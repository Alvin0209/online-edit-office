import crypto from 'node:crypto';
import cors from '@fastify/cors';
import Fastify from 'fastify';
import { Redis } from 'ioredis';
import jwt from 'jsonwebtoken';
import {
  type CollabJwtPayload,
  type DocRole,
  type DocType,
  EXCEL_TEMPLATES,
  STATELESS_EVENTS,
  extractAssetManifest,
  extractPlainTextExcerpt,
} from '@online-office/shared-schema';
import { encodeYDocSnapshotZstd } from '@online-office/shared-schema/node';
import { config } from './config.js';
import {
  detectDocTypeFromFileName,
  stripFileExtension,
} from './file-importer.js';
import {
  SEED_USERS,
  callCollabInternal,
  createDocumentWithInitialSnapshot,
  downloadS3,
  duplicateDocument,
  loadSnapshotBytes,
  pool,
  reconstructLatestYDoc,
  replaceDocDocumentFromFile,
  replacePptDocumentFromFile,
  restoreSnapshotWithNewEpoch,
  storeAssetBlob,
  uploadS3,
} from './db.js';

const app = Fastify({
  logger: true,
  bodyLimit: 50 * 1024 * 1024, // Support uploading Office / PDF files up to ~36MB binary
});

const valkeyPub = new Redis(config.valkeyUrl, {
  lazyConnect: true,
  maxRetriesPerRequest: 1,
});
valkeyPub.on('error', () => {
  // Non-fatal in single-node local mode; direct internal HTTP fallback remains active
});

await app.register(cors, {
  origin: true,
  credentials: true,
});

interface AuthUser {
  id: string;
  email: string;
  name: string;
  avatar_color: string;
}

const VALID_DOC_TYPES: DocType[] = ['doc', 'sheet', 'slide', 'pdf'];

const DEFAULT_TITLES: Record<DocType, string> = {
  doc: '未命名 Word 文档',
  sheet: '未命名 Excel 表格',
  slide: '未命名 PPT 演示',
  pdf: '未命名 PDF 文档',
};

async function resolveCurrentUser(userIdHeader?: string): Promise<AuthUser> {
  const targetId = userIdHeader || SEED_USERS.ALICE;
  const res = await pool.query<AuthUser>(
    `SELECT id, email, name, avatar_color FROM users WHERE id = $1`,
    [targetId],
  );
  if (!res.rows[0]) {
    throw Object.assign(new Error('Unknown user'), { statusCode: 401 });
  }
  return res.rows[0];
}

async function requireDocRole(
  docId: string,
  userId: string,
  allowed: DocRole[],
): Promise<DocRole> {
  const res = await pool.query<{ role: DocRole }>(
    `SELECT role FROM doc_acl WHERE doc_id = $1 AND user_id = $2`,
    [docId, userId],
  );
  const role = res.rows[0]?.role;
  if (!role || !allowed.includes(role)) {
    throw Object.assign(new Error('无权执行此操作'), { statusCode: 403 });
  }
  return role;
}

app.get('/health', async () => {
  await pool.query('SELECT 1');
  return { status: 'ok', service: 'online-office-api' };
});

app.get('/api/users', async () => {
  const res = await pool.query<AuthUser>(
    `SELECT id, email, name, avatar_color FROM users ORDER BY id ASC`,
  );
  return { users: res.rows };
});

app.get<{
  Querystring: {
    scope?: 'active' | 'trash';
    docType?: string;
    q?: string;
    starred?: string;
  };
}>('/api/docs', async (req) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const scope = req.query.scope === 'trash' ? 'trash' : 'active';
  const docTypeFilter =
    req.query.docType && VALID_DOC_TYPES.includes(req.query.docType as DocType)
      ? req.query.docType
      : null;
  const search = (req.query.q ?? '').trim();
  const starredOnly = req.query.starred === 'true';

  const params: unknown[] = [user.id];
  const conditions: string[] = [
    scope === 'trash' ? 'd.deleted_at IS NOT NULL' : 'd.deleted_at IS NULL',
  ];

  if (docTypeFilter) {
    params.push(docTypeFilter);
    conditions.push(`d.doc_type = $${params.length}`);
  }
  if (search) {
    params.push(`%${search}%`);
    conditions.push(`d.title ILIKE $${params.length}`);
  }
  if (starredOnly && scope === 'active') {
    conditions.push('d.is_starred = TRUE');
  }

  const res = await pool.query(
    `SELECT d.id, d.doc_type AS "docType", d.title, d.doc_epoch AS "docEpoch",
            d.latest_version_no AS "latestVersionNo", d.is_starred AS "isStarred",
            d.base_asset_id AS "baseAssetId",
            d.updated_at AS "updatedAt", d.created_at AS "createdAt",
            d.deleted_at AS "deletedAt", a.role,
            u.name AS "updatedByName"
       FROM documents d
       JOIN doc_acl a ON a.doc_id = d.id AND a.user_id = $1
       JOIN users u ON u.id = d.updated_by
      WHERE ${conditions.join(' AND ')}
      ORDER BY ${scope === 'trash' ? 'd.deleted_at DESC' : 'd.is_starred DESC, d.updated_at DESC'}`,
    params,
  );
  return { user, documents: res.rows };
});

app.post<{
  Body: {
    title?: string;
    docType?: DocType;
    initialText?: string;
    pdfBase64?: string;
    fileName?: string;
    fileBase64?: string;
  };
}>('/api/docs', async (req, reply) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  let docType: DocType =
    req.body?.docType && VALID_DOC_TYPES.includes(req.body.docType)
      ? req.body.docType
      : 'doc';

  if (req.body?.fileName && req.body?.fileBase64) {
    const detected = detectDocTypeFromFileName(req.body.fileName);
    if (!req.body.docType) {
      docType = detected;
    } else if (detected !== docType) {
      throw Object.assign(
        new Error(`所选文件（${req.body.fileName}）与当前文档类型不匹配，请切换对应类型或使用批量上传`),
        { statusCode: 400 },
      );
    }
  }

  const title =
    (req.body?.title ?? '').trim() ||
    (req.body?.fileName ? stripFileExtension(req.body.fileName) : '') ||
    DEFAULT_TITLES[docType];

  const created = await createDocumentWithInitialSnapshot({
    title,
    docType,
    creatorId: user.id,
    initialText: req.body?.initialText,
    pdfBase64: req.body?.pdfBase64,
    fileName: req.body?.fileName,
    fileBase64: req.body?.fileBase64,
    templateId: (req.body as { templateId?: string } | undefined)?.templateId,
  });
  return reply.code(201).send(created);
});

// List curated open-source enterprise Excel templates
app.get('/api/templates/excel', async () => {
  return { templates: EXCEL_TEMPLATES };
});

// Universal file import endpoint (used by single upload & batch multi-file upload)
app.post<{
  Body: {
    fileName: string;
    fileBase64: string;
    title?: string;
    docType?: DocType;
  };
}>('/api/docs/import', async (req, reply) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const fileName = (req.body?.fileName ?? '').trim();
  const fileBase64 = req.body?.fileBase64 ?? '';
  if (!fileName || !fileBase64) {
    throw Object.assign(new Error('缺少文件名或文件内容'), { statusCode: 400 });
  }

  const detectedType = detectDocTypeFromFileName(fileName);
  const docType =
    req.body?.docType && VALID_DOC_TYPES.includes(req.body.docType)
      ? req.body.docType
      : detectedType;
  if (docType !== detectedType) {
    throw Object.assign(
      new Error(`文件「${fileName}」类型识别为 ${detectedType}，与请求类型不一致`),
      { statusCode: 400 },
    );
  }

  const title = (req.body?.title ?? '').trim() || stripFileExtension(fileName) || DEFAULT_TITLES[docType];

  const created = await createDocumentWithInitialSnapshot({
    title,
    docType,
    creatorId: user.id,
    fileName,
    fileBase64,
  });
  return reply.code(201).send(created);
});

app.get<{ Params: { docId: string } }>('/api/docs/:docId/open', async (req) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const { docId } = req.params;
  const role = await requireDocRole(docId, user.id, [
    'owner',
    'editor',
    'commenter',
    'viewer',
  ]);

  const docRes = await pool.query<{
    id: string;
    doc_type: DocType;
    title: string;
    doc_epoch: number;
    latest_version_no: number;
    is_starred: boolean;
    base_asset_id: string | null;
    updated_at: string;
  }>(
    `SELECT id, doc_type, title, doc_epoch, latest_version_no, is_starred, base_asset_id, updated_at
       FROM documents WHERE id = $1 AND deleted_at IS NULL`,
    [docId],
  );
  const doc = docRes.rows[0];
  if (!doc) {
    throw Object.assign(new Error('文档不存在或已被移入回收站'), { statusCode: 404 });
  }

  const jwtPayload: CollabJwtPayload = {
    sub: user.id,
    name: user.name,
    avatarColor: user.avatar_color,
    docId: doc.id,
    docType: doc.doc_type,
    role,
    docEpoch: doc.doc_epoch,
  };

  const collabToken = jwt.sign(jwtPayload, config.jwtSecret, { expiresIn: '15m' });

  return {
    document: {
      id: doc.id,
      docType: doc.doc_type,
      title: doc.title,
      docEpoch: doc.doc_epoch,
      latestVersionNo: doc.latest_version_no,
      isStarred: doc.is_starred,
      baseAssetId: doc.base_asset_id,
      updatedAt: doc.updated_at,
    },
    role,
    user: {
      id: user.id,
      name: user.name,
      email: user.email,
      avatarColor: user.avatar_color,
    },
    collabToken,
    collabWsUrl: config.collabWsUrl,
  };
});

app.patch<{
  Params: { docId: string };
  Body: { title?: string; isStarred?: boolean };
}>('/api/docs/:docId', async (req) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const { docId } = req.params;
  await requireDocRole(docId, user.id, ['owner', 'editor']);

  const sets: string[] = ['updated_by = $2', 'updated_at = now()'];
  const values: unknown[] = [docId, user.id];

  if (typeof req.body?.title === 'string') {
    const trimmed = req.body.title.trim();
    if (!trimmed) {
      throw Object.assign(new Error('标题不能为空'), { statusCode: 400 });
    }
    values.push(trimmed);
    sets.push(`title = $${values.length}`);
  }

  if (typeof req.body?.isStarred === 'boolean') {
    values.push(req.body.isStarred);
    sets.push(`is_starred = $${values.length}`);
  }

  const res = await pool.query<{ title: string; is_starred: boolean }>(
    `UPDATE documents SET ${sets.join(', ')} WHERE id = $1 AND deleted_at IS NULL RETURNING title, is_starred`,
    values,
  );
  if (!res.rows[0]) {
    throw Object.assign(new Error('文档不存在'), { statusCode: 404 });
  }
  return { ok: true, title: res.rows[0].title, isStarred: res.rows[0].is_starred };
});

// Soft delete -> move to Recycle Bin
app.delete<{ Params: { docId: string } }>('/api/docs/:docId', async (req) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const { docId } = req.params;
  await requireDocRole(docId, user.id, ['owner', 'editor']);

  const res = await pool.query(
    `UPDATE documents
        SET deleted_at = now(), updated_by = $2, updated_at = now()
      WHERE id = $1 AND deleted_at IS NULL`,
    [docId, user.id],
  );
  if (res.rowCount === 0) {
    throw Object.assign(new Error('文档不存在或已删除'), { statusCode: 404 });
  }

  await callCollabInternal(`/internal/docs/${docId}/close-room`, {});
  return { ok: true };
});

// Recover from Recycle Bin
app.post<{ Params: { docId: string } }>('/api/docs/:docId/recover', async (req) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const { docId } = req.params;
  await requireDocRole(docId, user.id, ['owner', 'editor']);

  const res = await pool.query(
    `UPDATE documents
        SET deleted_at = NULL, updated_by = $2, updated_at = now()
      WHERE id = $1 AND deleted_at IS NOT NULL`,
    [docId, user.id],
  );
  if (res.rowCount === 0) {
    throw Object.assign(new Error('回收站中未找到该文档'), { statusCode: 404 });
  }
  return { ok: true };
});

// Permanent purge from Recycle Bin (Owner only)
app.delete<{ Params: { docId: string } }>('/api/docs/:docId/permanent', async (req) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const { docId } = req.params;
  await requireDocRole(docId, user.id, ['owner']);

  const client = await pool.connect();
  try {
    await client.query('BEGIN');
    await client.query(`UPDATE documents SET head_snapshot_id = NULL WHERE id = $1`, [docId]);
    const res = await client.query(
      `DELETE FROM documents WHERE id = $1 AND deleted_at IS NOT NULL`,
      [docId],
    );
    if (res.rowCount === 0) {
      await client.query('ROLLBACK');
      throw Object.assign(new Error('仅可彻底删除回收站中的文档'), { statusCode: 400 });
    }
    await client.query('COMMIT');
    return { ok: true };
  } catch (err) {
    await client.query('ROLLBACK');
    throw err;
  } finally {
    client.release();
  }
});

// Duplicate document (any suite type)
app.post<{ Params: { docId: string } }>('/api/docs/:docId/duplicate', async (req, reply) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const { docId } = req.params;
  await requireDocRole(docId, user.id, ['owner', 'editor', 'commenter', 'viewer']);
  const created = await duplicateDocument({ sourceDocId: docId, actorId: user.id });
  return reply.code(201).send(created);
});

// Replace PDF base file for a PDF document
app.post<{
  Params: { docId: string };
  Body: { pdfBase64: string; title?: string };
}>('/api/docs/:docId/replace-pdf', async (req) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const { docId } = req.params;
  await requireDocRole(docId, user.id, ['owner', 'editor']);
  if (!req.body?.pdfBase64) {
    throw Object.assign(new Error('缺少版式文档内容'), { statusCode: 400 });
  }
  const pdfBuf = Buffer.from(req.body.pdfBase64, 'base64');
  const stored = await storeAssetBlob({
    buffer: pdfBuf,
    mimeType: 'application/pdf',
    creatorId: user.id,
  });
  await pool.query(
    `UPDATE documents
        SET base_asset_id = $2,
            title = COALESCE($3, title),
            updated_by = $4,
            updated_at = now()
      WHERE id = $1 AND doc_type = 'pdf' AND deleted_at IS NULL`,
    [docId, stored.id, req.body.title?.trim() || null, user.id],
  );
  return { ok: true, baseAssetId: stored.id, byteSize: stored.byteSize };
});

// Re-import / replace a PPT slide deck with a local .pptx file (epoch-safe broadcast)
app.post<{
  Params: { docId: string };
  Body: { fileName: string; fileBase64: string; title?: string };
}>('/api/docs/:docId/replace-ppt', async (req) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const { docId } = req.params;
  await requireDocRole(docId, user.id, ['owner', 'editor']);
  if (!req.body?.fileBase64 || !req.body?.fileName) {
    throw Object.assign(new Error('缺少 PPT 文件内容'), { statusCode: 400 });
  }
  const detected = detectDocTypeFromFileName(req.body.fileName);
  if (detected !== 'slide') {
    throw Object.assign(new Error('仅支持上传 .pptx 格式文件'), { statusCode: 400 });
  }
  const result = await replacePptDocumentFromFile({
    docId,
    actorId: user.id,
    actorName: user.name,
    fileName: req.body.fileName,
    fileBuffer: Buffer.from(req.body.fileBase64, 'base64'),
    title: req.body.title,
  });
  return { ok: true, ...result };
});

// Re-import / replace a Word document with a local .docx/.md/.html file (epoch-safe broadcast)
app.post<{
  Params: { docId: string };
  Body: { fileName: string; fileBase64: string; title?: string };
}>('/api/docs/:docId/replace-doc', async (req) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const { docId } = req.params;
  await requireDocRole(docId, user.id, ['owner', 'editor']);
  if (!req.body?.fileBase64 || !req.body?.fileName) {
    throw Object.assign(new Error('缺少 Word 文档内容'), { statusCode: 400 });
  }
  const detected = detectDocTypeFromFileName(req.body.fileName);
  if (detected !== 'doc') {
    throw Object.assign(new Error('仅支持上传 .docx / .md / .txt / .html 格式文件'), { statusCode: 400 });
  }
  const result = await replaceDocDocumentFromFile({
    docId,
    actorId: user.id,
    actorName: user.name,
    fileName: req.body.fileName,
    fileBuffer: Buffer.from(req.body.fileBase64, 'base64'),
    title: req.body.title,
  });
  return { ok: true, ...result };
});

// Serve content-addressed binary assets (supports HTTP Range for PDF.js progressive streaming)
app.get<{ Params: { assetId: string } }>('/api/assets/:assetId', async (req, reply) => {
  const { assetId } = req.params;
  const res = await pool.query<{
    object_key: string;
    mime_type: string;
    byte_size: string;
  }>(
    `SELECT object_key, mime_type, byte_size::text FROM document_assets WHERE id = $1`,
    [assetId],
  );
  const asset = res.rows[0];
  if (!asset) {
    return reply.code(404).send({ error: '资源不存在' });
  }

  const buffer = await downloadS3(asset.object_key);
  const total = buffer.byteLength;
  const rangeHeader = req.headers.range;

  reply.header('Accept-Ranges', 'bytes');
  reply.header('Content-Type', asset.mime_type);
  reply.header('Cache-Control', 'public, max-age=31536000, immutable');

  if (rangeHeader && rangeHeader.startsWith('bytes=')) {
    const [startStr, endStr] = rangeHeader.replace('bytes=', '').split('-');
    const start = Math.max(0, Number(startStr) || 0);
    const end = Math.min(total - 1, endStr ? Number(endStr) : total - 1);
    const slice = buffer.subarray(start, end + 1);
    reply.code(206);
    reply.header('Content-Range', `bytes ${start}-${end}/${total}`);
    reply.header('Content-Length', slice.byteLength);
    return reply.send(slice);
  }

  reply.header('Content-Length', total);
  return reply.send(buffer);
});

app.get<{ Params: { docId: string } }>('/api/docs/:docId/acl', async (req) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const { docId } = req.params;
  await requireDocRole(docId, user.id, ['owner', 'editor', 'commenter', 'viewer']);
  const res = await pool.query(
    `SELECT a.user_id AS "userId", a.role, u.name, u.email, u.avatar_color AS "avatarColor"
       FROM doc_acl a
       JOIN users u ON u.id = a.user_id
      WHERE a.doc_id = $1
      ORDER BY u.id ASC`,
    [docId],
  );
  return { entries: res.rows };
});

app.put<{
  Params: { docId: string };
  Body: { userId: string; role: DocRole };
}>('/api/docs/:docId/acl', async (req) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const { docId } = req.params;
  await requireDocRole(docId, user.id, ['owner']);
  const { userId, role } = req.body;
  if (!['owner', 'editor', 'commenter', 'viewer'].includes(role)) {
    throw Object.assign(new Error('无效角色'), { statusCode: 400 });
  }
  await pool.query(
    `INSERT INTO doc_acl (doc_id, user_id, role, granted_by)
     VALUES ($1, $2, $3, $4)
     ON CONFLICT (doc_id, user_id)
     DO UPDATE SET role = EXCLUDED.role, granted_by = EXCLUDED.granted_by, updated_at = now()`,
    [docId, userId, role, user.id],
  );
  await callCollabInternal(`/internal/docs/${docId}/revoke-user`, { userId });
  return { ok: true };
});

app.get<{ Params: { docId: string } }>('/api/docs/:docId/snapshots', async (req) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const { docId } = req.params;
  await requireDocRole(docId, user.id, ['owner', 'editor', 'commenter', 'viewer']);

  const res = await pool.query(
    `SELECT s.id, s.doc_epoch AS "docEpoch", s.version_no AS "versionNo",
            s.snapshot_kind AS "snapshotKind", s.label, s.description,
            s.plain_text_excerpt AS "plainTextExcerpt",
            s.yjs_byte_size AS "yjsByteSize",
            s.ops_count AS "opsCount",
            s.is_pinned AS "isPinned",
            s.restored_from_snapshot_id AS "restoredFromSnapshotId",
            s.created_at AS "createdAt",
            u.name AS "createdByName"
       FROM doc_snapshots s
       LEFT JOIN users u ON u.id = s.created_by
      WHERE s.doc_id = $1
      ORDER BY s.version_no DESC
      LIMIT 100`,
    [docId],
  );
  return { snapshots: res.rows };
});

app.post<{
  Params: { docId: string };
  Body: { label?: string; description?: string };
}>('/api/docs/:docId/snapshots', async (req, reply) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const { docId } = req.params;
  await requireDocRole(docId, user.id, ['owner', 'editor']);

  await callCollabInternal(`/internal/docs/${docId}/flush`, { freeze: false });

  const reconstructed = await reconstructLatestYDoc(docId);
  const encoded = encodeYDocSnapshotZstd(reconstructed.ydoc);
  const excerpt = extractPlainTextExcerpt(reconstructed.ydoc, 500);
  const manifest = extractAssetManifest(reconstructed.ydoc);
  reconstructed.ydoc.destroy();

  const snapshotId = crypto.randomUUID();
  const label =
    (req.body?.label ?? '').trim() || `手动快照（${new Date().toLocaleTimeString('zh-CN')}）`;

  const client = await pool.connect();
  try {
    await client.query('BEGIN');
    const docRes = await client.query<{
      latest_version_no: number;
      head_snapshot_id: string | null;
      doc_epoch: number;
      latest_update_seq: string;
    }>(
      `SELECT latest_version_no, head_snapshot_id, doc_epoch, latest_update_seq::text
         FROM documents WHERE id = $1 FOR UPDATE`,
      [docId],
    );
    const docRow = docRes.rows[0];
    const nextVersionNo = docRow.latest_version_no + 1;

    let inlinePayload: Buffer | null = null;
    let objectKey: string | null = null;
    if (encoded.compressed.byteLength <= config.snapshotInlineMaxBytes) {
      inlinePayload = encoded.compressed;
    } else {
      objectKey = `snapshots/${docId}/e${docRow.doc_epoch}_v${nextVersionNo}_${snapshotId}.yjs.zst`;
      await uploadS3(objectKey, encoded.compressed, 'application/octet-stream');
    }

    await client.query(
      `INSERT INTO doc_snapshots (
         id, doc_id, doc_epoch, version_no, parent_snapshot_id,
         snapshot_kind, label, description, doc_type,
         compacted_up_to_seq, yjs_encoding, yjs_state_inline, yjs_state_object_key,
         yjs_state_vector, yjs_byte_size, yjs_sha256, plain_text_excerpt,
         asset_manifest, author_ids, created_by, ops_count, is_pinned
       ) VALUES (
         $1, $2, $3, $4, $5,
         'named_version', $6, $7, $8,
         $9, 'yjs-v2-zstd', $10, $11,
         $12, $13, $14, $15,
         $16::jsonb, $17::uuid[], $18, 0, TRUE
       )`,
      [
        snapshotId,
        docId,
        docRow.doc_epoch,
        nextVersionNo,
        docRow.head_snapshot_id,
        label,
        req.body?.description ?? null,
        reconstructed.docType,
        docRow.latest_update_seq,
        inlinePayload,
        objectKey,
        encoded.stateVector,
        encoded.compressed.byteLength,
        encoded.sha256,
        excerpt,
        JSON.stringify(manifest),
        [user.id],
        user.id,
      ],
    );

    await client.query(
      `UPDATE documents
          SET head_snapshot_id = $2, latest_version_no = $3, updated_at = now()
        WHERE id = $1`,
      [docId, snapshotId, nextVersionNo],
    );
    await client.query(
      `UPDATE doc_yjs_updates
          SET compacted_snapshot_id = $3
        WHERE doc_id = $1 AND doc_epoch = $2 AND seq <= $4 AND compacted_snapshot_id IS NULL`,
      [docId, docRow.doc_epoch, snapshotId, docRow.latest_update_seq],
    );
    await client.query('COMMIT');
    return reply.code(201).send({
      id: snapshotId,
      versionNo: nextVersionNo,
      label,
      yjsByteSize: encoded.compressed.byteLength,
    });
  } catch (err) {
    await client.query('ROLLBACK');
    throw err;
  } finally {
    client.release();
  }
});

app.get<{ Params: { docId: string; snapshotId: string } }>(
  '/api/docs/:docId/snapshots/:snapshotId/payload',
  async (req) => {
    const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
    const { docId, snapshotId } = req.params;
    await requireDocRole(docId, user.id, ['owner', 'editor', 'commenter', 'viewer']);

    const res = await pool.query<{
      id: string;
      version_no: number;
      doc_epoch: number;
      label: string | null;
      snapshot_kind: string;
      doc_type: DocType;
      yjs_encoding: string;
      yjs_state_inline: Buffer | null;
      yjs_state_object_key: string | null;
      plain_text_excerpt: string | null;
      created_at: string;
    }>(
      `SELECT id, version_no, doc_epoch, label, snapshot_kind, doc_type,
              yjs_encoding, yjs_state_inline, yjs_state_object_key,
              plain_text_excerpt, created_at
         FROM doc_snapshots
        WHERE id = $1 AND doc_id = $2`,
      [snapshotId, docId],
    );

    const snap = res.rows[0];
    if (!snap) {
      throw Object.assign(new Error('快照不存在'), { statusCode: 404 });
    }

    const rawV2 = await loadSnapshotBytes(snap);
    return {
      snapshot: {
        id: snap.id,
        versionNo: snap.version_no,
        docEpoch: snap.doc_epoch,
        label: snap.label,
        snapshotKind: snap.snapshot_kind,
        docType: snap.doc_type,
        plainTextExcerpt: snap.plain_text_excerpt,
        createdAt: snap.created_at,
      },
      yjsUpdateV2Base64: Buffer.from(rawV2).toString('base64'),
    };
  },
);

app.post<{
  Params: { docId: string };
  Body: { targetSnapshotId: string };
}>('/api/docs/:docId/restore', async (req) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const { docId } = req.params;
  await requireDocRole(docId, user.id, ['owner', 'editor']);

  if (!req.body?.targetSnapshotId) {
    throw Object.assign(new Error('缺少目标快照编号'), { statusCode: 400 });
  }

  const result = await restoreSnapshotWithNewEpoch({
    docId,
    targetSnapshotId: req.body.targetSnapshotId,
    actorId: user.id,
    actorName: user.name,
  });

  try {
    if (valkeyPub.status === 'wait') await valkeyPub.connect();
    await valkeyPub.publish(
      'online-office:control',
      JSON.stringify({
        type: STATELESS_EVENTS.EPOCH_RESET,
        docId,
        newEpoch: result.newEpoch,
        versionNo: result.versionNo,
        restoredBy: user.name,
        timestamp: Date.now(),
      }),
    );
  } catch {
    // Direct HTTP fallback handles local single-node collab
  }

  return { ok: true, ...result };
});

async function start() {
  await app.listen({ port: config.port, host: '0.0.0.0' });
  console.log(`[api] Fastify server listening on http://localhost:${config.port}`);
}

start().catch((err) => {
  app.log.error(err);
  process.exit(1);
});
