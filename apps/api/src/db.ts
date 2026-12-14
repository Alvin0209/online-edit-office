import crypto from 'node:crypto';
import {
  CreateBucketCommand,
  GetObjectCommand,
  HeadBucketCommand,
  PutObjectCommand,
  S3Client,
} from '@aws-sdk/client-s3';
import { PDFDocument, StandardFonts, rgb } from 'pdf-lib';
import pg from 'pg';
import * as Y from 'yjs';
import {
  type DocType,
  YDOC_ROOTS,
  extractAssetManifest,
  extractPlainTextExcerpt,
  initializeUnifiedYDoc,
  populateYDocFromExcelTemplate,
} from '@online-office/shared-schema';
import {
  decodeYDocSnapshot,
  encodeYDocSnapshotZstd,
  sha256Hex,
} from '@online-office/shared-schema/node';
import { config } from './config.js';
import { populateYDocFromUploadedFile } from './file-importer.js';

export const DEFAULT_WORKSPACE_ID = '00000000-0000-4000-8000-000000000001';

export const SEED_USERS = {
  ALICE: '11111111-1111-4111-8111-111111111111',
  BOB: '22222222-2222-4222-8222-222222222222',
  CAROL: '33333333-3333-4333-8333-333333333333',
  DAVE: '44444444-4444-4444-8444-444444444444',
} as const;

export const pool = new pg.Pool({
  connectionString: config.databaseUrl,
  max: 20,
});

export const s3 = new S3Client({
  endpoint: config.s3.endpoint,
  region: config.s3.region,
  forcePathStyle: true,
  credentials: {
    accessKeyId: config.s3.accessKeyId,
    secretAccessKey: config.s3.secretAccessKey,
  },
});

let bucketReady = false;
export async function ensureS3Bucket(): Promise<void> {
  if (bucketReady) return;
  try {
    await s3.send(new HeadBucketCommand({ Bucket: config.s3.bucket }));
    bucketReady = true;
  } catch {
    try {
      await s3.send(new CreateBucketCommand({ Bucket: config.s3.bucket }));
      bucketReady = true;
    } catch (err) {
      console.warn('[api:s3] bucket setup warning:', (err as Error).message);
    }
  }
}

export async function uploadS3(key: string, body: Buffer, contentType: string): Promise<void> {
  await ensureS3Bucket();
  await s3.send(
    new PutObjectCommand({
      Bucket: config.s3.bucket,
      Key: key,
      Body: body,
      ContentType: contentType,
    }),
  );
}

export async function downloadS3(key: string): Promise<Buffer> {
  const out = await s3.send(new GetObjectCommand({ Bucket: config.s3.bucket, Key: key }));
  const bytes = await out.Body?.transformToByteArray();
  if (!bytes) throw new Error(`Missing S3 object: ${key}`);
  return Buffer.from(bytes);
}

/**
 * Generates a clean 2-page vector PDF using pdf-lib (MIT) when a user creates
 * a collaborative PDF document without uploading a local file first.
 */
export async function generateStarterPdfBuffer(): Promise<Buffer> {
  const pdfDoc = await PDFDocument.create();
  const fontBold = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
  const fontRegular = await pdfDoc.embedFont(StandardFonts.Helvetica);

  const page1 = pdfDoc.addPage([595.28, 841.89]); // A4
  page1.drawRectangle({ x: 40, y: 710, width: 515, height: 86, color: rgb(0.06, 0.1, 0.2) });
  page1.drawText('COLLABORATIVE PDF WORKSPACE', {
    x: 64,
    y: 758,
    size: 20,
    font: fontBold,
    color: rgb(1, 1, 1),
  });
  page1.drawText('Page 1 / 2  |  Real-Time Multi-User Annotation Canvas', {
    x: 64,
    y: 730,
    size: 11,
    font: fontRegular,
    color: rgb(0.75, 0.85, 0.98),
  });

  const sections = [
    { y: 650, title: '1. Immutable Base Layer + CRDT Overlay', body: 'Original PDF bytes stay immutable in SeaweedFS S3 (SHA-256 content addressed).' },
    { y: 550, title: '2. Resolution-Independent Normalized Coordinates', body: 'All highlights, ink drawings, and sticky notes use [0..1] coordinates synced via Yjs.' },
    { y: 450, title: '3. Instant Multi-User Review & Flattened Export', body: 'Use the toolbar above to highlight, draw ink, add notes, or upload your own PDF.' },
  ];

  for (const sec of sections) {
    page1.drawRectangle({
      x: 44,
      y: sec.y - 36,
      width: 507,
      height: 76,
      color: rgb(0.97, 0.98, 1),
      borderColor: rgb(0.84, 0.89, 0.96),
      borderWidth: 1,
    });
    page1.drawText(sec.title, { x: 60, y: sec.y + 14, size: 14, font: fontBold, color: rgb(0.08, 0.15, 0.3) });
    page1.drawText(sec.body, { x: 60, y: sec.y - 12, size: 11, font: fontRegular, color: rgb(0.28, 0.35, 0.45) });
  }

  page1.drawRectangle({
    x: 44,
    y: 120,
    width: 507,
    height: 260,
    borderColor: rgb(0.8, 0.85, 0.92),
    borderWidth: 1,
    color: rgb(0.99, 0.99, 1),
  });
  page1.drawText('Annotation & Drawing Area (Try Highlight / Ink / Sticky Note here)', {
    x: 110,
    y: 250,
    size: 12,
    font: fontRegular,
    color: rgb(0.55, 0.62, 0.72),
  });

  const page2 = pdfDoc.addPage([595.28, 841.89]);
  page2.drawText('Page 2 / 2 - Review Sign-off & Checklist', {
    x: 52,
    y: 770,
    size: 18,
    font: fontBold,
    color: rgb(0.08, 0.15, 0.3),
  });
  for (let i = 0; i < 6; i++) {
    const y = 700 - i * 70;
    page2.drawRectangle({
      x: 52,
      y: y - 24,
      width: 490,
      height: 48,
      borderColor: rgb(0.86, 0.89, 0.94),
      borderWidth: 1,
    });
    page2.drawText(`Review Item #${i + 1} - Click to annotate or leave comments`, {
      x: 68,
      y: y - 5,
      size: 12,
      font: fontRegular,
      color: rgb(0.25, 0.32, 0.42),
    });
  }

  const bytes = await pdfDoc.save();
  return Buffer.from(bytes);
}

/**
 * Content-addressed binary storage (SHA-256 deduplicated in document_assets + SeaweedFS S3).
 */
export async function storeAssetBlob(params: {
  buffer: Buffer;
  mimeType: string;
  creatorId: string;
  meta?: Record<string, unknown>;
}): Promise<{ id: string; sha256: string; objectKey: string; byteSize: number }> {
  const sha256 = sha256Hex(params.buffer);
  const existing = await pool.query<{
    id: string;
    object_key: string;
    byte_size: string;
  }>(
    `SELECT id, object_key, byte_size::text
       FROM document_assets
      WHERE workspace_id = $1 AND sha256 = $2`,
    [DEFAULT_WORKSPACE_ID, sha256],
  );

  if (existing.rows[0]) {
    await pool.query(
      `UPDATE document_assets SET ref_count = ref_count + 1, gc_eligible_at = NULL WHERE id = $1`,
      [existing.rows[0].id],
    );
    return {
      id: existing.rows[0].id,
      sha256,
      objectKey: existing.rows[0].object_key,
      byteSize: Number(existing.rows[0].byte_size),
    };
  }

  const assetId = crypto.randomUUID();
  const objectKey = `blobs/${sha256.slice(0, 2)}/${sha256.slice(2, 4)}/${sha256}`;
  await uploadS3(objectKey, params.buffer, params.mimeType);

  await pool.query(
    `INSERT INTO document_assets
       (id, workspace_id, sha256, object_key, mime_type, byte_size, meta_json, ref_count, created_by)
     VALUES ($1, $2, $3, $4, $5, $6, $7::jsonb, 1, $8)`,
    [
      assetId,
      DEFAULT_WORKSPACE_ID,
      sha256,
      objectKey,
      params.mimeType,
      params.buffer.byteLength,
      JSON.stringify(params.meta ?? {}),
      params.creatorId,
    ],
  );

  return { id: assetId, sha256, objectKey, byteSize: params.buffer.byteLength };
}

export async function loadSnapshotBytes(snap: {
  yjs_encoding: string;
  yjs_state_inline: Buffer | null;
  yjs_state_object_key: string | null;
}): Promise<Uint8Array> {
  const raw = snap.yjs_state_inline
    ? snap.yjs_state_inline
    : await downloadS3(snap.yjs_state_object_key!);
  return decodeYDocSnapshot(raw, snap.yjs_encoding);
}

/**
 * Reconstructs the full latest Y.Doc from PostgreSQL (head snapshot + uncompacted WAL).
 */
export async function reconstructLatestYDoc(docId: string): Promise<{
  ydoc: Y.Doc;
  docEpoch: number;
  latestUpdateSeq: string;
  docType: DocType;
  title: string;
  baseAssetId: string | null;
  parentFolderId: string | null;
}> {
  const docRes = await pool.query<{
    doc_type: DocType;
    title: string;
    doc_epoch: number;
    latest_update_seq: string;
    head_snapshot_id: string | null;
    base_asset_id: string | null;
    parent_folder_id: string | null;
  }>(
    `SELECT doc_type, title, doc_epoch, latest_update_seq::text, head_snapshot_id, base_asset_id, parent_folder_id
       FROM documents
      WHERE id = $1 AND deleted_at IS NULL`,
    [docId],
  );
  const docRow = docRes.rows[0];
  if (!docRow) throw new Error('Document not found');

  const ydoc = new Y.Doc();
  let compactedSeq = '0';

  if (docRow.head_snapshot_id) {
    const snapRes = await pool.query<{
      yjs_encoding: string;
      yjs_state_inline: Buffer | null;
      yjs_state_object_key: string | null;
      compacted_up_to_seq: string;
    }>(
      `SELECT yjs_encoding, yjs_state_inline, yjs_state_object_key, compacted_up_to_seq::text
         FROM doc_snapshots WHERE id = $1`,
      [docRow.head_snapshot_id],
    );
    if (snapRes.rows[0]) {
      compactedSeq = snapRes.rows[0].compacted_up_to_seq;
      const v2 = await loadSnapshotBytes(snapRes.rows[0]);
      Y.applyUpdateV2(ydoc, v2);
    }
  }

  const walRes = await pool.query<{ encoding: string; update_data: Buffer }>(
    `SELECT encoding, update_data
       FROM doc_yjs_updates
      WHERE doc_id = $1 AND doc_epoch = $2 AND seq > $3
      ORDER BY seq ASC`,
    [docId, docRow.doc_epoch, compactedSeq],
  );
  for (const row of walRes.rows) {
    if (row.encoding === 'yjs-v2') {
      Y.applyUpdateV2(ydoc, new Uint8Array(row.update_data));
    } else {
      Y.applyUpdate(ydoc, new Uint8Array(row.update_data));
    }
  }

  return {
    ydoc,
    docEpoch: docRow.doc_epoch,
    latestUpdateSeq: docRow.latest_update_seq,
    docType: docRow.doc_type,
    title: docRow.title,
    baseAssetId: docRow.base_asset_id,
    parentFolderId: docRow.parent_folder_id,
  };
}

async function persistNewDocumentFromYDoc(params: {
  docId: string;
  title: string;
  docType: DocType;
  creatorId: string;
  ydoc: Y.Doc;
  baseAssetId?: string | null;
  parentFolderId?: string | null;
  initialLabel?: string;
}): Promise<{
  id: string;
  docType: DocType;
  title: string;
  docEpoch: number;
  versionNo: number;
  parentFolderId: string | null;
}> {
  const snapshotId = crypto.randomUUID();
  const encoded = encodeYDocSnapshotZstd(params.ydoc);
  const excerpt = extractPlainTextExcerpt(params.ydoc, 500);
  const assetManifest = extractAssetManifest(params.ydoc);

  let inlinePayload: Buffer | null = null;
  let objectKey: string | null = null;
  if (encoded.compressed.byteLength <= config.snapshotInlineMaxBytes) {
    inlinePayload = encoded.compressed;
  } else {
    objectKey = `snapshots/${params.docId}/e1_v1_${snapshotId}.yjs.zst`;
    await uploadS3(objectKey, encoded.compressed, 'application/octet-stream');
  }

  const client = await pool.connect();
  try {
    await client.query('BEGIN');
    await client.query(
      `INSERT INTO documents
         (id, workspace_id, parent_folder_id, doc_type, title, doc_epoch, latest_version_no, latest_update_seq, head_snapshot_id, base_asset_id, created_by, updated_by)
       VALUES ($1, $2, $3, $4, $5, 1, 1, 0, $6, $7, $8, $8)`,
      [
        params.docId,
        DEFAULT_WORKSPACE_ID,
        params.parentFolderId ?? null,
        params.docType,
        params.title,
        snapshotId,
        params.baseAssetId ?? null,
        params.creatorId,
      ],
    );

    await client.query(
      `INSERT INTO doc_snapshots (
         id, doc_id, doc_epoch, version_no, snapshot_kind, label, doc_type,
         compacted_up_to_seq, yjs_encoding, yjs_state_inline, yjs_state_object_key,
         yjs_state_vector, yjs_byte_size, yjs_sha256, plain_text_excerpt,
         asset_manifest, author_ids, created_by, ops_count, is_pinned
       ) VALUES (
         $1, $2, 1, 1, 'initial', $3, $4,
         0, 'yjs-v2-zstd', $5, $6,
         $7, $8, $9, $10,
         $11::jsonb, $12::uuid[], $13, 0, TRUE
       )`,
      [
        snapshotId,
        params.docId,
        params.initialLabel ?? '初始版本',
        params.docType,
        inlinePayload,
        objectKey,
        encoded.stateVector,
        encoded.compressed.byteLength,
        encoded.sha256,
        excerpt,
        JSON.stringify(assetManifest),
        [params.creatorId],
        params.creatorId,
      ],
    );

    const defaultAcls: Array<[string, string]> = [
      [params.creatorId, 'owner'],
      [SEED_USERS.ALICE, params.creatorId === SEED_USERS.ALICE ? 'owner' : 'editor'],
      [SEED_USERS.BOB, params.creatorId === SEED_USERS.BOB ? 'owner' : 'editor'],
      [SEED_USERS.CAROL, params.creatorId === SEED_USERS.CAROL ? 'owner' : 'commenter'],
      [SEED_USERS.DAVE, params.creatorId === SEED_USERS.DAVE ? 'owner' : 'viewer'],
    ];

    const seen = new Set<string>();
    for (const [uid, role] of defaultAcls) {
      if (seen.has(uid)) continue;
      seen.add(uid);
      await client.query(
        `INSERT INTO doc_acl (doc_id, user_id, role, granted_by)
         VALUES ($1, $2, $3, $4)
         ON CONFLICT (doc_id, user_id) DO NOTHING`,
        [params.docId, uid, role, params.creatorId],
      );
    }

    await client.query('COMMIT');
    return {
      id: params.docId,
      docType: params.docType,
      title: params.title,
      docEpoch: 1,
      versionNo: 1,
      parentFolderId: params.parentFolderId ?? null,
    };
  } catch (err) {
    await client.query('ROLLBACK');
    throw err;
  } finally {
    client.release();
  }
}

/**
 * Creates a brand-new document (doc / sheet / slide / pdf) with initial v1 snapshot.
 * Supports importing local Word (.docx/.md/.txt/.html), Excel (.xlsx/.csv/.tsv),
 * PPT (.pptx), and PDF (.pdf) files directly into collaborative CRDT Y.Doc state.
 */
export async function createDocumentWithInitialSnapshot(params: {
  title: string;
  docType: DocType;
  creatorId: string;
  initialText?: string;
  pdfBase64?: string;
  fileName?: string;
  fileBase64?: string;
  templateId?: string;
  parentFolderId?: string | null;
}): Promise<{
  id: string;
  docType: DocType;
  title: string;
  docEpoch: number;
  versionNo: number;
  parentFolderId: string | null;
  importSummary?: string;
}> {
  const docId = crypto.randomUUID();
  let baseAssetId: string | undefined;
  let baseAssetSha256: string | undefined;
  let baseAssetByteSize = 0;

  const rawBase64 = params.fileBase64 ?? (params.docType === 'pdf' ? params.pdfBase64 : undefined);
  const uploadedBuffer = rawBase64 ? Buffer.from(rawBase64, 'base64') : null;

  if (params.docType === 'pdf') {
    let pdfBuf: Buffer;
    if (uploadedBuffer) {
      const head = uploadedBuffer.subarray(0, 1024).toString('latin1');
      if (!head.includes('%PDF-')) {
        throw Object.assign(new Error('上传的文件不是有效的 PDF 文档'), { statusCode: 400 });
      }
      pdfBuf = uploadedBuffer;
    } else {
      pdfBuf = await generateStarterPdfBuffer();
    }
    const stored = await storeAssetBlob({
      buffer: pdfBuf,
      mimeType: 'application/pdf',
      creatorId: params.creatorId,
    });
    baseAssetId = stored.id;
    baseAssetSha256 = stored.sha256;
    baseAssetByteSize = stored.byteSize;
  } else if (uploadedBuffer && (params.docType === 'slide' || params.docType === 'doc' || params.docType === 'sheet')) {
    const mimeByType: Record<string, string> = {
      slide: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      doc: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      sheet: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    };
    const stored = await storeAssetBlob({
      buffer: uploadedBuffer,
      mimeType: mimeByType[params.docType] ?? 'application/octet-stream',
      creatorId: params.creatorId,
    });
    baseAssetId = stored.id;
    baseAssetSha256 = stored.sha256;
    baseAssetByteSize = stored.byteSize;
  }

  const ydoc = new Y.Doc();
  let importSummary: string | undefined;
  let initialLabel = '初始版本';
  try {
    if (uploadedBuffer) {
      const stats = await populateYDocFromUploadedFile({
        ydoc,
        docId,
        docType: params.docType,
        title: params.title,
        fileName: params.fileName || `${params.title}.${params.docType === 'doc' ? 'docx' : params.docType === 'sheet' ? 'xlsx' : params.docType === 'slide' ? 'pptx' : 'pdf'}`,
        fileBuffer: uploadedBuffer,
        baseAssetId,
        baseAssetSha256,
        storeMediaAsset: async ({ buffer, mimeType }) => {
          const saved = await storeAssetBlob({
            buffer,
            mimeType,
            creatorId: params.creatorId,
          });
          return { ...saved, mimeType };
        },
      });
      importSummary = stats.summary;
      if (params.fileName) initialLabel = `本地导入：${params.fileName}`;
    } else if (params.docType === 'sheet' && params.templateId) {
      const tpl = populateYDocFromExcelTemplate({
        ydoc,
        docId,
        title: params.title,
        templateId: params.templateId,
      });
      importSummary = tpl.summary;
      initialLabel = `模板创建：${tpl.templateName}`;
    } else {
      initializeUnifiedYDoc(ydoc, {
        docId,
        docType: params.docType,
        title: params.title,
        docEpoch: 1,
        baseAssetId,
        baseAssetSha256,
        initialText:
          params.initialText ??
          (params.docType === 'doc'
            ? '欢迎使用云协办公多人协同文档工作台！打开多个浏览器标签页并在左侧切换不同协作者，即可体验毫秒级多人协同编辑、实时彩色光标、离线续写与安全版本回滚。'
            : undefined),
      });
    }

    if (baseAssetId && baseAssetSha256) {
      ydoc.transact(() => {
        ydoc.getMap(YDOC_ROOTS.ASSETS).set(baseAssetId!, {
          assetId: baseAssetId,
          sha256: baseAssetSha256,
          mimeType:
            params.docType === 'pdf'
              ? 'application/pdf'
              : params.docType === 'slide'
                ? 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
                : params.docType === 'doc'
                  ? 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
                  : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          byteSize: baseAssetByteSize,
          refType: params.docType === 'pdf' ? 'pdf_base' : `${params.docType}_source`,
        });
      }, 'system-init');
    }

    const created = await persistNewDocumentFromYDoc({
      docId,
      title: params.title,
      docType: params.docType,
      creatorId: params.creatorId,
      ydoc,
      baseAssetId,
      parentFolderId: params.parentFolderId ?? null,
      initialLabel,
    });
    return { ...created, importSummary };
  } finally {
    ydoc.destroy();
  }
}

/**
 * Clones an existing document (including its latest CRDT content & PDF base asset) into a new document.
 */
export async function duplicateDocument(params: {
  sourceDocId: string;
  actorId: string;
}): Promise<{ id: string; docType: DocType; title: string; docEpoch: number; versionNo: number }> {
  await callCollabInternal(`/internal/docs/${params.sourceDocId}/flush`, { freeze: false });
  const src = await reconstructLatestYDoc(params.sourceDocId);
  const newDocId = crypto.randomUUID();
  const newTitle = `${src.title}（副本）`;

  try {
    src.ydoc.transact(() => {
      const meta = src.ydoc.getMap(YDOC_ROOTS.META);
      meta.set('docId', newDocId);
      meta.set('title', newTitle);
      meta.set('docEpoch', 1);
    }, 'system-clone');

    return await persistNewDocumentFromYDoc({
      docId: newDocId,
      title: newTitle,
      docType: src.docType,
      creatorId: params.actorId,
      ydoc: src.ydoc,
      baseAssetId: src.baseAssetId,
      parentFolderId: src.parentFolderId,
      initialLabel: '由原文档复制创建',
    });
  } finally {
    src.ydoc.destroy();
  }
}

export async function callCollabInternal(
  pathName: string,
  payload: Record<string, unknown>,
): Promise<Record<string, unknown> | null> {
  try {
    const res = await fetch(`${config.collabInternalUrl}${pathName}`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
    });
    if (!res.ok) return null;
    return (await res.json()) as Record<string, unknown>;
  } catch (err) {
    console.warn(`[api->collab] internal call ${pathName} failed:`, (err as Error).message);
    return null;
  }
}

export async function restoreSnapshotWithNewEpoch(params: {
  docId: string;
  targetSnapshotId: string;
  actorId: string;
  actorName: string;
}): Promise<{ newEpoch: number; versionNo: number; snapshotId: string }> {
  await callCollabInternal(`/internal/docs/${params.docId}/flush`, {
    freeze: true,
    createBackup: true,
    createdBy: params.actorId,
  });

  const client = await pool.connect();
  try {
    await client.query('BEGIN');

    const docRes = await client.query<{
      doc_type: DocType;
      schema_version: string;
      doc_epoch: number;
      latest_version_no: number;
      head_snapshot_id: string | null;
    }>(
      `SELECT doc_type, schema_version, doc_epoch, latest_version_no, head_snapshot_id
         FROM documents
        WHERE id = $1 AND deleted_at IS NULL
        FOR UPDATE`,
      [params.docId],
    );
    const docRow = docRes.rows[0];
    if (!docRow) throw new Error('Document not found');

    const targetRes = await client.query<{
      id: string;
      version_no: number;
      yjs_encoding: string;
      yjs_state_inline: Buffer | null;
      yjs_state_object_key: string | null;
      asset_manifest: unknown;
    }>(
      `SELECT id, version_no, yjs_encoding, yjs_state_inline, yjs_state_object_key, asset_manifest
         FROM doc_snapshots
        WHERE id = $1 AND doc_id = $2`,
      [params.targetSnapshotId, params.docId],
    );
    const targetSnap = targetRes.rows[0];
    if (!targetSnap) throw new Error('Target snapshot not found');

    const targetV2 = await loadSnapshotBytes(targetSnap);
    const newEpoch = docRow.doc_epoch + 1;
    const nextVersionNo = docRow.latest_version_no + 1;

    const restoredDoc = new Y.Doc({ gc: true });
    Y.applyUpdateV2(restoredDoc, targetV2);
    restoredDoc.transact(() => {
      restoredDoc.getMap(YDOC_ROOTS.META).set('docEpoch', newEpoch);
    }, 'system-restore');

    const encoded = encodeYDocSnapshotZstd(restoredDoc);
    const excerpt = extractPlainTextExcerpt(restoredDoc, 500);
    const manifest = extractAssetManifest(restoredDoc);
    restoredDoc.destroy();

    const newSnapshotId = crypto.randomUUID();
    let inlinePayload: Buffer | null = null;
    let objectKey: string | null = null;
    if (encoded.compressed.byteLength <= config.snapshotInlineMaxBytes) {
      inlinePayload = encoded.compressed;
    } else {
      objectKey = `snapshots/${params.docId}/e${newEpoch}_v${nextVersionNo}_${newSnapshotId}.yjs.zst`;
      await uploadS3(objectKey, encoded.compressed, 'application/octet-stream');
    }

    await client.query(
      `INSERT INTO doc_snapshots (
         id, doc_id, doc_epoch, version_no, parent_snapshot_id, restored_from_snapshot_id,
         snapshot_kind, label, description, doc_type, schema_version,
         compacted_up_to_seq, yjs_encoding, yjs_state_inline, yjs_state_object_key,
         yjs_state_vector, yjs_byte_size, yjs_sha256, plain_text_excerpt,
         asset_manifest, author_ids, created_by, ops_count, is_pinned
       ) VALUES (
         $1, $2, $3, $4, $5, $6,
         'named_version', $7, $8, $9, $10,
         0, 'yjs-v2-zstd', $11, $12,
         $13, $14, $15, $16,
         $17::jsonb, $18::uuid[], $19, 0, TRUE
       )`,
      [
        newSnapshotId,
        params.docId,
        newEpoch,
        nextVersionNo,
        docRow.head_snapshot_id,
        targetSnap.id,
        `从第 ${targetSnap.version_no} 版恢复`,
        `由 ${params.actorName} 执行安全版本回滚（第 ${docRow.doc_epoch} 纪元 → 第 ${newEpoch} 纪元）`,
        docRow.doc_type,
        docRow.schema_version,
        inlinePayload,
        objectKey,
        encoded.stateVector,
        encoded.compressed.byteLength,
        encoded.sha256,
        excerpt,
        JSON.stringify(manifest),
        [params.actorId],
        params.actorId,
      ],
    );

    await client.query(
      `UPDATE documents
          SET doc_epoch = $2,
              latest_version_no = $3,
              latest_update_seq = 0,
              head_snapshot_id = $4,
              updated_by = $5,
              updated_at = now()
        WHERE id = $1`,
      [params.docId, newEpoch, nextVersionNo, newSnapshotId, params.actorId],
    );

    await client.query('COMMIT');

    await callCollabInternal(`/internal/docs/${params.docId}/epoch-reset`, {
      newEpoch,
      versionNo: nextVersionNo,
      restoredBy: params.actorName,
    });

    return { newEpoch, versionNo: nextVersionNo, snapshotId: newSnapshotId };
  } catch (err) {
    await client.query('ROLLBACK');
    await callCollabInternal(`/internal/docs/${params.docId}/unfreeze`, {});
    throw err;
  } finally {
    client.release();
  }
}

/**
 * Replaces an existing slide document's Y.Doc with a newly parsed high-fidelity .pptx upload,
 * safely incrementing doc_epoch so all active collaborators switch cleanly without ghost merges.
 */
export async function replacePptDocumentFromFile(params: {
  docId: string;
  actorId: string;
  actorName: string;
  fileName: string;
  fileBuffer: Buffer;
  title?: string;
}): Promise<{ newEpoch: number; versionNo: number; importSummary: string }> {
  await callCollabInternal(`/internal/docs/${params.docId}/flush`, {
    freeze: true,
    createBackup: true,
    createdBy: params.actorId,
  });

  const client = await pool.connect();
  try {
    await client.query('BEGIN');
    const docRes = await client.query<{
      doc_type: DocType;
      title: string;
      schema_version: string;
      doc_epoch: number;
      latest_version_no: number;
      head_snapshot_id: string | null;
    }>(
      `SELECT doc_type, title, schema_version, doc_epoch, latest_version_no, head_snapshot_id
         FROM documents
        WHERE id = $1 AND doc_type = 'slide' AND deleted_at IS NULL
        FOR UPDATE`,
      [params.docId],
    );
    const docRow = docRes.rows[0];
    if (!docRow) throw Object.assign(new Error('未找到对应的 PPT 文档'), { statusCode: 404 });

    const newEpoch = docRow.doc_epoch + 1;
    const nextVersionNo = docRow.latest_version_no + 1;
    const nextTitle = params.title?.trim() || docRow.title;

    const storedPptxSource = await storeAssetBlob({
      buffer: params.fileBuffer,
      mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      creatorId: params.actorId,
    });

    const ydoc = new Y.Doc({ gc: true });
    let importSummary = '';
    try {
      const stats = await populateYDocFromUploadedFile({
        ydoc,
        docId: params.docId,
        docType: 'slide',
        title: nextTitle,
        fileName: params.fileName,
        fileBuffer: params.fileBuffer,
        storeMediaAsset: async ({ buffer, mimeType }) => {
          const saved = await storeAssetBlob({
            buffer,
            mimeType,
            creatorId: params.actorId,
          });
          return { ...saved, mimeType };
        },
      });
      importSummary = stats.summary;
      ydoc.transact(() => {
        ydoc.getMap(YDOC_ROOTS.META).set('docEpoch', newEpoch);
        ydoc.getMap(YDOC_ROOTS.ASSETS).set(storedPptxSource.id, {
          assetId: storedPptxSource.id,
          sha256: storedPptxSource.sha256,
          mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
          byteSize: storedPptxSource.byteSize,
          refType: 'pptx_source',
        });
      }, 'system-import');

      const encoded = encodeYDocSnapshotZstd(ydoc);
      const excerpt = extractPlainTextExcerpt(ydoc, 500);
      const manifest = extractAssetManifest(ydoc);

      const newSnapshotId = crypto.randomUUID();
      let inlinePayload: Buffer | null = null;
      let objectKey: string | null = null;
      if (encoded.compressed.byteLength <= config.snapshotInlineMaxBytes) {
        inlinePayload = encoded.compressed;
      } else {
        objectKey = `snapshots/${params.docId}/e${newEpoch}_v${nextVersionNo}_${newSnapshotId}.yjs.zst`;
        await uploadS3(objectKey, encoded.compressed, 'application/octet-stream');
      }

      await client.query(
        `INSERT INTO doc_snapshots (
           id, doc_id, doc_epoch, version_no, parent_snapshot_id,
           snapshot_kind, label, description, doc_type, schema_version,
           compacted_up_to_seq, yjs_encoding, yjs_state_inline, yjs_state_object_key,
           yjs_state_vector, yjs_byte_size, yjs_sha256, plain_text_excerpt,
           asset_manifest, author_ids, created_by, ops_count, is_pinned
         ) VALUES (
           $1, $2, $3, $4, $5,
           'named_version', $6, $7, 'slide', $8,
           0, 'yjs-v2-zstd', $9, $10,
           $11, $12, $13, $14,
           $15::jsonb, $16::uuid[], $17, 0, TRUE
         )`,
        [
          newSnapshotId,
          params.docId,
          newEpoch,
          nextVersionNo,
          docRow.head_snapshot_id,
          `重新导入 PPT：${params.fileName}`,
          `由 ${params.actorName} 重新高保真解析导入（${importSummary}）`,
          docRow.schema_version,
          inlinePayload,
          objectKey,
          encoded.stateVector,
          encoded.compressed.byteLength,
          encoded.sha256,
          excerpt,
          JSON.stringify(manifest),
          [params.actorId],
          params.actorId,
        ],
      );

      await client.query(
        `UPDATE documents
            SET title = $2,
                doc_epoch = $3,
                latest_version_no = $4,
                latest_update_seq = 0,
                head_snapshot_id = $5,
                base_asset_id = $6,
                updated_by = $7,
                updated_at = now()
          WHERE id = $1`,
        [
          params.docId,
          nextTitle,
          newEpoch,
          nextVersionNo,
          newSnapshotId,
          storedPptxSource.id,
          params.actorId,
        ],
      );
    } finally {
      ydoc.destroy();
    }

    await client.query('COMMIT');

    await callCollabInternal(`/internal/docs/${params.docId}/epoch-reset`, {
      newEpoch,
      versionNo: nextVersionNo,
      restoredBy: params.actorName,
    });

    return { newEpoch, versionNo: nextVersionNo, importSummary };
  } catch (err) {
    await client.query('ROLLBACK');
    await callCollabInternal(`/internal/docs/${params.docId}/unfreeze`, {});
    throw err;
  } finally {
    client.release();
  }
}

/**
 * Replaces an existing Word ('doc') document with a freshly parsed high-fidelity .docx/.md/.html file,
 * bumping doc_epoch so all connected clients cleanly sync without stale merge conflicts.
 */
export async function replaceDocDocumentFromFile(params: {
  docId: string;
  actorId: string;
  actorName: string;
  fileName: string;
  fileBuffer: Buffer;
  title?: string;
}): Promise<{ newEpoch: number; versionNo: number; importSummary: string }> {
  await callCollabInternal(`/internal/docs/${params.docId}/flush`, {
    freeze: true,
    createBackup: true,
    createdBy: params.actorId,
  });

  const client = await pool.connect();
  try {
    await client.query('BEGIN');

    const docRes = await client.query<{
      doc_type: DocType;
      schema_version: string;
      doc_epoch: number;
      latest_version_no: number;
      head_snapshot_id: string | null;
      title: string;
    }>(
      `SELECT doc_type, schema_version, doc_epoch, latest_version_no, head_snapshot_id, title
         FROM documents
        WHERE id = $1 AND doc_type = 'doc' AND deleted_at IS NULL
        FOR UPDATE`,
      [params.docId],
    );
    const docRow = docRes.rows[0];
    if (!docRow) throw Object.assign(new Error('未找到对应的 Word 文档'), { statusCode: 404 });

    const newEpoch = docRow.doc_epoch + 1;
    const nextVersionNo = docRow.latest_version_no + 1;
    const nextTitle = params.title?.trim() || docRow.title;

    const storedSource = await storeAssetBlob({
      buffer: params.fileBuffer,
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      creatorId: params.actorId,
    });

    const ydoc = new Y.Doc({ gc: true });
    let importSummary = '';
    try {
      const stats = await populateYDocFromUploadedFile({
        ydoc,
        docId: params.docId,
        docType: 'doc',
        title: nextTitle,
        fileName: params.fileName,
        fileBuffer: params.fileBuffer,
        storeMediaAsset: async ({ buffer, mimeType }) => {
          const saved = await storeAssetBlob({
            buffer,
            mimeType,
            creatorId: params.actorId,
          });
          return { ...saved, mimeType };
        },
      });
      importSummary = stats.summary;
      ydoc.transact(() => {
        ydoc.getMap(YDOC_ROOTS.META).set('docEpoch', newEpoch);
        ydoc.getMap(YDOC_ROOTS.ASSETS).set(storedSource.id, {
          assetId: storedSource.id,
          sha256: storedSource.sha256,
          mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
          byteSize: storedSource.byteSize,
          refType: 'doc_source',
        });
      }, 'system-import');

      const encoded = encodeYDocSnapshotZstd(ydoc);
      const excerpt = extractPlainTextExcerpt(ydoc, 500);
      const manifest = extractAssetManifest(ydoc);

      const newSnapshotId = crypto.randomUUID();
      let inlinePayload: Buffer | null = null;
      let objectKey: string | null = null;
      if (encoded.compressed.byteLength <= config.snapshotInlineMaxBytes) {
        inlinePayload = encoded.compressed;
      } else {
        objectKey = `snapshots/${params.docId}/e${newEpoch}_v${nextVersionNo}_${newSnapshotId}.yjs.zst`;
        await uploadS3(objectKey, encoded.compressed, 'application/octet-stream');
      }

      await client.query(
        `INSERT INTO doc_snapshots (
           id, doc_id, doc_epoch, version_no, parent_snapshot_id,
           snapshot_kind, label, description, doc_type, schema_version,
           compacted_up_to_seq, yjs_encoding, yjs_state_inline, yjs_state_object_key,
           yjs_state_vector, yjs_byte_size, yjs_sha256, plain_text_excerpt,
           asset_manifest, author_ids, created_by, ops_count, is_pinned
         ) VALUES (
           $1, $2, $3, $4, $5,
           'named_version', $6, $7, 'doc', $8,
           0, 'yjs-v2-zstd', $9, $10,
           $11, $12, $13, $14,
           $15::jsonb, $16::uuid[], $17, 0, TRUE
         )`,
        [
          newSnapshotId,
          params.docId,
          newEpoch,
          nextVersionNo,
          docRow.head_snapshot_id,
          `重新导入 Word：${params.fileName}`,
          `由 ${params.actorName} 重新高保真解析导入（${importSummary}）`,
          docRow.schema_version,
          inlinePayload,
          objectKey,
          encoded.stateVector,
          encoded.compressed.byteLength,
          encoded.sha256,
          excerpt,
          JSON.stringify(manifest),
          [params.actorId],
          params.actorId,
        ],
      );

      await client.query(
        `UPDATE documents
            SET title = $2,
                doc_epoch = $3,
                latest_version_no = $4,
                latest_update_seq = 0,
                head_snapshot_id = $5,
                base_asset_id = $6,
                updated_by = $7,
                updated_at = now()
          WHERE id = $1`,
        [params.docId, nextTitle, newEpoch, nextVersionNo, newSnapshotId, storedSource.id, params.actorId],
      );
    } finally {
      ydoc.destroy();
    }

    await client.query('COMMIT');

    await callCollabInternal(`/internal/docs/${params.docId}/epoch-reset`, {
      newEpoch,
      versionNo: nextVersionNo,
      restoredBy: params.actorName,
    });

    return { newEpoch, versionNo: nextVersionNo, importSummary };
  } catch (err) {
    await client.query('ROLLBACK');
    await callCollabInternal(`/internal/docs/${params.docId}/unfreeze`, {});
    throw err;
  } finally {
    client.release();
  }
}
