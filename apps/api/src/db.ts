import crypto from 'node:crypto';
import { Readable } from 'node:stream';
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
  type DocRole,
  type DocType,
  type ImportWarning,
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
pool.on('error', (err) => {
  console.error('[api:pg] idle pool client error:', err.message);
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

let orgNodeAclSchemaPromise: Promise<void> | null = null;
let orgNodeAclSchemaReady = false;

/**
 * Ensures `org_node_acl` and its indexes exist so existing local dev databases never
 * crash with PostgreSQL 42P01 before `npm run db:migrate` applies migration 006.
 */
export async function ensureOrgNodeAclSchema(): Promise<void> {
  if (orgNodeAclSchemaReady) return;
  if (!orgNodeAclSchemaPromise) {
    orgNodeAclSchemaPromise = (async () => {
      await pool.query(`
        CREATE TABLE IF NOT EXISTS org_node_acl (
          org_node_id  UUID NOT NULL REFERENCES org_nodes(id) ON DELETE CASCADE,
          user_id      UUID NOT NULL REFERENCES users(id) ON DELETE CASCADE,
          role         VARCHAR(16) NOT NULL CHECK (role IN ('owner', 'editor', 'commenter', 'viewer')),
          granted_by   UUID NOT NULL REFERENCES users(id),
          created_at   TIMESTAMPTZ NOT NULL DEFAULT now(),
          updated_at   TIMESTAMPTZ NOT NULL DEFAULT now(),
          PRIMARY KEY (org_node_id, user_id)
        )
      `);
      await pool.query(`
        CREATE INDEX IF NOT EXISTS idx_org_node_acl_user
          ON org_node_acl (user_id, role, org_node_id)
      `);
      await pool.query(`
        CREATE INDEX IF NOT EXISTS idx_org_node_acl_node
          ON org_node_acl (org_node_id, role)
      `);
      orgNodeAclSchemaReady = true;
    })().catch((err) => {
      orgNodeAclSchemaPromise = null;
      throw err;
    });
  }
  await orgNodeAclSchemaPromise;
}

export interface OrgNodeAclInputNode {
  id: string;
  parentId: string | null;
  name: string;
  createdBy?: string | null;
}

export interface OrgNodeAclInputRow {
  orgNodeId: string;
  userId: string;
  role: DocRole;
}

export interface ResolvedOrgNodeAccess {
  nodeId: string;
  myRole: DocRole | null;
  visible: boolean;
  isTraverseOnly: boolean;
  canWrite: boolean;
  canUpload: boolean;
  canManage: boolean;
  roleInherited: boolean;
  inheritedFromId: string | null;
  inheritedFromName: string | null;
  /** Nearest ancestor (or self) defining explicit org_node_acl rows, or null when legacy fallback applies. */
  aclScopeNodeId: string | null;
  aclScopeNodeName: string | null;
}

export interface ResolveOrgNodeAccessParams {
  nodes: OrgNodeAclInputNode[];
  aclRows: OrgNodeAclInputRow[];
  userId: string;
  userFallbackRole: DocRole | null;
  accessibleDocFolderIds?: Iterable<string>;
}

/**
 * Resolves the nearest-ancestor explicit ACL scope (`S`) and its entries for a single org node.
 * Walks `[node, parent, ..., root]` with cycle protection and stops at the first node having >= 1 row in `aclRows`.
 */
export function resolveFolderAclScopeEntries(params: {
  nodeId: string;
  nodes: OrgNodeAclInputNode[];
  aclRows: OrgNodeAclInputRow[];
}): {
  scopeNodeId: string | null;
  scopeNodeName: string | null;
  inherited: boolean;
  entries: Array<{ userId: string; role: DocRole }>;
} {
  const nodeById = new Map<string, OrgNodeAclInputNode>();
  for (const n of params.nodes) {
    nodeById.set(n.id, n);
  }
  const aclByNode = new Map<string, Map<string, DocRole>>();
  for (const row of params.aclRows) {
    let m = aclByNode.get(row.orgNodeId);
    if (!m) {
      m = new Map<string, DocRole>();
      aclByNode.set(row.orgNodeId, m);
    }
    m.set(row.userId, row.role);
  }

  let curr = nodeById.get(params.nodeId);
  const visited = new Set<string>();
  while (curr && !visited.has(curr.id)) {
    visited.add(curr.id);
    const scopeMap = aclByNode.get(curr.id);
    if (scopeMap && scopeMap.size > 0) {
      return {
        scopeNodeId: curr.id,
        scopeNodeName: curr.name,
        inherited: curr.id !== params.nodeId,
        entries: Array.from(scopeMap.entries()).map(([userId, role]) => ({ userId, role })),
      };
    }
    curr = curr.parentId ? nodeById.get(curr.parentId) : undefined;
  }

  return {
    scopeNodeId: null,
    scopeNodeName: null,
    inherited: false,
    entries: [],
  };
}

/**
 * Pure, unit-testable folder-level RBAC resolver supporting:
 *  - Nearest-ancestor explicit ACL scope (`S`) with strict override isolation (no fallback if absent from `S`)
 *  - Backward-compatible legacy fallback ONLY when no node on `[node ... root]` has any `org_node_acl` rows
 *  - Traverse-only ancestor visibility (strictly non-writable & non-uploadable)
 *  - Cycle guard against corrupt parent links
 */
export function resolveOrgNodeAccessMap(
  params: ResolveOrgNodeAccessParams,
): Map<string, ResolvedOrgNodeAccess> {
  const nodeById = new Map<string, OrgNodeAclInputNode>();
  for (const node of params.nodes) {
    nodeById.set(node.id, node);
  }

  const aclByNode = new Map<string, Map<string, DocRole>>();
  for (const row of params.aclRows) {
    let map = aclByNode.get(row.orgNodeId);
    if (!map) {
      map = new Map<string, DocRole>();
      aclByNode.set(row.orgNodeId, map);
    }
    map.set(row.userId, row.role);
  }

  const docFolderSet = new Set<string>(params.accessibleDocFolderIds ?? []);

  // Pass 1: Resolve nearest-ancestor ACL scope & direct/inherited myRole (cycle-safe)
  const baseMap = new Map<
    string,
    {
      myRole: DocRole | null;
      roleInherited: boolean;
      inheritedFromId: string | null;
      inheritedFromName: string | null;
      aclScopeNodeId: string | null;
      aclScopeNodeName: string | null;
    }
  >();

  for (const node of params.nodes) {
    let scopeNode: OrgNodeAclInputNode | null = null;
    const visited = new Set<string>();
    let curr: OrgNodeAclInputNode | undefined = node;
    while (curr && !visited.has(curr.id)) {
      visited.add(curr.id);
      const nodeAcl = aclByNode.get(curr.id);
      if (nodeAcl && nodeAcl.size > 0) {
        scopeNode = curr;
        break;
      }
      curr = curr.parentId ? nodeById.get(curr.parentId) : undefined;
    }

    if (scopeNode) {
      const myRole = aclByNode.get(scopeNode.id)?.get(params.userId) ?? null;
      const roleInherited = myRole !== null && scopeNode.id !== node.id;
      baseMap.set(node.id, {
        myRole,
        roleInherited,
        inheritedFromId: roleInherited ? scopeNode.id : null,
        inheritedFromName: roleInherited ? scopeNode.name : null,
        aclScopeNodeId: scopeNode.id,
        aclScopeNodeName: scopeNode.name,
      });
    } else {
      const myRole: DocRole | null =
        node.createdBy && node.createdBy === params.userId ? 'owner' : params.userFallbackRole;
      baseMap.set(node.id, {
        myRole,
        roleInherited: false,
        inheritedFromId: null,
        inheritedFromName: null,
        aclScopeNodeId: null,
        aclScopeNodeName: null,
      });
    }
  }

  // Pass 2: Propagate visibility upward from every node with `myRole !== null` or an accessible doc
  const visibleSet = new Set<string>();
  for (const node of params.nodes) {
    const base = baseMap.get(node.id)!;
    if (base.myRole !== null || docFolderSet.has(node.id)) {
      let curr: OrgNodeAclInputNode | undefined = node;
      const seen = new Set<string>();
      while (curr && !seen.has(curr.id)) {
        seen.add(curr.id);
        visibleSet.add(curr.id);
        curr = curr.parentId ? nodeById.get(curr.parentId) : undefined;
      }
    }
  }

  // Pass 3: Assemble final ResolvedOrgNodeAccess records
  const result = new Map<string, ResolvedOrgNodeAccess>();
  for (const node of params.nodes) {
    const base = baseMap.get(node.id)!;
    const visible = visibleSet.has(node.id);
    const isTraverseOnly = visible && base.myRole === null;
    const canWrite = !isTraverseOnly && (base.myRole === 'owner' || base.myRole === 'editor');
    const canUpload = canWrite;
    const canManage = !isTraverseOnly && base.myRole === 'owner';

    result.set(node.id, {
      nodeId: node.id,
      myRole: base.myRole,
      visible,
      isTraverseOnly,
      canWrite,
      canUpload,
      canManage,
      roleInherited: base.roleInherited,
      inheritedFromId: base.inheritedFromId,
      inheritedFromName: base.inheritedFromName,
      aclScopeNodeId: base.aclScopeNodeId,
      aclScopeNodeName: base.aclScopeNodeName,
    });
  }

  return result;
}

/**
 * Enforces the last-owner protection invariant before upserting a folder ACL entry.
 */
export function validateOrgNodeAclUpsert(params: {
  currentEntries: Array<{ userId: string; role: DocRole }>;
  targetUserId: string;
  nextRole: DocRole;
}): { ok: true } | { ok: false; code: 'LAST_OWNER_DEMOTION'; message: string } {
  const existing = params.currentEntries.find((e) => e.userId === params.targetUserId);
  if (existing?.role === 'owner' && params.nextRole !== 'owner') {
    const ownerCount = params.currentEntries.filter((e) => e.role === 'owner').length;
    if (ownerCount <= 1) {
      return {
        ok: false,
        code: 'LAST_OWNER_DEMOTION',
        message: '目录至少需要保留一名所有者，无法降级最后一位所有者',
      };
    }
  }
  return { ok: true };
}

/**
 * Enforces self-revoke and last-owner protection invariants before deleting a folder ACL entry.
 */
export function validateOrgNodeAclDelete(params: {
  currentEntries: Array<{ userId: string; role: DocRole }>;
  actorUserId: string;
  targetUserId: string;
}):
  | { ok: true }
  | { ok: false; code: 'SELF_REVOKE' | 'LAST_OWNER_REMOVAL'; message: string } {
  if (params.targetUserId === params.actorUserId) {
    return {
      ok: false,
      code: 'SELF_REVOKE',
      message: '不能撤销当前所有者自身的目录访问权限',
    };
  }
  const existing = params.currentEntries.find((e) => e.userId === params.targetUserId);
  if (existing?.role === 'owner') {
    const ownerCount = params.currentEntries.filter((e) => e.role === 'owner').length;
    if (ownerCount <= 1) {
      return {
        ok: false,
        code: 'LAST_OWNER_REMOVAL',
        message: '目录至少需要保留一名所有者，无法移除最后一位所有者',
      };
    }
  }
  return { ok: true };
}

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

export interface S3RangeDownloadResult {
  stream: Readable;
  contentLength?: number;
  contentRange?: string;
  contentType?: string;
  eTag?: string;
}

/**
 * Streams an S3 object (or an exact HTTP byte range) directly without buffering the entire file in RAM.
 */
export async function downloadS3Range(
  key: string,
  rangeHeader?: string,
): Promise<S3RangeDownloadResult> {
  const out = await s3.send(
    new GetObjectCommand({
      Bucket: config.s3.bucket,
      Key: key,
      ...(rangeHeader ? { Range: rangeHeader } : {}),
    }),
  );
  const body = out.Body;
  if (!body) throw new Error(`Missing S3 object: ${key}`);

  let stream: Readable;
  if (body instanceof Readable) {
    stream = body;
  } else if (typeof (body as { pipe?: unknown }).pipe === 'function') {
    stream = body as unknown as Readable;
  } else if (
    typeof (body as unknown as { transformToWebStream?: () => unknown }).transformToWebStream ===
    'function'
  ) {
    stream = Readable.fromWeb(
      (
        body as unknown as {
          transformToWebStream: () => Parameters<typeof Readable.fromWeb>[0];
        }
      ).transformToWebStream(),
    );
  } else {
    const bytes = await body.transformToByteArray();
    stream = Readable.from(Buffer.from(bytes));
  }

  return {
    stream,
    contentLength: out.ContentLength,
    contentRange: out.ContentRange,
    contentType: out.ContentType,
    eTag: out.ETag,
  };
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
 * Uses atomic ON CONFLICT upsert so concurrent identical uploads never fail with 23505.
 */
export async function storeAssetBlob(params: {
  buffer: Buffer;
  mimeType: string;
  creatorId: string;
  meta?: Record<string, unknown>;
  queryable?: pg.Pool | pg.PoolClient;
}): Promise<{ id: string; sha256: string; objectKey: string; byteSize: number }> {
  const db = params.queryable ?? pool;
  const sha256 = sha256Hex(params.buffer);
  const existing = await db.query<{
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
    await db.query(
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

  const upserted = await db.query<{
    id: string;
    object_key: string;
    byte_size: string;
  }>(
    `INSERT INTO document_assets
       (id, workspace_id, sha256, object_key, mime_type, byte_size, meta_json, ref_count, created_by)
     VALUES ($1, $2, $3, $4, $5, $6, $7::jsonb, 1, $8)
     ON CONFLICT (workspace_id, sha256) DO UPDATE
       SET ref_count = document_assets.ref_count + 1,
           gc_eligible_at = NULL
     RETURNING id, object_key, byte_size::text`,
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
  const row = upserted.rows[0];
  return {
    id: row.id,
    sha256,
    objectKey: row.object_key,
    byteSize: Number(row.byte_size),
  };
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
 * Reconstructs the full latest Y.Doc from PostgreSQL (head snapshot + uncompacted WAL)
 * and returns the exact `replayedMaxSeq` actually applied so snapshots never skip concurrent WAL.
 */
export async function reconstructLatestYDoc(docId: string): Promise<{
  ydoc: Y.Doc;
  docEpoch: number;
  latestUpdateSeq: string;
  replayedMaxSeq: string;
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
  if (!docRow) throw Object.assign(new Error('Document not found'), { statusCode: 404 });

  const ydoc = new Y.Doc();
  let compactedSeq = 0n;
  let replayedMaxSeq = 0n;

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
      compactedSeq = BigInt(snapRes.rows[0].compacted_up_to_seq);
      replayedMaxSeq = compactedSeq;
      const v2 = await loadSnapshotBytes(snapRes.rows[0]);
      Y.applyUpdateV2(ydoc, v2);
    }
  }

  const walRes = await pool.query<{ seq: string; encoding: string; update_data: Buffer }>(
    `SELECT seq::text, encoding, update_data
       FROM doc_yjs_updates
      WHERE doc_id = $1 AND doc_epoch = $2 AND seq > $3
      ORDER BY seq ASC`,
    [docId, docRow.doc_epoch, compactedSeq.toString()],
  );
  for (const row of walRes.rows) {
    if (row.encoding === 'yjs-v2') {
      Y.applyUpdateV2(ydoc, new Uint8Array(row.update_data));
    } else {
      Y.applyUpdate(ydoc, new Uint8Array(row.update_data));
    }
    const s = BigInt(row.seq);
    if (s > replayedMaxSeq) replayedMaxSeq = s;
  }

  return {
    ydoc,
    docEpoch: docRow.doc_epoch,
    latestUpdateSeq: docRow.latest_update_seq,
    replayedMaxSeq: replayedMaxSeq.toString(),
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
  folderAclEntries?: Array<{ userId: string; role: DocRole }>;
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

    const hasScopedFolderAcl =
      Boolean(params.parentFolderId) &&
      Array.isArray(params.folderAclEntries) &&
      params.folderAclEntries.length > 0;

    const defaultAcls: Array<[string, DocRole]> = hasScopedFolderAcl
      ? [
          [params.creatorId, 'owner'],
          ...params.folderAclEntries!.map((e): [string, DocRole] => [e.userId, e.role]),
        ]
      : [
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
  folderAclEntries?: Array<{ userId: string; role: DocRole }>;
}): Promise<{
  id: string;
  docType: DocType;
  title: string;
  docEpoch: number;
  versionNo: number;
  parentFolderId: string | null;
  importSummary?: string;
  importWarnings?: ImportWarning[];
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
  let importWarnings: ImportWarning[] | undefined;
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
      importWarnings = stats.warnings;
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
      folderAclEntries: params.folderAclEntries,
    });
    return { ...created, importSummary, ...(importWarnings?.length ? { importWarnings } : {}) };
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
  folderAclEntries?: Array<{ userId: string; role: DocRole }>;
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
      folderAclEntries: params.folderAclEntries,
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
    const headers: Record<string, string> = { 'Content-Type': 'application/json' };
    if (config.collabInternalSecret) {
      headers['x-internal-secret'] = config.collabInternalSecret;
    }
    const res = await fetch(`${config.collabInternalUrl}${pathName}`, {
      method: 'POST',
      headers,
      body: JSON.stringify(payload),
      signal: AbortSignal.timeout(10_000),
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
 * Shared epoch-safe replacement helper for Word / Excel / PPT re-imports.
 * Performs parsing, asset uploads, and Zstd encoding OUTSIDE the PostgreSQL transaction
 * to avoid pool-exhaustion deadlocks and long row locks.
 */
async function replaceOfficeDocumentFromFile(params: {
  docId: string;
  expectedDocType: 'doc' | 'sheet' | 'slide';
  mimeType: string;
  refType: 'doc_source' | 'sheet_source' | 'pptx_source';
  typeLabel: string;
  actorId: string;
  actorName: string;
  fileName: string;
  fileBuffer: Buffer;
  title?: string;
}): Promise<{
  newEpoch: number;
  versionNo: number;
  importSummary: string;
  importWarnings: ImportWarning[];
}> {
  const preCheck = await pool.query<{ title: string; doc_epoch: number; latest_version_no: number }>(
    `SELECT title, doc_epoch, latest_version_no
       FROM documents
      WHERE id = $1 AND doc_type = $2 AND deleted_at IS NULL`,
    [params.docId, params.expectedDocType],
  );
  if (!preCheck.rows[0]) {
    throw Object.assign(new Error(`未找到对应的 ${params.typeLabel} 文档`), { statusCode: 404 });
  }

  // Upload source blob & parse OOXML BEFORE opening the DB transaction or freezing the room
  const storedSource = await storeAssetBlob({
    buffer: params.fileBuffer,
    mimeType: params.mimeType,
    creatorId: params.actorId,
    meta: { fileName: params.fileName },
  });

  const nextTitlePreview = params.title?.trim() || preCheck.rows[0].title;
  const ydoc = new Y.Doc({ gc: true });
  let importSummary = '';
  let importWarnings: ImportWarning[] = [];
  try {
    const stats = await populateYDocFromUploadedFile({
      ydoc,
      docId: params.docId,
      docType: params.expectedDocType,
      title: nextTitlePreview,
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
    importWarnings = stats.warnings;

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
          WHERE id = $1 AND doc_type = $2 AND deleted_at IS NULL
          FOR UPDATE`,
        [params.docId, params.expectedDocType],
      );
      const docRow = docRes.rows[0];
      if (!docRow) {
        throw Object.assign(new Error(`未找到对应的 ${params.typeLabel} 文档`), { statusCode: 404 });
      }

      const newEpoch = docRow.doc_epoch + 1;
      const nextVersionNo = docRow.latest_version_no + 1;
      const nextTitle = params.title?.trim() || docRow.title;

      ydoc.transact(() => {
        ydoc.getMap(YDOC_ROOTS.META).set('title', nextTitle);
        ydoc.getMap(YDOC_ROOTS.META).set('docEpoch', newEpoch);
        ydoc.getMap(YDOC_ROOTS.ASSETS).set(storedSource.id, {
          assetId: storedSource.id,
          sha256: storedSource.sha256,
          mimeType: params.mimeType,
          byteSize: storedSource.byteSize,
          refType: params.refType,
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
           'named_version', $6, $7, $8, $9,
           0, 'yjs-v2-zstd', $10, $11,
           $12, $13, $14, $15,
           $16::jsonb, $17::uuid[], $18, 0, TRUE
         )`,
        [
          newSnapshotId,
          params.docId,
          newEpoch,
          nextVersionNo,
          docRow.head_snapshot_id,
          `重新导入 ${params.typeLabel}：${params.fileName}`,
          `由 ${params.actorName} 重新高保真解析导入（${importSummary}）`,
          params.expectedDocType,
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
          storedSource.id,
          params.actorId,
        ],
      );

      await client.query('COMMIT');

      await callCollabInternal(`/internal/docs/${params.docId}/epoch-reset`, {
        newEpoch,
        versionNo: nextVersionNo,
        restoredBy: params.actorName,
      });

      return { newEpoch, versionNo: nextVersionNo, importSummary, importWarnings };
    } catch (err) {
      await client.query('ROLLBACK');
      await callCollabInternal(`/internal/docs/${params.docId}/unfreeze`, {});
      throw err;
    } finally {
      client.release();
    }
  } finally {
    ydoc.destroy();
  }
}

export async function replacePptDocumentFromFile(params: {
  docId: string;
  actorId: string;
  actorName: string;
  fileName: string;
  fileBuffer: Buffer;
  title?: string;
}) {
  return replaceOfficeDocumentFromFile({
    ...params,
    expectedDocType: 'slide',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    refType: 'pptx_source',
    typeLabel: 'PPT',
  });
}

export async function replaceDocDocumentFromFile(params: {
  docId: string;
  actorId: string;
  actorName: string;
  fileName: string;
  fileBuffer: Buffer;
  title?: string;
}) {
  return replaceOfficeDocumentFromFile({
    ...params,
    expectedDocType: 'doc',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    refType: 'doc_source',
    typeLabel: 'Word',
  });
}

export async function replaceSheetDocumentFromFile(params: {
  docId: string;
  actorId: string;
  actorName: string;
  fileName: string;
  fileBuffer: Buffer;
  title?: string;
}) {
  return replaceOfficeDocumentFromFile({
    ...params,
    expectedDocType: 'sheet',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    refType: 'sheet_source',
    typeLabel: 'Excel',
  });
}

export interface LiveYDocResult {
  ydoc: Y.Doc;
  docId: string;
  docType: DocType;
  docEpoch: number;
  title: string;
  inMemory: boolean;
  liveConnections: number;
  baseAssetId: string | null;
}

/**
 * Loads the authoritative real-time Y.Doc state:
 * 1) Queries apps/collab `/internal/docs/:docId/live-state` so active in-memory rooms and
 *    uncompacted WAL edits are always included;
 * 2) Falls back cleanly to PostgreSQL snapshot + WAL reconstruction when collab is offline.
 */
export async function loadLiveYDoc(docId: string): Promise<LiveYDocResult> {
  const docMetaRes = await pool.query<{
    doc_type: DocType;
    title: string;
    doc_epoch: number;
    base_asset_id: string | null;
  }>(
    `SELECT doc_type, title, doc_epoch, base_asset_id
       FROM documents
      WHERE id = $1 AND deleted_at IS NULL`,
    [docId],
  );
  const meta = docMetaRes.rows[0];
  if (!meta) {
    throw Object.assign(new Error('文档不存在或已被删除'), { statusCode: 404 });
  }

  try {
    const headers: Record<string, string> = { Accept: 'application/json' };
    if (config.collabInternalSecret) {
      headers['x-internal-secret'] = config.collabInternalSecret;
    }
    const res = await fetch(
      `${config.collabInternalUrl}/internal/docs/${encodeURIComponent(docId)}/live-state`,
      {
        method: 'GET',
        headers,
        signal: AbortSignal.timeout(10_000),
      },
    );
    if (res.ok) {
      const data = (await res.json()) as {
        ok?: boolean;
        docEpoch?: number;
        inMemory?: boolean;
        liveConnections?: number;
        yjsUpdateV2Base64?: string;
      };
      if (data.ok && typeof data.yjsUpdateV2Base64 === 'string') {
        const ydoc = new Y.Doc();
        const bytes = Buffer.from(data.yjsUpdateV2Base64, 'base64');
        if (bytes.byteLength > 0) {
          Y.applyUpdateV2(ydoc, new Uint8Array(bytes));
        }
        return {
          ydoc,
          docId,
          docType: meta.doc_type,
          docEpoch: Number(data.docEpoch ?? meta.doc_epoch),
          title: meta.title,
          inMemory: Boolean(data.inMemory),
          liveConnections: Number(data.liveConnections ?? 0),
          baseAssetId: meta.base_asset_id,
        };
      }
    }
  } catch (err) {
    console.warn(`[api->collab] live-state fallback to PG for doc=${docId}:`, (err as Error).message);
  }

  const reconstructed = await reconstructLatestYDoc(docId);
  return {
    ydoc: reconstructed.ydoc,
    docId,
    docType: reconstructed.docType,
    docEpoch: reconstructed.docEpoch,
    title: reconstructed.title,
    inMemory: false,
    liveConnections: 0,
    baseAssetId: reconstructed.baseAssetId,
  };
}

/**
 * Applies a Yjs V2 delta update to the authoritative live collaborative document.
 * Broadcasts in real time to all connected browser sessions via Hocuspocus + Valkey and
 * flushes L1 WAL. Falls back to direct WAL insert when collab is unreachable (offline mode).
 */
export async function applyLiveYDocUpdate(params: {
  docId: string;
  yjsUpdateV2: Uint8Array;
  userId: string;
  userName?: string;
  origin?: string;
}): Promise<{ appliedVia: 'collab' | 'pg_wal'; docEpoch: number; liveConnections: number }> {
  const headers: Record<string, string> = { 'Content-Type': 'application/json' };
  if (config.collabInternalSecret) {
    headers['x-internal-secret'] = config.collabInternalSecret;
  }

  try {
    const res = await fetch(
      `${config.collabInternalUrl}/internal/docs/${encodeURIComponent(params.docId)}/apply-update`,
      {
        method: 'POST',
        headers,
        body: JSON.stringify({
          yjsUpdateV2Base64: Buffer.from(params.yjsUpdateV2).toString('base64'),
          userId: params.userId,
          userName: params.userName ?? 'AI Agent',
          origin: params.origin ?? 'mcp-agent',
        }),
        signal: AbortSignal.timeout(15_000),
      },
    );
    const data = (await res.json().catch(() => ({}))) as {
      ok?: boolean;
      error?: string;
      docEpoch?: number;
      liveConnections?: number;
    };
    if (!res.ok) {
      throw Object.assign(new Error(data.error || `Collab apply failed (HTTP ${res.status})`), {
        statusCode: res.status,
      });
    }
    return {
      appliedVia: 'collab',
      docEpoch: Number(data.docEpoch ?? 1),
      liveConnections: Number(data.liveConnections ?? 0),
    };
  } catch (err) {
    const statusCode = (err as { statusCode?: number }).statusCode;
    if (statusCode && statusCode >= 400 && statusCode < 500) {
      throw err;
    }
    console.warn(
      `[api->collab] apply-update fallback to direct PG WAL for doc=${params.docId}:`,
      (err as Error).message,
    );
  }

  // Fallback: persist V2 update directly into L1 WAL table when collab node is offline
  const client = await pool.connect();
  try {
    await client.query('BEGIN');
    const docRes = await client.query<{ doc_epoch: number }>(
      `SELECT doc_epoch FROM documents WHERE id = $1 AND deleted_at IS NULL FOR UPDATE`,
      [params.docId],
    );
    const row = docRes.rows[0];
    if (!row) {
      throw Object.assign(new Error('文档不存在或已被删除'), { statusCode: 404 });
    }
    const updateBuf = Buffer.from(params.yjsUpdateV2);
    const ins = await client.query<{ seq: string }>(
      `INSERT INTO doc_yjs_updates (doc_id, doc_epoch, yjs_update, encoding, byte_size, author_id)
       VALUES ($1, $2, $3, 'yjs-v2', $4, $5)
       RETURNING seq::text`,
      [params.docId, row.doc_epoch, updateBuf, updateBuf.byteLength, params.userId],
    );
    await client.query(
      `UPDATE documents
          SET latest_update_seq = GREATEST(latest_update_seq, $2::bigint),
              updated_by = $3,
              updated_at = now()
        WHERE id = $1`,
      [params.docId, ins.rows[0].seq, params.userId],
    );
    await client.query('COMMIT');
    return { appliedVia: 'pg_wal', docEpoch: row.doc_epoch, liveConnections: 0 };
  } catch (err) {
    await client.query('ROLLBACK');
    throw err;
  } finally {
    client.release();
  }
}

/**
 * Flushes live collab WAL and creates a pinned named milestone snapshot checkpoint.
 * Shared by manual snapshots, MCP `office_create_snapshot`, and auto-backup safety nets.
 */
export async function createNamedSnapshot(params: {
  docId: string;
  userId: string;
  label?: string;
  description?: string | null;
}): Promise<{ id: string; versionNo: number; label: string; yjsByteSize: number }> {
  await callCollabInternal(`/internal/docs/${params.docId}/flush`, { freeze: false });

  const reconstructed = await reconstructLatestYDoc(params.docId);
  const encoded = encodeYDocSnapshotZstd(reconstructed.ydoc);
  const excerpt = extractPlainTextExcerpt(reconstructed.ydoc, 500);
  const manifest = extractAssetManifest(reconstructed.ydoc);
  reconstructed.ydoc.destroy();

  const snapshotId = crypto.randomUUID();
  const label =
    (params.label ?? '').trim() || `自动快照（${new Date().toLocaleTimeString('zh-CN')}）`;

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
      [params.docId],
    );
    const docRow = docRes.rows[0];
    if (!docRow) {
      throw Object.assign(new Error('文档不存在或已被删除'), { statusCode: 404 });
    }
    if (docRow.doc_epoch !== reconstructed.docEpoch) {
      throw Object.assign(new Error('文档在保存快照期间已发生版本回滚，请重试'), { statusCode: 409 });
    }
    const nextVersionNo = docRow.latest_version_no + 1;
    const exactCompactedSeq = reconstructed.replayedMaxSeq;

    let inlinePayload: Buffer | null = null;
    let objectKey: string | null = null;
    if (encoded.compressed.byteLength <= config.snapshotInlineMaxBytes) {
      inlinePayload = encoded.compressed;
    } else {
      objectKey = `snapshots/${params.docId}/e${docRow.doc_epoch}_v${nextVersionNo}_${snapshotId}.yjs.zst`;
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
        params.docId,
        docRow.doc_epoch,
        nextVersionNo,
        docRow.head_snapshot_id,
        label,
        params.description ?? null,
        reconstructed.docType,
        exactCompactedSeq,
        inlinePayload,
        objectKey,
        encoded.stateVector,
        encoded.compressed.byteLength,
        encoded.sha256,
        excerpt,
        JSON.stringify(manifest),
        [params.userId],
        params.userId,
      ],
    );

    await client.query(
      `UPDATE documents
          SET head_snapshot_id = $2, latest_version_no = $3, updated_at = now()
        WHERE id = $1`,
      [params.docId, snapshotId, nextVersionNo],
    );
    await client.query(
      `UPDATE doc_yjs_updates
          SET compacted_snapshot_id = $3
        WHERE doc_id = $1 AND doc_epoch = $2 AND seq <= $4 AND compacted_snapshot_id IS NULL`,
      [params.docId, docRow.doc_epoch, snapshotId, exactCompactedSeq],
    );
    await client.query('COMMIT');
    return {
      id: snapshotId,
      versionNo: nextVersionNo,
      label,
      yjsByteSize: encoded.compressed.byteLength,
    };
  } catch (err) {
    await client.query('ROLLBACK');
    throw err;
  } finally {
    client.release();
  }
}

export async function recordMcpAuditLog(entry: {
  tokenId?: string | null;
  userId: string;
  source: 'mcp_http' | 'mcp_stdio' | 'ai_agent';
  toolName: string;
  docId?: string | null;
  summary?: string | null;
  backupSnapshotId?: string | null;
  status: 'ok' | 'denied' | 'error';
  latencyMs: number;
}): Promise<void> {
  try {
    await pool.query(
      `INSERT INTO mcp_audit_logs
         (token_id, user_id, source, tool_name, doc_id, summary, backup_snapshot_id, status, latency_ms)
       VALUES ($1, $2, $3, $4, $5, $6, $7, $8, $9)`,
      [
        entry.tokenId ?? null,
        entry.userId,
        entry.source,
        entry.toolName,
        entry.docId ?? null,
        entry.summary ? entry.summary.slice(0, 600) : null,
        entry.backupSnapshotId ?? null,
        entry.status,
        Math.max(0, Math.round(entry.latencyMs)),
      ],
    );
  } catch (err) {
    console.warn('[api:audit] failed to write mcp_audit_logs:', (err as Error).message);
  }
}
