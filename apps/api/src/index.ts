import crypto from 'node:crypto';
import type { ServerResponse } from 'node:http';
import cors from '@fastify/cors';
import Fastify from 'fastify';
import { Redis } from 'ioredis';
import jwt from 'jsonwebtoken';
import {
  type CollabJwtPayload,
  type DocRole,
  type DocType,
  EXCEL_TEMPLATES,
  type OrgNodeDto,
  type OrgNodeType,
  STATELESS_EVENTS,
  extractAssetManifest,
  extractPlainTextExcerpt,
} from '@online-office/shared-schema';
import { encodeYDocSnapshotZstd } from '@online-office/shared-schema/node';
import { config } from './config.js';
import { registerAiRoutes } from './ai-routes.js';
import { registerHttpCompression } from './http-compression.js';
import { registerMcpRoutes } from './mcp-routes.js';
import { registerPreviewRoutes } from './preview-routes.js';
import {
  detectDocTypeFromFileName,
  stripFileExtension,
} from './file-importer.js';
import {
  DEFAULT_WORKSPACE_ID,
  SEED_USERS,
  callCollabInternal,
  createDocumentWithInitialSnapshot,
  downloadS3,
  downloadS3Range,
  duplicateDocument,
  loadLiveYDoc,
  loadSnapshotBytes,
  pool,
  reconstructLatestYDoc,
  recordMcpAuditLog,
  replaceDocDocumentFromFile,
  replacePptDocumentFromFile,
  replaceSheetDocumentFromFile,
  restoreSnapshotWithNewEpoch,
  storeAssetBlob,
  uploadS3,
} from './db.js';
import type pg from 'pg';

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
registerHttpCompression(app);

// ============================================================================
// Lightweight Real-Time Workspace Event Bus (SSE) for instant multi-tab sync
// ============================================================================
export interface WorkspaceStreamEvent {
  type: 'doc.moved' | 'doc.updated' | 'doc.created' | 'doc.deleted' | 'doc.restored' | 'org.changed';
  actorId: string;
  actorName: string;
  ts: number;
  docIds?: string[];
  docId?: string;
  docTitles?: string[];
  parentFolderId?: string | null;
  orgPath?: string[];
  nodeId?: string;
  nodeName?: string;
  action?: string;
}

const sseClients = new Set<ServerResponse>();

function broadcastWorkspaceEvent(ev: WorkspaceStreamEvent): void {
  if (sseClients.size === 0) return;
  const payload = `event: workspace\ndata: ${JSON.stringify(ev)}\n\n`;
  for (const res of sseClients) {
    try {
      res.write(payload);
    } catch {
      sseClients.delete(res);
    }
  }
}

setInterval(() => {
  if (sseClients.size === 0) return;
  for (const res of sseClients) {
    try {
      res.write(': ping\n\n');
    } catch {
      sseClients.delete(res);
    }
  }
}, 25_000).unref();

app.get('/api/events', async (req, reply) => {
  reply.hijack();
  const raw = reply.raw;
  raw.writeHead(200, {
    'Content-Type': 'text/event-stream; charset=utf-8',
    'Cache-Control': 'no-cache, no-transform',
    Connection: 'keep-alive',
    'X-Accel-Buffering': 'no',
    'Access-Control-Allow-Origin': req.headers.origin || '*',
  });
  raw.write(`event: ready\ndata: ${JSON.stringify({ ok: true, ts: Date.now() })}\n\n`);
  sseClients.add(raw);
  req.raw.on('close', () => {
    sseClients.delete(raw);
  });
});

interface AuthUser {
  id: string;
  email: string;
  name: string;
  avatar_color: string;
}

const VALID_DOC_TYPES: DocType[] = ['doc', 'sheet', 'slide', 'pdf'];
const VALID_ORG_NODE_TYPES: OrgNodeType[] = ['department', 'team', 'folder'];
const UUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

interface RawOrgNodeRow {
  id: string;
  parent_id: string | null;
  name: string;
  node_type: OrgNodeType;
  sort_order: number;
  created_at: string;
  updated_at: string;
}

async function fetchWorkspaceOrgNodes(
  queryable: pg.Pool | pg.PoolClient = pool,
): Promise<RawOrgNodeRow[]> {
  const res = await queryable.query<RawOrgNodeRow>(
    `SELECT id, parent_id, name, node_type, sort_order, created_at, updated_at
       FROM org_nodes
      WHERE workspace_id = $1
      ORDER BY sort_order ASC, created_at ASC`,
    [DEFAULT_WORKSPACE_ID],
  );
  return res.rows;
}

async function publishCollabControl(msg: Record<string, unknown>): Promise<void> {
  try {
    if (valkeyPub.status === 'wait') await valkeyPub.connect();
    await valkeyPub.publish('online-office:control', JSON.stringify(msg));
  } catch {
    // Direct HTTP fallback handles single-node local setups
  }
}

async function requireWorkspaceWritePermission(
  userId: string,
  actionLabel = '执行此写入操作',
): Promise<void> {
  const res = await pool.query<{ has_write: boolean; has_any_docs: boolean }>(
    `SELECT
       EXISTS (
         SELECT 1
           FROM doc_acl a
           JOIN documents d ON d.id = a.doc_id
          WHERE a.user_id = $1
            AND a.role IN ('owner', 'editor')
            AND d.deleted_at IS NULL
       ) AS has_write,
       EXISTS (
         SELECT 1 FROM documents WHERE workspace_id = $2 AND deleted_at IS NULL
       ) AS has_any_docs`,
    [userId, DEFAULT_WORKSPACE_ID],
  );
  const row = res.rows[0];
  // Allow initial bootstrap only if the workspace has zero active documents
  if (row?.has_write || !row?.has_any_docs) {
    return;
  }
  throw Object.assign(
    new Error(`越权拦截：当前用户仅具备只读/评论者权限，无权${actionLabel}`),
    { statusCode: 403 },
  );
}

async function requireWorkspaceOrgWritePermission(userId: string): Promise<void> {
  return requireWorkspaceWritePermission(userId, '修改企业组织架构');
}

function buildOrgPathMap(nodes: RawOrgNodeRow[]): Map<string, string[]> {
  const byId = new Map(nodes.map((n) => [n.id, n]));
  const cache = new Map<string, string[]>();
  const resolve = (id: string, guard = new Set<string>()): string[] => {
    const cached = cache.get(id);
    if (cached) return cached;
    const node = byId.get(id);
    if (!node || guard.has(id)) return [];
    guard.add(id);
    const path = node.parent_id ? [...resolve(node.parent_id, guard), node.name] : [node.name];
    cache.set(id, path);
    return path;
  };
  for (const n of nodes) {
    resolve(n.id);
  }
  return cache;
}

async function normalizeValidOrgNodeId(raw?: string | null): Promise<string | null> {
  if (raw === undefined || raw === null || raw === '') return null;
  if (!UUID_RE.test(raw)) {
    throw Object.assign(new Error('组织节点 ID 格式无效'), { statusCode: 400 });
  }
  const check = await pool.query(
    `SELECT id FROM org_nodes WHERE id = $1 AND workspace_id = $2`,
    [raw, DEFAULT_WORKSPACE_ID],
  );
  if (check.rowCount === 0) {
    throw Object.assign(new Error('指定的组织部门或目录不存在'), { statusCode: 404 });
  }
  return raw;
}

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

// Standalone stateless URL Preview module (/api/preview/*)
registerPreviewRoutes(app);

// Opt-in BYOK / Local Ollama AI Proposal & Multi-Turn Spreadsheet Agent routes (/api/ai/*)
registerAiRoutes(app, {
  resolveCurrentUser,
  requireDocRole,
  loadLiveYDoc,
  recordAudit: (entry) => recordMcpAuditLog(entry),
});

// Enterprise MCP Server (Streamable HTTP /mcp + Scoped API Tokens + Audit Logs)
registerMcpRoutes(app, { resolveCurrentUser, requireDocRole });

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

// ============================================================================
// Organization Architecture Tree (Department -> Team -> Folder)
// ============================================================================
app.get('/api/org-nodes', async (req) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const rawNodes = await fetchWorkspaceOrgNodes();

  const countRes = await pool.query<{ parent_folder_id: string | null; cnt: string }>(
    `SELECT d.parent_folder_id, COUNT(*)::text AS cnt
       FROM documents d
       JOIN doc_acl a ON a.doc_id = d.id AND a.user_id = $1
      WHERE d.workspace_id = $2 AND d.deleted_at IS NULL
      GROUP BY d.parent_folder_id`,
    [user.id, DEFAULT_WORKSPACE_ID],
  );

  const directCountMap = new Map<string, number>();
  let unassignedDocCount = 0;
  let allDocCount = 0;

  for (const row of countRes.rows) {
    const c = Number(row.cnt) || 0;
    allDocCount += c;
    if (row.parent_folder_id) {
      directCountMap.set(row.parent_folder_id, c);
    } else {
      unassignedDocCount += c;
    }
  }

  // Compute recursive subtree doc count cleanly in O(N)
  const childrenMap = new Map<string, string[]>();
  for (const n of rawNodes) {
    if (n.parent_id) {
      const arr = childrenMap.get(n.parent_id) ?? [];
      arr.push(n.id);
      childrenMap.set(n.parent_id, arr);
    }
  }
  const totalCache = new Map<string, number>();
  const calcTotal = (id: string, guard = new Set<string>()): number => {
    const hit = totalCache.get(id);
    if (hit !== undefined) return hit;
    if (guard.has(id)) return 0;
    guard.add(id);
    let sum = directCountMap.get(id) ?? 0;
    for (const childId of childrenMap.get(id) ?? []) {
      sum += calcTotal(childId, guard);
    }
    totalCache.set(id, sum);
    return sum;
  };

  const nodes: OrgNodeDto[] = rawNodes.map((n) => ({
    id: n.id,
    parentId: n.parent_id,
    name: n.name,
    nodeType: n.node_type,
    sortOrder: n.sort_order,
    directDocCount: directCountMap.get(n.id) ?? 0,
    totalDocCount: calcTotal(n.id),
    createdAt: n.created_at,
    updatedAt: n.updated_at,
  }));

  return { nodes, allDocCount, unassignedDocCount };
});

app.post<{
  Body: {
    name?: string;
    parentId?: string | null;
    nodeType?: OrgNodeType;
  };
}>('/api/org-nodes', async (req, reply) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  await requireWorkspaceOrgWritePermission(user.id);
  const name = (req.body?.name ?? '').trim();
  if (!name) {
    throw Object.assign(new Error('组织/目录名称不能为空'), { statusCode: 400 });
  }
  const parentId = await normalizeValidOrgNodeId(req.body?.parentId ?? null);

  let nodeType: OrgNodeType =
    req.body?.nodeType && VALID_ORG_NODE_TYPES.includes(req.body.nodeType)
      ? req.body.nodeType
      : 'department';

  if (!req.body?.nodeType && parentId) {
    const parentRow = await pool.query<{ node_type: OrgNodeType }>(
      `SELECT node_type FROM org_nodes WHERE id = $1`,
      [parentId],
    );
    const pType = parentRow.rows[0]?.node_type;
    nodeType = pType === 'department' ? 'team' : 'folder';
  }

  const maxSortRes = await pool.query<{ max_sort: number }>(
    `SELECT COALESCE(MAX(sort_order), 0) AS max_sort
       FROM org_nodes
      WHERE workspace_id = $1 AND parent_id IS NOT DISTINCT FROM $2`,
    [DEFAULT_WORKSPACE_ID, parentId],
  );
  const sortOrder = (maxSortRes.rows[0]?.max_sort ?? 0) + 10;
  const id = crypto.randomUUID();

  const res = await pool.query<RawOrgNodeRow>(
    `INSERT INTO org_nodes (id, workspace_id, parent_id, name, node_type, sort_order, created_by)
     VALUES ($1, $2, $3, $4, $5, $6, $7)
     RETURNING id, parent_id, name, node_type, sort_order, created_at, updated_at`,
    [id, DEFAULT_WORKSPACE_ID, parentId, name, nodeType, sortOrder, user.id],
  );
  const row = res.rows[0];
  broadcastWorkspaceEvent({
    type: 'org.changed',
    action: 'created',
    nodeId: row.id,
    nodeName: row.name,
    actorId: user.id,
    actorName: user.name,
    ts: Date.now(),
  });
  return reply.code(201).send({
    node: {
      id: row.id,
      parentId: row.parent_id,
      name: row.name,
      nodeType: row.node_type,
      sortOrder: row.sort_order,
      directDocCount: 0,
      totalDocCount: 0,
      createdAt: row.created_at,
      updatedAt: row.updated_at,
    } satisfies OrgNodeDto,
  });
});

app.patch<{
  Params: { nodeId: string };
  Body: {
    name?: string;
    parentId?: string | null;
    nodeType?: OrgNodeType;
    sortOrder?: number;
  };
}>('/api/org-nodes/:nodeId', async (req) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  await requireWorkspaceOrgWritePermission(user.id);
  const { nodeId } = req.params;
  if (!UUID_RE.test(nodeId)) {
    throw Object.assign(new Error('组织节点 ID 无效'), { statusCode: 400 });
  }

  const existingRes = await pool.query<RawOrgNodeRow>(
    `SELECT id, parent_id, name, node_type, sort_order, created_at, updated_at
       FROM org_nodes WHERE id = $1 AND workspace_id = $2`,
    [nodeId, DEFAULT_WORKSPACE_ID],
  );
  if (!existingRes.rows[0]) {
    throw Object.assign(new Error('组织节点不存在'), { statusCode: 404 });
  }

  const sets: string[] = ['updated_at = now()'];
  const values: unknown[] = [nodeId];

  if (typeof req.body?.name === 'string') {
    const trimmed = req.body.name.trim();
    if (!trimmed) throw Object.assign(new Error('组织/目录名称不能为空'), { statusCode: 400 });
    values.push(trimmed);
    sets.push(`name = $${values.length}`);
  }

  if (req.body?.nodeType && VALID_ORG_NODE_TYPES.includes(req.body.nodeType)) {
    values.push(req.body.nodeType);
    sets.push(`node_type = $${values.length}`);
  }

  if (typeof req.body?.sortOrder === 'number' && Number.isFinite(req.body.sortOrder)) {
    values.push(Math.round(req.body.sortOrder));
    sets.push(`sort_order = $${values.length}`);
  }

  if (req.body && 'parentId' in req.body) {
    const nextParentId = await normalizeValidOrgNodeId(req.body.parentId ?? null);
    if (nextParentId === nodeId) {
      throw Object.assign(new Error('不能将节点移动到自身下方'), { statusCode: 400 });
    }
    if (nextParentId) {
      const cycleCheck = await pool.query(
        `WITH RECURSIVE descendants AS (
           SELECT id FROM org_nodes WHERE id = $1
           UNION ALL
           SELECT o.id FROM org_nodes o JOIN descendants d ON o.parent_id = d.id
         )
         SELECT 1 FROM descendants WHERE id = $2`,
        [nodeId, nextParentId],
      );
      if (cycleCheck.rowCount && cycleCheck.rowCount > 0) {
        throw Object.assign(new Error('不能将上级组织移动到其下级节点中'), { statusCode: 400 });
      }
    }
    values.push(nextParentId);
    sets.push(`parent_id = $${values.length}`);
  }

  const updated = await pool.query<RawOrgNodeRow>(
    `UPDATE org_nodes SET ${sets.join(', ')}
      WHERE id = $1
      RETURNING id, parent_id, name, node_type, sort_order, created_at, updated_at`,
    values,
  );
  const row = updated.rows[0];
  broadcastWorkspaceEvent({
    type: 'org.changed',
    action: 'updated',
    nodeId: row.id,
    nodeName: row.name,
    actorId: user.id,
    actorName: user.name,
    ts: Date.now(),
  });
  return {
    ok: true,
    node: {
      id: row.id,
      parentId: row.parent_id,
      name: row.name,
      nodeType: row.node_type,
      sortOrder: row.sort_order,
    },
  };
});

app.delete<{ Params: { nodeId: string } }>('/api/org-nodes/:nodeId', async (req) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  await requireWorkspaceOrgWritePermission(user.id);
  const { nodeId } = req.params;
  if (!UUID_RE.test(nodeId)) {
    throw Object.assign(new Error('组织节点 ID 无效'), { statusCode: 400 });
  }

  const client = await pool.connect();
  try {
    await client.query('BEGIN');
    // Lock all org_nodes in subtree in deterministic id order (FOR UPDATE)
    // so concurrent document moves (FOR KEY SHARE on target org_node) serialize cleanly.
    const subtreeRes = await client.query<{ id: string; parent_id: string | null; name: string }>(
      `WITH RECURSIVE subtree AS (
         SELECT id FROM org_nodes WHERE id = $1 AND workspace_id = $2
         UNION ALL
         SELECT o.id FROM org_nodes o JOIN subtree s ON o.parent_id = s.id
       )
       SELECT id, parent_id, name
         FROM org_nodes
        WHERE id IN (SELECT id FROM subtree)
        ORDER BY id ASC
        FOR UPDATE`,
      [nodeId, DEFAULT_WORKSPACE_ID],
    );
    const target = subtreeRes.rows.find((r) => r.id === nodeId);
    if (!target) {
      await client.query('ROLLBACK');
      throw Object.assign(new Error('组织节点不存在或已被删除'), { statusCode: 404 });
    }
    const subtreeIds = subtreeRes.rows.map((r) => r.id);

    // Lock affected documents in deterministic id order (global lock order: org_nodes -> documents)
    const moved = await client.query<{ id: string }>(
      `UPDATE documents
          SET parent_folder_id = $2, updated_by = $3, updated_at = now()
        WHERE id IN (
          SELECT id FROM documents WHERE parent_folder_id = ANY($1::uuid[]) ORDER BY id ASC FOR UPDATE
        )
       RETURNING id`,
      [subtreeIds, target.parent_id, user.id],
    );

    await client.query(`DELETE FROM org_nodes WHERE id = $1`, [nodeId]);
    await client.query('COMMIT');

    broadcastWorkspaceEvent({
      type: 'org.changed',
      action: 'deleted',
      nodeId,
      nodeName: target.name,
      docIds: moved.rows.map((r) => r.id),
      parentFolderId: target.parent_id,
      actorId: user.id,
      actorName: user.name,
      ts: Date.now(),
    });
    return { ok: true, movedDocCount: moved.rowCount ?? 0, fallbackParentId: target.parent_id };
  } catch (err) {
    await client.query('ROLLBACK');
    throw err;
  } finally {
    client.release();
  }
});

app.get<{
  Querystring: {
    scope?: 'active' | 'trash';
    docType?: string;
    q?: string;
    starred?: string;
    orgNodeId?: string;
    includeSubtree?: string;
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
  const orgNodeId = (req.query.orgNodeId ?? '').trim();
  const includeSubtree = req.query.includeSubtree !== 'false';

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

  let ctePrefix = '';
  if (scope === 'active' && orgNodeId) {
    if (orgNodeId === 'unassigned') {
      conditions.push('d.parent_folder_id IS NULL');
    } else if (UUID_RE.test(orgNodeId)) {
      params.push(orgNodeId);
      const pIdx = params.length;
      if (includeSubtree) {
        ctePrefix = `WITH RECURSIVE org_subtree AS (
          SELECT id FROM org_nodes WHERE id = $${pIdx}
          UNION ALL
          SELECT o.id FROM org_nodes o JOIN org_subtree s ON o.parent_id = s.id
        ) `;
        conditions.push('d.parent_folder_id IN (SELECT id FROM org_subtree)');
      } else {
        conditions.push(`d.parent_folder_id = $${pIdx}`);
      }
    }
  }

  const [res, orgNodes] = await Promise.all([
    pool.query(
      `${ctePrefix}SELECT d.id, d.doc_type AS "docType", d.title, d.doc_epoch AS "docEpoch",
              d.latest_version_no AS "latestVersionNo", d.is_starred AS "isStarred",
              d.base_asset_id AS "baseAssetId", d.parent_folder_id AS "parentFolderId",
              d.updated_at AS "updatedAt", d.created_at AS "createdAt",
              d.deleted_at AS "deletedAt", a.role,
              u.name AS "updatedByName"
         FROM documents d
         JOIN doc_acl a ON a.doc_id = d.id AND a.user_id = $1
         JOIN users u ON u.id = d.updated_by
        WHERE ${conditions.join(' AND ')}
        ORDER BY ${scope === 'trash' ? 'd.deleted_at DESC' : 'd.is_starred DESC, d.updated_at DESC'}`,
      params,
    ),
    fetchWorkspaceOrgNodes(),
  ]);

  const pathMap = buildOrgPathMap(orgNodes);
  const documents = res.rows.map((row) => ({
    ...row,
    orgPath: row.parentFolderId ? (pathMap.get(row.parentFolderId) ?? []) : [],
  }));
  return { user, documents };
});

app.post<{
  Body: {
    title?: string;
    docType?: DocType;
    initialText?: string;
    pdfBase64?: string;
    fileName?: string;
    fileBase64?: string;
    templateId?: string;
    parentFolderId?: string | null;
  };
}>('/api/docs', async (req, reply) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  await requireWorkspaceWritePermission(user.id, '新建工作区文档');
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

  const parentFolderId = await normalizeValidOrgNodeId(req.body?.parentFolderId ?? null);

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
    templateId: req.body?.templateId,
    parentFolderId,
  });
  broadcastWorkspaceEvent({
    type: 'doc.created',
    docId: created.id,
    parentFolderId: created.parentFolderId,
    actorId: user.id,
    actorName: user.name,
    ts: Date.now(),
  });
  return reply.code(201).send(created);
});

// List curated open-source enterprise Excel templates
app.get('/api/templates/excel', async (_req, reply) => {
  reply.header('Cache-Control', 'public, max-age=300');
  return { templates: EXCEL_TEMPLATES };
});

// Universal file import endpoint (used by single upload & batch multi-file upload)
app.post<{
  Body: {
    fileName: string;
    fileBase64: string;
    title?: string;
    docType?: DocType;
    parentFolderId?: string | null;
  };
}>('/api/docs/import', async (req, reply) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  await requireWorkspaceWritePermission(user.id, '导入上传文档');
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

  const parentFolderId = await normalizeValidOrgNodeId(req.body?.parentFolderId ?? null);
  const title = (req.body?.title ?? '').trim() || stripFileExtension(fileName) || DEFAULT_TITLES[docType];

  const created = await createDocumentWithInitialSnapshot({
    title,
    docType,
    creatorId: user.id,
    fileName,
    fileBase64,
    parentFolderId,
  });
  broadcastWorkspaceEvent({
    type: 'doc.created',
    docId: created.id,
    parentFolderId: created.parentFolderId,
    actorId: user.id,
    actorName: user.name,
    ts: Date.now(),
  });
  return reply.code(201).send(created);
});

// Batch move multiple documents into an organization node (or null for unassigned)
// Enforces atomic FOR KEY SHARE (org_nodes) -> FOR UPDATE ORDER BY id (documents) lock hierarchy
// plus optional optimistic lock (expectedParentFolders) returning HTTP 409 MOVE_CONFLICT.
app.post<{
  Body: {
    docIds?: string[];
    parentFolderId?: string | null;
    expectedParentFolders?: Record<string, string | null>;
    forceMove?: boolean;
  };
}>('/api/docs/batch-move', async (req, reply) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const docIds = Array.isArray(req.body?.docIds)
    ? Array.from(new Set(req.body.docIds.filter((id) => typeof id === 'string' && UUID_RE.test(id))))
    : [];
  if (docIds.length === 0) {
    throw Object.assign(new Error('请先选择需要移动的文档'), { statusCode: 400 });
  }

  const rawTarget = req.body?.parentFolderId ?? null;
  if (rawTarget !== null && rawTarget !== '' && !UUID_RE.test(rawTarget)) {
    throw Object.assign(new Error('组织节点 ID 格式无效'), { statusCode: 400 });
  }
  const targetNodeId = rawTarget === '' ? null : rawTarget;
  const expectedMap = req.body?.expectedParentFolders;
  const forceMove = Boolean(req.body?.forceMove);

  const client = await pool.connect();
  try {
    await client.query('BEGIN');

    // Lock rank 1: FOR KEY SHARE on target org node
    if (targetNodeId !== null) {
      const nodeCheck = await client.query(
        `SELECT id FROM org_nodes WHERE id = $1 AND workspace_id = $2 FOR KEY SHARE`,
        [targetNodeId, DEFAULT_WORKSPACE_ID],
      );
      if (nodeCheck.rowCount === 0) {
        await client.query('ROLLBACK');
        return reply.code(409).send({
          statusCode: 409,
          code: 'ORG_NODE_DELETED',
          message: '目标部门或目录刚被其他成员删除，请刷新组织架构后重试',
        });
      }
    }

    // Lock rank 2: lock permitted documents in deterministic id order
    const lockedDocs = await client.query<{
      id: string;
      title: string;
      parent_folder_id: string | null;
      updated_by: string | null;
      updated_at: string;
      moved_by_name: string | null;
    }>(
      `SELECT d.id, d.title, d.parent_folder_id, d.updated_by, d.updated_at, u.name AS moved_by_name
         FROM documents d
         JOIN doc_acl a ON d.id = a.doc_id
         LEFT JOIN users u ON u.id = d.updated_by
        WHERE a.user_id = $1
          AND a.role IN ('owner', 'editor')
          AND d.id = ANY($2::uuid[])
          AND d.deleted_at IS NULL
        ORDER BY d.id ASC
        FOR UPDATE OF d`,
      [user.id, docIds],
    );

    if (expectedMap && !forceMove) {
      const mismatched = lockedDocs.rows.filter((row) => {
        if (!(row.id in expectedMap)) return false;
        return (row.parent_folder_id ?? null) !== (expectedMap[row.id] ?? null);
      });
      if (mismatched.length > 0) {
        const allNodes = await fetchWorkspaceOrgNodes(client);
        const pathMap = buildOrgPathMap(allNodes);
        const conflicts = mismatched.map((m) => {
          const path = m.parent_folder_id ? (pathMap.get(m.parent_folder_id) ?? []) : [];
          return {
            docId: m.id,
            docTitle: m.title,
            currentParentFolderId: m.parent_folder_id,
            currentOrgPath: path,
            movedById: m.updated_by,
            movedByName: m.moved_by_name ?? '其他成员',
            updatedAt: m.updated_at,
          };
        });
        await client.query('ROLLBACK');
        const first = conflicts[0];
        const firstPathLabel =
          first.currentOrgPath.length > 0 ? first.currentOrgPath.join(' / ') : '未归类文档';
        return reply.code(409).send({
          statusCode: 409,
          code: 'MOVE_CONFLICT',
          message:
            conflicts.length === 1
              ? `文档「${first.docTitle}」刚刚已被 ${first.movedByName} 移至「${firstPathLabel}」`
              : `有 ${conflicts.length} 份文档的归属刚刚已被其他成员变更（如「${first.docTitle}」已被 ${first.movedByName} 移至「${firstPathLabel}」）`,
          conflicts,
          currentParentFolderId: first.currentParentFolderId,
          currentOrgPath: first.currentOrgPath,
          movedByName: first.movedByName,
        });
      }
    }

    const movableIds = lockedDocs.rows.map((r) => r.id);
    const movableTitles = lockedDocs.rows.map((r) => r.title);
    let movedCount = 0;
    if (movableIds.length > 0) {
      const upd = await client.query(
        `UPDATE documents
            SET parent_folder_id = $1, updated_by = $2, updated_at = now()
          WHERE id = ANY($3::uuid[])`,
        [targetNodeId, user.id, movableIds],
      );
      movedCount = upd.rowCount ?? 0;
    }

    await client.query('COMMIT');

    const allNodes = await fetchWorkspaceOrgNodes();
    const pathMap = buildOrgPathMap(allNodes);
    const orgPath = targetNodeId ? (pathMap.get(targetNodeId) ?? []) : [];

    if (movedCount > 0) {
      broadcastWorkspaceEvent({
        type: 'doc.moved',
        docIds: movableIds,
        docTitles: movableTitles,
        parentFolderId: targetNodeId,
        orgPath,
        actorId: user.id,
        actorName: user.name,
        ts: Date.now(),
      });
    }

    return { ok: true, movedCount, parentFolderId: targetNodeId, orgPath };
  } catch (err: any) {
    await client.query('ROLLBACK').catch(() => {});
    if (err?.code === '23503') {
      return reply.code(409).send({
        statusCode: 409,
        code: 'ORG_NODE_DELETED',
        message: '目标部门或目录刚被其他成员删除，请刷新组织架构后重试',
      });
    }
    throw err;
  } finally {
    client.release();
  }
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

  const [docRes, orgNodes] = await Promise.all([
    pool.query<{
      id: string;
      doc_type: DocType;
      title: string;
      doc_epoch: number;
      latest_version_no: number;
      is_starred: boolean;
      base_asset_id: string | null;
      parent_folder_id: string | null;
      updated_at: string;
    }>(
      `SELECT id, doc_type, title, doc_epoch, latest_version_no, is_starred, base_asset_id, parent_folder_id, updated_at
         FROM documents WHERE id = $1 AND deleted_at IS NULL`,
      [docId],
    ),
    fetchWorkspaceOrgNodes(),
  ]);
  const doc = docRes.rows[0];
  if (!doc) {
    throw Object.assign(new Error('文档不存在或已被移入回收站'), { statusCode: 404 });
  }

  const pathMap = buildOrgPathMap(orgNodes);
  const orgPath = doc.parent_folder_id ? (pathMap.get(doc.parent_folder_id) ?? []) : [];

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
      parentFolderId: doc.parent_folder_id,
      orgPath,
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
  Body: {
    title?: string;
    isStarred?: boolean;
    parentFolderId?: string | null;
    expectedParentFolderId?: string | null;
    forceMove?: boolean;
  };
}>('/api/docs/:docId', async (req, reply) => {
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

  const hasMove = Boolean(req.body && 'parentFolderId' in req.body);
  let nextParentId: string | null = null;
  if (hasMove) {
    const rawTarget = req.body?.parentFolderId ?? null;
    if (rawTarget !== null && rawTarget !== '' && !UUID_RE.test(rawTarget)) {
      throw Object.assign(new Error('组织节点 ID 格式无效'), { statusCode: 400 });
    }
    nextParentId = rawTarget === '' ? null : rawTarget;
    values.push(nextParentId);
    sets.push(`parent_folder_id = $${values.length}`);
  }

  const hasExpectedFolder = Boolean(req.body && 'expectedParentFolderId' in req.body);
  const forceMove = Boolean(req.body?.forceMove);

  const client = await pool.connect();
  try {
    await client.query('BEGIN');

    // Lock rank 1: FOR KEY SHARE on target org node
    if (hasMove && nextParentId !== null) {
      const nodeCheck = await client.query(
        `SELECT id FROM org_nodes WHERE id = $1 AND workspace_id = $2 FOR KEY SHARE`,
        [nextParentId, DEFAULT_WORKSPACE_ID],
      );
      if (nodeCheck.rowCount === 0) {
        await client.query('ROLLBACK');
        return reply.code(409).send({
          statusCode: 409,
          code: 'ORG_NODE_DELETED',
          message: '目标部门或目录刚被其他成员删除，请刷新组织架构后重试',
        });
      }
    }

    // Lock rank 2: lock target document row FOR UPDATE
    const curRes = await client.query<{
      id: string;
      title: string;
      parent_folder_id: string | null;
      updated_by: string | null;
      updated_at: string;
      moved_by_name: string | null;
    }>(
      `SELECT d.id, d.title, d.parent_folder_id, d.updated_by, d.updated_at, u.name AS moved_by_name
         FROM documents d
         LEFT JOIN users u ON u.id = d.updated_by
        WHERE d.id = $1 AND d.deleted_at IS NULL
        FOR UPDATE OF d`,
      [docId],
    );
    const cur = curRes.rows[0];
    if (!cur) {
      await client.query('ROLLBACK');
      throw Object.assign(new Error('文档不存在'), { statusCode: 404 });
    }

    // Optimistic concurrency guard for concurrent document migration
    if (hasMove && hasExpectedFolder && !forceMove) {
      const expected = req.body?.expectedParentFolderId ?? null;
      if ((cur.parent_folder_id ?? null) !== expected) {
        const allNodes = await fetchWorkspaceOrgNodes(client);
        const pathMap = buildOrgPathMap(allNodes);
        const currentOrgPath = cur.parent_folder_id ? (pathMap.get(cur.parent_folder_id) ?? []) : [];
        const pathLabel = currentOrgPath.length > 0 ? currentOrgPath.join(' / ') : '未归类文档';
        const movedByName = cur.moved_by_name ?? '其他成员';
        await client.query('ROLLBACK');
        return reply.code(409).send({
          statusCode: 409,
          code: 'MOVE_CONFLICT',
          message: `文档「${cur.title}」刚刚已被 ${movedByName} 移至「${pathLabel}」`,
          docId: cur.id,
          docTitle: cur.title,
          currentParentFolderId: cur.parent_folder_id,
          currentOrgPath,
          movedById: cur.updated_by,
          movedByName,
          updatedAt: cur.updated_at,
        });
      }
    }

    const res = await client.query<{
      title: string;
      is_starred: boolean;
      parent_folder_id: string | null;
      updated_at: string;
    }>(
      `UPDATE documents SET ${sets.join(', ')} WHERE id = $1 AND deleted_at IS NULL RETURNING title, is_starred, parent_folder_id, updated_at`,
      values,
    );
    await client.query('COMMIT');

    const row = res.rows[0];
    const allNodes = await fetchWorkspaceOrgNodes();
    const pathMap = buildOrgPathMap(allNodes);
    const orgPath = row.parent_folder_id ? (pathMap.get(row.parent_folder_id) ?? []) : [];

    broadcastWorkspaceEvent({
      type: hasMove ? 'doc.moved' : 'doc.updated',
      docId,
      docIds: [docId],
      docTitles: [row.title],
      parentFolderId: row.parent_folder_id,
      orgPath,
      actorId: user.id,
      actorName: user.name,
      ts: Date.now(),
    });

    return {
      ok: true,
      title: row.title,
      isStarred: row.is_starred,
      parentFolderId: row.parent_folder_id,
      orgPath,
      updatedAt: row.updated_at,
    };
  } catch (err: any) {
    await client.query('ROLLBACK').catch(() => {});
    if (err?.code === '23503') {
      return reply.code(409).send({
        statusCode: 409,
        code: 'ORG_NODE_DELETED',
        message: '目标部门或目录刚被其他成员删除，请刷新组织架构后重试',
      });
    }
    throw err;
  } finally {
    client.release();
  }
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
  await publishCollabControl({
    type: STATELESS_EVENTS.CLOSE_ROOM,
    docId,
    timestamp: Date.now(),
  });
  broadcastWorkspaceEvent({
    type: 'doc.deleted',
    docId,
    actorId: user.id,
    actorName: user.name,
    ts: Date.now(),
  });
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
  broadcastWorkspaceEvent({
    type: 'doc.restored',
    docId,
    actorId: user.id,
    actorName: user.name,
    ts: Date.now(),
  });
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

// Duplicate document (any suite type) — restricted to owner/editor to prevent viewer self-promotion
app.post<{ Params: { docId: string } }>('/api/docs/:docId/duplicate', async (req, reply) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const { docId } = req.params;
  await requireDocRole(docId, user.id, ['owner', 'editor']);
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
  if (!pdfBuf.subarray(0, 1024).toString('latin1').includes('%PDF-')) {
    throw Object.assign(new Error('上传的文件不是有效的 PDF 文档'), { statusCode: 400 });
  }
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
  await publishCollabControl({
    type: STATELESS_EVENTS.EPOCH_RESET,
    docId,
    newEpoch: result.newEpoch,
    versionNo: result.versionNo,
    restoredBy: user.name,
    timestamp: Date.now(),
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
  await publishCollabControl({
    type: STATELESS_EVENTS.EPOCH_RESET,
    docId,
    newEpoch: result.newEpoch,
    versionNo: result.versionNo,
    restoredBy: user.name,
    timestamp: Date.now(),
  });
  return { ok: true, ...result };
});

// Re-import / replace an Excel spreadsheet with a local .xlsx/.xlsm/.csv/.tsv file (epoch-safe)
app.post<{
  Params: { docId: string };
  Body: { fileName: string; fileBase64: string; title?: string };
}>('/api/docs/:docId/replace-sheet', async (req) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const { docId } = req.params;
  await requireDocRole(docId, user.id, ['owner', 'editor']);
  if (!req.body?.fileBase64 || !req.body?.fileName) {
    throw Object.assign(new Error('缺少 Excel 表格内容'), { statusCode: 400 });
  }
  const detected = detectDocTypeFromFileName(req.body.fileName);
  if (detected !== 'sheet') {
    throw Object.assign(new Error('仅支持上传 .xlsx / .xlsm / .csv / .tsv 格式文件'), { statusCode: 400 });
  }
  const result = await replaceSheetDocumentFromFile({
    docId,
    actorId: user.id,
    actorName: user.name,
    fileName: req.body.fileName,
    fileBuffer: Buffer.from(req.body.fileBase64, 'base64'),
    title: req.body.title,
  });
  await publishCollabControl({
    type: STATELESS_EVENTS.EPOCH_RESET,
    docId,
    newEpoch: result.newEpoch,
    versionNo: result.versionNo,
    restoredBy: user.name,
    timestamp: Date.now(),
  });
  return { ok: true, ...result };
});

// Refresh short-lived collaboration JWT for long-running sessions (>15 min)
app.post<{ Params: { docId: string } }>('/api/docs/:docId/collab-token', async (req) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const { docId } = req.params;
  const role = await requireDocRole(docId, user.id, ['owner', 'editor', 'commenter', 'viewer']);
  const docRes = await pool.query<{ id: string; doc_type: DocType; doc_epoch: number }>(
    `SELECT id, doc_type, doc_epoch FROM documents WHERE id = $1 AND deleted_at IS NULL`,
    [docId],
  );
  const doc = docRes.rows[0];
  if (!doc) {
    throw Object.assign(new Error('文档不存在或已被删除'), { statusCode: 404 });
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
  return { collabToken, docEpoch: doc.doc_epoch, role };
});

// Download original imported binary file (stored in base_asset_id) when available
app.get<{ Params: { docId: string } }>('/api/docs/:docId/source-file', async (req, reply) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const { docId } = req.params;
  await requireDocRole(docId, user.id, ['owner', 'editor', 'commenter', 'viewer']);
  const res = await pool.query<{
    title: string;
    doc_type: DocType;
    object_key: string;
    mime_type: string;
    meta_json: { fileName?: string } | null;
  }>(
    `SELECT d.title, d.doc_type, a.object_key, a.mime_type, a.meta_json
       FROM documents d
       JOIN document_assets a ON a.id = d.base_asset_id
      WHERE d.id = $1 AND d.deleted_at IS NULL`,
    [docId],
  );
  const row = res.rows[0];
  if (!row) {
    throw Object.assign(new Error('该文档无保留的导入原件'), { statusCode: 404 });
  }
  const extByType: Record<DocType, string> = {
    doc: '.docx',
    sheet: '.xlsx',
    slide: '.pptx',
    pdf: '.pdf',
  };
  const downloadName =
    row.meta_json?.fileName || `${row.title}${extByType[row.doc_type]}`;
  const buffer = await downloadS3(row.object_key);
  reply
    .header('Content-Type', row.mime_type || 'application/octet-stream')
    .header('X-Content-Type-Options', 'nosniff')
    .header('Content-Disposition', `attachment; filename*=UTF-8''${encodeURIComponent(downloadName)}`)
    .header('Content-Length', buffer.byteLength);
  return reply.send(buffer);
});

// Upload image/media asset to SeaweedFS S3 (used by Word paste/upload & PPT insert image)
const ALLOWED_IMAGE_MIME = new Set([
  'image/png',
  'image/jpeg',
  'image/jpg',
  'image/webp',
  'image/gif',
  'image/svg+xml',
]);

app.post<{
  Body: { fileName?: string; mimeType?: string; dataBase64?: string };
}>('/api/assets/upload', async (req, reply) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  await requireWorkspaceWritePermission(user.id, '上传图片/媒体资源');
  const mimeType = (req.body?.mimeType ?? 'image/png').toLowerCase();
  if (!ALLOWED_IMAGE_MIME.has(mimeType)) {
    throw Object.assign(new Error('仅支持上传 PNG / JPG / WebP / GIF / SVG 图片格式'), {
      statusCode: 400,
    });
  }
  const rawBase64 = (req.body?.dataBase64 ?? '').replace(/^data:[^;]+;base64,/, '');
  if (!rawBase64) {
    throw Object.assign(new Error('缺少图片数据'), { statusCode: 400 });
  }
  const buffer = Buffer.from(rawBase64, 'base64');
  if (buffer.byteLength === 0 || buffer.byteLength > 15 * 1024 * 1024) {
    throw Object.assign(new Error('图片大小需在 1B – 15MB 之间'), { statusCode: 400 });
  }
  const stored = await storeAssetBlob({
    buffer,
    mimeType,
    creatorId: user.id,
    meta: { fileName: req.body?.fileName ?? 'pasted-image.png' },
  });
  return reply.code(201).send({
    assetId: stored.id,
    url: `/api/assets/${stored.id}`,
    byteSize: stored.byteSize,
    mimeType,
  });
});

// Serve content-addressed binary assets (true S3 HTTP Range streaming for PDF.js without full-file RAM buffering)
app.get<{ Params: { assetId: string } }>('/api/assets/:assetId', async (req, reply) => {
  const { assetId } = req.params;
  if (!UUID_RE.test(assetId)) {
    return reply.code(400).send({ error: '无效的资源编号' });
  }
  const res = await pool.query<{
    object_key: string;
    mime_type: string;
    byte_size: string;
    sha256: string;
  }>(
    `SELECT object_key, mime_type, byte_size::text, sha256 FROM document_assets WHERE id = $1`,
    [assetId],
  );
  const asset = res.rows[0];
  if (!asset) {
    return reply.code(404).send({ error: '资源不存在' });
  }

  const total = Number(asset.byte_size);
  const rangeHeader = req.headers.range;
  const etag = `"${asset.sha256}"`;
  const isActiveContent =
    asset.mime_type.includes('svg') || asset.mime_type.includes('html');

  reply.header('Accept-Ranges', 'bytes');
  reply.header(
    'Access-Control-Expose-Headers',
    'Accept-Ranges, Content-Range, Content-Length, ETag',
  );
  reply.header('ETag', etag);
  reply.header('Content-Type', asset.mime_type);
  reply.header('X-Content-Type-Options', 'nosniff');
  if (isActiveContent) {
    reply.header('Content-Security-Policy', "default-src 'none'; sandbox");
  }
  reply.header('Cache-Control', 'public, max-age=31536000, immutable');

  const ifNoneMatch = req.headers['if-none-match'];
  if (
    !rangeHeader &&
    typeof ifNoneMatch === 'string' &&
    (ifNoneMatch === etag || ifNoneMatch === `W/${etag}`)
  ) {
    return reply.code(304).send();
  }

  if (rangeHeader && rangeHeader.startsWith('bytes=')) {
    if (!Number.isFinite(total) || total <= 0) {
      return reply.code(416).header('Content-Range', 'bytes */0').send('');
    }
    const m = rangeHeader.match(/^bytes=(\d*)-(\d*)$/);
    if (!m || (!m[1] && !m[2])) {
      return reply.code(416).header('Content-Range', `bytes */${total}`).send('');
    }
    let start: number;
    let end: number;
    if (!m[1]) {
      const suffix = Number(m[2]);
      if (!Number.isFinite(suffix) || suffix <= 0) {
        return reply.code(416).header('Content-Range', `bytes */${total}`).send('');
      }
      start = Math.max(0, total - suffix);
      end = total - 1;
    } else {
      start = Number(m[1]);
      end = m[2] ? Math.min(Number(m[2]), total - 1) : total - 1;
    }
    if (
      !Number.isFinite(start) ||
      !Number.isFinite(end) ||
      start < 0 ||
      start >= total ||
      start > end
    ) {
      return reply.code(416).header('Content-Range', `bytes */${total}`).send('');
    }

    const ranged = await downloadS3Range(asset.object_key, `bytes=${start}-${end}`);
    req.raw.once('close', () => {
      if (!reply.raw.writableEnded && !ranged.stream.destroyed) {
        ranged.stream.destroy();
      }
    });
    const chunkLen = end - start + 1;
    reply.code(206);
    reply.header('Content-Range', `bytes ${start}-${end}/${total}`);
    reply.header('Content-Length', ranged.contentLength ?? chunkLen);
    return reply.send(ranged.stream);
  }

  const full = await downloadS3Range(asset.object_key);
  req.raw.once('close', () => {
    if (!reply.raw.writableEnded && !full.stream.destroyed) {
      full.stream.destroy();
    }
  });
  reply.header('Content-Length', full.contentLength ?? total);
  return reply.send(full.stream);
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
  await publishCollabControl({
    type: STATELESS_EVENTS.ROLE_UPDATED,
    docId,
    userId,
    role,
    timestamp: Date.now(),
  });
  return { ok: true };
});

app.delete<{ Params: { docId: string; targetUserId: string } }>(
  '/api/docs/:docId/acl/:targetUserId',
  async (req) => {
    const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
    const { docId, targetUserId } = req.params;
    await requireDocRole(docId, user.id, ['owner']);
    if (!UUID_RE.test(targetUserId)) {
      throw Object.assign(new Error('无效的用户编号'), { statusCode: 400 });
    }
    if (targetUserId === user.id) {
      throw Object.assign(new Error('不能撤销当前所有者自身的访问权限'), { statusCode: 400 });
    }
    const del = await pool.query(
      `DELETE FROM doc_acl WHERE doc_id = $1 AND user_id = $2`,
      [docId, targetUserId],
    );
    if (del.rowCount === 0) {
      throw Object.assign(new Error('该成员不在文档权限列表中'), { statusCode: 404 });
    }
    await callCollabInternal(`/internal/docs/${docId}/revoke-user`, { userId: targetUserId });
    await publishCollabControl({
      type: STATELESS_EVENTS.ROLE_UPDATED,
      docId,
      userId: targetUserId,
      timestamp: Date.now(),
    });
    return { ok: true };
  },
);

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
    if (!docRow) {
      throw Object.assign(new Error('文档不存在或已被删除'), { statusCode: 404 });
    }
    if (docRow.doc_epoch !== reconstructed.docEpoch) {
      throw Object.assign(new Error('文档在保存快照期间已发生版本回滚，请重试'), { statusCode: 409 });
    }
    const nextVersionNo = docRow.latest_version_no + 1;
    // Stamp ONLY the exact WAL seq actually replayed into reconstructed.ydoc — never skip newer WAL!
    const exactCompactedSeq = reconstructed.replayedMaxSeq;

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
        exactCompactedSeq,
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
      [docId, docRow.doc_epoch, snapshotId, exactCompactedSeq],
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

let shuttingDown = false;
async function shutdown(signal: string): Promise<void> {
  if (shuttingDown) return;
  shuttingDown = true;
  console.log(`[api] received ${signal}, shutting down cleanly...`);
  for (const res of sseClients) {
    try {
      res.end();
    } catch {
      // ignore
    }
  }
  sseClients.clear();
  try {
    await app.close();
    await valkeyPub.quit().catch(() => {});
    await pool.end();
  } catch (err) {
    console.error('[api] shutdown error:', err);
  }
  process.exit(0);
}

process.on('SIGTERM', () => void shutdown('SIGTERM'));
process.on('SIGINT', () => void shutdown('SIGINT'));
