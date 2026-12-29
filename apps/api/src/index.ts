import crypto from 'node:crypto';
import type { ServerResponse } from 'node:http';
import cors from '@fastify/cors';
import Fastify, { type FastifyReply } from 'fastify';
import { Redis } from 'ioredis';
import jwt from 'jsonwebtoken';
import {
  type CollabJwtPayload,
  type DocRole,
  type DocType,
  EXCEL_TEMPLATES,
  type OrgNodeAclEntryDto,
  type OrgNodeAclResponseDto,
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
import { shutdownPrintPdfBrowser } from './print-pdf-service.js';
import { registerPrintRoutes } from './print-routes.js';
import {
  isAllowedCorsOrigin,
  parseCorsOrigins,
  resolveCorsOriginHeader,
  resolveUserIdHeader,
  toPublicWorkspaceEvent,
} from './security.js';
import {
  MAX_UPLOAD_BINARY_BYTES,
  detectDocTypeFromFileName,
  stripBase64DataUrlPrefix,
  stripFileExtension,
} from './file-importer.js';
import {
  DEFAULT_WORKSPACE_ID,
  type OrgNodeAclInputRow,
  type ResolvedOrgNodeAccess,
  SEED_USERS,
  callCollabInternal,
  createDocumentWithInitialSnapshot,
  downloadS3,
  downloadS3Range,
  duplicateDocument,
  ensureOrgNodeAclSchema,
  loadLiveYDoc,
  loadSnapshotBytes,
  pool,
  reconstructLatestYDoc,
  recordMcpAuditLog,
  replaceDocDocumentFromFile,
  replacePptDocumentFromFile,
  replaceSheetDocumentFromFile,
  resolveFolderAclScopeEntries,
  resolveOrgNodeAccessMap,
  restoreSnapshotWithNewEpoch,
  storeAssetBlob,
  uploadS3,
  validateOrgNodeAclDelete,
  validateOrgNodeAclUpsert,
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

const allowedCorsOrigins = parseCorsOrigins(config.corsOrigin);
await app.register(cors, {
  // Reflect only explicitly configured origins. Requests without an Origin header
  // (health checks, server-to-server calls and Fastify inject tests) remain allowed.
  origin: (origin, callback) => {
    callback(null, isAllowedCorsOrigin(origin, allowedCorsOrigins));
  },
  credentials: true,
});
registerHttpCompression(app);

// Support raw binary file uploads (zero Base64 inflation / real upload progress via XHR)
app.addContentTypeParser(
  'application/octet-stream',
  { parseAs: 'buffer', bodyLimit: MAX_UPLOAD_BINARY_BYTES + 1024 * 1024 },
  (_req, body, done) => {
    done(null, body);
  },
);

// Translate Fastify internal payload / parser errors into actionable Chinese UX messages
app.setErrorHandler((err, _req, reply) => {
  const fastifyErr = err as Error & { statusCode?: number; code?: string };
  if (fastifyErr.code === 'FST_ERR_CTP_BODY_TOO_LARGE' || fastifyErr.statusCode === 413) {
    return reply.code(413).send({
      error: `上传内容超过服务端限制（单个文件最大 ${Math.round(MAX_UPLOAD_BINARY_BYTES / (1024 * 1024))}MB），请压缩后重试`,
      code: 'PAYLOAD_TOO_LARGE',
    });
  }
  const status =
    typeof fastifyErr.statusCode === 'number' && fastifyErr.statusCode >= 400 && fastifyErr.statusCode < 600
      ? fastifyErr.statusCode
      : 500;
  if (status >= 500) {
    app.log.error(err);
  }
  return reply.code(status).send({
    error: status >= 500 ? '服务端处理异常，请稍后重试' : fastifyErr.message || '请求参数无效',
    ...(fastifyErr.code ? { code: fastifyErr.code } : {}),
  });
});

// ============================================================================
// Lightweight Real-Time Workspace Event Bus (SSE) for instant multi-tab sync
// ============================================================================
export interface WorkspaceStreamEvent {
  type:
    | 'doc.moved'
    | 'doc.updated'
    | 'doc.created'
    | 'doc.deleted'
    | 'doc.restored'
    | 'org.changed'
    | 'org.acl.changed';
  actorId?: string;
  actorName?: string;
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
  // Workspace streams are intentionally global because EventSource cannot send
  // custom auth headers. Publish only a refresh hint. Document IDs, titles,
  // folder paths and actor identities are kept out of the cross-user channel.
  const payload = `event: workspace\ndata: ${JSON.stringify(toPublicWorkspaceEvent(ev))}\n\n`;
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
  const corsOrigin = resolveCorsOriginHeader(req.headers.origin, allowedCorsOrigins);
  const headers: Record<string, string> = {
    'Content-Type': 'text/event-stream; charset=utf-8',
    'Cache-Control': 'no-cache, no-transform',
    Connection: 'keep-alive',
    'X-Accel-Buffering': 'no',
  };
  if (corsOrigin) headers['Access-Control-Allow-Origin'] = corsOrigin;
  raw.writeHead(200, headers);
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
const VALID_DOC_ROLES: DocRole[] = ['owner', 'editor', 'commenter', 'viewer'];
const VALID_ORG_NODE_TYPES: OrgNodeType[] = ['department', 'team', 'folder'];
const UUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const FOLDER_UPLOAD_DENIED_MESSAGE = '当前目录为只读或无访问权限，无法上传、创建或移入文件';

const ROLE_RANK: Record<DocRole, number> = {
  viewer: 1,
  commenter: 2,
  editor: 3,
  owner: 4,
};

function highestDocRole(roles: Iterable<DocRole>): DocRole | null {
  let best: DocRole | null = null;
  let bestRank = 0;
  for (const role of roles) {
    const rank = ROLE_RANK[role] ?? 0;
    if (rank > bestRank) {
      bestRank = rank;
      best = role;
    }
  }
  return best;
}

interface RawOrgNodeRow {
  id: string;
  parent_id: string | null;
  name: string;
  node_type: OrgNodeType;
  sort_order: number;
  created_by: string;
  created_at: string;
  updated_at: string;
}

interface UserOrgAccessContext {
  nodes: RawOrgNodeRow[];
  aclRows: OrgNodeAclInputRow[];
  accessMap: Map<string, ResolvedOrgNodeAccess>;
  explicitFolderRoleMap: Map<string, DocRole>;
  pathMap: Map<string, string[]>;
  accessibleDocFolderIds: Set<string>;
  userFallbackRole: DocRole | null;
  highestWorkspaceRole: DocRole | null;
  canCreateRootFolder: boolean;
  canUploadUnassigned: boolean;
}

async function fetchWorkspaceOrgNodes(
  queryable: pg.Pool | pg.PoolClient = pool,
): Promise<RawOrgNodeRow[]> {
  const res = await queryable.query<RawOrgNodeRow>(
    `SELECT id, parent_id, name, node_type, sort_order, created_by, created_at, updated_at
       FROM org_nodes
      WHERE workspace_id = $1
      ORDER BY sort_order ASC, created_at ASC`,
    [DEFAULT_WORKSPACE_ID],
  );
  return res.rows;
}

async function fetchWorkspaceOrgNodeAcls(
  queryable: pg.Pool | pg.PoolClient = pool,
): Promise<OrgNodeAclInputRow[]> {
  try {
    const res = await queryable.query<{
      org_node_id: string;
      user_id: string;
      role: DocRole;
    }>(
      `SELECT a.org_node_id, a.user_id, a.role
         FROM org_node_acl a
         JOIN org_nodes n ON n.id = a.org_node_id
        WHERE n.workspace_id = $1`,
      [DEFAULT_WORKSPACE_ID],
    );
    return res.rows.map((r) => ({
      orgNodeId: r.org_node_id,
      userId: r.user_id,
      role: r.role,
    }));
  } catch (err: unknown) {
    if ((err as { code?: string })?.code === '42P01') {
      await ensureOrgNodeAclSchema().catch(() => {});
      return [];
    }
    throw err;
  }
}

async function resolveUserOrgAccess(
  userId: string,
  queryable: pg.Pool | pg.PoolClient = pool,
): Promise<UserOrgAccessContext> {
  const [nodes, aclRows, docAccessRes] = await Promise.all([
    fetchWorkspaceOrgNodes(queryable),
    fetchWorkspaceOrgNodeAcls(queryable),
    queryable.query<{
      parent_folder_id: string | null;
      role: DocRole | null;
      is_user_row: boolean;
    }>(
      `SELECT d.parent_folder_id, a.role, TRUE AS is_user_row
         FROM doc_acl a
         JOIN documents d ON d.id = a.doc_id
        WHERE a.user_id = $1
          AND d.workspace_id = $2
          AND d.deleted_at IS NULL
        GROUP BY d.parent_folder_id, a.role
       UNION ALL
       SELECT NULL::uuid AS parent_folder_id, NULL::varchar AS role, FALSE AS is_user_row
        WHERE EXISTS (
          SELECT 1 FROM documents WHERE workspace_id = $2 AND deleted_at IS NULL
        )`,
      [userId, DEFAULT_WORKSPACE_ID],
    ),
  ]);

  const accessibleDocFolderIds = new Set<string>();
  const docRoles: DocRole[] = [];
  let hasAnyActiveDocs = false;

  for (const row of docAccessRes.rows) {
    hasAnyActiveDocs = true;
    if (row.is_user_row) {
      if (row.parent_folder_id) {
        accessibleDocFolderIds.add(row.parent_folder_id);
      }
      if (row.role) {
        docRoles.push(row.role);
      }
    }
  }

  const userDocHighestRole = highestDocRole(docRoles);
  const userOrgRoles = aclRows.filter((r) => r.userId === userId).map((r) => r.role);
  const highestWorkspaceRole = highestDocRole([...docRoles, ...userOrgRoles]);
  const hasAnyGovernance = hasAnyActiveDocs || aclRows.length > 0;

  const userFallbackRole: DocRole | null =
    userDocHighestRole ??
    (!hasAnyGovernance ? (userId === SEED_USERS.ALICE ? 'owner' : 'editor') : null);

  const accessMap = resolveOrgNodeAccessMap({
    nodes: nodes.map((n) => ({
      id: n.id,
      parentId: n.parent_id,
      name: n.name,
      createdBy: n.created_by,
    })),
    aclRows,
    userId,
    userFallbackRole,
    accessibleDocFolderIds,
  });

  const explicitFolderRoleMap = new Map<string, DocRole>();
  for (const [nodeId, access] of accessMap.entries()) {
    if (access.aclScopeNodeId !== null && access.myRole !== null) {
      explicitFolderRoleMap.set(nodeId, access.myRole);
    }
  }

  const pathMap = buildOrgPathMap(nodes);
  const canCreateRootFolder = highestWorkspaceRole === 'owner' || !hasAnyGovernance;
  const canUploadUnassigned =
    highestWorkspaceRole === 'owner' ||
    highestWorkspaceRole === 'editor' ||
    !hasAnyGovernance;

  return {
    nodes,
    aclRows,
    accessMap,
    explicitFolderRoleMap,
    pathMap,
    accessibleDocFolderIds,
    userFallbackRole,
    highestWorkspaceRole,
    canCreateRootFolder,
    canUploadUnassigned,
  };
}

function collectVisibleSubtreeIds(
  rootId: string,
  orgAccess: UserOrgAccessContext,
  opts?: { excludeTraverseOnly?: boolean },
): string[] {
  const childrenByParent = new Map<string, string[]>();
  for (const n of orgAccess.nodes) {
    if (n.parent_id && orgAccess.accessMap.get(n.id)?.visible) {
      const arr = childrenByParent.get(n.parent_id) ?? [];
      arr.push(n.id);
      childrenByParent.set(n.parent_id, arr);
    }
  }
  const out: string[] = [];
  const visited = new Set<string>();
  const queue: string[] = [rootId];
  while (queue.length > 0) {
    const id = queue.shift()!;
    if (visited.has(id)) continue;
    visited.add(id);
    const access = orgAccess.accessMap.get(id);
    if (!access?.visible) continue;
    if (!opts?.excludeTraverseOnly || !access.isTraverseOnly) {
      out.push(id);
    }
    for (const childId of childrenByParent.get(id) ?? []) {
      if (!visited.has(childId)) {
        queue.push(childId);
      }
    }
  }
  return out;
}

async function fetchAccessibleDocCounts(
  userId: string,
  explicitPermittedFolderIds: string[],
  queryable: pg.Pool | pg.PoolClient = pool,
): Promise<{
  directCountMap: Map<string, number>;
  allDocCount: number;
  unassignedDocCount: number;
}> {
  const countRes = await queryable.query<{ parent_folder_id: string | null; cnt: string }>(
    `SELECT d.parent_folder_id, COUNT(*)::text AS cnt
       FROM documents d
       LEFT JOIN doc_acl a ON a.doc_id = d.id AND a.user_id = $1
      WHERE d.workspace_id = $2
        AND d.deleted_at IS NULL
        AND (a.role IS NOT NULL OR d.parent_folder_id = ANY($3::uuid[]))
      GROUP BY d.parent_folder_id`,
    [userId, DEFAULT_WORKSPACE_ID, explicitPermittedFolderIds],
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
  return { directCountMap, allDocCount, unassignedDocCount };
}

function buildEnrichedOrgNodes(
  orgAccess: UserOrgAccessContext,
  directCountMap: Map<string, number>,
): {
  visibleNodes: OrgNodeDto[];
  byId: Map<string, OrgNodeDto>;
  visibleChildrenByParent: Map<string | null, OrgNodeDto[]>;
} {
  const visibleRaw = orgAccess.nodes.filter((n) => orgAccess.accessMap.get(n.id)?.visible);
  const visibleChildrenIds = new Map<string, string[]>();
  for (const n of visibleRaw) {
    if (n.parent_id) {
      const arr = visibleChildrenIds.get(n.parent_id) ?? [];
      arr.push(n.id);
      visibleChildrenIds.set(n.parent_id, arr);
    }
  }

  const totalCache = new Map<string, number>();
  const calcTotal = (id: string, guard = new Set<string>()): number => {
    const hit = totalCache.get(id);
    if (hit !== undefined) return hit;
    if (guard.has(id)) return 0;
    guard.add(id);
    let sum = directCountMap.get(id) ?? 0;
    for (const childId of visibleChildrenIds.get(id) ?? []) {
      sum += calcTotal(childId, guard);
    }
    totalCache.set(id, sum);
    return sum;
  };

  const visibleNodes: OrgNodeDto[] = [];
  const byId = new Map<string, OrgNodeDto>();
  const visibleChildrenByParent = new Map<string | null, OrgNodeDto[]>();

  for (const n of visibleRaw) {
    const access = orgAccess.accessMap.get(n.id)!;
    const dto: OrgNodeDto = {
      id: n.id,
      parentId: n.parent_id,
      name: n.name,
      nodeType: n.node_type,
      sortOrder: n.sort_order,
      directDocCount: directCountMap.get(n.id) ?? 0,
      totalDocCount: calcTotal(n.id),
      myRole: access.myRole,
      canWrite: access.canWrite,
      canUpload: access.canUpload,
      canManage: access.canManage,
      isTraverseOnly: access.isTraverseOnly,
      roleInherited: access.roleInherited,
      inheritedFromId: access.inheritedFromId,
      inheritedFromName: access.inheritedFromName,
      childFolderCount: visibleChildrenIds.get(n.id)?.length ?? 0,
      createdAt: n.created_at,
      updatedAt: n.updated_at,
    };
    visibleNodes.push(dto);
    byId.set(dto.id, dto);
    const siblings = visibleChildrenByParent.get(dto.parentId) ?? [];
    siblings.push(dto);
    visibleChildrenByParent.set(dto.parentId, siblings);
  }

  return { visibleNodes, byId, visibleChildrenByParent };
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
  const orgAccess = await resolveUserOrgAccess(userId);
  if (orgAccess.canUploadUnassigned) {
    return;
  }
  throw Object.assign(
    new Error(`越权拦截：当前用户仅具备只读/评论者权限，无权${actionLabel}`),
    { statusCode: 403 },
  );
}

async function requireFolderUploadPermission(
  folderId: string | null,
  userId: string,
  opts?: { missingStatus?: 404 | 409 },
): Promise<{
  orgAccess: UserOrgAccessContext;
  folderAclEntries: Array<{ userId: string; role: DocRole }>;
}> {
  const orgAccess = await resolveUserOrgAccess(userId);
  if (folderId === null) {
    if (!orgAccess.canUploadUnassigned) {
      throw Object.assign(new Error(FOLDER_UPLOAD_DENIED_MESSAGE), { statusCode: 403 });
    }
    return { orgAccess, folderAclEntries: [] };
  }

  const access = orgAccess.accessMap.get(folderId);
  if (!access) {
    if (opts?.missingStatus === 409) {
      throw Object.assign(
        new Error('目标部门或目录刚被其他成员删除，请刷新组织架构后重试'),
        { statusCode: 409, code: 'ORG_NODE_DELETED' },
      );
    }
    throw Object.assign(new Error('指定的组织部门或目录不存在'), { statusCode: 404 });
  }
  if (!access.canUpload) {
    throw Object.assign(new Error(FOLDER_UPLOAD_DENIED_MESSAGE), { statusCode: 403 });
  }

  const scope = resolveFolderAclScopeEntries({
    nodeId: folderId,
    nodes: orgAccess.nodes.map((n) => ({
      id: n.id,
      parentId: n.parent_id,
      name: n.name,
      createdBy: n.created_by,
    })),
    aclRows: orgAccess.aclRows,
  });

  return { orgAccess, folderAclEntries: scope.entries };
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
  const requestedUserId = resolveUserIdHeader(userIdHeader, config.allowImplicitUser);
  if (requestedUserId === undefined) {
    throw Object.assign(new Error('Missing X-User-Id'), { statusCode: 401 });
  }
  const targetId = requestedUserId || SEED_USERS.ALICE;
  const res = await pool.query<AuthUser>(
    `SELECT id, email, name, avatar_color FROM users WHERE id = $1`,
    [targetId],
  );
  if (!res.rows[0]) {
    throw Object.assign(new Error('Unknown user'), { statusCode: 401 });
  }
  return res.rows[0];
}

async function resolveEffectiveDocRole(docId: string, userId: string): Promise<DocRole | null> {
  if (!UUID_RE.test(docId)) return null;
  const directRes = await pool.query<{ role: DocRole }>(
    `SELECT role FROM doc_acl WHERE doc_id = $1 AND user_id = $2`,
    [docId, userId],
  );
  if (directRes.rows[0]?.role) {
    return directRes.rows[0].role;
  }

  try {
    const folderRes = await pool.query<{ role: DocRole }>(
      `WITH RECURSIVE chain AS (
         SELECT n.id, n.parent_id, 0 AS depth, ARRAY[n.id] AS visited
           FROM documents d
           JOIN org_nodes n ON n.id = d.parent_folder_id
          WHERE d.id = $1
         UNION ALL
         SELECT p.id, p.parent_id, c.depth + 1, c.visited || p.id
           FROM chain c
           JOIN org_nodes p ON p.id = c.parent_id
          WHERE NOT (p.id = ANY(c.visited))
       ),
       nearest_scope AS (
         SELECT c.id
           FROM chain c
          WHERE EXISTS (SELECT 1 FROM org_node_acl a WHERE a.org_node_id = c.id)
          ORDER BY c.depth ASC
          LIMIT 1
       )
       SELECT a.role
         FROM nearest_scope s
         JOIN org_node_acl a ON a.org_node_id = s.id AND a.user_id = $2`,
      [docId, userId],
    );
    return folderRes.rows[0]?.role ?? null;
  } catch (err: unknown) {
    if ((err as { code?: string })?.code === '42P01') {
      await ensureOrgNodeAclSchema().catch(() => {});
      return null;
    }
    throw err;
  }
}

async function requireDocRole(
  docId: string,
  userId: string,
  allowed: DocRole[],
): Promise<DocRole> {
  const role = await resolveEffectiveDocRole(docId, userId);
  if (!role || !allowed.includes(role)) {
    throw Object.assign(new Error('无权执行此操作'), { statusCode: 403 });
  }
  return role;
}

async function buildOrgNodeAclResponse(
  nodeId: string,
  userId: string,
  queryable: pg.Pool | pg.PoolClient = pool,
): Promise<OrgNodeAclResponseDto> {
  const orgAccess = await resolveUserOrgAccess(userId, queryable);
  const node = orgAccess.nodes.find((n) => n.id === nodeId);
  if (!node) {
    throw Object.assign(new Error('组织节点不存在'), { statusCode: 404 });
  }
  const access = orgAccess.accessMap.get(nodeId);
  if (!access || access.myRole === null) {
    throw Object.assign(new Error('无权查看该目录的权限配置'), { statusCode: 403 });
  }

  const scopeNodeId = access.aclScopeNodeId;
  if (scopeNodeId) {
    const inherited = scopeNodeId !== nodeId;
    const rowsRes = await queryable.query<{
      userId: string;
      role: DocRole;
      name: string;
      email: string;
      avatarColor: string;
    }>(
      `SELECT a.user_id AS "userId", a.role, u.name, u.email, u.avatar_color AS "avatarColor"
         FROM org_node_acl a
         JOIN users u ON u.id = a.user_id
        WHERE a.org_node_id = $1
        ORDER BY
          CASE a.role WHEN 'owner' THEN 1 WHEN 'editor' THEN 2 WHEN 'commenter' THEN 3 ELSE 4 END ASC,
          u.id ASC`,
      [scopeNodeId],
    );
    const entries: OrgNodeAclEntryDto[] = rowsRes.rows.map((r) => ({
      userId: r.userId,
      role: r.role,
      name: r.name,
      email: r.email,
      avatarColor: r.avatarColor,
      source: inherited ? 'inherited' : 'direct',
      inheritedFromId: inherited ? scopeNodeId : null,
      inheritedFromName: inherited ? access.aclScopeNodeName : null,
    }));
    return {
      nodeId: node.id,
      nodeName: node.name,
      myRole: access.myRole,
      canManage: access.canManage,
      inherited,
      sourceNodeId: scopeNodeId,
      sourceNodeName: access.aclScopeNodeName,
      entries,
    };
  }

  // Legacy folder without explicit org_node_acl rows on its ancestor chain
  const legacyUserIds = Array.from(new Set([node.created_by, userId]));
  const usersRes = await queryable.query<{
    id: string;
    name: string;
    email: string;
    avatar_color: string;
  }>(
    `SELECT id, name, email, avatar_color FROM users WHERE id = ANY($1::uuid[]) ORDER BY id ASC`,
    [legacyUserIds],
  );
  const entries: OrgNodeAclEntryDto[] = usersRes.rows.map((u) => ({
    userId: u.id,
    role: u.id === node.created_by ? 'owner' : access.myRole!,
    name: u.name,
    email: u.email,
    avatarColor: u.avatar_color,
    source: 'direct',
    inheritedFromId: null,
    inheritedFromName: null,
  }));
  return {
    nodeId: node.id,
    nodeName: node.name,
    myRole: access.myRole,
    canManage: access.canManage,
    inherited: false,
    sourceNodeId: null,
    sourceNodeName: null,
    entries,
  };
}

// Standalone stateless URL Preview module (/api/preview/*)
registerPreviewRoutes(app);

// Headless Chromium CDP Vector PDF Print Compilation (/api/print/*)
registerPrintRoutes(app);

// Opt-in BYOK / Local Ollama AI Proposal & Multi-Turn Spreadsheet Agent routes (/api/ai/*)
registerAiRoutes(app, {
  resolveCurrentUser,
  requireDocRole,
  loadLiveYDoc,
  async loadDocumentInfo(docId) {
    const { rows } = await pool.query<{ docType: DocType; docEpoch: number; title: string }>(
      `SELECT doc_type AS "docType", doc_epoch AS "docEpoch", title
         FROM documents WHERE id = $1 AND deleted_at IS NULL`,
      [docId],
    );
    if (!rows[0]) throw Object.assign(new Error('文档不存在或已移入回收站'), { statusCode: 404 });
    return rows[0];
  },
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
// Organization Architecture Tree (Department -> Team -> Folder) + Folder RBAC
// ============================================================================
app.get('/api/org-nodes', async (req) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const orgAccess = await resolveUserOrgAccess(user.id);
  const explicitPermittedFolderIds = Array.from(orgAccess.explicitFolderRoleMap.keys());
  const { directCountMap, allDocCount, unassignedDocCount } = await fetchAccessibleDocCounts(
    user.id,
    explicitPermittedFolderIds,
  );
  const { visibleNodes } = buildEnrichedOrgNodes(orgAccess, directCountMap);

  return {
    nodes: visibleNodes,
    allDocCount,
    unassignedDocCount,
    canCreateRootFolder: orgAccess.canCreateRootFolder,
    canUploadUnassigned: orgAccess.canUploadUnassigned,
  };
});

app.post<{
  Body: {
    name?: string;
    parentId?: string | null;
    nodeType?: OrgNodeType;
  };
}>('/api/org-nodes', async (req, reply) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const name = (req.body?.name ?? '').trim();
  if (!name) {
    throw Object.assign(new Error('组织/目录名称不能为空'), { statusCode: 400 });
  }
  const parentId = await normalizeValidOrgNodeId(req.body?.parentId ?? null);
  const orgAccess = await resolveUserOrgAccess(user.id);

  if (parentId === null) {
    if (!orgAccess.canCreateRootFolder) {
      throw Object.assign(new Error('越权拦截：仅工作区所有者可创建顶级组织部门'), {
        statusCode: 403,
      });
    }
  } else {
    const parentAccess = orgAccess.accessMap.get(parentId);
    if (!parentAccess?.canWrite) {
      throw Object.assign(new Error('越权拦截：当前目录为只读或无访问权限，无法新建子目录'), {
        statusCode: 403,
      });
    }
  }

  let nodeType: OrgNodeType =
    req.body?.nodeType && VALID_ORG_NODE_TYPES.includes(req.body.nodeType)
      ? req.body.nodeType
      : 'department';

  if (!req.body?.nodeType && parentId) {
    const parentNode = orgAccess.nodes.find((n) => n.id === parentId);
    nodeType = parentNode?.node_type === 'department' ? 'team' : 'folder';
  }

  const client = await pool.connect();
  let row: RawOrgNodeRow;
  try {
    await client.query('BEGIN');
    const maxSortRes = await client.query<{ max_sort: number }>(
      `SELECT COALESCE(MAX(sort_order), 0) AS max_sort
         FROM org_nodes
        WHERE workspace_id = $1 AND parent_id IS NOT DISTINCT FROM $2`,
      [DEFAULT_WORKSPACE_ID, parentId],
    );
    const sortOrder = (maxSortRes.rows[0]?.max_sort ?? 0) + 10;
    const id = crypto.randomUUID();

    const res = await client.query<RawOrgNodeRow>(
      `INSERT INTO org_nodes (id, workspace_id, parent_id, name, node_type, sort_order, created_by)
       VALUES ($1, $2, $3, $4, $5, $6, $7)
       RETURNING id, parent_id, name, node_type, sort_order, created_by, created_at, updated_at`,
      [id, DEFAULT_WORKSPACE_ID, parentId, name, nodeType, sortOrder, user.id],
    );
    row = res.rows[0];

    if (parentId === null) {
      await ensureOrgNodeAclSchema();
      await client.query(
        `INSERT INTO org_node_acl (org_node_id, user_id, role, granted_by)
         VALUES ($1, $2, 'owner', $2)
         ON CONFLICT (org_node_id, user_id) DO NOTHING`,
        [row.id, user.id],
      );
    }

    await client.query('COMMIT');
  } catch (err) {
    await client.query('ROLLBACK').catch(() => {});
    throw err;
  } finally {
    client.release();
  }

  const refreshedAccess = await resolveUserOrgAccess(user.id);
  const createdAccess = refreshedAccess.accessMap.get(row.id);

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
      myRole: createdAccess?.myRole ?? 'owner',
      canWrite: createdAccess?.canWrite ?? true,
      canUpload: createdAccess?.canUpload ?? true,
      canManage: createdAccess?.canManage ?? parentId === null,
      isTraverseOnly: false,
      roleInherited: createdAccess?.roleInherited ?? false,
      inheritedFromId: createdAccess?.inheritedFromId ?? null,
      inheritedFromName: createdAccess?.inheritedFromName ?? null,
      childFolderCount: 0,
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
  const { nodeId } = req.params;
  if (!UUID_RE.test(nodeId)) {
    throw Object.assign(new Error('组织节点 ID 无效'), { statusCode: 400 });
  }

  const orgAccess = await resolveUserOrgAccess(user.id);
  const existing = orgAccess.nodes.find((n) => n.id === nodeId);
  if (!existing) {
    throw Object.assign(new Error('组织节点不存在'), { statusCode: 404 });
  }
  const nodeAccess = orgAccess.accessMap.get(nodeId);
  if (!nodeAccess?.canManage) {
    throw Object.assign(new Error('越权拦截：仅目录所有者可修改或移动该组织节点'), {
      statusCode: 403,
    });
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
    if (nextParentId === null) {
      if (!orgAccess.canCreateRootFolder) {
        throw Object.assign(new Error('越权拦截：仅工作区所有者可将目录提升为顶级组织部门'), {
          statusCode: 403,
        });
      }
    } else {
      const targetParentAccess = orgAccess.accessMap.get(nextParentId);
      if (!targetParentAccess?.canWrite) {
        throw Object.assign(new Error('越权拦截：目标上级目录为只读或无访问权限，无法移入'), {
          statusCode: 403,
        });
      }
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
      RETURNING id, parent_id, name, node_type, sort_order, created_by, created_at, updated_at`,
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
  const { nodeId } = req.params;
  if (!UUID_RE.test(nodeId)) {
    throw Object.assign(new Error('组织节点 ID 无效'), { statusCode: 400 });
  }

  const orgAccess = await resolveUserOrgAccess(user.id);
  const existing = orgAccess.nodes.find((n) => n.id === nodeId);
  if (!existing) {
    throw Object.assign(new Error('组织节点不存在或已被删除'), { statusCode: 404 });
  }
  const nodeAccess = orgAccess.accessMap.get(nodeId);
  if (!nodeAccess?.canManage) {
    throw Object.assign(new Error('越权拦截：仅目录所有者可删除该组织节点'), { statusCode: 403 });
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

// ============================================================================
// Folder-Level ACL Management (org_node_acl) with Copy-On-Write Inheritance
// ============================================================================
app.get<{ Params: { nodeId: string } }>('/api/org-nodes/:nodeId/acl', async (req) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const { nodeId } = req.params;
  if (!UUID_RE.test(nodeId)) {
    throw Object.assign(new Error('组织节点 ID 无效'), { statusCode: 400 });
  }
  return buildOrgNodeAclResponse(nodeId, user.id);
});

async function handleUpsertOrgNodeAcl(
  nodeId: string,
  user: AuthUser,
  body: { userId?: string; role?: DocRole; applyToDocs?: boolean } | undefined,
): Promise<{ ok: true; updatedDocCount: number } & OrgNodeAclResponseDto> {
  if (!UUID_RE.test(nodeId)) {
    throw Object.assign(new Error('组织节点 ID 无效'), { statusCode: 400 });
  }
  const targetUserId = (body?.userId ?? '').trim();
  const role = body?.role;
  const applyToDocs = Boolean(body?.applyToDocs);
  if (!UUID_RE.test(targetUserId)) {
    throw Object.assign(new Error('无效的用户编号'), { statusCode: 400 });
  }
  if (!role || !VALID_DOC_ROLES.includes(role)) {
    throw Object.assign(new Error('无效角色'), { statusCode: 400 });
  }

  await ensureOrgNodeAclSchema();
  const initialAccess = await resolveUserOrgAccess(user.id);
  const existingNode = initialAccess.nodes.find((n) => n.id === nodeId);
  if (!existingNode) {
    throw Object.assign(new Error('组织节点不存在'), { statusCode: 404 });
  }
  const myAccess = initialAccess.accessMap.get(nodeId);
  if (!myAccess?.canManage) {
    throw Object.assign(new Error('越权拦截：仅目录所有者可管理目录权限'), { statusCode: 403 });
  }

  const targetUserCheck = await pool.query<{ id: string }>(
    `SELECT id FROM users WHERE id = $1`,
    [targetUserId],
  );
  if (targetUserCheck.rowCount === 0) {
    throw Object.assign(new Error('目标成员不存在'), { statusCode: 404 });
  }

  const client = await pool.connect();
  let nodeName = existingNode.name;
  let affectedDocIds: string[] = [];
  let updatedDocCount = 0;
  try {
    await client.query('BEGIN');
    const lockRes = await client.query<{ id: string; name: string; created_by: string }>(
      `SELECT id, name, created_by
         FROM org_nodes
        WHERE id = $1 AND workspace_id = $2
        FOR UPDATE`,
      [nodeId, DEFAULT_WORKSPACE_ID],
    );
    if (!lockRes.rows[0]) {
      await client.query('ROLLBACK');
      throw Object.assign(new Error('组织节点不存在'), { statusCode: 404 });
    }
    nodeName = lockRes.rows[0].name;

    const [txNodes, txAclRows] = await Promise.all([
      fetchWorkspaceOrgNodes(client),
      fetchWorkspaceOrgNodeAcls(client),
    ]);
    const scope = resolveFolderAclScopeEntries({
      nodeId,
      nodes: txNodes.map((n) => ({
        id: n.id,
        parentId: n.parent_id,
        name: n.name,
        createdBy: n.created_by,
      })),
      aclRows: txAclRows,
    });

    const hasDirectRows = scope.scopeNodeId === nodeId && scope.entries.length > 0;
    const currentEntries: Array<{ userId: string; role: DocRole }> =
      scope.entries.length > 0
        ? scope.entries
        : Array.from(new Set([lockRes.rows[0].created_by, user.id])).map((uid) => ({
            userId: uid,
            role: 'owner' as DocRole,
          }));

    const check = validateOrgNodeAclUpsert({
      currentEntries,
      targetUserId,
      nextRole: role,
    });
    if (!check.ok) {
      await client.query('ROLLBACK');
      throw Object.assign(new Error(check.message), { statusCode: 400, code: check.code });
    }

    // Copy-on-write materialization of inherited/legacy ACLs before modifying this node
    if (!hasDirectRows) {
      for (const entry of currentEntries) {
        await client.query(
          `INSERT INTO org_node_acl (org_node_id, user_id, role, granted_by)
           VALUES ($1, $2, $3, $4)
           ON CONFLICT (org_node_id, user_id) DO NOTHING`,
          [nodeId, entry.userId, entry.role, user.id],
        );
      }
    }

    await client.query(
      `INSERT INTO org_node_acl (org_node_id, user_id, role, granted_by)
       VALUES ($1, $2, $3, $4)
       ON CONFLICT (org_node_id, user_id)
       DO UPDATE SET role = EXCLUDED.role, granted_by = EXCLUDED.granted_by, updated_at = now()`,
      [nodeId, targetUserId, role, user.id],
    );

    const subtreeDocsRes = await client.query<{ id: string }>(
      `WITH RECURSIVE subtree AS (
         SELECT id, ARRAY[id] AS visited
           FROM org_nodes
          WHERE id = $1 AND workspace_id = $2
         UNION ALL
         SELECT o.id, s.visited || o.id
           FROM org_nodes o
           JOIN subtree s ON o.parent_id = s.id
          WHERE NOT (o.id = ANY(s.visited))
       )
       SELECT d.id
         FROM documents d
        WHERE d.parent_folder_id IN (SELECT id FROM subtree)
          AND d.deleted_at IS NULL`,
      [nodeId, DEFAULT_WORKSPACE_ID],
    );
    affectedDocIds = subtreeDocsRes.rows.map((r) => r.id);

    if (applyToDocs && affectedDocIds.length > 0) {
      const syncRes = await client.query(
        `INSERT INTO doc_acl (doc_id, user_id, role, granted_by)
         SELECT doc_id, $2, $3, $4
           FROM unnest($1::uuid[]) AS t(doc_id)
         ON CONFLICT (doc_id, user_id)
         DO UPDATE SET role = EXCLUDED.role, granted_by = EXCLUDED.granted_by, updated_at = now()`,
        [affectedDocIds, targetUserId, role, user.id],
      );
      updatedDocCount = syncRes.rowCount ?? affectedDocIds.length;
    }

    await client.query('COMMIT');
  } catch (err) {
    await client.query('ROLLBACK').catch(() => {});
    throw err;
  } finally {
    client.release();
  }

  if (affectedDocIds.length > 0) {
    await Promise.allSettled(
      affectedDocIds.map(async (docId) => {
        await callCollabInternal(`/internal/docs/${docId}/revoke-user`, { userId: targetUserId });
        await publishCollabControl({
          type: STATELESS_EVENTS.ROLE_UPDATED,
          docId,
          userId: targetUserId,
          role,
          timestamp: Date.now(),
        });
      }),
    );
  }

  broadcastWorkspaceEvent({
    type: 'org.changed',
    action: 'acl_updated',
    nodeId,
    nodeName,
    actorId: user.id,
    actorName: user.name,
    ts: Date.now(),
  });

  const updatedAcl = await buildOrgNodeAclResponse(nodeId, user.id);
  return { ok: true, updatedDocCount, ...updatedAcl };
}

app.put<{
  Params: { nodeId: string };
  Body: { userId?: string; role?: DocRole; applyToDocs?: boolean };
}>('/api/org-nodes/:nodeId/acl', async (req) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  return handleUpsertOrgNodeAcl(req.params.nodeId, user, req.body);
});

app.post<{
  Params: { nodeId: string };
  Body: { userId?: string; role?: DocRole; applyToDocs?: boolean };
}>('/api/org-nodes/:nodeId/acl', async (req) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  return handleUpsertOrgNodeAcl(req.params.nodeId, user, req.body);
});

app.delete<{ Params: { nodeId: string; targetUserId: string } }>(
  '/api/org-nodes/:nodeId/acl/:targetUserId',
  async (req) => {
    const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
    const { nodeId, targetUserId } = req.params;
    if (!UUID_RE.test(nodeId)) {
      throw Object.assign(new Error('组织节点 ID 无效'), { statusCode: 400 });
    }
    if (!UUID_RE.test(targetUserId)) {
      throw Object.assign(new Error('无效的用户编号'), { statusCode: 400 });
    }

    await ensureOrgNodeAclSchema();
    const initialAccess = await resolveUserOrgAccess(user.id);
    const existingNode = initialAccess.nodes.find((n) => n.id === nodeId);
    if (!existingNode) {
      throw Object.assign(new Error('组织节点不存在'), { statusCode: 404 });
    }
    const myAccess = initialAccess.accessMap.get(nodeId);
    if (!myAccess?.canManage) {
      throw Object.assign(new Error('越权拦截：仅目录所有者可管理目录权限'), { statusCode: 403 });
    }

    const client = await pool.connect();
    let nodeName = existingNode.name;
    let prunedDocCount = 0;
    let revokeDocIds: string[] = [];
    try {
      await client.query('BEGIN');
      const lockRes = await client.query<{ id: string; name: string; created_by: string }>(
        `SELECT id, name, created_by
           FROM org_nodes
          WHERE id = $1 AND workspace_id = $2
          FOR UPDATE`,
        [nodeId, DEFAULT_WORKSPACE_ID],
      );
      if (!lockRes.rows[0]) {
        await client.query('ROLLBACK');
        throw Object.assign(new Error('组织节点不存在'), { statusCode: 404 });
      }
      nodeName = lockRes.rows[0].name;

      const [txNodes, txAclRows] = await Promise.all([
        fetchWorkspaceOrgNodes(client),
        fetchWorkspaceOrgNodeAcls(client),
      ]);
      const scope = resolveFolderAclScopeEntries({
        nodeId,
        nodes: txNodes.map((n) => ({
          id: n.id,
          parentId: n.parent_id,
          name: n.name,
          createdBy: n.created_by,
        })),
        aclRows: txAclRows,
      });

      const hasDirectRows = scope.scopeNodeId === nodeId && scope.entries.length > 0;
      const currentEntries: Array<{ userId: string; role: DocRole }> =
        scope.entries.length > 0
          ? scope.entries
          : Array.from(new Set([lockRes.rows[0].created_by, user.id])).map((uid) => ({
              userId: uid,
              role: 'owner' as DocRole,
            }));

      const check = validateOrgNodeAclDelete({
        currentEntries,
        actorUserId: user.id,
        targetUserId,
      });
      if (!check.ok) {
        await client.query('ROLLBACK');
        throw Object.assign(new Error(check.message), { statusCode: 400, code: check.code });
      }

      if (!currentEntries.some((e) => e.userId === targetUserId)) {
        await client.query('ROLLBACK');
        throw Object.assign(new Error('该成员不在目录权限列表中'), { statusCode: 404 });
      }

      // Copy-on-write materialization of inherited/legacy ACLs before deleting target user
      if (!hasDirectRows) {
        for (const entry of currentEntries) {
          await client.query(
            `INSERT INTO org_node_acl (org_node_id, user_id, role, granted_by)
             VALUES ($1, $2, $3, $4)
             ON CONFLICT (org_node_id, user_id) DO NOTHING`,
            [nodeId, entry.userId, entry.role, user.id],
          );
        }
      }

      await client.query(
        `DELETE FROM org_node_acl WHERE org_node_id = $1 AND user_id = $2`,
        [nodeId, targetUserId],
      );

      // Prune non-owner doc_acl rows under this subtree and gather active docs for live WS revocation
      const prunedRes = await client.query<{ doc_id: string }>(
        `WITH RECURSIVE subtree AS (
           SELECT id, ARRAY[id] AS visited
             FROM org_nodes
            WHERE id = $1 AND workspace_id = $2
           UNION ALL
           SELECT o.id, s.visited || o.id
             FROM org_nodes o
             JOIN subtree s ON o.parent_id = s.id
            WHERE NOT (o.id = ANY(s.visited))
         )
         DELETE FROM doc_acl a
          USING documents d
          WHERE a.doc_id = d.id
            AND d.parent_folder_id IN (SELECT id FROM subtree)
            AND a.user_id = $3
            AND a.role <> 'owner'
         RETURNING a.doc_id`,
        [nodeId, DEFAULT_WORKSPACE_ID, targetUserId],
      );
      prunedDocCount = prunedRes.rowCount ?? 0;

      const activeDocsRes = await client.query<{ id: string }>(
        `WITH RECURSIVE subtree AS (
           SELECT id, ARRAY[id] AS visited
             FROM org_nodes
            WHERE id = $1 AND workspace_id = $2
           UNION ALL
           SELECT o.id, s.visited || o.id
             FROM org_nodes o
             JOIN subtree s ON o.parent_id = s.id
            WHERE NOT (o.id = ANY(s.visited))
         )
         SELECT d.id
           FROM documents d
          WHERE d.parent_folder_id IN (SELECT id FROM subtree)
            AND d.deleted_at IS NULL`,
        [nodeId, DEFAULT_WORKSPACE_ID],
      );

      revokeDocIds = Array.from(
        new Set([
          ...prunedRes.rows.map((r) => r.doc_id),
          ...activeDocsRes.rows.map((r) => r.id),
        ]),
      );

      await client.query('COMMIT');
    } catch (err) {
      await client.query('ROLLBACK').catch(() => {});
      throw err;
    } finally {
      client.release();
    }

    if (revokeDocIds.length > 0) {
      await Promise.allSettled(
        revokeDocIds.map(async (docId) => {
          await callCollabInternal(`/internal/docs/${docId}/revoke-user`, { userId: targetUserId });
          await publishCollabControl({
            type: STATELESS_EVENTS.ROLE_UPDATED,
            docId,
            userId: targetUserId,
            timestamp: Date.now(),
          });
        }),
      );
    }

    broadcastWorkspaceEvent({
      type: 'org.changed',
      action: 'acl_revoked',
      nodeId,
      nodeName,
      actorId: user.id,
      actorName: user.name,
      ts: Date.now(),
    });

    return { ok: true, prunedDocCount };
  },
);

// ============================================================================
// Enterprise Drive Browser API (/api/drive/browse)
// ============================================================================
type DriveSortMode =
  | 'updated_desc'
  | 'updated_asc'
  | 'name_asc'
  | 'name_desc'
  | 'type_asc'
  | 'size_desc';

const VALID_DRIVE_SORTS: DriveSortMode[] = [
  'updated_desc',
  'updated_asc',
  'name_asc',
  'name_desc',
  'type_asc',
  'size_desc',
];

app.get<{
  Querystring: {
    folderId?: string;
    q?: string;
    docType?: string;
    sort?: string;
    includeSubtree?: string;
  };
}>('/api/drive/browse', async (req) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const rawFolderId = (req.query.folderId ?? 'root').trim() || 'root';
  const search = (req.query.q ?? '').trim();
  const docTypeFilter =
    req.query.docType && VALID_DOC_TYPES.includes(req.query.docType as DocType)
      ? (req.query.docType as DocType)
      : null;
  const sortMode: DriveSortMode =
    req.query.sort && VALID_DRIVE_SORTS.includes(req.query.sort as DriveSortMode)
      ? (req.query.sort as DriveSortMode)
      : 'updated_desc';
  const includeSubtree = req.query.includeSubtree === 'true';

  const isVirtualScope =
    rawFolderId === 'root' || rawFolderId === 'all' || rawFolderId === 'unassigned';
  if (!isVirtualScope && !UUID_RE.test(rawFolderId)) {
    throw Object.assign(new Error('目录编号格式无效'), { statusCode: 400 });
  }

  const orgAccess = await resolveUserOrgAccess(user.id);
  const explicitPermittedFolderIds = Array.from(orgAccess.explicitFolderRoleMap.keys());
  const { directCountMap, allDocCount, unassignedDocCount } = await fetchAccessibleDocCounts(
    user.id,
    explicitPermittedFolderIds,
  );
  const { byId, visibleChildrenByParent } = buildEnrichedOrgNodes(orgAccess, directCountMap);

  let currentFolder: OrgNodeDto | null = null;
  const breadcrumbs: OrgNodeDto[] = [];

  if (!isVirtualScope) {
    const rawExists = orgAccess.nodes.some((n) => n.id === rawFolderId);
    if (!rawExists) {
      throw Object.assign(new Error('指定的组织部门或目录不存在'), { statusCode: 404 });
    }
    const access = orgAccess.accessMap.get(rawFolderId);
    if (!access?.visible) {
      throw Object.assign(new Error('无权访问该目录'), { statusCode: 403 });
    }
    currentFolder = byId.get(rawFolderId) ?? null;

    // Build root-to-current breadcrumbs (cycle-safe)
    const chain: OrgNodeDto[] = [];
    const seen = new Set<string>();
    let cursorId: string | null = rawFolderId;
    while (cursorId && !seen.has(cursorId)) {
      seen.add(cursorId);
      const dto = byId.get(cursorId);
      if (!dto) break;
      chain.push(dto);
      cursorId = dto.parentId;
    }
    chain.reverse();
    breadcrumbs.push(...chain);
  }

  // Visible direct child folders
  let folders: OrgNodeDto[] = [];
  if (rawFolderId === 'root') {
    folders = [...(visibleChildrenByParent.get(null) ?? [])];
  } else if (!isVirtualScope) {
    folders = [...(visibleChildrenByParent.get(rawFolderId) ?? [])];
  }

  if (search) {
    const qLower = search.toLowerCase();
    folders = folders.filter((f) => f.name.toLowerCase().includes(qLower));
  }

  if (sortMode === 'name_asc') {
    folders.sort((a, b) => a.name.localeCompare(b.name, 'zh-CN'));
  } else if (sortMode === 'name_desc') {
    folders.sort((a, b) => b.name.localeCompare(a.name, 'zh-CN'));
  } else if (sortMode === 'updated_desc') {
    folders.sort((a, b) => b.updatedAt.localeCompare(a.updatedAt));
  } else if (sortMode === 'updated_asc') {
    folders.sort((a, b) => a.updatedAt.localeCompare(b.updatedAt));
  }

  // Query ONLY accessible documents (strictly empty when currentFolder is traverse-only without subtree)
  let shouldQueryDocs = true;
  const params: unknown[] = [user.id, DEFAULT_WORKSPACE_ID, explicitPermittedFolderIds];
  const conditions: string[] = [
    'd.workspace_id = $2',
    'd.deleted_at IS NULL',
    '(a.role IS NOT NULL OR d.parent_folder_id = ANY($3::uuid[]))',
  ];

  if (docTypeFilter) {
    params.push(docTypeFilter);
    conditions.push(`d.doc_type = $${params.length}`);
  }
  if (search) {
    params.push(`%${search}%`);
    conditions.push(`d.title ILIKE $${params.length}`);
  }

  if (rawFolderId === 'unassigned') {
    conditions.push('d.parent_folder_id IS NULL');
  } else if (rawFolderId === 'root') {
    if (!includeSubtree) {
      conditions.push('d.parent_folder_id IS NULL');
    }
  } else if (rawFolderId !== 'all') {
    if (currentFolder?.isTraverseOnly && !includeSubtree) {
      shouldQueryDocs = false;
    } else if (includeSubtree) {
      const allowedSubtreeIds = collectVisibleSubtreeIds(rawFolderId, orgAccess, {
        excludeTraverseOnly: true,
      });
      if (allowedSubtreeIds.length === 0) {
        shouldQueryDocs = false;
      } else {
        params.push(allowedSubtreeIds);
        conditions.push(`d.parent_folder_id = ANY($${params.length}::uuid[])`);
      }
    } else {
      params.push(rawFolderId);
      conditions.push(`d.parent_folder_id = $${params.length}`);
    }
  }

  const orderByClause: Record<DriveSortMode, string> = {
    updated_desc: 'd.updated_at DESC, d.title ASC',
    updated_asc: 'd.updated_at ASC, d.title ASC',
    name_asc: 'd.title ASC, d.updated_at DESC',
    name_desc: 'd.title DESC, d.updated_at DESC',
    type_asc: 'd.doc_type ASC, d.title ASC',
    size_desc: 'COALESCE(ba.byte_size, hs.yjs_byte_size, 0) DESC, d.updated_at DESC',
  };

  interface DriveDocRow {
    id: string;
    docType: DocType;
    title: string;
    docEpoch: number;
    latestVersionNo: number;
    isStarred: boolean;
    baseAssetId: string | null;
    parentFolderId: string | null;
    createdAt: string;
    updatedAt: string;
    deletedAt: string | null;
    createdBy: string;
    createdByName: string | null;
    updatedBy: string;
    updatedByName: string | null;
    byteSize: string;
    directRole: DocRole | null;
  }

  const documents: Array<{
    id: string;
    docType: DocType;
    title: string;
    docEpoch: number;
    latestVersionNo: number;
    isStarred: boolean;
    baseAssetId: string | null;
    parentFolderId: string | null;
    orgPath: string[];
    createdAt: string;
    updatedAt: string;
    deletedAt: string | null;
    createdBy: string;
    createdByName: string;
    updatedBy: string;
    updatedByName: string;
    byteSize: number;
    role: DocRole;
    myRole: DocRole;
    canEdit: boolean;
    canMove: boolean;
    canDelete: boolean;
    canManageAcl: boolean;
  }> = [];

  if (shouldQueryDocs) {
    const docRes = await pool.query<DriveDocRow>(
      `SELECT d.id,
              d.doc_type AS "docType",
              d.title,
              d.doc_epoch AS "docEpoch",
              d.latest_version_no AS "latestVersionNo",
              d.is_starred AS "isStarred",
              d.base_asset_id AS "baseAssetId",
              d.parent_folder_id AS "parentFolderId",
              d.created_at AS "createdAt",
              d.updated_at AS "updatedAt",
              d.deleted_at AS "deletedAt",
              d.created_by AS "createdBy",
              cu.name AS "createdByName",
              d.updated_by AS "updatedBy",
              uu.name AS "updatedByName",
              COALESCE(ba.byte_size, hs.yjs_byte_size, 0)::text AS "byteSize",
              a.role AS "directRole"
         FROM documents d
         LEFT JOIN doc_acl a ON a.doc_id = d.id AND a.user_id = $1
         LEFT JOIN users cu ON cu.id = d.created_by
         LEFT JOIN users uu ON uu.id = d.updated_by
         LEFT JOIN document_assets ba ON ba.id = d.base_asset_id
         LEFT JOIN doc_snapshots hs ON hs.id = d.head_snapshot_id
        WHERE ${conditions.join(' AND ')}
        ORDER BY ${orderByClause[sortMode]}`,
      params,
    );

    for (const row of docRes.rows) {
      const effectiveRole: DocRole | null =
        row.directRole ??
        (row.parentFolderId ? (orgAccess.explicitFolderRoleMap.get(row.parentFolderId) ?? null) : null);
      if (!effectiveRole) continue;
      const canWriteDoc = effectiveRole === 'owner' || effectiveRole === 'editor';
      documents.push({
        id: row.id,
        docType: row.docType,
        title: row.title,
        docEpoch: row.docEpoch,
        latestVersionNo: row.latestVersionNo,
        isStarred: row.isStarred,
        baseAssetId: row.baseAssetId,
        parentFolderId: row.parentFolderId,
        orgPath: row.parentFolderId ? (orgAccess.pathMap.get(row.parentFolderId) ?? []) : [],
        createdAt: row.createdAt,
        updatedAt: row.updatedAt,
        deletedAt: row.deletedAt,
        createdBy: row.createdBy,
        createdByName: row.createdByName ?? '未知成员',
        updatedBy: row.updatedBy,
        updatedByName: row.updatedByName ?? '未知成员',
        byteSize: Number(row.byteSize) || 0,
        role: effectiveRole,
        myRole: effectiveRole,
        canEdit: canWriteDoc,
        canMove: canWriteDoc,
        canDelete: canWriteDoc,
        canManageAcl: effectiveRole === 'owner',
      });
    }
  }

  const canUploadHere = currentFolder
    ? Boolean(currentFolder.canUpload)
    : orgAccess.canUploadUnassigned;
  const canCreateFolderHere = currentFolder
    ? Boolean(currentFolder.canWrite)
    : orgAccess.canCreateRootFolder;

  return {
    breadcrumbs,
    currentFolder,
    folder: currentFolder,
    folders,
    documents,
    totalCount: documents.length,
    canCreateFolder: canCreateFolderHere,
    canUpload: canUploadHere,
    stats: {
      folderCount: folders.length,
      documentCount: documents.length,
      totalByteSize: documents.reduce((acc, doc) => acc + doc.byteSize, 0),
      allDocCount,
      unassignedDocCount,
      canCreateRootFolder: orgAccess.canCreateRootFolder,
      canUploadUnassigned: orgAccess.canUploadUnassigned,
      canUploadHere,
    },
  };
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

  const orgAccess = await resolveUserOrgAccess(user.id);
  const explicitPermittedFolderIds = Array.from(orgAccess.explicitFolderRoleMap.keys());

  const params: unknown[] = [user.id, DEFAULT_WORKSPACE_ID, explicitPermittedFolderIds];
  const conditions: string[] = [
    'd.workspace_id = $2',
    scope === 'trash' ? 'd.deleted_at IS NOT NULL' : 'd.deleted_at IS NULL',
    '(a.role IS NOT NULL OR d.parent_folder_id = ANY($3::uuid[]))',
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

  let emptyResult = false;
  if (scope === 'active' && orgNodeId) {
    if (orgNodeId === 'unassigned') {
      conditions.push('d.parent_folder_id IS NULL');
    } else if (UUID_RE.test(orgNodeId)) {
      const nodeExists = orgAccess.nodes.some((n) => n.id === orgNodeId);
      if (!nodeExists) {
        throw Object.assign(new Error('指定的组织部门或目录不存在'), { statusCode: 404 });
      }
      const nodeAccess = orgAccess.accessMap.get(orgNodeId);
      if (!nodeAccess?.visible) {
        throw Object.assign(new Error('无权访问该目录'), { statusCode: 403 });
      }
      if (includeSubtree) {
        const visibleSubtreeIds = collectVisibleSubtreeIds(orgNodeId, orgAccess);
        if (visibleSubtreeIds.length === 0) {
          emptyResult = true;
        } else {
          params.push(visibleSubtreeIds);
          conditions.push(`d.parent_folder_id = ANY($${params.length}::uuid[])`);
        }
      } else {
        params.push(orgNodeId);
        conditions.push(`d.parent_folder_id = $${params.length}`);
      }
    }
  }

  if (emptyResult) {
    return { user, documents: [] };
  }

  const res = await pool.query<{
    id: string;
    docType: DocType;
    title: string;
    docEpoch: number;
    latestVersionNo: number;
    isStarred: boolean;
    baseAssetId: string | null;
    parentFolderId: string | null;
    updatedAt: string;
    createdAt: string;
    deletedAt: string | null;
    directRole: DocRole | null;
    updatedByName: string;
  }>(
    `SELECT d.id, d.doc_type AS "docType", d.title, d.doc_epoch AS "docEpoch",
            d.latest_version_no AS "latestVersionNo", d.is_starred AS "isStarred",
            d.base_asset_id AS "baseAssetId", d.parent_folder_id AS "parentFolderId",
            d.updated_at AS "updatedAt", d.created_at AS "createdAt",
            d.deleted_at AS "deletedAt", a.role AS "directRole",
            u.name AS "updatedByName"
       FROM documents d
       LEFT JOIN doc_acl a ON a.doc_id = d.id AND a.user_id = $1
       JOIN users u ON u.id = d.updated_by
      WHERE ${conditions.join(' AND ')}
      ORDER BY ${scope === 'trash' ? 'd.deleted_at DESC' : 'd.is_starred DESC, d.updated_at DESC'}`,
    params,
  );

  const documents = res.rows
    .map((row) => {
      const role =
        row.directRole ??
        (row.parentFolderId ? (orgAccess.explicitFolderRoleMap.get(row.parentFolderId) ?? null) : null);
      if (!role) return null;
      return {
        id: row.id,
        docType: row.docType,
        title: row.title,
        docEpoch: row.docEpoch,
        latestVersionNo: row.latestVersionNo,
        isStarred: row.isStarred,
        baseAssetId: row.baseAssetId,
        parentFolderId: row.parentFolderId,
        updatedAt: row.updatedAt,
        createdAt: row.createdAt,
        deletedAt: row.deletedAt,
        role,
        updatedByName: row.updatedByName,
        orgPath: row.parentFolderId ? (orgAccess.pathMap.get(row.parentFolderId) ?? []) : [],
      };
    })
    .filter((d): d is NonNullable<typeof d> => d !== null);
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
  let docType: DocType =
    req.body?.docType && VALID_DOC_TYPES.includes(req.body.docType)
      ? req.body.docType
      : 'doc';

  if (req.body?.fileName) {
    const rawB64 = req.body.fileBase64 ?? (docType === 'pdf' ? req.body.pdfBase64 : undefined);
    if (!rawB64 || !stripBase64DataUrlPrefix(rawB64)) {
      throw Object.assign(new Error(`文件「${req.body.fileName}」为空文件（0 字节），无法解析导入`), {
        statusCode: 400,
      });
    }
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
  const { folderAclEntries } = await requireFolderUploadPermission(parentFolderId, user.id);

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
    folderAclEntries,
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
  const fileName = (req.body?.fileName ?? '').trim();
  const fileBase64 = stripBase64DataUrlPrefix(req.body?.fileBase64 ?? '');
  if (!fileName) {
    throw Object.assign(new Error('缺少上传文件名'), { statusCode: 400 });
  }
  if (!fileBase64) {
    throw Object.assign(new Error(`文件「${fileName}」为空文件（0 字节），无法解析导入`), {
      statusCode: 400,
    });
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
  const { folderAclEntries } = await requireFolderUploadPermission(parentFolderId, user.id);
  const title = (req.body?.title ?? '').trim() || stripFileExtension(fileName) || DEFAULT_TITLES[docType];

  const created = await createDocumentWithInitialSnapshot({
    title,
    docType,
    creatorId: user.id,
    fileName,
    fileBase64,
    parentFolderId,
    folderAclEntries,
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

// Zero-Base64 binary streaming file import endpoint (enables real XHR upload progress & lower peak RAM)
app.post('/api/docs/import-raw', async (req, reply) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const rawFileNameHeader = String(req.headers['x-file-name'] ?? '').trim();
  let fileName = rawFileNameHeader;
  try {
    fileName = decodeURIComponent(rawFileNameHeader).trim();
  } catch {
    fileName = rawFileNameHeader;
  }
  if (!fileName) {
    throw Object.assign(new Error('缺少上传文件名（X-File-Name）'), { statusCode: 400 });
  }

  const fileBuffer = Buffer.isBuffer(req.body)
    ? req.body
    : req.body instanceof Uint8Array
      ? Buffer.from(req.body)
      : Buffer.alloc(0);
  if (fileBuffer.byteLength === 0) {
    throw Object.assign(new Error(`文件「${fileName}」为空文件（0 字节），无法解析导入`), {
      statusCode: 400,
    });
  }

  const detectedType = detectDocTypeFromFileName(fileName);
  const rawDocType = String(req.headers['x-doc-type'] ?? '').trim() as DocType;
  const docType =
    rawDocType && VALID_DOC_TYPES.includes(rawDocType) ? rawDocType : detectedType;
  if (docType !== detectedType) {
    throw Object.assign(
      new Error(`文件「${fileName}」类型识别为 ${detectedType}，与请求类型不一致`),
      { statusCode: 400 },
    );
  }

  const rawOrgHeader = String(req.headers['x-org-node-id'] ?? '').trim();
  const parentFolderId = await normalizeValidOrgNodeId(rawOrgHeader || null);
  const { folderAclEntries } = await requireFolderUploadPermission(parentFolderId, user.id);

  const rawTitleHeader = String(req.headers['x-title'] ?? '').trim();
  let decodedTitle = rawTitleHeader;
  try {
    decodedTitle = decodeURIComponent(rawTitleHeader).trim();
  } catch {
    decodedTitle = rawTitleHeader;
  }
  const title = decodedTitle || stripFileExtension(fileName) || DEFAULT_TITLES[docType];

  const created = await createDocumentWithInitialSnapshot({
    title,
    docType,
    creatorId: user.id,
    fileName,
    fileBuffer,
    parentFolderId,
    folderAclEntries,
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

  const { orgAccess } = await requireFolderUploadPermission(targetNodeId, user.id, {
    missingStatus: 409,
  });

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

    // Lock rank 2: lock target documents in deterministic id order and verify effective edit role
    const lockedDocsRes = await client.query<{
      id: string;
      title: string;
      parent_folder_id: string | null;
      updated_by: string | null;
      updated_at: string;
      moved_by_name: string | null;
      direct_role: DocRole | null;
    }>(
      `SELECT d.id, d.title, d.parent_folder_id, d.updated_by, d.updated_at,
              u.name AS moved_by_name, a.role AS direct_role
         FROM documents d
         LEFT JOIN doc_acl a ON d.id = a.doc_id AND a.user_id = $1
         LEFT JOIN users u ON u.id = d.updated_by
        WHERE d.id = ANY($2::uuid[])
          AND d.deleted_at IS NULL
        ORDER BY d.id ASC
        FOR UPDATE OF d`,
      [user.id, docIds],
    );

    const movableRows = lockedDocsRes.rows.filter((row) => {
      const effectiveRole =
        row.direct_role ??
        (row.parent_folder_id ? (orgAccess.explicitFolderRoleMap.get(row.parent_folder_id) ?? null) : null);
      return effectiveRole === 'owner' || effectiveRole === 'editor';
    });

    if (movableRows.length === 0) {
      await client.query('ROLLBACK');
      throw Object.assign(new Error('越权拦截：您没有所选文档的移动权限'), { statusCode: 403 });
    }

    if (expectedMap && !forceMove) {
      const mismatched = movableRows.filter((row) => {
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

    const movableIds = movableRows.map((r) => r.id);
    const movableTitles = movableRows.map((r) => r.title);
    const upd = await client.query(
      `UPDATE documents
          SET parent_folder_id = $1, updated_by = $2, updated_at = now()
        WHERE id = ANY($3::uuid[])`,
      [targetNodeId, user.id, movableIds],
    );
    const movedCount = upd.rowCount ?? 0;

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

async function executeDocumentUpdateOrMove(params: {
  docId: string;
  user: AuthUser;
  reply: FastifyReply;
  title?: string;
  isStarred?: boolean;
  hasMove: boolean;
  rawParentFolderId?: string | null;
  hasExpectedFolder: boolean;
  expectedParentFolderId?: string | null;
  forceMove: boolean;
}) {
  const { docId, user, reply, hasMove, hasExpectedFolder, forceMove } = params;
  await requireDocRole(docId, user.id, ['owner', 'editor']);

  const sets: string[] = ['updated_by = $2', 'updated_at = now()'];
  const values: unknown[] = [docId, user.id];

  if (typeof params.title === 'string') {
    const trimmed = params.title.trim();
    if (!trimmed) {
      throw Object.assign(new Error('标题不能为空'), { statusCode: 400 });
    }
    values.push(trimmed);
    sets.push(`title = $${values.length}`);
  }

  if (typeof params.isStarred === 'boolean') {
    values.push(params.isStarred);
    sets.push(`is_starred = $${values.length}`);
  }

  let nextParentId: string | null = null;
  if (hasMove) {
    const rawTarget = params.rawParentFolderId ?? null;
    if (rawTarget !== null && rawTarget !== '' && !UUID_RE.test(rawTarget)) {
      throw Object.assign(new Error('组织节点 ID 格式无效'), { statusCode: 400 });
    }
    nextParentId = rawTarget === '' ? null : rawTarget;
    await requireFolderUploadPermission(nextParentId, user.id, { missingStatus: 409 });
    values.push(nextParentId);
    sets.push(`parent_folder_id = $${values.length}`);
  }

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
      const expected = params.expectedParentFolderId ?? null;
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
      docId,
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
}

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
  return executeDocumentUpdateOrMove({
    docId: req.params.docId,
    user,
    reply,
    title: req.body?.title,
    isStarred: req.body?.isStarred,
    hasMove: Boolean(req.body && 'parentFolderId' in req.body),
    rawParentFolderId: req.body?.parentFolderId ?? null,
    hasExpectedFolder: Boolean(req.body && 'expectedParentFolderId' in req.body),
    expectedParentFolderId: req.body?.expectedParentFolderId ?? null,
    forceMove: Boolean(req.body?.forceMove),
  });
});

// Dedicated single-document move endpoint sharing atomic lock/conflict logic with PATCH /api/docs/:docId
app.post<{
  Params: { docId: string };
  Body: {
    parentFolderId?: string | null;
    expectedParentFolderId?: string | null;
    forceMove?: boolean;
  };
}>('/api/docs/:docId/move', async (req, reply) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  return executeDocumentUpdateOrMove({
    docId: req.params.docId,
    user,
    reply,
    hasMove: true,
    rawParentFolderId: req.body?.parentFolderId ?? null,
    hasExpectedFolder: Boolean(req.body && 'expectedParentFolderId' in req.body),
    expectedParentFolderId: req.body?.expectedParentFolderId ?? null,
    forceMove: Boolean(req.body?.forceMove),
  });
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

  const docLookup = await pool.query<{ parent_folder_id: string | null }>(
    `SELECT parent_folder_id FROM documents WHERE id = $1 AND deleted_at IS NOT NULL`,
    [docId],
  );
  const trashedDoc = docLookup.rows[0];
  if (!trashedDoc) {
    throw Object.assign(new Error('回收站中未找到该文档'), { statusCode: 404 });
  }
  await requireFolderUploadPermission(trashedDoc.parent_folder_id, user.id);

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

// Duplicate document (any suite type) — restricted to owner/editor + target folder upload permission
app.post<{ Params: { docId: string } }>('/api/docs/:docId/duplicate', async (req, reply) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const { docId } = req.params;
  await requireDocRole(docId, user.id, ['owner', 'editor']);
  const docLookup = await pool.query<{ parent_folder_id: string | null }>(
    `SELECT parent_folder_id FROM documents WHERE id = $1 AND deleted_at IS NULL`,
    [docId],
  );
  const srcDoc = docLookup.rows[0];
  if (!srcDoc) {
    throw Object.assign(new Error('文档不存在或已被删除'), { statusCode: 404 });
  }
  const { folderAclEntries } = await requireFolderUploadPermission(srcDoc.parent_folder_id, user.id);
  const created = await duplicateDocument({
    sourceDocId: docId,
    actorId: user.id,
    folderAclEntries,
  });
  return reply.code(201).send(created);
});

// Replace PDF base file for a PDF document (epoch-safe broadcast to remote collaborators)
app.post<{
  Params: { docId: string };
  Body: { pdfBase64: string; title?: string; fileName?: string };
}>('/api/docs/:docId/replace-pdf', async (req) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const { docId } = req.params;
  await requireDocRole(docId, user.id, ['owner', 'editor']);
  const cleanB64 = stripBase64DataUrlPrefix(req.body?.pdfBase64 ?? '');
  if (!cleanB64) {
    throw Object.assign(new Error('缺少版式文档内容或文件为空（0 字节）'), { statusCode: 400 });
  }
  const pdfBuf = Buffer.from(cleanB64, 'base64');
  if (pdfBuf.byteLength === 0) {
    throw Object.assign(new Error('上传的 PDF 文件为空（0 字节）'), { statusCode: 400 });
  }
  if (!pdfBuf.subarray(0, 1024).toString('latin1').includes('%PDF-')) {
    throw Object.assign(new Error('上传的文件不是有效的 PDF 文档'), { statusCode: 400 });
  }
  const stored = await storeAssetBlob({
    buffer: pdfBuf,
    mimeType: 'application/pdf',
    creatorId: user.id,
    meta: req.body?.fileName ? { fileName: req.body.fileName } : undefined,
  });
  const updated = await pool.query<{ doc_epoch: number; latest_version_no: number }>(
    `UPDATE documents
        SET base_asset_id = $2,
            title = COALESCE($3, title),
            doc_epoch = doc_epoch + 1,
            updated_by = $4,
            updated_at = now()
      WHERE id = $1 AND doc_type = 'pdf' AND deleted_at IS NULL
      RETURNING doc_epoch, latest_version_no`,
    [docId, stored.id, req.body.title?.trim() || null, user.id],
  );
  const row = updated.rows[0];
  if (row) {
    await callCollabInternal(`/internal/docs/${docId}/epoch-reset`, {
      newEpoch: row.doc_epoch,
      versionNo: row.latest_version_no,
      restoredBy: user.name,
    });
    await publishCollabControl({
      type: STATELESS_EVENTS.EPOCH_RESET,
      docId,
      newEpoch: row.doc_epoch,
      versionNo: row.latest_version_no,
      restoredBy: user.name,
      timestamp: Date.now(),
    });
  }
  return {
    ok: true,
    baseAssetId: stored.id,
    byteSize: stored.byteSize,
    newEpoch: row?.doc_epoch,
  };
});

// Re-import / replace a PPT slide deck with a local .pptx/.pptm/.potx file (epoch-safe broadcast)
app.post<{
  Params: { docId: string };
  Body: { fileName: string; fileBase64: string; title?: string };
}>('/api/docs/:docId/replace-ppt', async (req) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const { docId } = req.params;
  await requireDocRole(docId, user.id, ['owner', 'editor']);
  const cleanB64 = stripBase64DataUrlPrefix(req.body?.fileBase64 ?? '');
  if (!cleanB64 || !req.body?.fileName) {
    throw Object.assign(new Error('缺少 PPT 文件内容或文件为空（0 字节）'), { statusCode: 400 });
  }
  const detected = detectDocTypeFromFileName(req.body.fileName);
  if (detected !== 'slide') {
    throw Object.assign(new Error('仅支持上传 .pptx / .pptm / .potx 格式文件'), { statusCode: 400 });
  }
  const result = await replacePptDocumentFromFile({
    docId,
    actorId: user.id,
    actorName: user.name,
    fileName: req.body.fileName,
    fileBuffer: Buffer.from(cleanB64, 'base64'),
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

// Re-import / replace a Word document with a local .docx/.docm/.dotx/.md/.html file (epoch-safe broadcast)
app.post<{
  Params: { docId: string };
  Body: { fileName: string; fileBase64: string; title?: string };
}>('/api/docs/:docId/replace-doc', async (req) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const { docId } = req.params;
  await requireDocRole(docId, user.id, ['owner', 'editor']);
  const cleanB64 = stripBase64DataUrlPrefix(req.body?.fileBase64 ?? '');
  if (!cleanB64 || !req.body?.fileName) {
    throw Object.assign(new Error('缺少 Word 文档内容或文件为空（0 字节）'), { statusCode: 400 });
  }
  const detected = detectDocTypeFromFileName(req.body.fileName);
  if (detected !== 'doc') {
    throw Object.assign(new Error('仅支持上传 .docx / .docm / .dotx / .md / .txt / .html 格式文件'), {
      statusCode: 400,
    });
  }
  const result = await replaceDocDocumentFromFile({
    docId,
    actorId: user.id,
    actorName: user.name,
    fileName: req.body.fileName,
    fileBuffer: Buffer.from(cleanB64, 'base64'),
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

// Re-import / replace an Excel spreadsheet with a local .xlsx/.xlsm/.xltx/.csv/.tsv file (epoch-safe)
app.post<{
  Params: { docId: string };
  Body: { fileName: string; fileBase64: string; title?: string };
}>('/api/docs/:docId/replace-sheet', async (req) => {
  const user = await resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
  const { docId } = req.params;
  await requireDocRole(docId, user.id, ['owner', 'editor']);
  const cleanB64 = stripBase64DataUrlPrefix(req.body?.fileBase64 ?? '');
  if (!cleanB64 || !req.body?.fileName) {
    throw Object.assign(new Error('缺少 Excel 表格内容或文件为空（0 字节）'), { statusCode: 400 });
  }
  const detected = detectDocTypeFromFileName(req.body.fileName);
  if (detected !== 'sheet') {
    throw Object.assign(new Error('仅支持上传 .xlsx / .xlsm / .xltx / .csv / .tsv 格式文件'), {
      statusCode: 400,
    });
  }
  const result = await replaceSheetDocumentFromFile({
    docId,
    actorId: user.id,
    actorName: user.name,
    fileName: req.body.fileName,
    fileBuffer: Buffer.from(cleanB64, 'base64'),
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
  try {
    await ensureOrgNodeAclSchema();
  } catch (err) {
    app.log.warn({ err }, '[api] org_node_acl self-heal deferred until database is ready');
  }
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
    await shutdownPrintPdfBrowser().catch(() => {});
    await valkeyPub.quit().catch(() => {});
    await pool.end();
  } catch (err) {
    console.error('[api] shutdown error:', err);
  }
  process.exit(0);
}

process.on('SIGTERM', () => void shutdown('SIGTERM'));
process.on('SIGINT', () => void shutdown('SIGINT'));
