import crypto from 'node:crypto';
import type { FastifyInstance, FastifyRequest } from 'fastify';
import * as Y from 'yjs';
import {
  type DocRole,
  type DocType,
  EXCEL_TEMPLATES,
  PdfYjsModel,
  type SheetToolOperation,
  SlidesYjsModel,
  YDOC_ROOTS,
  applyPdfToolAnnotation,
  applySheetOperations,
  applySlideToolEdit,
  applyWordMarkdownEdit,
  extractPlainTextExcerpt,
  getSheetOverview,
  querySheetCells,
  readSheetRange,
} from '@online-office/shared-schema';
import {
  applyLiveYDocUpdate,
  createNamedSnapshot,
  loadLiveYDoc,
  pool,
  recordMcpAuditLog,
} from './db.js';
import { buildAgentSystemPrompt } from './ai-skills.js';

export type McpScope =
  | 'read'
  | 'sheet:write'
  | 'doc:write'
  | 'org:write'
  | 'preview:sign'
  | 'admin';

export const ALL_MCP_SCOPES: readonly McpScope[] = [
  'read',
  'sheet:write',
  'doc:write',
  'org:write',
  'preview:sign',
  'admin',
];

const VALID_SCOPE_SET = new Set<string>(ALL_MCP_SCOPES);
const UUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const MCP_PROTOCOL_VERSION = '2025-03-26';
const MCP_SERVER_NAME = 'online-office-mcp';
const MCP_SERVER_VERSION = '0.6.0';

export interface McpRouteUser {
  id: string;
  email: string;
  name: string;
  avatar_color: string;
}

export interface McpRouteDeps {
  resolveCurrentUser: (userIdHeader?: string) => Promise<McpRouteUser>;
  requireDocRole: (docId: string, userId: string, allowed: DocRole[]) => Promise<DocRole>;
}

interface McpPrincipal {
  user: McpRouteUser;
  tokenId: string | null;
  scopes: Set<McpScope>;
  allowedOrgNodeIds: Set<string> | null;
  source: 'mcp_http' | 'mcp_stdio';
}

interface JsonRpcRequest {
  jsonrpc: '2.0';
  id?: string | number | null;
  method: string;
  params?: unknown;
}

interface McpToolDef {
  name: string;
  requiredScope: McpScope;
  category: 'workspace' | 'sheet' | 'suite' | 'snapshot_preview';
  description: string;
  inputSchema: Record<string, unknown>;
  handler: (args: Record<string, unknown>, ctx: McpPrincipal) => Promise<{
    result: unknown;
    docId?: string | null;
    summary?: string;
    backupSnapshotId?: string | null;
  }>;
}

function sha256Hex(raw: string): string {
  return crypto.createHash('sha256').update(raw, 'utf8').digest('hex');
}

function isPlainObj(v: unknown): v is Record<string, unknown> {
  return Boolean(v && typeof v === 'object' && !Array.isArray(v));
}

function hasScope(principal: McpPrincipal, needed: McpScope): boolean {
  if (principal.scopes.has('admin')) return true;
  if (needed === 'read') {
    return principal.scopes.size > 0;
  }
  return principal.scopes.has(needed);
}

function requireUuidArg(args: Record<string, unknown>, key: string): string {
  const val = typeof args[key] === 'string' ? args[key].trim() : '';
  if (!UUID_RE.test(val)) {
    throw Object.assign(new Error(`参数 "${key}" 必须是有效的 UUID`), { statusCode: 400 });
  }
  return val;
}

// ============================================================================
// Live Y.Doc Content Extractors (Word Markdown / Slides / PDF)
// ============================================================================

function renderXmlTextMd(textNode: Y.XmlText, plain = false): string {
  const deltas = textNode.toDelta() as Array<{
    insert?: unknown;
    attributes?: Record<string, unknown>;
  }>;
  let out = '';
  for (const d of deltas) {
    if (typeof d.insert !== 'string') continue;
    let chunk = d.insert;
    if (!plain && d.attributes) {
      if (d.attributes.code && chunk.trim()) chunk = `\`${chunk}\``;
      if (d.attributes.bold && chunk.trim()) chunk = `**${chunk}**`;
      if (d.attributes.italic && chunk.trim()) chunk = `*${chunk}*`;
      const link = d.attributes.link as { href?: string } | undefined;
      if (link?.href && chunk.trim()) chunk = `[${chunk.trim()}](${link.href})`;
    }
    out += chunk;
  }
  return out;
}

function renderXmlElementMd(el: Y.XmlElement): string {
  const inline = (node: Y.XmlElement, plain = false): string => {
    let s = '';
    for (let i = 0; i < node.length; i++) {
      const ch = node.get(i);
      if (ch instanceof Y.XmlText) s += renderXmlTextMd(ch, plain);
      else if (ch instanceof Y.XmlElement) {
        if (ch.nodeName === 'hardBreak') s += '\n';
        else s += inline(ch, plain);
      }
    }
    return s;
  };

  switch (el.nodeName) {
    case 'heading': {
      const lvl = Math.max(1, Math.min(6, Number(el.getAttribute('level') ?? 1) || 1));
      const t = inline(el).trim();
      return t ? `${'#'.repeat(lvl)} ${t}` : '';
    }
    case 'paragraph':
      return inline(el).trim();
    case 'bulletList':
    case 'orderedList': {
      const lines: string[] = [];
      for (let i = 0; i < el.length; i++) {
        const li = el.get(i);
        if (li instanceof Y.XmlElement) {
          const txt = inline(li).trim();
          if (txt) lines.push(el.nodeName === 'orderedList' ? `${i + 1}. ${txt}` : `- ${txt}`);
        }
      }
      return lines.join('\n');
    }
    case 'blockquote':
      return `> ${inline(el).trim()}`;
    case 'codeBlock':
      return `\`\`\`${String(el.getAttribute('language') ?? '')}\n${inline(el, true)}\n\`\`\``;
    case 'horizontalRule':
    case 'pageBreak':
      return '---';
    default:
      return inline(el).trim();
  }
}

function extractLiveDocContent(
  ydoc: Y.Doc,
  docType: DocType,
  opts: { sheetName?: string; range?: string; maxRows?: number; maxCols?: number; maxChars?: number },
): unknown {
  const maxChars = Math.max(200, Math.min(100_000, opts.maxChars ?? 16_000));
  if (docType === 'sheet') {
    const overview = getSheetOverview(ydoc, { sheetName: opts.sheetName, sampleRows: 5 });
    const data = readSheetRange(ydoc, {
      sheetName: opts.sheetName,
      range: opts.range,
      maxRows: opts.maxRows ?? 100,
      maxCols: opts.maxCols ?? 26,
    });
    return { overview, data };
  }
  if (docType === 'doc') {
    const frag = ydoc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
    const blocks: string[] = [];
    for (let i = 0; i < frag.length; i++) {
      const ch = frag.get(i);
      if (ch instanceof Y.XmlElement) {
        const b = renderXmlElementMd(ch);
        if (b) blocks.push(b);
      } else if (ch instanceof Y.XmlText) {
        const t = renderXmlTextMd(ch).trim();
        if (t) blocks.push(t);
      }
    }
    const md = blocks.join('\n\n').trim();
    return {
      markdown: md.length > maxChars ? `${md.slice(0, maxChars)}\n...[truncated]` : md,
      totalChars: md.length,
      truncated: md.length > maxChars,
      plainTextExcerpt: extractPlainTextExcerpt(ydoc, 500),
    };
  }
  if (docType === 'slide') {
    const sm = new SlidesYjsModel(ydoc);
    const pages = sm.listSlides();
    return {
      slideCount: pages.length,
      slides: pages.slice(0, 40).map((s, idx) => ({
        index: idx + 1,
        id: s.id,
        title: s.title,
        notes: s.notes ?? null,
        elements: s.elements
          .filter((e) => !e.fromMaster)
          .slice(0, 40)
          .map((e) => ({
            id: e.id,
            type: e.type,
            content: e.content?.slice(0, 400),
            ...(e.chart ? { chart: e.chart } : {}),
            ...(e.table ? { tableRowCount: e.table.rows.length } : {}),
          })),
      })),
    };
  }
  // PDF
  const pdfModel = new PdfYjsModel(ydoc);
  const annotations = pdfModel.listAnnotations().slice(0, 200);
  return {
    annotationCount: annotations.length,
    annotations,
  };
}

// ============================================================================
// Register Token Admin REST + Streamable HTTP MCP Endpoint (/mcp)
// ============================================================================

export function registerMcpRoutes(app: FastifyInstance, deps: McpRouteDeps): void {
  const activeSessions = new Map<string, { userId: string; createdAt: number }>();

  // Helper: enforce allowedOrgNodeIds restriction on a document when token is folder-scoped
  async function assertOrgScopeAllowed(docId: string, principal: McpPrincipal): Promise<void> {
    if (!principal.allowedOrgNodeIds || principal.allowedOrgNodeIds.size === 0) return;
    const res = await pool.query<{ parent_folder_id: string | null }>(
      `SELECT parent_folder_id FROM documents WHERE id = $1 AND deleted_at IS NULL`,
      [docId],
    );
    const folderId = res.rows[0]?.parent_folder_id;
    if (!folderId || !principal.allowedOrgNodeIds.has(folderId)) {
      throw Object.assign(
        new Error('当前 API Token 仅限访问指定部门目录内的文档，无权操作此文档'),
        { statusCode: 403 },
      );
    }
  }

  // Helper: execute a live Y.Doc mutation and broadcast delta via collab
  async function mutateLiveDoc<T>(params: {
    docId: string;
    expectedTypes?: DocType[];
    allowedRoles: DocRole[];
    principal: McpPrincipal;
    autoBackupLabel?: string;
    forceBackup?: boolean;
    dryRun?: boolean;
    mutate: (ydoc: Y.Doc, docType: DocType) => { output: T; isHighRisk?: boolean; summary: string };
  }): Promise<{
    output: T;
    backupSnapshotId: string | null;
    appliedVia?: 'collab' | 'pg_wal';
    liveConnections?: number;
    summary: string;
  }> {
    await assertOrgScopeAllowed(params.docId, params.principal);
    await deps.requireDocRole(params.docId, params.principal.user.id, params.allowedRoles);

    const loaded = await loadLiveYDoc(params.docId);
    try {
      if (params.expectedTypes && !params.expectedTypes.includes(loaded.docType)) {
        throw Object.assign(
          new Error(`文档类型不匹配：当前为 ${loaded.docType}，此工具仅支持 ${params.expectedTypes.join('/')}`),
          { statusCode: 400 },
        );
      }

      const beforeSv = Y.encodeStateVector(loaded.ydoc);
      const { output, isHighRisk, summary } = params.mutate(loaded.ydoc, loaded.docType);

      if (params.dryRun) {
        return { output, backupSnapshotId: null, summary: `[Dry-Run] ${summary}` };
      }

      const deltaV2 = Y.encodeStateAsUpdateV2(loaded.ydoc, beforeSv);
      if (deltaV2.byteLength <= 2) {
        return { output, backupSnapshotId: null, summary };
      }

      let backupSnapshotId: string | null = null;
      if (params.forceBackup || isHighRisk) {
        try {
          const snap = await createNamedSnapshot({
            docId: params.docId,
            userId: params.principal.user.id,
            label: params.autoBackupLabel || `AI/MCP 自动备份（${summary.slice(0, 40)}）`,
            description: `由 ${params.principal.source} 自动在变更前创建的安全回滚检查点`,
          });
          backupSnapshotId = snap.id;
        } catch (err) {
          console.warn('[mcp] auto backup snapshot warning:', (err as Error).message);
        }
      }

      const applied = await applyLiveYDocUpdate({
        docId: params.docId,
        yjsUpdateV2: deltaV2,
        userId: params.principal.user.id,
        userName: `${params.principal.user.name} (MCP)`,
        origin: `mcp:${params.principal.user.id}`,
      });

      return {
        output,
        backupSnapshotId,
        appliedVia: applied.appliedVia,
        liveConnections: applied.liveConnections,
        summary,
      };
    } finally {
      loaded.ydoc.destroy();
    }
  }

  // ==========================================================================
  // Unified 20-Tool Production MCP Registry
  // ==========================================================================
  const MCP_TOOLS: McpToolDef[] = [
    {
      name: 'office_list_org_tree',
      requiredScope: 'read',
      category: 'workspace',
      description:
        'List the organization hierarchy (departments, teams, folders) with direct and subtree document counts.',
      inputSchema: { type: 'object', properties: {}, additionalProperties: false },
      handler: async (_args, ctx) => {
        const res = await app.inject({
          method: 'GET',
          url: '/api/org-nodes',
          headers: { 'x-user-id': ctx.user.id },
        });
        const data = res.json();
        return { result: data, summary: `列出 ${Array.isArray(data.nodes) ? data.nodes.length : 0} 个组织节点` };
      },
    },
    {
      name: 'office_manage_org_node',
      requiredScope: 'org:write',
      category: 'workspace',
      description: 'Create, rename, move, or delete an organization department/team/folder node.',
      inputSchema: {
        type: 'object',
        properties: {
          action: { type: 'string', enum: ['create', 'update', 'delete'] },
          nodeId: { type: 'string', description: 'Required for update/delete.' },
          name: { type: 'string', description: 'Node name (required for create).' },
          parentId: { type: ['string', 'null'], description: 'Parent org node UUID or null for root.' },
          nodeType: { type: 'string', enum: ['department', 'team', 'folder'] },
        },
        required: ['action'],
      },
      handler: async (args, ctx) => {
        const action = String(args.action ?? '');
        let res;
        if (action === 'create') {
          res = await app.inject({
            method: 'POST',
            url: '/api/org-nodes',
            headers: { 'x-user-id': ctx.user.id },
            payload: {
              name: args.name,
              parentId: args.parentId ?? null,
              nodeType: args.nodeType ?? 'folder',
            },
          });
        } else if (action === 'update') {
          const nodeId = requireUuidArg(args, 'nodeId');
          res = await app.inject({
            method: 'PATCH',
            url: `/api/org-nodes/${nodeId}`,
            headers: { 'x-user-id': ctx.user.id },
            payload: {
              ...(args.name !== undefined ? { name: args.name } : {}),
              ...(args.parentId !== undefined ? { parentId: args.parentId } : {}),
              ...(args.nodeType !== undefined ? { nodeType: args.nodeType } : {}),
            },
          });
        } else if (action === 'delete') {
          const nodeId = requireUuidArg(args, 'nodeId');
          res = await app.inject({
            method: 'DELETE',
            url: `/api/org-nodes/${nodeId}`,
            headers: { 'x-user-id': ctx.user.id },
          });
        } else {
          throw Object.assign(new Error('action 必须为 create / update / delete'), { statusCode: 400 });
        }
        const data = res.json();
        if (res.statusCode >= 400) {
          throw Object.assign(new Error(data.message || data.error || `HTTP ${res.statusCode}`), {
            statusCode: res.statusCode,
          });
        }
        return { result: data, summary: `组织节点 ${action}` };
      },
    },
    {
      name: 'office_search_docs',
      requiredScope: 'read',
      category: 'workspace',
      description:
        'Search and list accessible Word, Excel, PowerPoint, and PDF documents with RBAC & org folder filtering.',
      inputSchema: {
        type: 'object',
        properties: {
          q: { type: 'string', description: 'Title keyword search.' },
          docType: { type: 'string', enum: ['doc', 'sheet', 'slide', 'pdf'] },
          orgNodeId: { type: 'string', description: 'Org node UUID or "unassigned".' },
          includeSubtree: { type: 'boolean', default: true },
          starred: { type: 'boolean' },
          scope: { type: 'string', enum: ['active', 'trash'], default: 'active' },
          limit: { type: 'integer', default: 50, minimum: 1, maximum: 200 },
        },
      },
      handler: async (args, ctx) => {
        const params = new URLSearchParams();
        if (typeof args.q === 'string' && args.q.trim()) params.set('q', args.q.trim());
        if (typeof args.docType === 'string') params.set('docType', args.docType);
        if (typeof args.orgNodeId === 'string') params.set('orgNodeId', args.orgNodeId);
        if (args.includeSubtree === false) params.set('includeSubtree', 'false');
        if (args.starred === true) params.set('starred', 'true');
        if (args.scope === 'trash') params.set('scope', 'trash');
        const qs = params.toString();
        const res = await app.inject({
          method: 'GET',
          url: `/api/docs${qs ? `?${qs}` : ''}`,
          headers: { 'x-user-id': ctx.user.id },
        });
        const data = res.json() as { user?: unknown; documents?: Array<Record<string, unknown>> };
        let docs = data.documents ?? [];
        if (ctx.allowedOrgNodeIds && ctx.allowedOrgNodeIds.size > 0) {
          docs = docs.filter(
            (d) => typeof d.parentFolderId === 'string' && ctx.allowedOrgNodeIds!.has(d.parentFolderId),
          );
        }
        const limit = Math.max(1, Math.min(200, Number(args.limit ?? 50) || 50));
        return {
          result: {
            totalMatched: docs.length,
            returned: Math.min(docs.length, limit),
            documents: docs.slice(0, limit),
          },
          summary: `检索到 ${docs.length} 篇文档`,
        };
      },
    },
    {
      name: 'office_manage_doc',
      requiredScope: 'doc:write',
      category: 'workspace',
      description:
        'Create, rename, move to department folder, star, duplicate, soft-delete (trash), or recover a document. Supports Excel templateId on creation.',
      inputSchema: {
        type: 'object',
        properties: {
          action: {
            type: 'string',
            enum: ['create', 'update', 'duplicate', 'trash', 'recover'],
          },
          docId: { type: 'string', description: 'Required for update/duplicate/trash/recover.' },
          title: { type: 'string' },
          docType: { type: 'string', enum: ['doc', 'sheet', 'slide', 'pdf'], default: 'doc' },
          templateId: { type: 'string', description: 'Optional Excel template ID from office_list_excel_templates.' },
          initialText: { type: 'string', description: 'Optional starter text for Word docs.' },
          parentFolderId: { type: ['string', 'null'] },
          isStarred: { type: 'boolean' },
          forceMove: { type: 'boolean' },
        },
        required: ['action'],
      },
      handler: async (args, ctx) => {
        const action = String(args.action ?? '');
        let res;
        let docId: string | null = null;
        if (action === 'create') {
          res = await app.inject({
            method: 'POST',
            url: '/api/docs',
            headers: { 'x-user-id': ctx.user.id },
            payload: {
              title: args.title,
              docType: args.docType ?? 'doc',
              templateId: args.templateId,
              initialText: args.initialText,
              parentFolderId: args.parentFolderId ?? null,
            },
          });
        } else {
          docId = requireUuidArg(args, 'docId');
          await assertOrgScopeAllowed(docId, ctx);
          if (action === 'update') {
            res = await app.inject({
              method: 'PATCH',
              url: `/api/docs/${docId}`,
              headers: { 'x-user-id': ctx.user.id },
              payload: {
                ...(args.title !== undefined ? { title: args.title } : {}),
                ...(args.isStarred !== undefined ? { isStarred: args.isStarred } : {}),
                ...(args.parentFolderId !== undefined ? { parentFolderId: args.parentFolderId } : {}),
                ...(args.forceMove ? { forceMove: true } : {}),
              },
            });
          } else if (action === 'duplicate') {
            res = await app.inject({
              method: 'POST',
              url: `/api/docs/${docId}/duplicate`,
              headers: { 'x-user-id': ctx.user.id },
              payload: {},
            });
          } else if (action === 'trash') {
            res = await app.inject({
              method: 'DELETE',
              url: `/api/docs/${docId}`,
              headers: { 'x-user-id': ctx.user.id },
            });
          } else if (action === 'recover') {
            res = await app.inject({
              method: 'POST',
              url: `/api/docs/${docId}/recover`,
              headers: { 'x-user-id': ctx.user.id },
              payload: {},
            });
          } else {
            throw Object.assign(new Error(`未知 action: ${action}`), { statusCode: 400 });
          }
        }
        const data = res.json();
        if (res.statusCode >= 400) {
          throw Object.assign(new Error(data.message || data.error || `HTTP ${res.statusCode}`), {
            statusCode: res.statusCode,
          });
        }
        return {
          result: data,
          docId: docId ?? (typeof data.id === 'string' ? data.id : null),
          summary: `文档操作 ${action}`,
        };
      },
    },
    {
      name: 'office_manage_acl',
      requiredScope: 'admin',
      category: 'workspace',
      description: 'List, grant/update, or revoke collaborator permissions (owner/editor/commenter/viewer) on a document.',
      inputSchema: {
        type: 'object',
        properties: {
          action: { type: 'string', enum: ['list', 'upsert', 'revoke'] },
          docId: { type: 'string' },
          targetUserId: { type: 'string', description: 'Required for upsert/revoke.' },
          role: { type: 'string', enum: ['owner', 'editor', 'commenter', 'viewer'] },
        },
        required: ['action', 'docId'],
      },
      handler: async (args, ctx) => {
        const docId = requireUuidArg(args, 'docId');
        const action = String(args.action ?? '');
        let res;
        if (action === 'list') {
          res = await app.inject({
            method: 'GET',
            url: `/api/docs/${docId}/acl`,
            headers: { 'x-user-id': ctx.user.id },
          });
        } else if (action === 'upsert') {
          const targetUserId = requireUuidArg(args, 'targetUserId');
          res = await app.inject({
            method: 'PUT',
            url: `/api/docs/${docId}/acl`,
            headers: { 'x-user-id': ctx.user.id },
            payload: { userId: targetUserId, role: args.role },
          });
        } else if (action === 'revoke') {
          const targetUserId = requireUuidArg(args, 'targetUserId');
          res = await app.inject({
            method: 'DELETE',
            url: `/api/docs/${docId}/acl/${targetUserId}`,
            headers: { 'x-user-id': ctx.user.id },
          });
        } else {
          throw Object.assign(new Error('action 必须为 list / upsert / revoke'), { statusCode: 400 });
        }
        const data = res.json();
        if (res.statusCode >= 400) {
          throw Object.assign(new Error(data.message || data.error || `HTTP ${res.statusCode}`), {
            statusCode: res.statusCode,
          });
        }
        return { result: data, docId, summary: `ACL ${action}` };
      },
    },
    {
      name: 'office_read_doc',
      requiredScope: 'read',
      category: 'suite',
      description:
        'Read the LIVE authoritative state of any document (Word Markdown, Excel sheet matrix, PPT outline/charts, or PDF annotations), including uncompacted real-time collaborative edits.',
      inputSchema: {
        type: 'object',
        properties: {
          docId: { type: 'string' },
          sheetName: { type: 'string', description: 'Optional Excel worksheet name.' },
          range: { type: 'string', description: 'Optional Excel A1 range (e.g. "A1:H40").' },
          maxRows: { type: 'integer', default: 100 },
          maxCols: { type: 'integer', default: 26 },
          maxChars: { type: 'integer', default: 16000 },
        },
        required: ['docId'],
      },
      handler: async (args, ctx) => {
        const docId = requireUuidArg(args, 'docId');
        await assertOrgScopeAllowed(docId, ctx);
        const role = await deps.requireDocRole(docId, ctx.user.id, [
          'owner',
          'editor',
          'commenter',
          'viewer',
        ]);
        const loaded = await loadLiveYDoc(docId);
        try {
          const content = extractLiveDocContent(loaded.ydoc, loaded.docType, {
            sheetName: typeof args.sheetName === 'string' ? args.sheetName : undefined,
            range: typeof args.range === 'string' ? args.range : undefined,
            maxRows: typeof args.maxRows === 'number' ? args.maxRows : undefined,
            maxCols: typeof args.maxCols === 'number' ? args.maxCols : undefined,
            maxChars: typeof args.maxChars === 'number' ? args.maxChars : undefined,
          });
          return {
            docId,
            summary: `读取实时 ${loaded.docType}「${loaded.title}」`,
            result: {
              document: {
                id: loaded.docId,
                title: loaded.title,
                docType: loaded.docType,
                docEpoch: loaded.docEpoch,
                role,
                inMemoryLiveRoom: loaded.inMemory,
                liveConnections: loaded.liveConnections,
              },
              content,
            },
          };
        } finally {
          loaded.ydoc.destroy();
        }
      },
    },
    {
      name: 'office_list_excel_templates',
      requiredScope: 'read',
      category: 'sheet',
      description: 'List the 10 built-in MIT-licensed Chinese enterprise Excel templates.',
      inputSchema: {
        type: 'object',
        properties: {
          category: { type: 'string' },
        },
      },
      handler: async (args) => {
        const cat = typeof args.category === 'string' ? args.category.trim() : '';
        const list = cat
          ? EXCEL_TEMPLATES.filter((t) => t.category.includes(cat))
          : EXCEL_TEMPLATES;
        return {
          result: { total: list.length, templates: list },
          summary: `返回 ${list.length} 套开源 Excel 模板`,
        };
      },
    },
    // ======================== Spreadsheet Deep Tools ========================
    {
      name: 'sheet_get_overview',
      requiredScope: 'read',
      category: 'sheet',
      description:
        'Inspect live Excel workbook structure: all sheet names, used A1 bounds, inferred column headers & types, min/max/sum stats, merges, formula error cells (#REF!/#DIV/0!), and sample rows.',
      inputSchema: {
        type: 'object',
        properties: {
          docId: { type: 'string' },
          sheetName: { type: 'string' },
          sampleRows: { type: 'integer', default: 6, minimum: 1, maximum: 20 },
        },
        required: ['docId'],
      },
      handler: async (args, ctx) => {
        const docId = requireUuidArg(args, 'docId');
        await assertOrgScopeAllowed(docId, ctx);
        await deps.requireDocRole(docId, ctx.user.id, ['owner', 'editor', 'commenter', 'viewer']);
        const loaded = await loadLiveYDoc(docId);
        try {
          if (loaded.docType !== 'sheet') {
            throw Object.assign(new Error('目标文档不是 Excel 表格'), { statusCode: 400 });
          }
          const overview = getSheetOverview(loaded.ydoc, {
            sheetName: typeof args.sheetName === 'string' ? args.sheetName : undefined,
            sampleRows: typeof args.sampleRows === 'number' ? args.sampleRows : 6,
          });
          return {
            docId,
            summary: `读取工作簿概览（${overview.sheets.length} 张表）`,
            result: {
              inMemoryLiveRoom: loaded.inMemory,
              liveConnections: loaded.liveConnections,
              ...overview,
            },
          };
        } finally {
          loaded.ydoc.destroy();
        }
      },
    },
    {
      name: 'sheet_read_range',
      requiredScope: 'read',
      category: 'sheet',
      description: 'Read live values and formulas inside an A1 range (e.g. "A1:F30" or "Sheet2!B2:E20").',
      inputSchema: {
        type: 'object',
        properties: {
          docId: { type: 'string' },
          sheetName: { type: 'string' },
          range: { type: 'string', description: 'A1 range like "A1:G40".' },
          maxRows: { type: 'integer', default: 100, minimum: 1, maximum: 300 },
          maxCols: { type: 'integer', default: 26, minimum: 1, maximum: 50 },
        },
        required: ['docId'],
      },
      handler: async (args, ctx) => {
        const docId = requireUuidArg(args, 'docId');
        await assertOrgScopeAllowed(docId, ctx);
        await deps.requireDocRole(docId, ctx.user.id, ['owner', 'editor', 'commenter', 'viewer']);
        const loaded = await loadLiveYDoc(docId);
        try {
          if (loaded.docType !== 'sheet') {
            throw Object.assign(new Error('目标文档不是 Excel 表格'), { statusCode: 400 });
          }
          const data = readSheetRange(loaded.ydoc, {
            sheetName: typeof args.sheetName === 'string' ? args.sheetName : undefined,
            range: typeof args.range === 'string' ? args.range : undefined,
            maxRows: typeof args.maxRows === 'number' ? args.maxRows : 100,
            maxCols: typeof args.maxCols === 'number' ? args.maxCols : 26,
          });
          return { docId, summary: `读取 ${data.sheetName}!${data.rangeA1}`, result: data };
        } finally {
          loaded.ydoc.destroy();
        }
      },
    },
    {
      name: 'sheet_query_cells',
      requiredScope: 'read',
      category: 'sheet',
      description:
        'Search live spreadsheet cells by keyword, column letter, formula-only, numeric bounds, or Excel error codes (#REF!/#DIV/0!).',
      inputSchema: {
        type: 'object',
        properties: {
          docId: { type: 'string' },
          sheetName: { type: 'string' },
          query: { type: 'string' },
          column: { type: 'string' },
          formulaOnly: { type: 'boolean' },
          errorsOnly: { type: 'boolean' },
          minValue: { type: 'number' },
          maxValue: { type: 'number' },
          limit: { type: 'integer', default: 50, minimum: 1, maximum: 200 },
        },
        required: ['docId'],
      },
      handler: async (args, ctx) => {
        const docId = requireUuidArg(args, 'docId');
        await assertOrgScopeAllowed(docId, ctx);
        await deps.requireDocRole(docId, ctx.user.id, ['owner', 'editor', 'commenter', 'viewer']);
        const loaded = await loadLiveYDoc(docId);
        try {
          if (loaded.docType !== 'sheet') {
            throw Object.assign(new Error('目标文档不是 Excel 表格'), { statusCode: 400 });
          }
          const res = querySheetCells(loaded.ydoc, {
            sheetName: typeof args.sheetName === 'string' ? args.sheetName : undefined,
            query: typeof args.query === 'string' ? args.query : undefined,
            column: typeof args.column === 'string' ? args.column : undefined,
            formulaOnly: Boolean(args.formulaOnly),
            errorsOnly: Boolean(args.errorsOnly),
            minValue: typeof args.minValue === 'number' ? args.minValue : undefined,
            maxValue: typeof args.maxValue === 'number' ? args.maxValue : undefined,
            limit: typeof args.limit === 'number' ? args.limit : 50,
          });
          return { docId, summary: `检索命中 ${res.matchCount} 格`, result: res };
        } finally {
          loaded.ydoc.destroy();
        }
      },
    },
    {
      name: 'sheet_write_range',
      requiredScope: 'sheet:write',
      category: 'sheet',
      description:
        'Write a 2D array of values or Excel formulas (strings starting with "=") starting at an A1 cell (e.g. "B2"). Broadcasts live to all connected browsers via CRDT.',
      inputSchema: {
        type: 'object',
        properties: {
          docId: { type: 'string' },
          sheetName: { type: 'string' },
          startCell: { type: 'string', description: 'Top-left A1 cell, e.g. "A1" or "Sheet1!C5".' },
          values: {
            type: 'array',
            items: { type: 'array' },
            description: '2D array of rows; strings starting with "=" are written as live formulas.',
          },
          dryRun: { type: 'boolean', default: false },
        },
        required: ['docId', 'startCell', 'values'],
      },
      handler: async (args, ctx) => {
        const docId = requireUuidArg(args, 'docId');
        const op: SheetToolOperation = {
          op: 'write_range',
          sheetName: typeof args.sheetName === 'string' ? args.sheetName : undefined,
          startCell: String(args.startCell),
          values: args.values as Array<Array<string | number | boolean | null>>,
        };
        const out = await mutateLiveDoc({
          docId,
          expectedTypes: ['sheet'],
          allowedRoles: ['owner', 'editor'],
          principal: ctx,
          dryRun: Boolean(args.dryRun),
          mutate: (ydoc) => {
            const res = applySheetOperations(ydoc, [op], {
              dryRun: Boolean(args.dryRun),
              origin: `mcp:${ctx.user.id}`,
            });
            return { output: res, isHighRisk: res.isHighRisk, summary: res.summaryLines.join('；') };
          },
        });
        return {
          docId,
          summary: out.summary,
          backupSnapshotId: out.backupSnapshotId,
          result: {
            ...out.output,
            backupSnapshotId: out.backupSnapshotId,
            appliedVia: out.appliedVia,
            liveConnections: out.liveConnections,
          },
        };
      },
    },
    {
      name: 'sheet_transform_data',
      requiredScope: 'sheet:write',
      category: 'sheet',
      description:
        'Run deterministic high-level spreadsheet transforms: fill_formula (auto-shifting relative refs), sort_range, deduplicate_rows, or create_summary_sheet (live SUMIF/COUNTIF/AVERAGEIF pivot).',
      inputSchema: {
        type: 'object',
        properties: {
          docId: { type: 'string' },
          operation: {
            type: 'object',
            description:
              'One of fill_formula, sort_range, deduplicate_rows, or create_summary_sheet operation objects.',
          },
          dryRun: { type: 'boolean', default: false },
        },
        required: ['docId', 'operation'],
      },
      handler: async (args, ctx) => {
        const docId = requireUuidArg(args, 'docId');
        if (!isPlainObj(args.operation)) {
          throw Object.assign(new Error('operation 必须是对象'), { statusCode: 400 });
        }
        const op = args.operation as unknown as SheetToolOperation;
        const allowedOps = new Set(['fill_formula', 'sort_range', 'deduplicate_rows', 'create_summary_sheet']);
        if (!allowedOps.has(op.op)) {
          throw Object.assign(
            new Error(`sheet_transform_data 仅支持 ${Array.from(allowedOps).join(', ')}`),
            { statusCode: 400 },
          );
        }
        const out = await mutateLiveDoc({
          docId,
          expectedTypes: ['sheet'],
          allowedRoles: ['owner', 'editor'],
          principal: ctx,
          dryRun: Boolean(args.dryRun),
          mutate: (ydoc) => {
            const res = applySheetOperations(ydoc, [op], {
              dryRun: Boolean(args.dryRun),
              origin: `mcp:${ctx.user.id}`,
            });
            return { output: res, isHighRisk: res.isHighRisk, summary: res.summaryLines.join('；') };
          },
        });
        return {
          docId,
          summary: out.summary,
          backupSnapshotId: out.backupSnapshotId,
          result: { ...out.output, backupSnapshotId: out.backupSnapshotId, liveConnections: out.liveConnections },
        };
      },
    },
    {
      name: 'sheet_batch_ops',
      requiredScope: 'sheet:write',
      category: 'sheet',
      description:
        'Atomically execute an ordered batch of up to 80 WPS-grade spreadsheet operations (write_range, fill_formula, clear_range, format_range, add_chart, update_chart, delete_chart, auto_fit, set_filter, add_conditional_format, set_cell_note, insert_rows, delete_rows, insert_cols, delete_cols, merge_cells, unmerge_cells, set_column_width, set_row_height, set_freeze, create_sheet, rename_sheet, delete_sheet, sort_range, deduplicate_rows, create_summary_sheet) in a single real-time CRDT transaction with optional dryRun preview and automatic backup snapshot on high-risk edits.',
      inputSchema: {
        type: 'object',
        properties: {
          docId: { type: 'string' },
          operations: { type: 'array', items: { type: 'object' } },
          dryRun: { type: 'boolean', default: false },
          createBackup: { type: 'boolean', default: false },
        },
        required: ['docId', 'operations'],
      },
      handler: async (args, ctx) => {
        const docId = requireUuidArg(args, 'docId');
        if (!Array.isArray(args.operations) || args.operations.length === 0) {
          throw Object.assign(new Error('operations 必须为非空数组'), { statusCode: 400 });
        }
        const ops = args.operations as SheetToolOperation[];
        const out = await mutateLiveDoc({
          docId,
          expectedTypes: ['sheet'],
          allowedRoles: ['owner', 'editor'],
          principal: ctx,
          dryRun: Boolean(args.dryRun),
          forceBackup: Boolean(args.createBackup),
          mutate: (ydoc) => {
            const res = applySheetOperations(ydoc, ops, {
              dryRun: Boolean(args.dryRun),
              origin: `mcp:${ctx.user.id}`,
            });
            return { output: res, isHighRisk: res.isHighRisk, summary: res.summaryLines.join('；') };
          },
        });
        return {
          docId,
          summary: out.summary,
          backupSnapshotId: out.backupSnapshotId,
          result: {
            ...out.output,
            backupSnapshotId: out.backupSnapshotId,
            appliedVia: out.appliedVia,
            liveConnections: out.liveConnections,
          },
        };
      },
    },
    // ======================== Word / PPT / PDF Write Tools ========================
    {
      name: 'word_edit_blocks',
      requiredScope: 'doc:write',
      category: 'suite',
      description:
        'Insert or replace Markdown content (headings, paragraphs, bold/italic/links, bullet/ordered lists, quotes) inside a live collaborative Word document.',
      inputSchema: {
        type: 'object',
        properties: {
          docId: { type: 'string' },
          mode: {
            type: 'string',
            enum: ['append', 'prepend', 'insert_after_heading', 'replace_all'],
            default: 'append',
          },
          markdown: { type: 'string' },
          headingMatch: { type: 'string', description: 'Target heading substring when mode is insert_after_heading.' },
        },
        required: ['docId', 'markdown'],
      },
      handler: async (args, ctx) => {
        const docId = requireUuidArg(args, 'docId');
        const mode = (args.mode as 'append' | 'prepend' | 'insert_after_heading' | 'replace_all') ?? 'append';
        const out = await mutateLiveDoc({
          docId,
          expectedTypes: ['doc'],
          allowedRoles: ['owner', 'editor'],
          principal: ctx,
          forceBackup: mode === 'replace_all',
          mutate: (ydoc) => {
            const res = applyWordMarkdownEdit(ydoc, {
              mode,
              markdown: String(args.markdown ?? ''),
              headingMatch: typeof args.headingMatch === 'string' ? args.headingMatch : undefined,
              origin: `mcp:${ctx.user.id}`,
            });
            return {
              output: res,
              isHighRisk: mode === 'replace_all',
              summary: `Word ${mode} 写入 ${res.blocksInserted} 个内容块`,
            };
          },
        });
        return {
          docId,
          summary: out.summary,
          backupSnapshotId: out.backupSnapshotId,
          result: { ...out.output, backupSnapshotId: out.backupSnapshotId, liveConnections: out.liveConnections },
        };
      },
    },
    {
      name: 'slide_edit_elements',
      requiredScope: 'doc:write',
      category: 'suite',
      description: 'Add a new slide, add text element, or update speaker notes on a live collaborative PowerPoint deck.',
      inputSchema: {
        type: 'object',
        properties: {
          docId: { type: 'string' },
          action: { type: 'string', enum: ['add_slide', 'add_text', 'update_notes'] },
          slideIndex: { type: 'integer', minimum: 1, description: '1-based slide index for add_text/update_notes.' },
          title: { type: 'string' },
          bodyText: { type: 'string' },
          notes: { type: 'string' },
        },
        required: ['docId', 'action'],
      },
      handler: async (args, ctx) => {
        const docId = requireUuidArg(args, 'docId');
        const out = await mutateLiveDoc({
          docId,
          expectedTypes: ['slide'],
          allowedRoles: ['owner', 'editor'],
          principal: ctx,
          mutate: (ydoc) => {
            const res = applySlideToolEdit(ydoc, {
              action: args.action as 'add_slide' | 'add_text' | 'update_notes',
              slideIndex: typeof args.slideIndex === 'number' ? args.slideIndex : undefined,
              title: typeof args.title === 'string' ? args.title : undefined,
              bodyText: typeof args.bodyText === 'string' ? args.bodyText : undefined,
              notes: typeof args.notes === 'string' ? args.notes : undefined,
              origin: `mcp:${ctx.user.id}`,
            });
            return { output: res, summary: res.summary };
          },
        });
        return {
          docId,
          summary: out.summary,
          result: { ...out.output, liveConnections: out.liveConnections },
        };
      },
    },
    {
      name: 'pdf_add_annotation',
      requiredScope: 'doc:write',
      category: 'suite',
      description: 'Add a live collaborative highlight or Chinese sticky-note review comment onto a PDF page (normalized 0..1 coordinates). Allowed for owner, editor, and commenter roles.',
      inputSchema: {
        type: 'object',
        properties: {
          docId: { type: 'string' },
          kind: { type: 'string', enum: ['highlight', 'note'], default: 'note' },
          page: { type: 'integer', minimum: 1, default: 1 },
          x: { type: 'number', minimum: 0, maximum: 0.95, default: 0.1 },
          y: { type: 'number', minimum: 0, maximum: 0.95, default: 0.15 },
          width: { type: 'number' },
          height: { type: 'number' },
          text: { type: 'string' },
          color: { type: 'string' },
        },
        required: ['docId'],
      },
      handler: async (args, ctx) => {
        const docId = requireUuidArg(args, 'docId');
        const out = await mutateLiveDoc({
          docId,
          expectedTypes: ['pdf'],
          allowedRoles: ['owner', 'editor', 'commenter'],
          principal: ctx,
          mutate: (ydoc) => {
            const res = applyPdfToolAnnotation(ydoc, {
              kind: args.kind === 'highlight' ? 'highlight' : 'note',
              page: Number(args.page ?? 1) || 1,
              x: Number(args.x ?? 0.1),
              y: Number(args.y ?? 0.15),
              width: typeof args.width === 'number' ? args.width : undefined,
              height: typeof args.height === 'number' ? args.height : undefined,
              text: typeof args.text === 'string' ? args.text : undefined,
              color: typeof args.color === 'string' ? args.color : undefined,
              authorId: ctx.user.id,
              authorName: `${ctx.user.name} (AI)`,
              origin: `mcp:${ctx.user.id}`,
            });
            return { output: res, summary: res.summary };
          },
        });
        return { docId, summary: out.summary, result: { ...out.output, liveConnections: out.liveConnections } };
      },
    },
    // ======================== Snapshots & Stateless Preview ========================
    {
      name: 'office_list_snapshots',
      requiredScope: 'read',
      category: 'snapshot_preview',
      description: 'List version history snapshots for a document (newest first).',
      inputSchema: {
        type: 'object',
        properties: {
          docId: { type: 'string' },
          limit: { type: 'integer', default: 20, minimum: 1, maximum: 100 },
        },
        required: ['docId'],
      },
      handler: async (args, ctx) => {
        const docId = requireUuidArg(args, 'docId');
        await assertOrgScopeAllowed(docId, ctx);
        const res = await app.inject({
          method: 'GET',
          url: `/api/docs/${docId}/snapshots`,
          headers: { 'x-user-id': ctx.user.id },
        });
        const data = res.json() as { snapshots?: unknown[]; message?: string };
        if (res.statusCode >= 400) {
          throw Object.assign(new Error(data.message || `HTTP ${res.statusCode}`), { statusCode: res.statusCode });
        }
        const limit = Math.max(1, Math.min(100, Number(args.limit ?? 20) || 20));
        const all = data.snapshots ?? [];
        return {
          docId,
          summary: `查询到 ${all.length} 个历史版本`,
          result: { docId, total: all.length, snapshots: all.slice(0, limit) },
        };
      },
    },
    {
      name: 'office_create_snapshot',
      requiredScope: 'doc:write',
      category: 'snapshot_preview',
      description: 'Flush active collaborative edits and create a pinned named milestone snapshot checkpoint.',
      inputSchema: {
        type: 'object',
        properties: {
          docId: { type: 'string' },
          label: { type: 'string' },
          description: { type: 'string' },
        },
        required: ['docId'],
      },
      handler: async (args, ctx) => {
        const docId = requireUuidArg(args, 'docId');
        await assertOrgScopeAllowed(docId, ctx);
        await deps.requireDocRole(docId, ctx.user.id, ['owner', 'editor']);
        const snap = await createNamedSnapshot({
          docId,
          userId: ctx.user.id,
          label: typeof args.label === 'string' ? args.label : undefined,
          description: typeof args.description === 'string' ? args.description : null,
        });
        return { docId, summary: `创建版本快照 v${snap.versionNo}`, result: snap };
      },
    },
    {
      name: 'office_restore_snapshot',
      requiredScope: 'admin',
      category: 'snapshot_preview',
      description: 'Perform an Epoch-safe rollback to a historical snapshot (prevents stale offline clients from resurrecting old edits).',
      inputSchema: {
        type: 'object',
        properties: {
          docId: { type: 'string' },
          snapshotId: { type: 'string' },
        },
        required: ['docId', 'snapshotId'],
      },
      handler: async (args, ctx) => {
        const docId = requireUuidArg(args, 'docId');
        const snapshotId = requireUuidArg(args, 'snapshotId');
        await assertOrgScopeAllowed(docId, ctx);
        const res = await app.inject({
          method: 'POST',
          url: `/api/docs/${docId}/restore`,
          headers: { 'x-user-id': ctx.user.id },
          payload: { targetSnapshotId: snapshotId },
        });
        const data = res.json();
        if (res.statusCode >= 400) {
          throw Object.assign(new Error(data.message || data.error || `HTTP ${res.statusCode}`), {
            statusCode: res.statusCode,
          });
        }
        return { docId, summary: `已安全回滚至快照 ${snapshotId}`, result: data };
      },
    },
    {
      name: 'preview_create_link',
      requiredScope: 'preview:sign',
      category: 'snapshot_preview',
      description:
        'Generate a tamper-proof short-lived URL preview ticket & ready-to-embed <iframe> snippet (with locked diagonal watermark, download=0 / print=0 protection) for any remote Word/Excel/PPT/PDF/image URL.',
      inputSchema: {
        type: 'object',
        properties: {
          url: { type: 'string', description: 'HTTP/HTTPS URL of the target Office/PDF/image file.' },
          name: { type: 'string', description: 'Optional display filename & format hint (e.g. "report.xlsx").' },
          watermark: { type: 'string', description: 'Optional locked anti-screenshot watermark text.' },
          download: { type: 'boolean', default: true },
          print: { type: 'boolean' },
          theme: { type: 'string', enum: ['light', 'dark'], default: 'light' },
          ttlSec: { type: 'integer', default: 300, minimum: 30, maximum: 86400 },
        },
        required: ['url'],
      },
      handler: async (args) => {
        const headers: Record<string, string> = {};
        if (process.env.PREVIEW_SIGN_SECRET) {
          headers['x-preview-secret'] = process.env.PREVIEW_SIGN_SECRET;
        }
        const res = await app.inject({
          method: 'POST',
          url: '/api/preview/ticket',
          headers,
          payload: {
            url: args.url,
            name: args.name,
            watermark: args.watermark,
            download: args.download,
            print: args.print,
            theme: args.theme,
            ttlSec: args.ttlSec,
          },
        });
        const data = res.json() as {
          ok?: boolean;
          ticket?: string;
          previewPath?: string;
          expiresAt?: string;
          message?: string;
        };
        if (res.statusCode >= 400) {
          throw Object.assign(new Error(data.message || `HTTP ${res.statusCode}`), {
            statusCode: res.statusCode,
          });
        }
        const webBase = (process.env.CORS_ORIGIN ?? 'http://localhost:4120').replace(/\/+$/, '');
        const fullUrl = `${webBase}${data.previewPath}`;
        return {
          summary: `签发防篡改预览票据（有效期 ${args.ttlSec ?? 300}s）`,
          result: {
            ...data,
            previewUrl: fullUrl,
            iframeHtml: `<iframe src="${fullUrl}" width="100%" height="780" frameborder="0" allowfullscreen></iframe>`,
          },
        };
      },
    },
  ];

  const TOOL_MAP = new Map(MCP_TOOLS.map((t) => [t.name, t]));

  // ==========================================================================
  // MCP Resources & Prompts
  // ==========================================================================
  const MCP_RESOURCES = [
    {
      uri: 'office://org/tree',
      name: 'Organization Hierarchy Tree',
      description: 'Live departments, teams, and document counts visible to this token.',
      mimeType: 'application/json',
    },
    {
      uri: 'office://docs/recent',
      name: 'Recent Accessible Documents',
      description: 'Latest 30 active documents across Word, Excel, PowerPoint, and PDF.',
      mimeType: 'application/json',
    },
    {
      uri: 'office://templates/excel',
      name: 'Built-in MIT Excel Templates',
      description: '10 enterprise Chinese Excel templates ready for one-click workbook creation.',
      mimeType: 'application/json',
    },
  ];

  const MCP_PROMPTS = [
    {
      name: 'online_office_master_skill',
      description: 'Complete domain Skill instructions for operating Online Edit Office (Document Title vs Sheet Tab rules, A1 formulas, Word/PPT/PDF ops, and safe workflows).',
      arguments: [{ name: 'docType', description: 'Optional focus type: sheet | doc | slide | pdf', required: false }],
    },
    {
      name: 'sheet_financial_audit',
      description: 'Audit an Excel spreadsheet for formula errors (#REF!/#DIV/0!), missing totals, and anomalous values.',
      arguments: [{ name: 'docId', description: 'Target Excel document UUID', required: true }],
    },
    {
      name: 'sheet_auto_summary_report',
      description: 'Analyze an Excel workbook, build a live SUMIF summary tab, and draft an executive summary.',
      arguments: [
        { name: 'docId', description: 'Target Excel document UUID', required: true },
        { name: 'groupByCol', description: 'Column letter to group by (e.g. B)', required: true },
      ],
    },
    {
      name: 'doc_review_and_annotate',
      description: 'Read a live Word or PDF document, identify risks or ambiguities, and add structured review notes.',
      arguments: [{ name: 'docId', description: 'Target document UUID', required: true }],
    },
  ];

  // ==========================================================================
  // Principal Authentication (Scoped Bearer Token or Dev X-User-Id Header)
  // ==========================================================================
  async function resolveMcpPrincipal(req: FastifyRequest): Promise<McpPrincipal> {
    const authHeader = String(req.headers.authorization ?? '').trim();
    const source: 'mcp_http' | 'mcp_stdio' =
      req.headers['x-mcp-source'] === 'stdio' ? 'mcp_stdio' : 'mcp_http';

    if (authHeader.toLowerCase().startsWith('bearer ')) {
      const rawToken = authHeader.slice(7).trim();
      if (!rawToken) {
        throw Object.assign(new Error('空的 Bearer API Token'), { statusCode: 401 });
      }
      const tokenHash = sha256Hex(rawToken);
      const res = await pool.query<{
        token_id: string;
        user_id: string;
        scopes: string[];
        allowed_org_node_ids: string[] | null;
        expires_at: string | null;
        revoked_at: string | null;
        email: string;
        name: string;
        avatar_color: string;
      }>(
        `SELECT t.id AS token_id, t.user_id, t.scopes, t.allowed_org_node_ids,
                t.expires_at, t.revoked_at, u.email, u.name, u.avatar_color
           FROM api_tokens t
           JOIN users u ON u.id = t.user_id
          WHERE t.token_hash = $1`,
        [tokenHash],
      );
      const row = res.rows[0];
      if (!row || row.revoked_at) {
        throw Object.assign(new Error('无效或已吊销的 MCP API Token'), { statusCode: 401 });
      }
      if (row.expires_at && new Date(row.expires_at).getTime() < Date.now()) {
        throw Object.assign(new Error('MCP API Token 已过期，请重新生成'), { statusCode: 401 });
      }
      void pool
        .query(`UPDATE api_tokens SET last_used_at = now() WHERE id = $1`, [row.token_id])
        .catch(() => {});

      const scopes = new Set<McpScope>(
        (row.scopes ?? ['read']).filter((s): s is McpScope => VALID_SCOPE_SET.has(s)),
      );
      return {
        user: {
          id: row.user_id,
          email: row.email,
          name: row.name,
          avatar_color: row.avatar_color,
        },
        tokenId: row.token_id,
        scopes,
        allowedOrgNodeIds:
          Array.isArray(row.allowed_org_node_ids) && row.allowed_org_node_ids.length > 0
            ? new Set(row.allowed_org_node_ids)
            : null,
        source,
      };
    }

    if (process.env.MCP_DISABLE_HEADER_AUTH === 'true') {
      throw Object.assign(
        new Error('缺少 Authorization: Bearer <API_TOKEN> 认证头'),
        { statusCode: 401 },
      );
    }

    const userHeader = req.headers['x-user-id'] as string | undefined;
    const user = await deps.resolveCurrentUser(userHeader);
    const readOnlyHeader = String(req.headers['x-mcp-read-only'] ?? '').trim() === '1';
    const scopes = new Set<McpScope>(readOnlyHeader ? ['read'] : ALL_MCP_SCOPES);
    return {
      user,
      tokenId: null,
      scopes,
      allowedOrgNodeIds: null,
      source,
    };
  }

  // ==========================================================================
  // JSON-RPC 2.0 MCP Method Dispatcher
  // ==========================================================================
  async function handleMcpJsonRpc(
    rpc: JsonRpcRequest,
    principal: McpPrincipal,
  ): Promise<Record<string, unknown> | null> {
    const hasId = rpc.id !== undefined;
    const ok = (result: unknown) => (hasId ? { jsonrpc: '2.0', id: rpc.id, result } : null);
    const fail = (code: number, message: string) =>
      hasId ? { jsonrpc: '2.0', id: rpc.id, error: { code, message } } : null;

    switch (rpc.method) {
      case 'initialize': {
        return ok({
          protocolVersion: MCP_PROTOCOL_VERSION,
          capabilities: {
            tools: { listChanged: false },
            resources: { subscribe: false, listChanged: false },
            prompts: { listChanged: false },
          },
          serverInfo: {
            name: MCP_SERVER_NAME,
            version: MCP_SERVER_VERSION,
          },
          instructions:
            'Online Edit Office Enterprise MCP Server. Supports live collaborative Y.Doc reads/writes across Excel (A1 notation), Word, PowerPoint, PDF, org tree, snapshots, and watermarked URL previews. High-risk edits automatically create a backup snapshot.',
        });
      }

      case 'notifications/initialized':
      case 'initialized':
      case 'notifications/cancelled':
        return hasId ? ok({}) : null;

      case 'ping':
        return ok({});

      case 'tools/list': {
        const visible = MCP_TOOLS.filter((t) => hasScope(principal, t.requiredScope)).map((t) => ({
          name: t.name,
          description: t.description,
          inputSchema: t.inputSchema,
        }));
        return ok({ tools: visible });
      }

      case 'tools/call': {
        if (!isPlainObj(rpc.params) || typeof rpc.params.name !== 'string') {
          return fail(-32602, 'Invalid params: expected { name, arguments? }');
        }
        const toolName = rpc.params.name;
        const tool = TOOL_MAP.get(toolName);
        if (!tool) {
          return fail(-32602, `Unknown tool: ${toolName}`);
        }
        const t0 = Date.now();
        if (!hasScope(principal, tool.requiredScope)) {
          await recordMcpAuditLog({
            tokenId: principal.tokenId,
            userId: principal.user.id,
            source: principal.source,
            toolName,
            summary: `Missing required scope "${tool.requiredScope}"`,
            status: 'denied',
            latencyMs: Date.now() - t0,
          });
          return ok({
            isError: true,
            content: [
              {
                type: 'text',
                text: `权限不足：工具 "${toolName}" 需要令牌具备 "${tool.requiredScope}" 权限范围。`,
              },
            ],
          });
        }

        const rawArgs = isPlainObj(rpc.params.arguments) ? rpc.params.arguments : {};
        try {
          const exec = await tool.handler(rawArgs, principal);
          await recordMcpAuditLog({
            tokenId: principal.tokenId,
            userId: principal.user.id,
            source: principal.source,
            toolName,
            docId: exec.docId ?? null,
            summary: exec.summary ?? null,
            backupSnapshotId: exec.backupSnapshotId ?? null,
            status: 'ok',
            latencyMs: Date.now() - t0,
          });
          return ok({
            content: [
              {
                type: 'text',
                text: JSON.stringify(exec.result, null, 2),
              },
            ],
          });
        } catch (err) {
          const msg = err instanceof Error ? err.message : 'Tool execution error';
          await recordMcpAuditLog({
            tokenId: principal.tokenId,
            userId: principal.user.id,
            source: principal.source,
            toolName,
            docId: typeof rawArgs.docId === 'string' && UUID_RE.test(rawArgs.docId) ? rawArgs.docId : null,
            summary: msg,
            status: 'error',
            latencyMs: Date.now() - t0,
          });
          return ok({
            isError: true,
            content: [{ type: 'text', text: msg }],
          });
        }
      }

      case 'resources/list':
        return ok({ resources: MCP_RESOURCES });

      case 'resources/read': {
        const uri = isPlainObj(rpc.params) && typeof rpc.params.uri === 'string' ? rpc.params.uri : '';
        if (uri === 'office://org/tree') {
          const res = await app.inject({
            method: 'GET',
            url: '/api/org-nodes',
            headers: { 'x-user-id': principal.user.id },
          });
          return ok({
            contents: [{ uri, mimeType: 'application/json', text: res.body }],
          });
        }
        if (uri === 'office://docs/recent') {
          const res = await app.inject({
            method: 'GET',
            url: '/api/docs',
            headers: { 'x-user-id': principal.user.id },
          });
          const data = res.json() as { documents?: unknown[] };
          return ok({
            contents: [
              {
                uri,
                mimeType: 'application/json',
                text: JSON.stringify((data.documents ?? []).slice(0, 30), null, 2),
              },
            ],
          });
        }
        if (uri === 'office://templates/excel') {
          return ok({
            contents: [
              {
                uri,
                mimeType: 'application/json',
                text: JSON.stringify(EXCEL_TEMPLATES, null, 2),
              },
            ],
          });
        }
        return fail(-32602, `Unknown resource URI: ${uri}`);
      }

      case 'prompts/list':
        return ok({ prompts: MCP_PROMPTS });

      case 'prompts/get': {
        const name = isPlainObj(rpc.params) && typeof rpc.params.name === 'string' ? rpc.params.name : '';
        const pArgs = isPlainObj(rpc.params) && isPlainObj(rpc.params.arguments) ? rpc.params.arguments : {};
        if (name === 'online_office_master_skill') {
          const dt =
            pArgs.docType === 'doc' || pArgs.docType === 'slide' || pArgs.docType === 'pdf'
              ? pArgs.docType
              : 'sheet';
          return ok({
            description: 'Online Edit Office Master Domain Skill Prompt',
            messages: [
              {
                role: 'user',
                content: {
                  type: 'text',
                  text: buildAgentSystemPrompt(dt),
                },
              },
            ],
          });
        }
        if (name === 'sheet_financial_audit') {
          return ok({
            description: 'Audit an Excel spreadsheet for formula errors and anomalies.',
            messages: [
              {
                role: 'user',
                content: {
                  type: 'text',
                  text: `请调用 sheet_get_overview 和 sheet_query_cells(errorsOnly=true) 对表格 docId=${String(pArgs.docId ?? '')} 进行全面公式和财务数据稽核，列出异常单元格并给出修复建议。`,
                },
              },
            ],
          });
        }
        if (name === 'sheet_auto_summary_report') {
          return ok({
            description: 'Build a live SUMIF summary tab and summarize findings.',
            messages: [
              {
                role: 'user',
                content: {
                  type: 'text',
                  text: `请先调用 sheet_get_overview 查看表格 docId=${String(pArgs.docId ?? '')} 的表头，再调用 sheet_transform_data(create_summary_sheet) 按 ${String(pArgs.groupByCol ?? 'B')} 列生成动态公式汇总新表，并用中文输出核心洞察。`,
                },
              },
            ],
          });
        }
        if (name === 'doc_review_and_annotate') {
          return ok({
            description: 'Read live document and add review notes.',
            messages: [
              {
                role: 'user',
                content: {
                  type: 'text',
                  text: `请调用 office_read_doc(docId=${String(pArgs.docId ?? '')}) 阅读实时内容，总结风险点并按需追加审阅意见。`,
                },
              },
            ],
          });
        }
        return fail(-32602, `Unknown prompt: ${name}`);
      }

      default:
        return fail(-32601, `Method not found: ${rpc.method}`);
    }
  }

  // ==========================================================================
  // Streamable HTTP MCP Routes (/mcp)
  // ==========================================================================
  app.post('/mcp', { logLevel: 'silent' }, async (req, reply) => {
    const principal = await resolveMcpPrincipal(req);
    let sessionId = String(req.headers['mcp-session-id'] ?? '').trim();
    if (!sessionId) {
      sessionId = crypto.randomUUID();
      activeSessions.set(sessionId, { userId: principal.user.id, createdAt: Date.now() });
    }

    const body = req.body;
    const accept = String(req.headers.accept ?? '');
    const wantsSse = accept.includes('text/event-stream') && !accept.includes('application/json');

    const processSingle = async (item: unknown) => {
      if (!isPlainObj(item) || item.jsonrpc !== '2.0' || typeof item.method !== 'string') {
        return {
          jsonrpc: '2.0',
          id: isPlainObj(item) ? (item.id ?? null) : null,
          error: { code: -32600, message: 'Invalid JSON-RPC 2.0 request' },
        };
      }
      return handleMcpJsonRpc(item as unknown as JsonRpcRequest, principal);
    };

    if (Array.isArray(body)) {
      const results = (await Promise.all(body.map(processSingle))).filter(
        (r): r is Record<string, unknown> => r !== null,
      );
      reply.header('Mcp-Session-Id', sessionId);
      if (results.length === 0) return reply.code(202).send();
      return reply.code(200).send(results);
    }

    const result = await processSingle(body);
    reply.header('Mcp-Session-Id', sessionId);
    if (result === null) {
      return reply.code(202).send();
    }
    if (wantsSse) {
      reply.hijack();
      reply.raw.writeHead(200, {
        'Content-Type': 'text/event-stream; charset=utf-8',
        'Cache-Control': 'no-cache, no-transform',
        'Mcp-Session-Id': sessionId,
        'Access-Control-Allow-Origin': req.headers.origin || '*',
      });
      reply.raw.write(`event: message\ndata: ${JSON.stringify(result)}\n\n`);
      reply.raw.end();
      return;
    }
    return reply.code(200).send(result);
  });

  app.get('/mcp', async (req, reply) => {
    const accept = String(req.headers.accept ?? '');
    if (accept.includes('text/event-stream')) {
      await resolveMcpPrincipal(req);
      reply.hijack();
      reply.raw.writeHead(200, {
        'Content-Type': 'text/event-stream; charset=utf-8',
        'Cache-Control': 'no-cache, no-transform',
        Connection: 'keep-alive',
        'Access-Control-Allow-Origin': req.headers.origin || '*',
      });
      reply.raw.write(`: online-office-mcp stream ready\n\n`);
      const timer = setInterval(() => {
        try {
          reply.raw.write(': ping\n\n');
        } catch {
          clearInterval(timer);
        }
      }, 25_000);
      req.raw.on('close', () => clearInterval(timer));
      return;
    }
    return {
      service: MCP_SERVER_NAME,
      version: MCP_SERVER_VERSION,
      protocolVersion: MCP_PROTOCOL_VERSION,
      transport: 'streamable-http',
      endpoint: '/mcp',
      toolCount: MCP_TOOLS.length,
      scopes: ALL_MCP_SCOPES,
    };
  });

  app.delete('/mcp', async (req) => {
    const sessionId = String(req.headers['mcp-session-id'] ?? '').trim();
    if (sessionId) activeSessions.delete(sessionId);
    return { ok: true };
  });

  // ==========================================================================
  // Token Management & Audit REST APIs (for Web UI MCP Integration Modal)
  // ==========================================================================
  app.get('/api/mcp/tools', async () => {
    return {
      serverName: MCP_SERVER_NAME,
      serverVersion: MCP_SERVER_VERSION,
      protocolVersion: MCP_PROTOCOL_VERSION,
      scopes: ALL_MCP_SCOPES,
      tools: MCP_TOOLS.map((t) => ({
        name: t.name,
        category: t.category,
        requiredScope: t.requiredScope,
        description: t.description,
      })),
      resources: MCP_RESOURCES,
      prompts: MCP_PROMPTS,
    };
  });

  app.get('/api/mcp/tokens', async (req) => {
    const user = await deps.resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
    const res = await pool.query<{
      id: string;
      name: string;
      token_prefix: string;
      scopes: string[];
      allowed_org_node_ids: string[] | null;
      expires_at: string | null;
      last_used_at: string | null;
      revoked_at: string | null;
      created_at: string;
    }>(
      `SELECT id, name, token_prefix, scopes, allowed_org_node_ids,
              expires_at, last_used_at, revoked_at, created_at
         FROM api_tokens
        WHERE user_id = $1
        ORDER BY created_at DESC
        LIMIT 50`,
      [user.id],
    );
    return {
      tokens: res.rows.map((r) => ({
        id: r.id,
        name: r.name,
        tokenPrefix: r.token_prefix,
        scopes: r.scopes,
        allowedOrgNodeIds: r.allowed_org_node_ids,
        expiresAt: r.expires_at,
        lastUsedAt: r.last_used_at,
        revokedAt: r.revoked_at,
        createdAt: r.created_at,
      })),
    };
  });

  app.post<{
    Body: {
      name?: string;
      scopes?: string[];
      expiresInDays?: number | null;
      allowedOrgNodeIds?: string[] | null;
    };
  }>('/api/mcp/tokens', async (req, reply) => {
    const user = await deps.resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
    const name = typeof req.body?.name === 'string' ? req.body.name.trim().slice(0, 120) : '';
    if (!name) {
      throw Object.assign(new Error('请输入 API 令牌名称'), { statusCode: 400 });
    }
    const rawScopes = Array.isArray(req.body?.scopes) ? req.body.scopes : ['read'];
    const scopes = Array.from(
      new Set(rawScopes.filter((s): s is McpScope => VALID_SCOPE_SET.has(s))),
    );
    if (scopes.length === 0) scopes.push('read');

    const allowedOrg =
      Array.isArray(req.body?.allowedOrgNodeIds) && req.body.allowedOrgNodeIds.length > 0
        ? req.body.allowedOrgNodeIds.filter((id) => UUID_RE.test(id))
        : null;

    let expiresAt: Date | null = null;
    if (typeof req.body?.expiresInDays === 'number' && req.body.expiresInDays > 0) {
      const days = Math.min(365, Math.max(1, Math.round(req.body.expiresInDays)));
      expiresAt = new Date(Date.now() + days * 86_400_000);
    }

    const secret = `oo_mcp_${crypto.randomBytes(24).toString('hex')}`;
    const prefix = secret.slice(0, 16);
    const hash = sha256Hex(secret);

    const ins = await pool.query<{ id: string; created_at: string }>(
      `INSERT INTO api_tokens (user_id, name, token_prefix, token_hash, scopes, allowed_org_node_ids, expires_at)
       VALUES ($1, $2, $3, $4, $5::text[], $6::uuid[], $7)
       RETURNING id, created_at`,
      [user.id, name, prefix, hash, scopes, allowedOrg, expiresAt],
    );

    return reply.code(201).send({
      id: ins.rows[0].id,
      name,
      token: secret, // Returned ONCE only!
      tokenPrefix: prefix,
      scopes,
      allowedOrgNodeIds: allowedOrg,
      expiresAt: expiresAt ? expiresAt.toISOString() : null,
      createdAt: ins.rows[0].created_at,
    });
  });

  app.delete<{ Params: { tokenId: string } }>('/api/mcp/tokens/:tokenId', async (req) => {
    const user = await deps.resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
    const { tokenId } = req.params;
    if (!UUID_RE.test(tokenId)) {
      throw Object.assign(new Error('无效的令牌 ID'), { statusCode: 400 });
    }
    const upd = await pool.query(
      `UPDATE api_tokens
          SET revoked_at = now()
        WHERE id = $1 AND user_id = $2 AND revoked_at IS NULL`,
      [tokenId, user.id],
    );
    if (upd.rowCount === 0) {
      throw Object.assign(new Error('令牌不存在或已吊销'), { statusCode: 404 });
    }
    return { ok: true };
  });

  app.get('/api/mcp/audit', async (req) => {
    const user = await deps.resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
    const res = await pool.query<{
      id: string;
      token_id: string | null;
      source: string;
      tool_name: string;
      doc_id: string | null;
      summary: string | null;
      backup_snapshot_id: string | null;
      status: string;
      latency_ms: number;
      created_at: string;
    }>(
      `SELECT id::text, token_id, source, tool_name, doc_id, summary,
              backup_snapshot_id, status, latency_ms, created_at
         FROM mcp_audit_logs
        WHERE user_id = $1
        ORDER BY created_at DESC
        LIMIT 80`,
      [user.id],
    );
    return {
      logs: res.rows.map((r) => ({
        id: r.id,
        tokenId: r.token_id,
        source: r.source,
        toolName: r.tool_name,
        docId: r.doc_id,
        summary: r.summary,
        backupSnapshotId: r.backup_snapshot_id,
        status: r.status,
        latencyMs: r.latency_ms,
        createdAt: r.created_at,
      })),
    };
  });
}
