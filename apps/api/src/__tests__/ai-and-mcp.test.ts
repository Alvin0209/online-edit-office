import crypto from 'node:crypto';
import http from 'node:http';
import Fastify from 'fastify';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import {
  type DocRole,
  type DocType,
  UniverYjsModel,
  initializeUnifiedYDoc,
} from '@online-office/shared-schema';
import { registerAiRoutes } from '../ai-routes.js';
import {
  type ApiTokenLookupRecord,
  type McpRouteUser,
  type UserWorkspaceProfile,
  allowedScopesForHighestRole,
  registerMcpRoutes,
} from '../mcp-routes.js';
import { registerPreviewRoutes } from '../preview-routes.js';

const USERS = {
  ALICE: {
    id: '11111111-1111-4111-8111-111111111111',
    email: 'alice@test.local',
    name: '张明（所有者）',
    avatar_color: '#2563EB',
  },
  BOB: {
    id: '22222222-2222-4222-8222-222222222222',
    email: 'bob@test.local',
    name: '李华（编辑者）',
    avatar_color: '#059669',
  },
  CAROL: {
    id: '33333333-3333-4333-8333-333333333333',
    email: 'carol@test.local',
    name: '王芳（评论者）',
    avatar_color: '#D97706',
  },
  DAVE: {
    id: '44444444-4444-4444-8444-444444444444',
    email: 'dave@test.local',
    name: '赵强（只读成员）',
    avatar_color: '#7C3AED',
  },
} satisfies Record<string, McpRouteUser>;

const ORG_IDS = {
  DEPT_IT: 'aaaa0000-0000-4000-8000-000000000001',
  TEAM_SW: 'aaaa0000-0000-4000-8000-000000000002',
  DEPT_FIN: 'aaaa0000-0000-4000-8000-000000000003',
};

const DOC_IDS = {
  SHEET_SW: 'bbbb0000-0000-4000-8000-000000000001',
  WORD_SW: 'bbbb0000-0000-4000-8000-000000000002',
  SLIDE_SW: 'bbbb0000-0000-4000-8000-000000000003',
  PDF_SW: 'bbbb0000-0000-4000-8000-000000000004',
  SHEET_FIN: 'bbbb0000-0000-4000-8000-000000000005',
  SHEET_UNASSIGNED: 'bbbb0000-0000-4000-8000-000000000006',
};

function sha256Hex(raw: string): string {
  return crypto.createHash('sha256').update(raw, 'utf8').digest('hex');
}

function makeSeededSheetBase64(): string {
  const ydoc = new Y.Doc();
  initializeUnifiedYDoc(ydoc, { docId: 'sheet-1', docType: 'sheet', title: '预算表' });
  const m = new UniverYjsModel(ydoc);
  const sid = m.toWorkbookSnapshot().sheetOrder[0];
  m.setRangeCells(sid, [
    { row: 0, col: 0, cell: { v: '部门', t: 1 } },
    { row: 0, col: 1, cell: { v: '机密薪资预算', t: 1 } },
    { row: 1, col: 0, cell: { v: '研发部', t: 1 } },
    { row: 1, col: 1, cell: { v: 987654, t: 2 } },
    { row: 2, col: 0, cell: { v: '产品部', t: 1 } },
    { row: 2, col: 1, cell: { v: 456789, t: 2 } },
  ]);
  const b64 = Buffer.from(Y.encodeStateAsUpdateV2(ydoc)).toString('base64');
  ydoc.destroy();
  return b64;
}

function makeSeededPdfBase64(): string {
  const ydoc = new Y.Doc();
  initializeUnifiedYDoc(ydoc, { docId: DOC_IDS.PDF_SW, docType: 'pdf', title: '保密合同.pdf' });
  const b64 = Buffer.from(Y.encodeStateAsUpdateV2(ydoc)).toString('base64');
  ydoc.destroy();
  return b64;
}

function makeProfile(role: DocRole): UserWorkspaceProfile {
  return {
    highestRole: role,
    allowedScopes: allowedScopesForHighestRole(role, false),
    docRoleCounts: {
      owner: role === 'owner' ? 6 : 0,
      editor: role === 'editor' ? 5 : 0,
      commenter: role === 'commenter' ? 6 : 0,
      viewer: role === 'viewer' ? 6 : 1,
    },
  };
}

describe('Multi-Model AI Spreadsheet Agent & Streamable HTTP MCP', () => {
  let mockLlmServer: http.Server;
  let mockLlmPort = 0;
  let llmCallCount = 0;
  let lastSeenBodies: Array<Record<string, unknown>> = [];
  let mockLlmMode: 'sheet_self_fix' | 'commenter_escalation_attempt' = 'sheet_self_fix';

  beforeAll(async () => {
    mockLlmServer = http.createServer(async (req, res) => {
      const chunks: Buffer[] = [];
      for await (const ch of req) chunks.push(Buffer.isBuffer(ch) ? ch : Buffer.from(ch));
      const body = JSON.parse(Buffer.concat(chunks).toString('utf8')) as {
        messages?: Array<{ role: string; content?: string }>;
        tools?: unknown[];
      };
      lastSeenBodies.push(body);
      llmCallCount++;

      res.writeHead(200, { 'Content-Type': 'application/json' });
      // Simple ping test-connection
      if (!body.tools || body.tools.length === 0) {
        res.end(
          JSON.stringify({
            choices: [{ message: { role: 'assistant', content: 'OK' } }],
          }),
        );
        return;
      }

      if (mockLlmMode === 'commenter_escalation_attempt') {
        const hasError = (body.messages ?? []).some(
          (m) => m.role === 'tool' && typeof m.content === 'string' && m.content.includes('"error"'),
        );
        if (!hasError) {
          // Malicious/confused LLM tries to rename a PDF document as a commenter!
          res.end(
            JSON.stringify({
              choices: [
                {
                  message: {
                    role: 'assistant',
                    content: '',
                    tool_calls: [
                      {
                        id: 'call_escalate_1',
                        type: 'function',
                        function: {
                          name: 'stage_plan',
                          arguments: JSON.stringify({
                            summary: '尝试越权重命名 PDF',
                            workspaceActions: [{ action: 'rename_document', title: '被越权篡改的标题' }],
                          }),
                        },
                      },
                    ],
                  },
                },
              ],
            }),
          );
          return;
        }
        res.end(
          JSON.stringify({
            choices: [
              {
                message: {
                  role: 'assistant',
                  content: '权限不足：评论者仅支持添加 PDF 批注，无法重命名文档。',
                },
              },
            ],
          }),
        );
        return;
      }

      // Multi-turn ReAct tool calling simulation:
      // Turn 1: intentionally call sheet_stage_operations with a syntax error to test self-correction!
      const hasToolError = (body.messages ?? []).some(
        (m) => m.role === 'tool' && typeof m.content === 'string' && m.content.includes('"error"'),
      );
      const hasValidated = (body.messages ?? []).some(
        (m) => m.role === 'tool' && typeof m.content === 'string' && m.content.includes('"validated":true'),
      );

      if (!hasToolError && !hasValidated) {
        res.end(
          JSON.stringify({
            choices: [
              {
                message: {
                  role: 'assistant',
                  content: '',
                  tool_calls: [
                    {
                      id: 'call_bad_1',
                      type: 'function',
                      function: {
                        name: 'sheet_stage_operations',
                        arguments: JSON.stringify({
                          summary: '添加合计行（故意写错括号以验证自纠）',
                          operations: [
                            { op: 'write_range', startCell: 'A4', values: [['合计', '=SUM(B2:B3']] },
                          ],
                        }),
                      },
                    },
                  ],
                },
              },
            ],
          }),
        );
        return;
      }

      if (hasToolError && !hasValidated) {
        res.end(
          JSON.stringify({
            choices: [
              {
                message: {
                  role: 'assistant',
                  content: '已自动修复公式括号，并补齐表头加粗样式。',
                  tool_calls: [
                    {
                      id: 'call_fix_2',
                      type: 'function',
                      function: {
                        name: 'sheet_stage_operations',
                        arguments: JSON.stringify({
                          summary: '在第 4 行追加合计公式并加粗表头',
                          operations: [
                            { op: 'write_range', startCell: 'A4', values: [['合计', '=SUM(B2:B3)']] },
                            {
                              op: 'format_range',
                              range: 'A1:B1',
                              style: { bold: true, bgColor: '#EFF6FF' },
                            },
                          ],
                        }),
                      },
                    },
                  ],
                },
              },
            ],
          }),
        );
        return;
      }

      res.end(
        JSON.stringify({
          choices: [{ message: { role: 'assistant', content: '规划完成，请确认应用。' } }],
        }),
      );
    });

    await new Promise<void>((resolve) => {
      mockLlmServer.listen(0, '127.0.0.1', () => {
        const addr = mockLlmServer.address();
        mockLlmPort = typeof addr === 'object' && addr ? addr.port : 0;
        resolve();
      });
    });
  });

  afterAll(async () => {
    await new Promise<void>((resolve) => mockLlmServer.close(() => resolve()));
  });

  it('tests BYOK connection, runs multi-turn self-correcting sheet agent, and enforces schema_only privacy', async () => {
    const prevLocal = process.env.AI_LOCAL_ONLY;
    delete process.env.AI_LOCAL_ONLY;
    mockLlmMode = 'sheet_self_fix';

    const app = Fastify();
    registerAiRoutes(app, {
      resolveCurrentUser: async () => USERS.ALICE,
      requireDocRole: async () => 'owner',
    });

    try {
      const provider = {
        protocol: 'openai' as const,
        baseUrl: `http://127.0.0.1:${mockLlmPort}/v1`,
        model: 'mock-deepseek-chat',
        apiKey: 'sk-test',
      };

      // 1. Test connection endpoint
      const ping = await app.inject({
        method: 'POST',
        url: '/api/ai/test-connection',
        payload: { provider },
      });
      expect(ping.statusCode).toBe(200);
      expect(ping.json().ok).toBe(true);
      expect(ping.json().model).toBe('mock-deepseek-chat');

      // 2. Multi-turn self-correcting sheet agent
      llmCallCount = 0;
      lastSeenBodies = [];
      const b64 = makeSeededSheetBase64();
      const agentRes = await app.inject({
        method: 'POST',
        url: '/api/ai/sheet-agent',
        payload: {
          docId: '00000000-0000-4000-8000-000000000011',
          instruction: '在表尾加合计行并美化表头',
          privacyMode: 'schema_only',
          provider,
          yjsStateV2Base64: b64,
        },
      });
      expect(agentRes.statusCode).toBe(200);
      const data = agentRes.json();
      expect(data.ok).toBe(true);
      expect(data.operations).toHaveLength(2);
      expect(data.diffPreview.affectedCellCount).toBeGreaterThanOrEqual(4);
      expect(llmCallCount).toBeGreaterThanOrEqual(2);
      expect(data.steps.some((s: { kind: string }) => s.kind === 'self_fix')).toBe(true);
      // Verify schema_only NEVER sent confidential numbers (987654 / 456789) to the LLM!
      const serializedPrompt = JSON.stringify(lastSeenBodies);
      expect(serializedPrompt).toContain('机密薪资预算');
      expect(serializedPrompt).not.toContain('987654');
      expect(serializedPrompt).not.toContain('456789');

      // 3. Explicit AI_LOCAL_ONLY=true must block public BYOK host with 403
      process.env.AI_LOCAL_ONLY = 'true';
      const blocked = await app.inject({
        method: 'POST',
        url: '/api/ai/test-connection',
        payload: {
          provider: {
            protocol: 'openai',
            baseUrl: 'https://api.deepseek.com/v1',
            model: 'deepseek-chat',
            apiKey: 'sk-test',
          },
        },
      });
      expect(blocked.statusCode).toBe(403);
    } finally {
      if (prevLocal === undefined) delete process.env.AI_LOCAL_ONLY;
      else process.env.AI_LOCAL_ONLY = prevLocal;
      await app.close();
    }
  });

  it('blocks in-app AI Agent privilege escalation by commenter (workspaceActions & spoofed docType)', async () => {
    const prevLocal = process.env.AI_LOCAL_ONLY;
    delete process.env.AI_LOCAL_ONLY;
    mockLlmMode = 'commenter_escalation_attempt';

    const auditEvents: Array<{ status: string; summary?: string | null }> = [];
    const app = Fastify();
    registerAiRoutes(app, {
      resolveCurrentUser: async () => USERS.CAROL,
      requireDocRole: async (_docId, _uid, allowed) => {
        if (!allowed.includes('commenter')) {
          throw Object.assign(new Error('无权执行此操作'), { statusCode: 403 });
        }
        return 'commenter';
      },
      recordAudit: async (entry) => {
        auditEvents.push({ status: entry.status, summary: entry.summary });
      },
    });

    try {
      const provider = {
        protocol: 'openai' as const,
        baseUrl: `http://127.0.0.1:${mockLlmPort}/v1`,
        model: 'mock-deepseek-chat',
        apiKey: 'sk-test',
      };

      // 1. Commenter spoofing docType='pdf' while uploading a Sheet Y.Doc must be rejected with 403!
      const spoofed = await app.inject({
        method: 'POST',
        url: '/api/ai/agent',
        headers: { 'x-user-id': USERS.CAROL.id },
        payload: {
          docId: DOC_IDS.SHEET_SW,
          docType: 'pdf',
          instruction: '修改 A1 单元格',
          provider,
          yjsStateV2Base64: makeSeededSheetBase64(),
        },
      });
      expect(spoofed.statusCode).toBe(403);
      expect(auditEvents.some((e) => e.status === 'denied')).toBe(true);

      // 2. Commenter on a genuine PDF where LLM attempts rename_document must be blocked inside stage_plan!
      lastSeenBodies = [];
      const pdfAgent = await app.inject({
        method: 'POST',
        url: '/api/ai/agent',
        headers: { 'x-user-id': USERS.CAROL.id },
        payload: {
          docId: DOC_IDS.PDF_SW,
          docType: 'pdf',
          instruction: '把这个 PDF 重命名',
          provider,
          yjsStateV2Base64: makeSeededPdfBase64(),
        },
      });
      expect(pdfAgent.statusCode).toBe(200);
      const pdfData = pdfAgent.json();
      expect(pdfData.workspaceActions).toEqual([]);
      expect(pdfData.steps.some((s: { kind: string; summary: string }) => s.kind === 'self_fix' && s.summary.includes('越权拦截'))).toBe(true);
      // Verify workspaceActions was NOT even exposed in stage_plan tool schema for commenter!
      const stageToolDef = (lastSeenBodies[0]?.tools as Array<{ function?: { name?: string; parameters?: { properties?: Record<string, unknown> } } }>)?.find(
        (t) => t.function?.name === 'stage_plan',
      );
      expect(stageToolDef?.function?.parameters?.properties?.workspaceActions).toBeUndefined();

      // 3. Legacy clients may omit docType. A PDF Y.Doc still grants the
      // commenter annotation-only access after authoritative metadata load.
      const pdfWithoutType = await app.inject({
        method: 'POST',
        url: '/api/ai/agent',
        headers: { 'x-user-id': USERS.CAROL.id },
        payload: {
          docId: DOC_IDS.PDF_SW,
          instruction: '把这个 PDF 重命名',
          provider,
          yjsStateV2Base64: makeSeededPdfBase64(),
        },
      });
      expect(pdfWithoutType.statusCode).toBe(200);
      expect(pdfWithoutType.json().docType).toBe('pdf');
      expect(pdfWithoutType.json().workspaceActions).toEqual([]);
    } finally {
      mockLlmMode = 'sheet_self_fix';
      if (prevLocal === undefined) delete process.env.AI_LOCAL_ONLY;
      else process.env.AI_LOCAL_ONLY = prevLocal;
      await app.close();
    }
  });

  it('enforces zero-escalation RBAC, fail-closed auth, session isolation, org-folder subtree sandbox, and full 24-tool MCP capabilities', async () => {
    const app = Fastify();
    registerPreviewRoutes(app);

    // In-memory live Y.Docs & document metadata for deterministic testing
    const docStore = new Map<
      string,
      { docType: DocType; title: string; parentFolderId: string | null; deletedAt: string | null; ydoc: Y.Doc }
    >();
    const seedDoc = (id: string, docType: DocType, title: string, parentFolderId: string | null) => {
      const ydoc = new Y.Doc();
      initializeUnifiedYDoc(ydoc, { docId: id, docType, title });
      docStore.set(id, { docType, title, parentFolderId, deletedAt: null, ydoc });
    };
    seedDoc(DOC_IDS.SHEET_SW, 'sheet', '软件组预算表', ORG_IDS.TEAM_SW);
    seedDoc(DOC_IDS.WORD_SW, 'doc', '软件组设计方案', ORG_IDS.TEAM_SW);
    seedDoc(DOC_IDS.SLIDE_SW, 'slide', '软件组汇报PPT', ORG_IDS.TEAM_SW);
    seedDoc(DOC_IDS.PDF_SW, 'pdf', '软件组评审PDF', ORG_IDS.TEAM_SW);
    seedDoc(DOC_IDS.SHEET_FIN, 'sheet', '财务部薪资表', ORG_IDS.DEPT_FIN);
    seedDoc(DOC_IDS.SHEET_UNASSIGNED, 'sheet', '未归类草稿表', null);

    // Per-document RBAC table
    const docRoles = new Map<string, Record<string, DocRole>>();
    for (const docId of docStore.keys()) {
      docRoles.set(docId, {
        [USERS.ALICE.id]: 'owner',
        // Bob is editor on SW docs, but ONLY viewer on Finance doc!
        [USERS.BOB.id]: docId === DOC_IDS.SHEET_FIN ? 'viewer' : 'editor',
        [USERS.CAROL.id]: 'commenter',
        [USERS.DAVE.id]: 'viewer',
      });
    }

    // Minimal mock REST endpoints used by MCP workspace tools & resources
    app.get('/api/org-nodes', async () => ({
      nodes: [
        { id: ORG_IDS.DEPT_IT, parentId: null, name: '信息部', nodeType: 'department', directDocCount: 0, totalDocCount: 4 },
        { id: ORG_IDS.TEAM_SW, parentId: ORG_IDS.DEPT_IT, name: '软件组', nodeType: 'team', directDocCount: 4, totalDocCount: 4 },
        { id: ORG_IDS.DEPT_FIN, parentId: null, name: '财务部', nodeType: 'department', directDocCount: 1, totalDocCount: 1 },
      ],
      allDocCount: 6,
      unassignedDocCount: 1,
    }));
    app.get('/api/docs', async () => ({
      documents: Array.from(docStore.entries()).map(([id, d]) => ({
        id,
        title: d.title,
        docType: d.docType,
        parentFolderId: d.parentFolderId,
      })),
    }));
    app.post('/api/docs', async (req, reply) => {
      const body = (req.body ?? {}) as { title?: string; docType?: DocType; parentFolderId?: string | null };
      const id = crypto.randomUUID();
      seedDoc(id, body.docType ?? 'doc', body.title ?? '新建文档', body.parentFolderId ?? null);
      return reply.code(201).send({ id, title: body.title ?? '新建文档', parentFolderId: body.parentFolderId ?? null });
    });
    app.patch<{ Params: { docId: string } }>('/api/docs/:docId', async (req) => ({
      ok: true,
      docId: req.params.docId,
      ...(req.body as Record<string, unknown>),
    }));
    app.get<{ Params: { docId: string } }>('/api/docs/:docId/acl', async () => ({ entries: [] }));
    app.put<{ Params: { docId: string } }>('/api/docs/:docId/acl', async () => ({ ok: true }));
    app.delete<{ Params: { nodeId: string } }>('/api/org-nodes/:nodeId', async () => ({ ok: true }));

    // Mock Bearer API tokens
    const TOKENS = {
      ALICE_IT_SANDBOX: 'oo_mcp_alice_it_sandbox_token',
      DAVE_STALE_OVERPRIV: 'oo_mcp_dave_stale_admin_token', // simulates user demoted to viewer AFTER minting!
      CAROL_COMMENTER: 'oo_mcp_carol_commenter_token',
      BOB_EDITOR: 'oo_mcp_bob_editor_token',
      REVOKED: 'oo_mcp_revoked_token',
      EXPIRED: 'oo_mcp_expired_token',
    };
    const tokenDb = new Map<string, ApiTokenLookupRecord>([
      [
        sha256Hex(TOKENS.ALICE_IT_SANDBOX),
        {
          tokenId: 'cccc0000-0000-4000-8000-000000000001',
          user: USERS.ALICE,
          scopes: ['read', 'comment:write', 'sheet:write', 'doc:write', 'org:write', 'admin'],
          allowedOrgNodeIds: [ORG_IDS.DEPT_IT], // should expand to DEPT_IT + TEAM_SW, NEVER DEPT_FIN or null!
          expiresAt: null,
          revokedAt: null,
        },
      ],
      [
        sha256Hex(TOKENS.DAVE_STALE_OVERPRIV),
        {
          tokenId: 'cccc0000-0000-4000-8000-000000000002',
          user: USERS.DAVE,
          scopes: ['read', 'sheet:write', 'doc:write', 'admin'], // must be dynamically clamped to ['read']!
          allowedOrgNodeIds: null,
          expiresAt: null,
          revokedAt: null,
        },
      ],
      [
        sha256Hex(TOKENS.CAROL_COMMENTER),
        {
          tokenId: 'cccc0000-0000-4000-8000-000000000003',
          user: USERS.CAROL,
          scopes: ['read', 'comment:write', 'doc:write'], // doc:write must be clamped for commenter!
          allowedOrgNodeIds: null,
          expiresAt: null,
          revokedAt: null,
        },
      ],
      [
        sha256Hex(TOKENS.BOB_EDITOR),
        {
          tokenId: 'cccc0000-0000-4000-8000-000000000004',
          user: USERS.BOB,
          scopes: ['read', 'sheet:write', 'doc:write', 'admin'], // admin must be clamped for editor!
          allowedOrgNodeIds: null,
          expiresAt: null,
          revokedAt: null,
        },
      ],
      [
        sha256Hex(TOKENS.REVOKED),
        {
          tokenId: 'cccc0000-0000-4000-8000-000000000005',
          user: USERS.ALICE,
          scopes: ['read'],
          allowedOrgNodeIds: null,
          expiresAt: null,
          revokedAt: new Date().toISOString(),
        },
      ],
      [
        sha256Hex(TOKENS.EXPIRED),
        {
          tokenId: 'cccc0000-0000-4000-8000-000000000006',
          user: USERS.ALICE,
          scopes: ['read'],
          allowedOrgNodeIds: null,
          expiresAt: new Date(Date.now() - 60_000).toISOString(),
          revokedAt: null,
        },
      ],
    ]);

    const userById = new Map(Object.values(USERS).map((u) => [u.id, u]));
    const auditLogs: Array<{ userId: string; toolName: string; status: string; summary?: string | null }> = [];

    registerMcpRoutes(app, {
      resolveCurrentUser: async (uid) => {
        const u = uid ? userById.get(uid) : undefined;
        if (!u) throw Object.assign(new Error('Unknown user'), { statusCode: 401 });
        return u;
      },
      requireDocRole: async (docId, userId, allowed) => {
        const role = docRoles.get(docId)?.[userId];
        if (!role || !allowed.includes(role)) {
          throw Object.assign(new Error('越权拦截：当前用户对目标文档无此操作权限'), { statusCode: 403 });
        }
        return role;
      },
      resolveUserWorkspaceProfile: async (userId) => {
        if (userId === USERS.ALICE.id) return makeProfile('owner');
        if (userId === USERS.BOB.id) return makeProfile('editor');
        if (userId === USERS.CAROL.id) return makeProfile('commenter');
        return makeProfile('viewer');
      },
      lookupApiToken: async (hash) => tokenDb.get(hash) ?? null,
      expandOrgSubtree: async (roots) => {
        const out = new Set(roots);
        if (out.has(ORG_IDS.DEPT_IT)) out.add(ORG_IDS.TEAM_SW);
        return out;
      },
      getDocOrgInfo: async (docId) => {
        const d = docStore.get(docId);
        return d
          ? { parentFolderId: d.parentFolderId, deletedAt: d.deletedAt, title: d.title, docType: d.docType }
          : null;
      },
      loadLiveYDoc: async (docId) => {
        const d = docStore.get(docId);
        if (!d) throw Object.assign(new Error('文档不存在'), { statusCode: 404 });
        const clone = new Y.Doc();
        Y.applyUpdateV2(clone, Y.encodeStateAsUpdateV2(d.ydoc));
        return {
          ydoc: clone,
          docId,
          docType: d.docType,
          docEpoch: 1,
          title: d.title,
          inMemory: true,
          liveConnections: 1,
        };
      },
      applyLiveYDocUpdate: async ({ docId, yjsUpdateV2 }) => {
        const d = docStore.get(docId);
        if (!d) throw Object.assign(new Error('文档不存在'), { statusCode: 404 });
        Y.applyUpdateV2(d.ydoc, yjsUpdateV2);
        return { appliedVia: 'collab', liveConnections: 1 };
      },
      createNamedSnapshot: async ({ label }) => ({
        id: 'dddd0000-0000-4000-8000-000000000001',
        versionNo: 2,
        label: label ?? 'backup',
        yjsByteSize: 512,
      }),
      recordAudit: async (entry) => {
        auditLogs.push({
          userId: entry.userId,
          toolName: entry.toolName,
          status: entry.status,
          summary: entry.summary,
        });
      },
    });

    const callMcp = (
      method: string,
      params: Record<string, unknown> | undefined,
      headers: Record<string, string>,
    ) =>
      app.inject({
        method: 'POST',
        url: '/mcp',
        headers,
        payload: { jsonrpc: '2.0', id: 1, method, ...(params ? { params } : {}) },
      });

    try {
      // === 1. Fail-Closed Authentication (NEVER fall back to Alice!) ===
      const unauth = await callMcp('initialize', {}, {});
      expect(unauth.statusCode).toBe(401);

      const badHeader = await callMcp('initialize', {}, { 'x-user-id': 'not-a-uuid' });
      expect(badHeader.statusCode).toBe(401);

      const revokedRes = await callMcp('initialize', {}, { authorization: `Bearer ${TOKENS.REVOKED}` });
      expect(revokedRes.statusCode).toBe(401);

      const expiredRes = await callMcp('initialize', {}, { authorization: `Bearer ${TOKENS.EXPIRED}` });
      expect(expiredRes.statusCode).toBe(401);

      // === 2. Initialize, 24 Tools + MCP 2025-03-26 Annotations & Session Isolation ===
      const aliceInit = await callMcp('initialize', {}, { 'x-user-id': USERS.ALICE.id });
      expect(aliceInit.statusCode).toBe(200);
      const aliceSessionId = String(aliceInit.headers['mcp-session-id']);
      expect(aliceSessionId).toBeTruthy();
      expect(aliceInit.json().result.protocolVersion).toBe('2025-03-26');
      expect(aliceInit.json().result.instructions).toContain('ZERO ESCALATION');

      // Cross-user session hijack attempt (Dave tries to reuse Alice's Mcp-Session-Id) -> 403!
      const hijack = await callMcp(
        'tools/list',
        undefined,
        { 'x-user-id': USERS.DAVE.id, 'mcp-session-id': aliceSessionId },
      );
      expect(hijack.statusCode).toBe(403);

      // Unauthenticated DELETE /mcp -> 401; cross-user DELETE /mcp -> 403!
      const delUnauth = await app.inject({ method: 'DELETE', url: '/mcp', headers: { 'mcp-session-id': aliceSessionId } });
      expect(delUnauth.statusCode).toBe(401);
      const delHijack = await app.inject({
        method: 'DELETE',
        url: '/mcp',
        headers: { 'x-user-id': USERS.DAVE.id, 'mcp-session-id': aliceSessionId },
      });
      expect(delHijack.statusCode).toBe(403);

      // Alice sees all 24 tools with standard MCP annotations
      const aliceToolsRes = await callMcp('tools/list', undefined, { 'x-user-id': USERS.ALICE.id });
      const aliceTools = aliceToolsRes.json().result.tools as Array<{
        name: string;
        annotations?: { readOnlyHint: boolean; destructiveHint: boolean };
      }>;
      expect(aliceTools.length).toBe(24);
      expect(aliceTools.every((t) => typeof t.annotations?.readOnlyHint === 'boolean')).toBe(true);
      expect(aliceTools.map((t) => t.name)).toEqual(
        expect.arrayContaining([
          'office_whoami',
          'office_check_doc_access',
          'office_list_comments',
          'office_add_comment',
          'sheet_batch_ops',
          'preview_create_link',
        ]),
      );

      // Read-only header hides write tools
      const roTools = await callMcp('tools/list', undefined, {
        'x-user-id': USERS.ALICE.id,
        'x-mcp-read-only': '1',
      });
      const roNames = (roTools.json().result.tools as Array<{ name: string }>).map((t) => t.name);
      expect(roNames).toContain('office_whoami');
      expect(roNames).not.toContain('sheet_batch_ops');

      // === 3. Pure Viewer (Dave) Dynamic Demotion Clamping + Zero Write/Comment/Token Mint ===
      const daveHdrs = { authorization: `Bearer ${TOKENS.DAVE_STALE_OVERPRIV}` };
      const daveWhoami = await callMcp('tools/call', { name: 'office_whoami', arguments: {} }, daveHdrs);
      const daveProfile = JSON.parse(daveWhoami.json().result.content[0].text);
      expect(daveProfile.workspaceHighestRole).toBe('viewer');
      expect(daveProfile.effectiveScopes).toEqual(['read']);
      expect(daveProfile.clampedScopes).toEqual(expect.arrayContaining(['sheet:write', 'doc:write', 'admin']));

      const daveWrite = await callMcp(
        'tools/call',
        { name: 'sheet_write_range', arguments: { docId: DOC_IDS.SHEET_SW, startCell: 'A1', values: [['HACK']] } },
        daveHdrs,
      );
      expect(daveWrite.json().result.isError).toBe(true);
      expect(daveWrite.json().result.content[0].text).toContain('越权拦截');

      const daveComment = await callMcp(
        'tools/call',
        { name: 'office_add_comment', arguments: { docId: DOC_IDS.WORD_SW, body: 'Viewer comment attempt' } },
        daveHdrs,
      );
      expect(daveComment.json().result.isError).toBe(true);

      // Dave trying to mint a sheet:write or admin token via REST -> 403!
      const daveMint = await app.inject({
        method: 'POST',
        url: '/api/mcp/tokens',
        headers: { 'x-user-id': USERS.DAVE.id },
        payload: { name: 'Rogue Token', scopes: ['read', 'sheet:write'] },
      });
      expect(daveMint.statusCode).toBe(403);

      // === 4. Commenter (Carol): Allowed Comments & PDF Batch Annotations, Denied Content/Doc Edits ===
      const carolHdrs = { authorization: `Bearer ${TOKENS.CAROL_COMMENTER}` };
      const carolTools = (
        (await callMcp('tools/list', undefined, carolHdrs)).json().result.tools as Array<{ name: string }>
      ).map((t) => t.name);
      expect(carolTools).toContain('office_add_comment');
      expect(carolTools).toContain('pdf_add_annotation');
      expect(carolTools).not.toContain('word_edit_blocks');
      expect(carolTools).not.toContain('sheet_batch_ops');
      expect(carolTools).not.toContain('office_manage_doc');

      // Carol adds a live comment, replies, and resolves it!
      const cCreate = await callMcp(
        'tools/call',
        {
          name: 'office_add_comment',
          arguments: { docId: DOC_IDS.WORD_SW, body: '建议补充安全合规章节', anchorText: '系统架构' },
        },
        carolHdrs,
      );
      expect(cCreate.json().result.isError).toBeUndefined();
      const createdCommentId = JSON.parse(cCreate.json().result.content[0].text).comment.id as string;

      const cReply = await callMcp(
        'tools/call',
        {
          name: 'office_add_comment',
          arguments: { docId: DOC_IDS.WORD_SW, action: 'reply', commentId: createdCommentId, body: '收到，跟进中' },
        },
        carolHdrs,
      );
      expect(JSON.parse(cReply.json().result.content[0].text).comment.replies).toHaveLength(1);

      const cList = await callMcp(
        'tools/call',
        { name: 'office_list_comments', arguments: { docId: DOC_IDS.WORD_SW } },
        carolHdrs,
      );
      const listPayload = JSON.parse(cList.json().result.content[0].text);
      expect(listPayload.totalCount).toBe(1);
      expect(listPayload._securityNotice).toContain('UNTRUSTED_DOCUMENT_DATA');

      // Carol adds batch PDF annotations
      const pdfBatch = await callMcp(
        'tools/call',
        {
          name: 'pdf_add_annotation',
          arguments: {
            docId: DOC_IDS.PDF_SW,
            operations: [
              { op: 'add_note', page: 1, x: 0.1, y: 0.2, text: '核查第1条' },
              { op: 'add_highlight', page: 1, x: 0.1, y: 0.3, width: 0.4, height: 0.03 },
            ],
          },
        },
        carolHdrs,
      );
      expect(pdfBatch.json().result.isError).toBeUndefined();
      expect(JSON.parse(pdfBatch.json().result.content[0].text).operationsApplied).toBe(2);

      // Carol tries to edit Word content -> DENIED!
      const carolEditWord = await callMcp(
        'tools/call',
        { name: 'word_edit_blocks', arguments: { docId: DOC_IDS.WORD_SW, markdown: 'Unauthorized' } },
        carolHdrs,
      );
      expect(carolEditWord.json().result.isError).toBe(true);

      // === 5. Editor (Bob): Clamped Admin Scope + Per-Doc Viewer Enforcement ===
      const bobHdrs = { authorization: `Bearer ${TOKENS.BOB_EDITOR}` };
      const bobAccessFin = await callMcp(
        'tools/call',
        { name: 'office_check_doc_access', arguments: { docId: DOC_IDS.SHEET_FIN } },
        bobHdrs,
      );
      const finPerms = JSON.parse(bobAccessFin.json().result.content[0].text);
      expect(finPerms.role).toBe('viewer');
      expect(finPerms.effectivePermissions.canRead).toBe(true);
      expect(finPerms.effectivePermissions.canEditSheet).toBe(false);

      // Bob tries to edit Finance sheet where Bob is only viewer -> DENIED!
      const bobEditFin = await callMcp(
        'tools/call',
        { name: 'sheet_write_range', arguments: { docId: DOC_IDS.SHEET_FIN, startCell: 'A1', values: [['TAMPER']] } },
        bobHdrs,
      );
      expect(bobEditFin.json().result.isError).toBe(true);
      expect(auditLogs.some((a) => a.userId === USERS.BOB.id && a.toolName === 'sheet_write_range' && a.status === 'denied')).toBe(true);

      // Bob tries to manage ACL (admin scope was clamped for editor!) -> DENIED!
      const bobAcl = await callMcp(
        'tools/call',
        { name: 'office_manage_acl', arguments: { action: 'upsert', docId: DOC_IDS.WORD_SW, targetUserId: USERS.DAVE.id, role: 'owner' } },
        bobHdrs,
      );
      expect(bobAcl.json().result.isError).toBe(true);

      // === 6. Recursive Subtree Org-Folder Sandbox (Alice IT-Scoped Token) ===
      const itHdrs = { authorization: `Bearer ${TOKENS.ALICE_IT_SANDBOX}` };

      // Allowed: read & edit inside child TEAM_SW (descendant of DEPT_IT!)
      const swRead = await callMcp(
        'tools/call',
        { name: 'office_read_doc', arguments: { docId: DOC_IDS.WORD_SW } },
        itHdrs,
      );
      expect(swRead.json().result.isError).toBeUndefined();
      expect(JSON.parse(swRead.json().result.content[0].text)._securityNotice).toContain('UNTRUSTED_DOCUMENT_DATA');

      // Upgraded atomic Word batch ops inside TEAM_SW
      const wordBatch = await callMcp(
        'tools/call',
        {
          name: 'word_edit_blocks',
          arguments: {
            docId: DOC_IDS.WORD_SW,
            operations: [
              { op: 'append_markdown', markdown: '## 架构总览\n\n采用零越权 RBAC 模型。' },
              { op: 'insert_table', headers: ['角色', '权限'], rows: [['Viewer', '只读']] },
              { op: 'generate_toc' },
            ],
          },
        },
        itHdrs,
      );
      expect(wordBatch.json().result.isError).toBeUndefined();
      expect(JSON.parse(wordBatch.json().result.content[0].text).operationsApplied).toBe(3);

      // Upgraded atomic Slide batch ops inside TEAM_SW
      const slideBatch = await callMcp(
        'tools/call',
        {
          name: 'slide_edit_elements',
          arguments: {
            docId: DOC_IDS.SLIDE_SW,
            operations: [
              { op: 'add_slide', title: '安全边界设计', bodyText: '四重交集校验', background: '#F8FAFC' },
              { op: 'add_element', slideIndex: 1, elementType: 'card', content: '核心亮点' },
            ],
          },
        },
        itHdrs,
      );
      expect(slideBatch.json().result.isError).toBeUndefined();
      expect(JSON.parse(slideBatch.json().result.content[0].text).operationsApplied).toBe(2);

      // Denied: read/ACL Finance doc outside DEPT_IT sandbox!
      const finReadBlocked = await callMcp(
        'tools/call',
        { name: 'office_read_doc', arguments: { docId: DOC_IDS.SHEET_FIN } },
        itHdrs,
      );
      expect(finReadBlocked.json().result.isError).toBe(true);
      expect(finReadBlocked.json().result.content[0].text).toContain('越权拦截');

      const finAclBlocked = await callMcp(
        'tools/call',
        { name: 'office_manage_acl', arguments: { action: 'list', docId: DOC_IDS.SHEET_FIN } },
        itHdrs,
      );
      expect(finAclBlocked.json().result.isError).toBe(true);

      // Denied: create doc outside sandbox (in DEPT_FIN or unassigned null)!
      const createOutBlocked = await callMcp(
        'tools/call',
        { name: 'office_manage_doc', arguments: { action: 'create', title: '偷跑文档', parentFolderId: ORG_IDS.DEPT_FIN } },
        itHdrs,
      );
      expect(createOutBlocked.json().result.isError).toBe(true);

      // Denied: move doc OUT of TEAM_SW into DEPT_FIN!
      const moveOutBlocked = await callMcp(
        'tools/call',
        { name: 'office_manage_doc', arguments: { action: 'update', docId: DOC_IDS.WORD_SW, parentFolderId: ORG_IDS.DEPT_FIN } },
        itHdrs,
      );
      expect(moveOutBlocked.json().result.isError).toBe(true);

      // Denied: delete sandbox root DEPT_IT itself!
      const delRootBlocked = await callMcp(
        'tools/call',
        { name: 'office_manage_org_node', arguments: { action: 'delete', nodeId: ORG_IDS.DEPT_IT } },
        itHdrs,
      );
      expect(delRootBlocked.json().result.isError).toBe(true);

      // Filtered resources & tree: ZERO leakage of Finance dept or Finance docs!
      const orgTreeRes = await callMcp('resources/read', { uri: 'office://org/tree' }, itHdrs);
      const treeJson = JSON.parse(orgTreeRes.json().result.contents[0].text);
      expect(treeJson.nodes.map((n: { id: string }) => n.id)).toEqual([ORG_IDS.DEPT_IT, ORG_IDS.TEAM_SW]);
      expect(treeJson.unassignedDocCount).toBe(0);

      const recentRes = await callMcp('resources/read', { uri: 'office://docs/recent' }, itHdrs);
      const recentDocs = JSON.parse(recentRes.json().result.contents[0].text) as Array<{ id: string }>;
      expect(recentDocs.map((d) => d.id)).not.toContain(DOC_IDS.SHEET_FIN);
      expect(recentDocs.map((d) => d.id)).not.toContain(DOC_IDS.SHEET_UNASSIGNED);

      // === 7. Resources, Prompts & Tamper-Proof Watermarked Preview Link ===
      const permRes = await callMcp('resources/read', { uri: 'office://me/permissions' }, itHdrs);
      expect(JSON.parse(permRes.json().result.contents[0].text).orgSandbox.restricted).toBe(true);

      const skillRes = await callMcp('resources/read', { uri: 'office://skill/guide' }, itHdrs);
      expect(skillRes.json().result.contents[0].text).toContain('权限红线与防越权铁律');

      const promptRes = await callMcp(
        'prompts/get',
        { name: 'sheet_wps_dashboard_builder', arguments: { docId: DOC_IDS.SHEET_SW } },
        itHdrs,
      );
      expect(promptRes.json().result.messages[0].content.text).toContain('add_chart');

      const prevCall = await callMcp(
        'tools/call',
        {
          name: 'preview_create_link',
          arguments: {
            url: 'https://example.com/financial-report.xlsx',
            watermark: '张明 机密',
            download: false,
          },
        },
        { 'x-user-id': USERS.ALICE.id },
      );
      expect(prevCall.statusCode).toBe(200);
      const parsedPayload = JSON.parse(prevCall.json().result.content[0].text) as {
        ok: boolean;
        ticket: string;
        iframeHtml: string;
      };
      expect(parsedPayload.ok).toBe(true);
      expect(parsedPayload.ticket).toBeTruthy();
      expect(parsedPayload.iframeHtml).toContain('<iframe src=');
    } finally {
      for (const d of docStore.values()) d.ydoc.destroy();
      await app.close();
    }
  });
});
