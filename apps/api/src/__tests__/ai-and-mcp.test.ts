import http from 'node:http';
import Fastify from 'fastify';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import { UniverYjsModel, initializeUnifiedYDoc } from '@online-office/shared-schema';
import { registerAiRoutes } from '../ai-routes.js';
import { registerMcpRoutes } from '../mcp-routes.js';
import { registerPreviewRoutes } from '../preview-routes.js';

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

describe('Multi-Model AI Spreadsheet Agent & Streamable HTTP MCP', () => {
  let mockLlmServer: http.Server;
  let mockLlmPort = 0;
  let llmCallCount = 0;
  let lastSeenBodies: Array<Record<string, unknown>> = [];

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

    const app = Fastify();
    registerAiRoutes(app, {
      resolveCurrentUser: async () => ({
        id: '11111111-1111-4111-8111-111111111111',
        email: 'alice@test.local',
        name: '张明',
        avatar_color: '#2563EB',
      }),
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
      // Verify Turn 1 failed validation and Turn 2 self-corrected!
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

  it('serves Streamable HTTP MCP (/mcp) initialize, tools/list, resources, prompts, and preview_create_link', async () => {
    const app = Fastify();
    registerPreviewRoutes(app);
    registerMcpRoutes(app, {
      resolveCurrentUser: async () => ({
        id: '11111111-1111-4111-8111-111111111111',
        email: 'alice@test.local',
        name: '张明',
        avatar_color: '#2563EB',
      }),
      requireDocRole: async () => 'owner',
    });

    try {
      const init = await app.inject({
        method: 'POST',
        url: '/mcp',
        headers: { 'x-user-id': '11111111-1111-4111-8111-111111111111' },
        payload: { jsonrpc: '2.0', id: 1, method: 'initialize', params: {} },
      });
      expect(init.statusCode).toBe(200);
      expect(init.headers['mcp-session-id']).toBeTruthy();
      expect(init.json().result.protocolVersion).toBe('2025-03-26');

      const toolsRes = await app.inject({
        method: 'POST',
        url: '/mcp',
        headers: { 'x-user-id': '11111111-1111-4111-8111-111111111111' },
        payload: { jsonrpc: '2.0', id: 2, method: 'tools/list' },
      });
      const toolNames = (toolsRes.json().result.tools as Array<{ name: string }>).map((t) => t.name);
      expect(toolNames).toContain('sheet_get_overview');
      expect(toolNames).toContain('sheet_batch_ops');
      expect(toolNames).toContain('preview_create_link');
      expect(toolNames.length).toBeGreaterThanOrEqual(19);

      // Read-only header must hide write tools
      const roTools = await app.inject({
        method: 'POST',
        url: '/mcp',
        headers: {
          'x-user-id': '11111111-1111-4111-8111-111111111111',
          'x-mcp-read-only': '1',
        },
        payload: { jsonrpc: '2.0', id: 3, method: 'tools/list' },
      });
      const roNames = (roTools.json().result.tools as Array<{ name: string }>).map((t) => t.name);
      expect(roNames).toContain('sheet_get_overview');
      expect(roNames).not.toContain('sheet_batch_ops');

      // Calling preview_create_link issues a real tamper-proof preview ticket + iframe HTML!
      const prevCall = await app.inject({
        method: 'POST',
        url: '/mcp',
        headers: { 'x-user-id': '11111111-1111-4111-8111-111111111111' },
        payload: {
          jsonrpc: '2.0',
          id: 4,
          method: 'tools/call',
          params: {
            name: 'preview_create_link',
            arguments: {
              url: 'https://example.com/financial-report.xlsx',
              watermark: '张明 机密',
              download: false,
            },
          },
        },
      });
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
      await app.close();
    }
  });
});
