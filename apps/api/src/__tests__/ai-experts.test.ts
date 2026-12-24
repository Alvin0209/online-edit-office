import Fastify from 'fastify';
import { afterEach, describe, expect, it, vi } from 'vitest';
import * as Y from 'yjs';
import {
  AI_EXPERT_NAMES,
  AI_EXPERTS_BY_DOC,
  type DocType,
  initializeUnifiedYDoc,
} from '@online-office/shared-schema';
import { registerAiRoutes } from '../ai-routes.js';
import { registerMcpRoutes } from '../mcp-routes.js';

const user = {
  id: '11111111-1111-4111-8111-111111111111',
  name: '李梅',
  email: 'test@example.local',
  avatar_color: '#2563EB',
};
const docId = 'bbbb0000-0000-4000-8000-000000000001';
const referenceId = 'bbbb0000-0000-4000-8000-000000000002';

function documentOf(docType: DocType, id = docId) {
  const ydoc = new Y.Doc();
  const title = id === docId ? '季度报告' : '上期汇报';
  initializeUnifiedYDoc(ydoc, { docId: id, docType, title });
  return { ydoc, docId: id, docType, title, docEpoch: 1, baseAssetId: null, inMemory: true, liveConnections: 1 };
}

interface ModelRequest {
  messages: Array<{ role: string; content: string }>;
  tools: Array<{ function: { name: string } }>;
}

function setup(
  docType: DocType,
  calls: string[] = [],
  toolArgs: Record<string, unknown> | Record<string, unknown>[] = {},
  role: 'editor' | 'commenter' = 'editor',
) {
  const app = Fastify();
  const seen: ModelRequest[] = [];
  const reads: string[] = [];
  const audit: string[] = [];
  // No real model or database. The in-process MCP gateway and its tools are real.
  vi.stubGlobal('fetch', async (_url: string, init: RequestInit) => {
    seen.push(JSON.parse(String(init.body)));
    const toolCalls = seen.length === 1 ? calls.map((name, i) => ({
      id: `call_${i}`,
      type: 'function',
      function: {
        name,
        arguments: JSON.stringify(name === 'stage_plan'
          ? (Array.isArray(toolArgs) ? toolArgs[i] : toolArgs)
          : { docId: referenceId, q: '上期' }),
      },
    })) : [];
    return Response.json({
      choices: [{ message: { role: 'assistant', content: '分析完成', tool_calls: toolCalls } }],
    });
  });
  const identity = {
    resolveCurrentUser: async () => user,
    requireDocRole: async () => role,
  };
  const onUpdate = vi.fn();
  registerAiRoutes(app, {
    ...identity,
    loadLiveYDoc: async () => {
      const doc = documentOf(docType);
      doc.ydoc.on('updateV2', onUpdate);
      return doc;
    },
  });
  app.get('/api/docs', async () => ({ documents: [{ id: referenceId, title: '上期汇报' }] }));
  app.get('/api/org-nodes', async () => ({ nodes: [{ name: '产品部' }] }));
  registerMcpRoutes(app, {
    ...identity,
    resolveUserWorkspaceProfile: async () => ({
      highestRole: 'editor',
      allowedScopes: ['read'],
      docRoleCounts: { owner: 0, editor: 1, commenter: 0, viewer: 1 },
    }),
    loadLiveYDoc: async (id) => {
      reads.push(id);
      return documentOf('doc', id);
    },
    recordAudit: async ({ toolName, status }) => { audit.push(`${toolName}:${status}`); },
  });
  const run = (options: Record<string, unknown> = {}) => app.inject({
    method: 'POST',
    url: '/api/ai/agent',
    payload: {
      docId, docType, instruction: '梳理本季度工作',
      provider: { baseUrl: 'http://127.0.0.1:11434/v1', model: 'test', protocol: 'openai' },
      ...options,
    },
  });
  return { app, run, seen, reads, audit, onUpdate };
}

describe('AI expert selection and MCP library', () => {
  afterEach(() => vi.unstubAllGlobals());

  it.each([
    ['doc', 'word', 'Word 专家', 'word_read_doc'],
    ['sheet', 'sheet', 'Excel 专家', 'sheet_get_overview'],
    ['slide', 'slide', 'PPT 专家', 'slide_read_deck'],
    ['pdf', 'pdf', 'PDF 专家', 'pdf_read_annotations'],
    ['doc', 'review', '内容审校专家', 'word_read_doc'],
    ['slide', 'briefing', '工作汇报专家', 'slide_read_deck'],
  ] as const)('combines the %s toolset with the %s workflow', async (docType, expertId, title, tool) => {
    const { app, run, seen } = setup(docType);
    try {
      const result = await run({ expertId, enabledMcpTools: [] });
      expect(result.statusCode).toBe(200);
      expect(seen[0].messages[0].content).toContain(`本次专家：${title}`);
      const names = seen[0].tools.map((t) => t.function.name);
      expect(names).toEqual(expect.arrayContaining([tool, 'stage_plan']));
      expect(names.some((name) => name.startsWith('workspace_'))).toBe(false);
    } finally {
      await app.close();
    }
  });

  it.each([
    ['doc', 'word', 'wordOperations', { op: 'prepend_markdown', markdown: '## 执行摘要' }],
    ['sheet', 'sheet', 'operations', { op: 'set_freeze', rows: 1, cols: 0 }],
    ['slide', 'slide', 'slideOperations', { op: 'update_slide', slideIndex: 1, notes: '首先介绍进展。' }],
    ['pdf', 'pdf', 'pdfOperations', { op: 'add_note', page: 1, x: 0.1, y: 0.2, text: '核对条款' }],
  ] as const)('previews a native %s edit with optional MCP reads disabled', async (docType, expertId, field, operation) => {
    const { app, run, audit } = setup(docType, ['stage_plan'], { summary: '预览操作', [field]: [operation] });
    try {
      const result = await run({ expertId, enabledMcpTools: [] });
      expect(result.statusCode).toBe(200);
      expect(result.json()[field]).toEqual([expect.objectContaining(operation)]);
      expect(result.json().summaryLines.length).toBeGreaterThan(0);
      expect(audit).toEqual([]);
    } finally {
      await app.close();
    }
  });

  it.each(['doc', 'sheet', 'slide', 'pdf'] as const)(
    'loads every selectable %s expert in a single conversation with one planning tool',
    async (docType) => {
      const { app, run, seen } = setup(docType);
      const expertIds = AI_EXPERTS_BY_DOC[docType];
      try {
        const result = await run({ expertIds, enabledMcpTools: [] });
        expect(result.statusCode).toBe(200);
        expect(seen).toHaveLength(1);
        const prompt = seen[0].messages[0].content;
        for (const id of expertIds) expect(prompt).toContain(AI_EXPERT_NAMES[id]);
        const tools = seen[0].tools.map((tool) => tool.function.name);
        expect(tools.filter((name) => name === 'stage_plan')).toHaveLength(1);
        expect(tools.some((name) => name.startsWith('workspace_'))).toBe(false);
      } finally {
        await app.close();
      }
    },
  );

  it.each([
    {
      docType: 'doc', expertIds: ['minutes', 'actions'], field: 'wordOperations',
      instruction: '整理会议纪要，在文末追加结论和行动清单',
      edits: [
        { op: 'append_markdown', markdown: '## 会议纪要\n确认本周发布计划。' },
        { op: 'insert_table', headers: ['任务', '负责人'], rows: [['复核计划', '待确认']] },
      ],
    },
    {
      docType: 'sheet', expertIds: ['formulas', 'charts'], field: 'operations',
      instruction: '按数据计算差额，并插入对比图表',
      edits: [
        { op: 'write_range', startCell: 'A1', values: [['项目', '实际', '预算', '差额'], ['甲', 12, 10], ['乙', 8, 9]] },
        { op: 'fill_formula', sourceCell: 'D2', targetRange: 'D2:D3', formula: '=B2-C2' },
        { op: 'add_chart', title: '实际与预算', chartType: 'column', dataRange: 'A1:C3' },
      ],
    },
    {
      docType: 'slide', expertIds: ['story', 'speaker'], field: 'slideOperations',
      instruction: '新增总结页并写好演讲备注',
      edits: [{ op: 'add_slide', title: '后续计划', bodyText: '复核发布进度', notes: '先介绍下一阶段的目标。' }],
    },
    {
      docType: 'pdf', expertIds: ['triage', 'notes'], field: 'pdfOperations',
      instruction: '整理审阅意见，在第一页左上角添加核对便签',
      edits: [{ op: 'add_note', page: 1, x: 0.1, y: 0.1, text: '请核对日期' }],
    },
  ] as const)('previews one native plan combining $expertIds in $docType', async ({
    docType, expertIds, instruction, field, edits,
  }) => {
    const { app, run, seen, onUpdate } = setup(
      docType, ['stage_plan'], { summary: instruction, [field]: edits }, docType === 'pdf' ? 'commenter' : 'editor',
    );
    try {
      const result = await run({ expertIds, expertId: expertIds[0], instruction, enabledMcpTools: [] });
      expect(result.statusCode).toBe(200);
      expect(seen).toHaveLength(1);
      const prompt = seen[0].messages[0].content;
      for (const id of expertIds) expect(prompt).toContain(AI_EXPERT_NAMES[id]);
      expect(prompt).not.toContain(AI_EXPERT_NAMES.briefing);
      const body = result.json();
      expect(body.outcome).toBe('preview');
      expect(body[field]).toMatchObject(edits);
      expect(onUpdate).not.toHaveBeenCalled();
      if (docType === 'sheet') {
        expect(body.diffPreview).toMatchObject({ dryRun: true, operationsApplied: edits.length });
      }
    } finally {
      await app.close();
    }
  });

  it('combines separate expert tool calls in dependency order before the preview', async () => {
    const content = { op: 'write_range', startCell: 'A1', values: [['季度', '预算'], ['Q1', 42], ['Q2', 57]] };
    const chart = { op: 'add_chart', title: '季度预算', chartType: 'column', dataRange: 'A1:B3' };
    const { app, run, seen, onUpdate } = setup('sheet', ['stage_plan', 'stage_plan'], [
      { operations: [content] }, { operations: [chart] },
    ]);
    try {
      const result = await run({ expertIds: ['sheet', 'charts'], instruction: '写入季度预算，并插入图表' });
      expect(result.json()).toMatchObject({
        outcome: 'preview', operations: [content, chart], diffPreview: { dryRun: true, operationsApplied: 2 },
      });
      expect(onUpdate).not.toHaveBeenCalled();
      expect(seen).toHaveLength(1);
    } finally {
      await app.close();
    }
  });

  it('never silently applies a partial or duplicate plan from parallel calls', async () => {
    const edit = { wordOperations: [{ op: 'append_markdown', markdown: '## 会议纪要' }] };
    const { app, run, onUpdate } = setup('doc', ['stage_plan', 'stage_plan'], [edit, edit]);
    try {
      const result = await run({ expertIds: ['minutes', 'actions'], instruction: '追加纪要与待办' });
      expect(result.json()).toMatchObject({ outcome: 'incomplete', wordOperations: [] });
      expect(onUpdate).not.toHaveBeenCalled();
    } finally {
      await app.close();
    }
  });

  it('keeps PDF commenter write restrictions for multiple selected experts', async () => {
    const { app, run, seen } = setup('pdf', ['stage_plan'], {
      summary: '重命名文件', workspaceActions: [{ action: 'rename_document', title: '新名称' }],
    }, 'commenter');
    try {
      const result = await run({ expertIds: ['notes', 'translation'], enabledMcpTools: [] });
      expect(result.statusCode).toBe(200);
      const plan = seen[0].tools.find((tool) => tool.function.name === 'stage_plan');
      expect(plan?.function).toHaveProperty('parameters.properties.pdfOperations');
      expect(plan?.function).not.toHaveProperty('parameters.properties.workspaceActions');
      expect(result.json()).toMatchObject({ outcome: 'incomplete', workspaceActions: [], pdfOperations: [] });
    } finally {
      await app.close();
    }
  });

  it('keeps default reads for legacy requests and passes them through MCP', async () => {
    const { app, run, seen, audit, reads } = setup('doc', [
      'workspace_list_org_tree', 'workspace_search_docs', 'workspace_read_doc',
    ]);
    try {
      const response = await run();
      expect(response.statusCode).toBe(200);
      expect(seen[0].messages[0].content).toContain('本次专家：Word 专家');
      expect(audit).toEqual(['office_list_org_tree:ok', 'office_search_docs:ok', 'office_read_doc:ok']);
      expect(reads).toEqual([referenceId]);
      expect(JSON.stringify(seen[1].messages)).toContain('产品部');
      expect(JSON.stringify(seen[1].messages)).toContain('上期汇报');
    } finally {
      await app.close();
    }
  });

  it.each([
    { enabledMcpTools: ['office_search_docs'] },
    { enabledMcpTools: ['office_search_docs', 'office_read_doc'], privacyMode: 'schema_only' },
  ])('enforces the effective selection during dispatch for %j', async (options) => {
    const { app, run, seen, audit, reads } = setup('sheet', ['workspace_search_docs', 'workspace_read_doc']);
    try {
      const response = await run({ ...options, expertIds: ['variance', 'cleaning', 'review'] });
      expect(response.statusCode).toBe(200);
      const names = seen[0].tools.map((t) => t.function.name);
      expect(names).toContain('workspace_search_docs');
      expect(names).not.toContain('workspace_read_doc');
      if (options.privacyMode === 'schema_only') {
        expect(names).not.toContain('sheet_read_range');
        expect(names).not.toContain('sheet_query_cells');
      }
      expect(audit).toEqual(['office_search_docs:ok']);
      expect(reads).toEqual([]);
      expect(JSON.stringify(seen[1].messages)).toContain('当前会话未启用此工具');
    } finally {
      await app.close();
    }
  });

  it('rejects unknown experts, incompatible document types and unsupported tools before the model runs', async () => {
    const { app, run, seen } = setup('pdf');
    try {
      for (const options of [
        { expertId: 'custom' }, { expertId: 'sheet' }, { enabledMcpTools: 'office_read_doc' },
        { enabledMcpTools: ['office_manage_doc'] },
        { expertIds: null }, { expertIds: 'pdf' }, { expertIds: [] }, { expertIds: ['pdf', null] },
        { expertIds: ['pdf', 'custom'] }, { expertIds: ['pdf', 'sheet'] },
        { expertIds: ['pdf', 'pdf'] }, { expertIds: ['pdf', '__proto__'] },
        { expertIds: ['pdf', 'review'], expertId: 'briefing' },
        { docType: 'sheet', expertIds: ['sheet', 'briefing'] },
      ]) {
        expect((await run(options)).statusCode).toBe(400);
      }
      expect(seen).toHaveLength(0);
    } finally {
      await app.close();
    }
  });
});
