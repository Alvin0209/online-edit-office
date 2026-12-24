import Fastify from 'fastify';
import { afterEach, describe, expect, it, vi } from 'vitest';
import * as Y from 'yjs';
import { applySheetOperations, initializeUnifiedYDoc, UniverYjsModel } from '@online-office/shared-schema';
import { registerAiRoutes, type SheetAgentResponse } from '../ai-routes.js';

const docId = 'bbbb0000-0000-4000-8000-000000000001';
const sheetName = '利润表';
const instruction = '帮我在利润表里面多做几个图表';
const progress = '我先查看「利润表」的完整数据，确认可用的项目行和数值范围，再设计图表。';
const operations = [
  { op: 'add_chart', sheetName, chartType: 'column', title: '营收与净利润对比', dataRange: 'A1:C4' },
  { op: 'add_chart', sheetName, chartType: 'line', title: '营业收入趋势', dataRange: 'A1:B4' },
];

function call(name: string, args: Record<string, unknown>) {
  return { name, arguments: JSON.stringify(args) };
}

const read = call('sheet_read_range', { sheetName, range: 'A1:C4' });
const plan = call('stage_plan', { operations, summary: '在利润表中添加两张图表' });

type ToolCall = ReturnType<typeof call>;

async function runAgent(
  replies: Array<string | ToolCall | ToolCall[]>,
  request = instruction,
  activeSheetName = sheetName,
) {
  const app = Fastify();
  const ydoc = new Y.Doc();
  const title = '利润分析';
  initializeUnifiedYDoc(ydoc, { docId, docType: 'sheet', title });
  new UniverYjsModel(ydoc).renameSheet('sheet_01', sheetName);
  applySheetOperations(ydoc, [{
    op: 'write_range', sheetName, startCell: 'A1',
    values: [['月份', '营业收入', '净利润'], ['一月', 120, 25], ['二月', 100, 15], ['三月', 140, 38]],
  }]);
  if (activeSheetName !== sheetName) {
    applySheetOperations(ydoc, [{ op: 'create_sheet', name: activeSheetName }]);
  }
  const original = Y.encodeStateAsUpdateV2(ydoc);
  const onUpdate = vi.fn();
  ydoc.on('updateV2', onUpdate);
  let turns = 0;
  const toolSets: string[][] = [];
  vi.stubGlobal('fetch', async (_url: string, init: RequestInit) => {
    const { tools } = JSON.parse(String(init.body)) as { tools: { function: { name: string } }[] };
    toolSets.push(tools.map((t) => t.function.name));
    const reply = replies[turns++] ?? progress;
    const message = typeof reply === 'string'
      ? { role: 'assistant', content: reply }
      : {
          role: 'assistant', content: reply === read ? progress : null,
          tool_calls: (Array.isArray(reply) ? reply : [reply]).map((tool, index) => ({
            id: `call_${turns}_${index}`, type: 'function', function: tool,
          })),
        };
    return Response.json({ choices: [{ message }] });
  });
  registerAiRoutes(app, {
    resolveCurrentUser: async () => ({
      id: '11111111-1111-4111-8111-111111111111',
      name: '李梅', email: 'test@example.local', avatar_color: '#2563EB',
    }),
    requireDocRole: async () => 'editor' as const,
    loadLiveYDoc: async () => ({
      ydoc, docId, docType: 'sheet' as const, title, docEpoch: 1, baseAssetId: null, inMemory: true, liveConnections: 1,
    }),
  });
  try {
    const result = await app.inject({
      method: 'POST',
      url: '/api/ai/agent',
      payload: {
        docId, docType: 'sheet', instruction: request, activeSheetName,
        provider: { baseUrl: 'http://127.0.0.1:11434/v1', model: 'deepseek-chat', protocol: 'openai' },
      },
    });
    expect(onUpdate).not.toHaveBeenCalled();
    return { result, original, turns, toolSets };
  } finally {
    await app.close();
    ydoc.destroy();
  }
}

describe('AI chart execution in the active worksheet', () => {
  afterEach(() => vi.unstubAllGlobals());

  it.each([
    { scenario: 'a read', replies: [read, plan] },
    { scenario: 'a read and a progress-only reply', replies: [read, progress, plan] },
    { scenario: 'two parallel chart proposals', replies: [
      read, operations.map((op) => call('stage_plan', { operations: [op] })),
    ] },
    { scenario: 'a partial plan followed by a correction', replies: [
      read, call('stage_plan', { operations: operations.slice(0, 1) }), plan,
    ] },
    { scenario: 'two copies of the same chart followed by a correction', replies: [
      read, call('stage_plan', { operations: [operations[0], operations[0]] }), plan,
    ] },
  ])('returns a usable two-chart preview after $scenario', async ({ replies }) => {
    const { result, original } = await runAgent(replies);
    expect(result.statusCode).toBe(200);
    const body = result.json<SheetAgentResponse>();
    expect(body.outcome).toBe('preview');
    expect(body.operations).toMatchObject(operations);
    expect(body.diffPreview).toMatchObject({ dryRun: true, operationsApplied: 2 });
    expect(body.assistantMessage).not.toContain('我先查看');
    expect(body.steps).toContainEqual(expect.objectContaining({
      kind: 'tool_result', toolName: 'sheet_read_range', ok: true,
    }));

    // Apply the returned preview to an independent workbook, as on user confirmation.
    const copy = new Y.Doc();
    try {
      Y.applyUpdateV2(copy, original);
      applySheetOperations(copy, body.operations);
      const { charts } = new UniverYjsModel(copy).toWorkbookSnapshot();
      expect(charts).toMatchObject(operations.map(({ title, chartType, dataRange }) => ({
        sheetId: 'sheet_01', title, chartType, dataRange,
      })));
    } finally {
      copy.destroy();
    }
  });

  it('uses the requested sheet for a first-turn plan even when another tab is active', async () => {
    const noTarget = operations.map(({ sheetName: _sheetName, ...op }) => op);
    const { result, turns } = await runAgent([
      call('stage_plan', { operations: noTarget }),
    ], '帮我多做几个图表在利润表里面', '预算表');
    expect(turns).toBe(1);
    expect(result.json<SheetAgentResponse>().operations).toMatchObject(operations);
  });

  it('validates the chart count in a plain JSON reply just like a tool call', async () => {
    const { result, turns } = await runAgent([
      JSON.stringify({ operations: [operations[0]] }),
      JSON.stringify({ operations }),
    ]);
    expect(turns).toBe(2);
    expect(result.json<SheetAgentResponse>().operations).toMatchObject(operations);
  });

  it('allows a final plan even after eight consecutive read turns', async () => {
    const reads = Array.from({ length: 8 }, (_, i) =>
      call('sheet_read_range', { sheetName, range: `A1:C${i + 4}` }),
    );
    const { result, toolSets } = await runAgent([...reads, plan]);
    expect(toolSets).toHaveLength(9);
    expect(toolSets.at(-1)).toEqual(['stage_plan']);
    expect(result.statusCode).toBe(200);
    expect(result.json<SheetAgentResponse>().operations).toMatchObject(operations);
  });

  it('reports non-execution when the model keeps promising to act without staging a plan', async () => {
    const { result, turns } = await runAgent([read, progress]);
    expect(turns).toBe(3);
    const body = result.json<SheetAgentResponse>();
    expect(body).toMatchObject({ outcome: 'incomplete', operations: [], diffPreview: null });
    expect(body.assistantMessage).toContain('未修改文件');
    expect(body.assistantMessage).not.toContain('我先查看');
  });

  it.each([
    '不要新增图表，只分析利润表适合什么图表',
    '怎么做多个图表？',
    '做几个图表需要哪些数据？',
    '我想了解之前做的图表',
  ])('answers advice requests without forcing a plan: %s', async (question) => {
    const advice = '建议用柱状图对比收入和利润，用折线图展示月度趋势。';
    const { result, turns } = await runAgent([advice], question);
    expect(turns).toBe(1);
    expect(result.statusCode).toBe(200);
    expect(result.json()).toMatchObject({ outcome: 'answer', assistantMessage: advice, operations: [] });
  });
});
