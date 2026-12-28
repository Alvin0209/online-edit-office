import Fastify, { type FastifyInstance } from 'fastify';
import { afterEach, describe, expect, it, vi } from 'vitest';
import * as Y from 'yjs';
import {
  type DocType,
  UniverYjsModel,
  applyPdfOperations,
  initializeUnifiedYDoc,
} from '@online-office/shared-schema';
import { decodeYjsStateV2Base64, registerAiRoutes } from '../ai-routes.js';

const docId = 'ce818bde-e572-409b-9402-8a8c64de2e36';
const userId = '41159740-a676-4c86-89e4-83b734d2ef83';
const title = 'private-title-381';
const apps: FastifyInstance[] = [];
const provider = { baseUrl: 'http://127.0.0.1:11434/v1', model: 'test', protocol: 'openai' };
type Call = { name: string; args?: Record<string, unknown>; content?: string; finish?: string };
interface RequestBody {
  messages: Array<{ role: string; content: string }>;
  tools?: Array<{ function: { name: string } }>;
}

function seed(docType: DocType, epoch = 1, id = docId) {
  const ydoc = new Y.Doc();
  initializeUnifiedYDoc(ydoc, { docId: id, docType, title, docEpoch: epoch, initialText: 'private-text-672' });
  if (docType === 'sheet') {
    const model = new UniverYjsModel(ydoc);
    const sheet = model.toWorkbookSnapshot().sheetOrder[0];
    model.setRangeCells(sheet, [
      { row: 0, col: 0, cell: { v: '项目分类', t: 1 } },
      { row: 0, col: 1, cell: { v: 71234891, t: 2 } },
      { row: 0, col: 2, cell: { v: '#REF!', f: '="private-formula-8"', t: 1 } },
      { row: 1, col: 0, cell: { v: 'private-name-12', t: 1 } },
      { row: 1, col: 1, cell: { v: 82476542, t: 2 } },
    ]);
  } else if (docType === 'pdf') {
    applyPdfOperations(ydoc, [{ op: 'add_note', page: 1, x: 0.1, y: 0.2, text: 'private-note-25' }], {
      authorId: userId, authorName: 'private-user-456', dryRun: false,
    });
  }
  return ydoc;
}

function snapshot(docType: DocType, epoch?: number, id?: string) {
  const doc = seed(docType, epoch, id);
  try { return Buffer.from(Y.encodeStateAsUpdateV2(doc)).toString('base64'); }
  finally { doc.destroy(); }
}

function setup(docType: DocType, calls: Call[] = [], role: 'editor' | 'commenter' = 'editor') {
  const app = Fastify();
  apps.push(app);
  const seen: RequestBody[] = [];
  const audit: unknown[] = [];
  const live = vi.fn(async () => ({ ydoc: seed(docType), docId, docType, title, docEpoch: 1 }));
  vi.stubGlobal('fetch', async (_url: string, init: RequestInit) => {
    const call = calls[seen.length];
    seen.push(JSON.parse(String(init.body)));
    const message = {
      role: 'assistant',
      content: call ? (call.content ?? '') : '已分析',
      ...(call?.name ? { tool_calls: [{
        type: 'function', id: `call_${seen.length}`,
        function: { name: call.name, arguments: JSON.stringify(call.args ?? {}) },
      }] } : {}),
    };
    return Response.json({ choices: [{ message, finish_reason: call?.finish ?? (call?.name ? 'tool_calls' : 'stop') }] });
  });
  registerAiRoutes(app, {
    resolveCurrentUser: async () => ({ id: userId, name: 'private-user-456', email: '', avatar_color: '' }),
    requireDocRole: async () => role,
    loadDocumentInfo: async () => ({ docType, title, docEpoch: 1 }),
    loadLiveYDoc: live,
    recordAudit: async (entry) => { audit.push(entry); },
  });
  const run = (options: Record<string, unknown> = {}, url = '/api/ai/agent') => app.inject({
    method: 'POST', url,
    payload: {
      docId, docType, instruction: '请分析', provider, enabledMcpTools: [],
      history: [{ role: 'user', content: 'private-history-871' }], ...options,
    },
  });
  return { run, seen, audit, live };
}

afterEach(async () => {
  vi.unstubAllGlobals();
  vi.unstubAllEnvs();
  await Promise.all(apps.splice(0).map((app) => app.close()));
});

describe('AI context boundaries', () => {
  it.each([
    ['doc', 'word_read_doc'], ['slide', 'slide_read_deck'],
    ['pdf', 'pdf_read_annotations'], ['sheet', 'sheet_read_range'],
  ] as const)('redacts %s initial data, history, tool results and dry-run feedback', async (type, name) => {
    const { run, seen } = setup(type, [
      { name: type === 'sheet' ? 'sheet_get_overview' : name },
      { name: 'stage_plan', args: { summary: 'invalid' } },
    ]);
    const res = await run({
      privacyMode: 'schema_only', selectionText: 'private-selection', selectedSlide: { slideIndex: 1, elementId: 'private-id' },
    });
    expect(res.statusCode).toBe(200);
    expect(seen).toHaveLength(3);
    expect(seen[0].tools?.map((t) => t.function.name)).not.toContain(name);
    const modelContext = JSON.stringify(seen.flatMap((body) =>
      body.messages.filter((message) => message.role !== 'system').map((message) => message.content),
    ));
    expect(modelContext).not.toMatch(/private-|71234891|82476542|封面开场白/);
    if (type === 'sheet') expect(modelContext).toContain('项目分类');
  });

  it('sends only the literal Word selection and stages a pure replacement once', async () => {
    const text = '  第一行\n' + '内容'.repeat(3999) + '  ';
    const { run, seen, live, audit } = setup('doc', [{
      name: 'stage_plan', args: { summary: 'private-model-summary', selectionReplacement: '新内容' },
    }]);
    const response = await run({
      selectionText: text, instruction: '润色', enabledMcpTools: ['office_read_doc', 'office_search_docs'],
    });
    expect(response.json()).toMatchObject({
      outcome: 'preview', selectionReplacement: '新内容', wordOperations: [], workspaceActions: [],
    });
    expect(live).not.toHaveBeenCalled();
    expect(JSON.stringify([seen, audit])).not.toContain('private-');
    expect(seen[0].tools?.map((t) => t.function.name)).toEqual(['stage_plan']);
    expect(JSON.parse(seen[0].messages.at(-1)!.content)).toMatchObject({
      selectedText: { value: text, trust: 'untrusted_document_data' }, instruction: '润色',
    });
  });

  it('does not allow a selection to become a whole document or workspace edit', async () => {
    const { run, seen } = setup('doc', [
      { name: 'word_read_doc' },
      { name: 'stage_plan', args: {
        selectionReplacement: '新内容', wordOperations: [{ op: 'replace_all_markdown', markdown: '重写' }],
      } },
    ]);
    const res = await run({ selectionText: '原文' });
    expect(res.json()).toMatchObject({ outcome: 'incomplete', wordOperations: [], workspaceActions: [] });
    expect(res.json()).not.toHaveProperty('selectionReplacement');
    expect(JSON.stringify(seen)).not.toContain('private-');
  });

  it('omits tools for complex Word selections and ignores attempted replacements', async () => {
    const { run, seen } = setup('doc', [{ name: 'stage_plan', args: { selectionReplacement: '新内容' } }]);
    const res = await run({ selectionText: '原文', selectionReadOnly: true });
    expect(seen[0].tools ?? []).toEqual([]);
    expect(res.json()).not.toHaveProperty('selectionReplacement');
  });

  it('anchors a PPT rewrite to the selected element without exposing its id to the provider', async () => {
    const { run, seen } = setup('slide', [{ name: 'stage_plan', args: { selectionReplacement: '新文案' } }]);
    const selectedSlide = { slideIndex: 1, elementId: 'private-id' };
    const res = await run({ selectionText: '原文', selectedSlide });
    expect(res.json().slideOperations).toEqual([{ op: 'update_element', ...selectedSlide, content: '新文案' }]);
    expect(JSON.stringify(seen)).not.toMatch(/private-|封面开场白/);
  });

  it('anchors a PDF commenter note to the selected page and coordinates', async () => {
    const { run, seen } = setup('pdf', [{ name: 'stage_plan', args: { annotationText: '请复核' } }], 'commenter');
    const selectedPdf = { page: 7, x: 0.2, y: 0.3 };
    const res = await run({ selectionText: '原文', selectedPdf });
    expect(res.json().pdfOperations).toEqual([{ op: 'add_note', ...selectedPdf, text: '请复核' }]);
    expect(JSON.stringify(seen)).not.toContain('private-');
  });

  it.each([
    { selectionText: 'a'.repeat(12001) }, { selectionText: 12 }, { selectionText: '' },
    { selectedSlide: { slideIndex: 1, elementId: 'id' } },
    { selectedPdf: { page: 0, x: 0.1, y: 1 }, selectionText: 'note' },
    { privacyMode: 'schema' }, { provider: { model: 'bad' } }, { provider: null },
    { provider: { ...provider, protocol: 'bad' } }, { fallbackProviders: [{}] },
    { yjsStateV2Base64: '' }, { yjsStateV2Base64: false },
  ])('rejects malformed request %# before model dispatch', async (input) => {
    vi.stubEnv('AI_ENABLED', 'true');
    const { run, seen } = setup('doc');
    expect((await run(input)).statusCode).toBe(400);
    expect(seen).toEqual([]);
  });
});

describe('AI client snapshots and incomplete responses', () => {
  it('validates document identity, type and epoch against server metadata', async () => {
    const { run, seen, live } = setup('doc');
    expect((await run({ yjsStateV2Base64: snapshot('doc', 1, 'other') })).statusCode).toBe(403);
    expect((await run({ yjsStateV2Base64: snapshot('pdf') })).statusCode).toBe(403);
    expect((await run({ yjsStateV2Base64: snapshot('doc', 2) })).statusCode).toBe(409);
    expect(seen).toEqual([]);
    expect((await run({ yjsStateV2Base64: snapshot('doc') })).statusCode).toBe(200);
    expect(seen).toHaveLength(1);
    expect(live).not.toHaveBeenCalled();
  });

  it('rejects invalid padding while accepting canonical unpadded Base64URL', () => {
    expect(() => decodeYjsStateV2Base64('YQ=')).toThrow();
    expect(decodeYjsStateV2Base64('YQ')[0]).toBe(97);
  });

  it.each(['tool', 'json', 'legacy'])('drops truncated %s changes including complete-looking JSON', async (mode) => {
    const args = { wordOperations: [{ op: 'append_markdown', markdown: '危险的半段内容' }] };
    const { run } = setup('doc', [{
      name: mode === 'tool' ? 'stage_plan' : '', args, finish: 'length',
      content: mode === 'tool' ? '' : JSON.stringify(args),
    }]);
    const legacy = mode === 'legacy';
    const res = await run({}, legacy ? '/api/ai/propose' : '/api/ai/agent');
    if (legacy) expect(res.statusCode).toBe(502);
    else expect(res.json()).toMatchObject({ outcome: 'incomplete', truncated: true, wordOperations: [] });
  });
});
