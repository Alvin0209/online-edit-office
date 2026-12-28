import http from 'node:http';
import Fastify from 'fastify';
import { afterEach, describe, expect, it, vi } from 'vitest';
import * as Y from 'yjs';
import { initializeUnifiedYDoc } from '@online-office/shared-schema';
import {
  AI_PROVIDER_PRESETS,
  decodeYjsStateV2Base64,
  registerAiRoutes,
  resolveModelCapabilities,
  type SheetAgentResponse,
} from '../ai-routes.js';
import {
  callLlmWithRetryAndFallback,
  callLlmWithTools,
  normalizeAnthropicMessages,
  normalizeBaseUrl,
  sanitizeGeminiSchema,
} from '../llm/client.js';
import { LlmError } from '../llm/types.js';

const TEST_USER = {
  id: '11111111-1111-4111-8111-111111111111',
  email: 'ai-test@local.dev',
  name: '测试用户',
  avatar_color: '#2563EB',
};

const DOC_ID = 'cccc0000-0000-4000-8000-000000000001';

function makeDoc(docType: 'sheet' | 'doc' | 'slide' | 'pdf') {
  const ydoc = new Y.Doc();
  initializeUnifiedYDoc(ydoc, { docId: DOC_ID, docType, title: '测试文档' });
  return {
    ydoc,
    docId: DOC_ID,
    docType,
    docEpoch: 1,
    title: '测试文档',
  };
}

function makeSseResponse(chunks: string[], status = 200): Response {
  const encoder = new TextEncoder();
  const stream = new ReadableStream<Uint8Array>({
    start(controller) {
      for (const ch of chunks) {
        controller.enqueue(encoder.encode(ch));
      }
      controller.close();
    },
  });
  return new Response(stream, {
    status,
    headers: { 'Content-Type': 'text/event-stream; charset=utf-8' },
  });
}

function buildApp(docType: 'sheet' | 'doc' | 'slide' | 'pdf' = 'sheet') {
  const app = Fastify();
  registerAiRoutes(app, {
    resolveCurrentUser: async () => TEST_USER,
    requireDocRole: async () => 'owner',
    loadLiveYDoc: async () => makeDoc(docType),
  });
  return app;
}

describe('Multi-Provider BYOK LLM Engine', () => {
  afterEach(() => {
    vi.unstubAllGlobals();
    delete process.env.AI_LOCAL_ONLY;
  });

  // --------------------------------------------------------------------------
  // 1. Presets & Capabilities
  // --------------------------------------------------------------------------
  it('ships all 14 canonical presets with model metadata and resolves model capabilities accurately', () => {
    const ids = AI_PROVIDER_PRESETS.map((p) => p.id);
    expect(ids).toEqual([
      'deepseek',
      'openai',
      'anthropic',
      'gemini',
      'qwen',
      'zhipu',
      'kimi',
      'openrouter',
      'siliconflow',
      'groq',
      'azure',
      'ollama',
      'lmstudio',
      'custom',
    ]);
    for (const preset of AI_PROVIDER_PRESETS) {
      expect(preset.recommendedModels.length).toBeGreaterThan(0);
      expect(preset.hint.length).toBeGreaterThan(0);
    }

    const o3Caps = resolveModelCapabilities('openai', 'https://api.openai.com/v1', 'o3');
    expect(o3Caps).toMatchObject({
      isReasoningModel: true,
      supportsReasoningEffort: true,
      useMaxCompletionTokens: true,
      omitTemperature: true,
      systemRole: 'developer',
      minTestTokens: 256,
    });
    expect(o3Caps.inputPricePerMTok).toBeGreaterThan(0);

    const gpt5Caps = resolveModelCapabilities('openai', 'https://api.openai.com/v1', 'gpt-5-mini');
    expect(gpt5Caps).toMatchObject({
      isReasoningModel: true,
      useMaxCompletionTokens: true,
      omitTemperature: true,
      systemRole: 'developer',
      minTestTokens: 256,
    });

    const dsR1 = resolveModelCapabilities('openai', 'https://api.deepseek.com/v1', 'deepseek-reasoner');
    expect(dsR1.isReasoningModel).toBe(true);
    expect(dsR1.omitTemperature).toBe(true);
    expect(dsR1.useMaxCompletionTokens).toBe(false);

    const qwen3 = resolveModelCapabilities('openai', 'http://127.0.0.1:11434/v1', 'qwen3:14b');
    expect(qwen3.isReasoningModel).toBe(true);
    expect(qwen3.inputPricePerMTok).toBeUndefined(); // local models have no USD billing estimate

    const kimiThinking = resolveModelCapabilities('openai', 'https://api.moonshot.cn/v1', 'kimi-k2-thinking');
    expect(kimiThinking.isReasoningModel).toBe(true);

    const claude4 = resolveModelCapabilities('anthropic', 'https://api.anthropic.com/v1', 'claude-sonnet-4-20250514');
    expect(claude4.supportsAnthropicThinking).toBe(true);
    expect(claude4.supportsPromptCache).toBe(true);

    const gem25 = resolveModelCapabilities('gemini', 'https://generativelanguage.googleapis.com/v1beta', 'gemini-2.5-pro');
    expect(gem25.supportsGeminiThinking).toBe(true);
    expect(gem25.minTestTokens).toBe(256);
  });

  // --------------------------------------------------------------------------
  // 2. Smart URL Normalization & SSRF Metadata Guard
  // --------------------------------------------------------------------------
  it('normalizes bare roots, Gemini /openai paths, Azure query params, and blocks cloud IMDS SSRF', async () => {
    expect(normalizeBaseUrl('openai', 'http://127.0.0.1:11434').toString()).toBe('http://127.0.0.1:11434/v1');
    expect(normalizeBaseUrl('openai', 'https://api.openai.com').toString()).toBe('https://api.openai.com/v1');
    expect(normalizeBaseUrl('openai', 'https://openrouter.ai').toString()).toBe('https://openrouter.ai/api/v1');
    expect(normalizeBaseUrl('anthropic', 'https://api.anthropic.com').toString()).toBe('https://api.anthropic.com/v1');
    expect(
      normalizeBaseUrl('gemini', 'https://generativelanguage.googleapis.com/v1beta/openai').toString(),
    ).toBe('https://generativelanguage.googleapis.com/v1beta');
    expect(
      normalizeBaseUrl('gemini', 'https://generativelanguage.googleapis.com').toString(),
    ).toBe('https://generativelanguage.googleapis.com/v1beta');
    expect(
      normalizeBaseUrl(
        'azure',
        'https://myres.openai.azure.com/openai/deployments/gpt4o?api-version=2025-01-01-preview',
      ).searchParams.get('api-version'),
    ).toBe('2025-01-01-preview');

    // SSRF metadata hosts MUST always be blocked with 403 (even when AI_LOCAL_ONLY is unset)
    const blockedUrls = [
      'http://169.254.169.254/latest/meta-data',
      'http://169.254.170.2/v1',
      'http://metadata.google.internal/computeMetadata/v1',
      'http://metadata.goog/v1',
      'http://[fe80::1]/v1',
      'http://[::ffff:169.254.169.254]/v1',
      'http://100.100.100.200/latest',
    ];
    const app = buildApp('sheet');
    try {
      for (const badUrl of blockedUrls) {
        const res = await app.inject({
          method: 'POST',
          url: '/api/ai/test-connection',
          payload: {
            provider: { protocol: 'openai', baseUrl: badUrl, model: 'test' },
          },
        });
        expect(res.statusCode).toBe(403);
      }

      // Fallback providers cannot bypass SSRF guard either
      const fbBlocked = await app.inject({
        method: 'POST',
        url: '/api/ai/agent',
        payload: {
          docId: DOC_ID,
          docType: 'sheet',
          instruction: '你好',
          provider: { protocol: 'openai', baseUrl: 'http://127.0.0.1:11434/v1', model: 'qwen2.5:7b' },
          fallbackProviders: [
            { protocol: 'openai', baseUrl: 'http://169.254.169.254/v1', model: 'imds' },
          ],
        },
      });
      expect(fbBlocked.statusCode).toBe(403);
    } finally {
      await app.close();
    }
  });

  it('rejects malformed or oversized client Yjs snapshots before allocating model work', async () => {
    const app = buildApp('sheet');
    try {
      const common = {
        docId: DOC_ID,
        docType: 'sheet' as const,
        instruction: '分析当前表格',
        provider: { protocol: 'openai' as const, baseUrl: 'http://127.0.0.1:11434/v1', model: 'qwen2.5:7b' },
      };

      const malformed = await app.inject({
        method: 'POST',
        url: '/api/ai/agent',
        payload: { ...common, yjsStateV2Base64: 'not base64!!!' },
      });
      expect(malformed.statusCode).toBe(400);
      expect(malformed.json().message).toContain('Base64');

      expect(() => decodeYjsStateV2Base64('A'.repeat(45_000_000))).toThrowError(/过大/);

      const corrupt = await app.inject({
        method: 'POST',
        url: '/api/ai/agent',
        payload: { ...common, yjsStateV2Base64: Buffer.from([1, 2, 3]).toString('base64') },
      });
      expect(corrupt.statusCode).toBe(400);
      expect(corrupt.json().message).toContain('Yjs');
    } finally {
      await app.close();
    }
  });

  // --------------------------------------------------------------------------
  // 3. OpenAI o3 / gpt-5 Parameters, Custom Headers & Test Connection
  // --------------------------------------------------------------------------
  it('sends max_completion_tokens, developer role, reasoning_effort and omits temperature for OpenAI o3/gpt-5', async () => {
    const captured: Array<{ url: string; headers: Record<string, string>; body: Record<string, unknown> }> = [];
    vi.stubGlobal('fetch', async (url: string, init: RequestInit) => {
      captured.push({
        url,
        headers: init.headers as Record<string, string>,
        body: JSON.parse(String(init.body)),
      });
      return Response.json({
        choices: [{ message: { role: 'assistant', content: 'OK' } }],
        usage: {
          prompt_tokens: 120,
          completion_tokens: 40,
          prompt_tokens_details: { cached_tokens: 60 },
          completion_tokens_details: { reasoning_tokens: 25 },
        },
      });
    });

    const app = buildApp('doc');
    try {
      // Test connection on o3 -> max_completion_tokens: 256, no temperature, returns capabilities & usage
      const ping = await app.inject({
        method: 'POST',
        url: '/api/ai/test-connection',
        payload: {
          provider: {
            protocol: 'openai',
            baseUrl: 'https://api.openai.com',
            model: 'o3',
            apiKey: 'sk-o3',
          },
        },
      });
      expect(ping.statusCode).toBe(200);
      expect(captured[0].url).toBe('https://api.openai.com/v1/chat/completions');
      expect(captured[0].body.max_completion_tokens).toBe(256);
      expect(captured[0].body.max_tokens).toBeUndefined();
      expect(captured[0].body.temperature).toBeUndefined();
      expect(ping.json().capabilities.isReasoningModel).toBe(true);
      expect(ping.json().usage.reasoningTokens).toBe(25);

      // Agent run on gpt-5 with reasoningEffort + customHeaders (forbidden headers stripped)
      const res = await app.inject({
        method: 'POST',
        url: '/api/ai/agent',
        payload: {
          docId: DOC_ID,
          docType: 'doc',
          instruction: '简要总结',
          enabledMcpTools: [],
          provider: {
            protocol: 'openai',
            baseUrl: 'https://api.openai.com/v1',
            model: 'gpt-5',
            apiKey: 'sk-gpt5',
            reasoningEffort: 'high',
            customHeaders: {
              'X-Title': 'Online Office',
              Host: 'evil.com',
              Cookie: 'secret=1',
            },
          },
        },
      });
      expect(res.statusCode).toBe(200);
      const req2 = captured[1];
      const msgs = req2.body.messages as Array<{ role: string }>;
      expect(msgs[0].role).toBe('developer');
      expect(req2.body.reasoning_effort).toBe('high');
      expect(req2.body.temperature).toBeUndefined();
      expect(req2.headers['X-Title']).toBe('Online Office');
      expect(req2.headers.Host).toBeUndefined();
      expect(req2.headers.Cookie).toBeUndefined();
    } finally {
      await app.close();
    }
  });

  // --------------------------------------------------------------------------
  // 4. OpenAI Responses API (/responses) Streaming
  // --------------------------------------------------------------------------
  it('supports OpenAI Responses API (/responses) streaming reasoning, text, tool calls and usage', async () => {
    let seenUrl = '';
    let seenBody: Record<string, unknown> = {};
    vi.stubGlobal('fetch', async (url: string, init: RequestInit) => {
      seenUrl = url;
      seenBody = JSON.parse(String(init.body));
      return makeSseResponse([
        'event: response.reasoning_summary_text.delta\ndata: {"type":"response.reasoning_summary_text.delta","delta":"先分析结构"}\n\n',
        'event: response.output_text.delta\ndata: {"type":"response.output_text.delta","delta":"已完成分析。"}\n\n',
        'event: response.output_item.added\ndata: {"type":"response.output_item.added","item":{"id":"item_1","call_id":"call_r1","type":"function_call","name":"word_read_doc"}}\n\n',
        'event: response.function_call_arguments.delta\ndata: {"type":"response.function_call_arguments.delta","item_id":"item_1","delta":"{}"}\n\n',
        'event: response.completed\ndata: {"type":"response.completed","response":{"status":"completed","usage":{"input_tokens":300,"output_tokens":90,"input_tokens_details":{"cached_tokens":150},"output_tokens_details":{"reasoning_tokens":30}}}}\n\n',
      ]);
    });

    const reasoningChunks: string[] = [];
    const textChunks: string[] = [];
    const turn = await callLlmWithTools({
      provider: {
        protocol: 'openai-responses',
        baseUrl: 'https://api.openai.com',
        model: 'gpt-5',
        apiKey: 'sk-resp',
        reasoningEffort: 'medium',
      },
      messages: [
        { role: 'system', content: 'sys' },
        { role: 'user', content: '读文档' },
      ],
      tools: [{ name: 'word_read_doc', description: 'read', parameters: { type: 'object', properties: {} } }],
      timeoutMs: 10_000,
      stream: true,
      callbacks: {
        onReasoningDelta: (d) => reasoningChunks.push(d),
        onTextDelta: (d) => textChunks.push(d),
      },
    });

    expect(seenUrl).toBe('https://api.openai.com/v1/responses');
    expect(seenBody.instructions).toBe('sys');
    expect(seenBody.reasoning).toEqual({ effort: 'medium', summary: 'auto' });
    expect(reasoningChunks.join('')).toBe('先分析结构');
    expect(textChunks.join('')).toBe('已完成分析。');
    expect(turn.toolCalls).toEqual([{ id: 'call_r1', name: 'word_read_doc', arguments: {} }]);
    expect(turn.usage).toMatchObject({ inputTokens: 300, outputTokens: 90, cachedInputTokens: 150, reasoningTokens: 30 });
  });

  // --------------------------------------------------------------------------
  // 5. DeepSeek Reasoner Multi-Turn reasoning_content & Non-Null Content
  // --------------------------------------------------------------------------
  it('preserves DeepSeek Reasoner reasoning_content across multi-turn tool calls and uses empty string instead of null content', async () => {
    const bodies: Array<Record<string, unknown>> = [];
    vi.stubGlobal('fetch', async (_url: string, init: RequestInit) => {
      const body = JSON.parse(String(init.body)) as Record<string, unknown>;
      bodies.push(body);
      if (bodies.length === 1) {
        return Response.json({
          choices: [{
            message: {
              role: 'assistant',
              content: '',
              reasoning_content: '第一步需要读取 Word 正文再给建议',
              tool_calls: [{
                id: 'ds_tc_1',
                type: 'function',
                function: { name: 'word_read_doc', arguments: '{}' },
              }],
            },
          }],
          usage: { prompt_tokens: 500, completion_tokens: 100, prompt_cache_hit_tokens: 200 },
        });
      }
      return Response.json({
        choices: [{
          message: {
            role: 'assistant',
            reasoning_content: '正文已读取，给出最终回复',
            content: '文档结构清晰。',
          },
        }],
        usage: { prompt_tokens: 700, completion_tokens: 80, prompt_cache_hit_tokens: 500 },
      });
    });

    const app = buildApp('doc');
    try {
      const res = await app.inject({
        method: 'POST',
        url: '/api/ai/agent',
        payload: {
          docId: DOC_ID,
          docType: 'doc',
          instruction: '帮我看看这份文档',
          enabledMcpTools: [],
          provider: {
            protocol: 'openai',
            baseUrl: 'https://api.deepseek.com/v1',
            model: 'deepseek-reasoner',
            apiKey: 'sk-ds',
          },
        },
      });
      expect(res.statusCode).toBe(200);
      const data = res.json<SheetAgentResponse>();
      expect(data.outcome).toBe('answer');
      expect(data.reasoning).toContain('第一步需要读取 Word 正文再给建议');
      expect(data.usage?.cachedInputTokens).toBe(700);

      // Verify Turn 2 preserved reasoning_content AND sent content: '' (never null!)
      const turn2Msgs = bodies[1].messages as Array<Record<string, unknown>>;
      const assistantTurn1 = turn2Msgs.find((m) => m.role === 'assistant');
      expect(assistantTurn1?.reasoning_content).toBe('第一步需要读取 Word 正文再给建议');
      expect(assistantTurn1?.content).toBe('');
      expect(assistantTurn1?.content).not.toBeNull();
    } finally {
      await app.close();
    }
  });

  // --------------------------------------------------------------------------
  // 6. Azure OpenAI URL + api-key Header + api-version Query Param
  // --------------------------------------------------------------------------
  it('sends Azure api-key header and preserves/appends ?api-version=', async () => {
    let seenUrl = '';
    let seenHeaders: Record<string, string> = {};
    vi.stubGlobal('fetch', async (url: string, init: RequestInit) => {
      seenUrl = url;
      seenHeaders = init.headers as Record<string, string>;
      return Response.json({ choices: [{ message: { role: 'assistant', content: 'Azure OK' } }] });
    });

    const res = await callLlmWithTools({
      provider: {
        protocol: 'azure',
        baseUrl: 'https://contoso.openai.azure.com/openai/deployments/gpt4o',
        model: 'gpt-4o',
        apiKey: 'az-secret-key',
        apiVersion: '2025-01-01-preview',
      },
      messages: [{ role: 'user', content: 'hi' }],
      tools: [],
      timeoutMs: 10_000,
    });

    expect(res.text).toBe('Azure OK');
    expect(seenUrl).toBe(
      'https://contoso.openai.azure.com/openai/deployments/gpt4o/chat/completions?api-version=2025-01-01-preview',
    );
    expect(seenHeaders['api-key']).toBe('az-secret-key');
    expect(seenHeaders.Authorization).toBeUndefined();
  });

  // --------------------------------------------------------------------------
  // 7. Anthropic Messages: Prompt Cache, Role Alternation, Thinking + Signature
  // --------------------------------------------------------------------------
  it('implements Anthropic prompt caching, strict role alternation, and extended thinking block preservation', async () => {
    // Unit-check role alternation normalizer
    const normalized = normalizeAnthropicMessages([
      { role: 'assistant', content: 'orphan' },
      { role: 'user', content: 'u1' },
      { role: 'user', content: 'u2' },
      {
        role: 'assistant',
        content: '',
        thinkingBlocks: [{ type: 'thinking', thinking: 'hmm', signature: 'sig_abc' }],
        toolCalls: [{ id: 'tc1', name: 'word_read_doc', arguments: {} }],
      },
      { role: 'tool', toolCallId: 'tc1', name: 'word_read_doc', content: '{"text":"hi"}' },
      { role: 'user', content: 'follow up' },
    ]);
    // Starts with user, consecutive user messages merged, no empty text blocks
    expect(normalized[0].role).toBe('user');
    for (let i = 1; i < normalized.length; i++) {
      expect(normalized[i].role).not.toBe(normalized[i - 1].role);
    }

    const bodies: Array<Record<string, unknown>> = [];
    vi.stubGlobal('fetch', async (_url: string, init: RequestInit) => {
      const body = JSON.parse(String(init.body)) as Record<string, unknown>;
      bodies.push(body);
      if (bodies.length === 1) {
        return Response.json({
          stop_reason: 'tool_use',
          content: [
            { type: 'thinking', thinking: '先检查文档内容', signature: 'sig_claude_1' },
            { type: 'tool_use', id: 'toolu_1', name: 'word_read_doc', input: {} },
          ],
          usage: { input_tokens: 100, cache_read_input_tokens: 900, output_tokens: 150 },
        });
      }
      return Response.json({
        stop_reason: 'end_turn',
        content: [{ type: 'text', text: '审阅完成，暂无异常。' }],
        usage: { input_tokens: 50, cache_read_input_tokens: 1050, output_tokens: 60 },
      });
    });

    const app = buildApp('doc');
    try {
      const res = await app.inject({
        method: 'POST',
        url: '/api/ai/agent',
        payload: {
          docId: DOC_ID,
          docType: 'doc',
          instruction: '审阅这份文档',
          enabledMcpTools: [],
          provider: {
            protocol: 'anthropic',
            baseUrl: 'https://api.anthropic.com',
            model: 'claude-sonnet-4-20250514',
            apiKey: 'sk-ant-test',
            reasoningEffort: 'medium',
          },
        },
      });
      expect(res.statusCode).toBe(200);
      const b1 = bodies[0];
      // Prompt cache on system and last tool
      expect((b1.system as Array<Record<string, unknown>>)[0].cache_control).toEqual({ type: 'ephemeral' });
      const b1Tools = b1.tools as Array<Record<string, unknown>>;
      expect(b1Tools[b1Tools.length - 1].cache_control).toEqual({ type: 'ephemeral' });
      // Extended thinking enabled, temperature omitted, max_tokens >= 8192
      expect(b1.thinking).toEqual({ type: 'enabled', budget_tokens: 4096 });
      expect(b1.temperature).toBeUndefined();
      expect(Number(b1.max_tokens)).toBeGreaterThanOrEqual(8192);

      // Turn 2 echoes thinking + signature verbatim
      const b2Msgs = bodies[1].messages as Array<{ role: string; content: Array<Record<string, unknown>> }>;
      const assistantMsg = b2Msgs.find((m) => m.role === 'assistant');
      expect(assistantMsg?.content[0]).toEqual({
        type: 'thinking',
        thinking: '先检查文档内容',
        signature: 'sig_claude_1',
      });
      expect(res.json<SheetAgentResponse>().usage?.cachedInputTokens).toBe(1950);
    } finally {
      await app.close();
    }
  });

  // --------------------------------------------------------------------------
  // 8. Gemini Native: Schema Sanitization, x-goog-api-key, thought & thoughtSignature
  // --------------------------------------------------------------------------
  it('sanitizes Gemini tool schemas, uses x-goog-api-key header, separates thought parts, and round-trips thoughtSignature', async () => {
    const cleaned = sanitizeGeminiSchema({
      $schema: 'http://json-schema.org/draft-07/schema#',
      type: 'object',
      additionalProperties: false,
      properties: {
        emptyObj: { type: 'object', properties: {} },
        ops: { type: 'array', items: { type: 'object' }, default: [] },
      },
    });
    expect(cleaned?.$schema).toBeUndefined();
    expect(cleaned?.additionalProperties).toBeUndefined();
    const opsSchema = (cleaned?.properties as Record<string, Record<string, unknown>>).ops;
    expect((opsSchema.items as Record<string, unknown>).properties).toBeDefined();

    const seenReqs: Array<{ url: string; headers: Record<string, string>; body: Record<string, unknown> }> = [];
    vi.stubGlobal('fetch', async (url: string, init: RequestInit) => {
      seenReqs.push({
        url,
        headers: init.headers as Record<string, string>,
        body: JSON.parse(String(init.body)),
      });
      if (seenReqs.length === 1) {
        return Response.json({
          candidates: [{
            finishReason: 'STOP',
            content: {
              parts: [
                { thought: true, text: '先调用 word_read_doc 获取全文' },
                { functionCall: { name: 'word_read_doc', args: {} }, thoughtSignature: 'gem_sig_xyz' },
              ],
            },
          }],
          usageMetadata: { promptTokenCount: 400, candidatesTokenCount: 20, thoughtsTokenCount: 80 },
        });
      }
      return Response.json({
        candidates: [{
          finishReason: 'MAX_TOKENS',
          content: {
            parts: [
              { thought: true, text: '总结要点' },
              { text: '这是最终总结回答。' },
            ],
          },
        }],
        usageMetadata: { promptTokenCount: 500, candidatesTokenCount: 60, thoughtsTokenCount: 40 },
      });
    });

    const app = buildApp('doc');
    try {
      const res = await app.inject({
        method: 'POST',
        url: '/api/ai/agent',
        payload: {
          docId: DOC_ID,
          docType: 'doc',
          instruction: '总结文档',
          enabledMcpTools: [],
          provider: {
            protocol: 'gemini',
            baseUrl: 'https://generativelanguage.googleapis.com/v1beta/openai',
            model: 'gemini-2.5-flash',
            apiKey: 'AIza-secret-test',
          },
        },
      });
      expect(res.statusCode).toBe(200);
      const data = res.json<SheetAgentResponse>();

      // Security: key NEVER in URL, strictly in x-goog-api-key header, /openai stripped
      expect(seenReqs[0].url).not.toContain('AIza-secret-test');
      expect(seenReqs[0].url).not.toContain('?key=');
      expect(seenReqs[0].url).toBe(
        'https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent',
      );
      expect(seenReqs[0].headers['x-goog-api-key']).toBe('AIza-secret-test');

      // 0-arg tool `word_read_doc` has NO empty `parameters.properties: {}`
      const decls = ((seenReqs[0].body.tools as Array<{ functionDeclarations: Array<Record<string, unknown>> }>)[0])
        .functionDeclarations;
      const readTool = decls.find((d) => d.name === 'word_read_doc');
      expect(readTool?.parameters).toBeUndefined();

      // Turn 2 echoes thoughtSignature verbatim on model functionCall part
      const turn2Contents = seenReqs[1].body.contents as Array<{ role: string; parts: Array<Record<string, unknown>> }>;
      const modelPart = turn2Contents.find((c) => c.role === 'model')?.parts.find((p) => 'functionCall' in p);
      expect(modelPart?.thoughtSignature).toBe('gem_sig_xyz');

      // Thought text isolated into reasoning, NOT leaked into assistantMessage, MAX_TOKENS flagged truncated
      expect(data.assistantMessage).toBe('这是最终总结回答。');
      expect(data.assistantMessage).not.toContain('先调用 word_read_doc');
      expect(data.reasoning).toContain('先调用 word_read_doc');
      expect(data.truncated).toBe(true);
    } finally {
      await app.close();
    }
  });

  // --------------------------------------------------------------------------
  // 9. Upstream SSE Streaming (reasoning/token/usage) + stream_options Auto-Strip
  // --------------------------------------------------------------------------
  it('streams real-time SSE reasoning/token/usage events and auto-strips unsupported stream_options', async () => {
    let attempts = 0;
    const seenBodies: Array<Record<string, unknown>> = [];
    vi.stubGlobal('fetch', async (_url: string, init: RequestInit) => {
      attempts++;
      const body = JSON.parse(String(init.body)) as Record<string, unknown>;
      seenBodies.push(body);
      if (attempts === 1) {
        return new Response(JSON.stringify({ error: { message: 'Unknown parameter: stream_options' } }), {
          status: 400,
          headers: { 'Content-Type': 'application/json' },
        });
      }
      return makeSseResponse([
        'data: {"choices":[{"delta":{"reasoning_content":"思考中..."}}]}\n\n',
        'data: {"choices":[{"delta":{"content":"你好，"}}]}\n\n',
        'data: {"choices":[{"delta":{"content":"文档正常。"},"finish_reason":"stop"}]}\n\n',
        'data: {"choices":[],"usage":{"prompt_tokens":120,"completion_tokens":35}}\n\n',
        'data: [DONE]\n\n',
      ]);
    });

    const app = buildApp('doc');
    try {
      const res = await app.inject({
        method: 'POST',
        url: '/api/ai/agent',
        payload: {
          docId: DOC_ID,
          docType: 'doc',
          instruction: '打个招呼',
          enabledMcpTools: [],
          stream: true,
          provider: {
            protocol: 'openai',
            baseUrl: 'http://127.0.0.1:11434/v1',
            model: 'deepseek-reasoner',
          },
        },
      });
      expect(res.statusCode).toBe(200);
      expect(attempts).toBe(2);
      expect(seenBodies[0].stream_options).toEqual({ include_usage: true });
      expect(seenBodies[1].stream_options).toBeUndefined();

      const sseBody = res.body;
      expect(sseBody).toContain('event: reasoning');
      expect(sseBody).toContain('思考中...');
      expect(sseBody).toContain('event: token');
      expect(sseBody).toContain('你好，');
      expect(sseBody).toContain('event: usage');
      expect(sseBody).toContain('event: result');
      expect(sseBody).toContain('event: done');
    } finally {
      await app.close();
    }
  });

  // --------------------------------------------------------------------------
  // 10. True Client-Abort Cancellation Propagates to Upstream Fetch
  // --------------------------------------------------------------------------
  it('aborts upstream LLM fetch immediately when the SSE client disconnects', async () => {
    // Only the upstream transport is mocked. Exercise the actual Fastify socket.
    const clientFetch = globalThis.fetch;
    let upstreamAborted = false;
    let resolveUpstreamStarted!: () => void;
    const upstreamStarted = new Promise<void>((r) => { resolveUpstreamStarted = r; });
    let resolveUpstreamAborted!: () => void;
    const upstreamAbortedPromise = new Promise<void>((r) => { resolveUpstreamAborted = r; });

    vi.stubGlobal('fetch', (url: string, init: RequestInit) => {
      expect(url).toBe('http://127.0.0.1:11434/v1/chat/completions');
      resolveUpstreamStarted();
      return new Promise<Response>((_resolve, reject) => {
        init.signal?.addEventListener('abort', () => {
          upstreamAborted = true;
          resolveUpstreamAborted();
          reject(new DOMException('Aborted', 'AbortError'));
        });
      });
    });

    const app = buildApp('doc');
    await app.listen({ port: 0, host: '127.0.0.1' });
    const addr = app.server.address();
    const port = typeof addr === 'object' && addr ? addr.port : 0;

    try {
      const clientAbort = new AbortController();
      const reqPromise = clientFetch(`http://127.0.0.1:${port}/api/ai/agent`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          docId: DOC_ID,
          docType: 'doc',
          instruction: '长耗时任务',
          enabledMcpTools: [],
          stream: true,
          provider: { protocol: 'openai', baseUrl: 'http://127.0.0.1:11434/v1', model: 'qwen2.5:14b' },
        }),
        signal: clientAbort.signal,
      }).catch(() => undefined);

      await upstreamStarted;
      clientAbort.abort();
      await Promise.race([
        upstreamAbortedPromise,
        new Promise((_, reject) => setTimeout(() => reject(new Error('Upstream fetch was not aborted')), 3000)),
      ]);
      await reqPromise;
      expect(upstreamAborted).toBe(true);
    } finally {
      await app.close();
    }
  });

  // --------------------------------------------------------------------------
  // 11. 429 Retry-After Backoff & 503 Provider Fallback Failover
  // --------------------------------------------------------------------------
  it('retries HTTP 429 honoring Retry-After and fails over to fallback provider on HTTP 503', async () => {
    let primaryHits = 0;
    let fallbackHits = 0;
    vi.stubGlobal('fetch', async (url: string) => {
      if (url.includes('primary.local')) {
        primaryHits++;
        if (primaryHits === 1) {
          return new Response(JSON.stringify({ error: { message: 'Rate limited' } }), {
            status: 429,
            headers: { 'Retry-After': '0', 'Content-Type': 'application/json' },
          });
        }
        return new Response('Service Unavailable', { status: 503 });
      }
      fallbackHits++;
      return Response.json({
        choices: [{ message: { role: 'assistant', content: '备用模型已接管完成回答。' } }],
      });
    });

    const retries: number[] = [];
    const fallbacks: string[] = [];
    const out = await callLlmWithRetryAndFallback({
      providers: [
        { protocol: 'openai', baseUrl: 'http://primary.local/v1', model: 'primary-model', apiKey: 'k1' },
        { protocol: 'openai', baseUrl: 'http://backup.local/v1', model: 'backup-model', apiKey: 'k2' },
      ],
      messages: [{ role: 'user', content: 'hello' }],
      tools: [],
      timeoutMs: 10_000,
      maxRetries: 1,
      baseRetryDelayMs: 10,
      onRetry: ({ attempt }) => retries.push(attempt),
      onFallback: ({ from, to }) => fallbacks.push(`${from.model}->${to.model}`),
    });

    expect(primaryHits).toBe(2); // initial 429 + 1 retry -> 503
    expect(fallbackHits).toBe(1);
    expect(retries).toEqual([1]);
    expect(fallbacks).toEqual(['primary-model->backup-model']);
    expect(out.fallbackUsed).toBe(true);
    expect(out.usedProvider.model).toBe('backup-model');
    expect(out.result.text).toBe('备用模型已接管完成回答。');
  });

  // --------------------------------------------------------------------------
  // 12. Non-Tool-Calling Local Model <tool_call> Fallback & Pre-Parsed Object Args
  // --------------------------------------------------------------------------
  it('falls back to <tool_call> text contract when local Ollama rejects tools, and accepts pre-parsed object arguments', async () => {
    const seenBodies: Array<Record<string, unknown>> = [];
    vi.stubGlobal('fetch', async (_url: string, init: RequestInit) => {
      const body = JSON.parse(String(init.body)) as Record<string, unknown>;
      seenBodies.push(body);
      if (Array.isArray(body.tools) && body.tools.length > 0) {
        return new Response(
          JSON.stringify({ error: { message: 'registry.ollama.ai/library/deepseek-r1:14b does not support tools' } }),
          { status: 400, headers: { 'Content-Type': 'application/json' } },
        );
      }
      return Response.json({
        choices: [{
          message: {
            role: 'assistant',
            content:
              '<tool_call>{"name":"stage_plan","arguments":{"summary":"追加会议结论","wordOperations":[{"op":"append_markdown","markdown":"## 结论\\n项目按期推进。"}]}}</tool_call>',
          },
        }],
      });
    });

    const app = buildApp('doc');
    try {
      const res = await app.inject({
        method: 'POST',
        url: '/api/ai/agent',
        payload: {
          docId: DOC_ID,
          docType: 'doc',
          instruction: '在末尾追加结论',
          enabledMcpTools: [],
          provider: {
            protocol: 'openai',
            baseUrl: 'http://127.0.0.1:11434/v1',
            model: 'deepseek-r1:14b',
          },
        },
      });
      expect(res.statusCode).toBe(200);
      const data = res.json<SheetAgentResponse>();
      expect(data.outcome).toBe('preview');
      expect(data.wordOperations).toHaveLength(1);
      expect(data.wordOperations[0]).toMatchObject({ op: 'append_markdown' });
      expect(seenBodies.length).toBe(2);
      expect(seenBodies[1].tools).toBeUndefined();
    } finally {
      await app.close();
    }

    // Also verify pre-parsed JS object `function.arguments` (non-string) works cleanly
    vi.stubGlobal('fetch', async () =>
      Response.json({
        choices: [{
          message: {
            role: 'assistant',
            content: '',
            tool_calls: [{
              id: 'obj_tc_1',
              type: 'function',
              function: {
                name: 'sheet_read_range',
                arguments: { range: 'A1:C5' },
              },
            }],
          },
        }],
      }),
    );

    const objTurn = await callLlmWithTools({
      provider: { protocol: 'openai', baseUrl: 'http://127.0.0.1:11434/v1', model: 'qwen2.5:14b' },
      messages: [{ role: 'user', content: 'read' }],
      tools: [{ name: 'sheet_read_range', description: 'read', parameters: { type: 'object', properties: { range: { type: 'string' } } } }],
      timeoutMs: 10_000,
    });
    expect(objTurn.toolCalls[0].arguments).toEqual({ range: 'A1:C5' });
  });

  // --------------------------------------------------------------------------
  // 13. POST /api/ai/models Discovery & Actionable Error Classification
  // --------------------------------------------------------------------------
  it('discovers models across OpenAI, Anthropic, Gemini (header auth), and Ollama /api/tags fallback, and classifies 401/402/404 errors', async () => {
    const app = buildApp('sheet');
    const seenUrls: string[] = [];
    const seenHeaders: Array<Record<string, string>> = [];

    vi.stubGlobal('fetch', async (url: string, init?: RequestInit) => {
      seenUrls.push(url);
      seenHeaders.push((init?.headers as Record<string, string>) ?? {});

      if (url.endsWith('/api/tags')) {
        return Response.json({ models: [{ name: 'qwen3:14b' }, { name: 'deepseek-r1:14b' }] });
      }
      if (url.includes('127.0.0.1:11434/v1/models')) {
        return new Response('Not Found', { status: 404 });
      }
      if (url.includes('api.anthropic.com')) {
        return Response.json({ data: [{ id: 'claude-sonnet-4-20250514', display_name: 'Claude Sonnet 4' }] });
      }
      if (url.includes('generativelanguage.googleapis.com')) {
        return Response.json({
          models: [
            {
              name: 'models/gemini-2.5-pro',
              displayName: 'Gemini 2.5 Pro',
              inputTokenLimit: 1_048_576,
              supportedGenerationMethods: ['generateContent'],
            },
            {
              name: 'models/embedding-001',
              supportedGenerationMethods: ['embedContent'],
            },
          ],
        });
      }
      if (url.includes('badkey.example.com')) {
        return new Response(JSON.stringify({ error: { message: 'Invalid API key' } }), { status: 401 });
      }
      return Response.json({ data: [{ id: 'gpt-4.1', owned_by: 'openai' }, { id: 'o3', owned_by: 'openai' }] });
    });

    try {
      // OpenAI /models
      const oaiRes = await app.inject({
        method: 'POST',
        url: '/api/ai/models',
        payload: { provider: { protocol: 'openai', baseUrl: 'https://api.openai.com', apiKey: 'sk-1' } },
      });
      expect(oaiRes.statusCode).toBe(200);
      expect(oaiRes.json().models.map((m: { id: string }) => m.id)).toEqual(['gpt-4.1', 'o3']);

      // Anthropic /models
      const anthRes = await app.inject({
        method: 'POST',
        url: '/api/ai/models',
        payload: { provider: { protocol: 'anthropic', baseUrl: 'https://api.anthropic.com', apiKey: 'sk-ant' } },
      });
      expect(anthRes.statusCode).toBe(200);
      expect(anthRes.json().models[0]).toMatchObject({ id: 'claude-sonnet-4-20250514', label: 'Claude Sonnet 4' });

      // Gemini /models via x-goog-api-key header (never ?key=), filters out embedding-only models
      const gemRes = await app.inject({
        method: 'POST',
        url: '/api/ai/models',
        payload: {
          provider: {
            protocol: 'gemini',
            baseUrl: 'https://generativelanguage.googleapis.com/v1beta',
            apiKey: 'AIza-list',
          },
        },
      });
      expect(gemRes.statusCode).toBe(200);
      expect(gemRes.json().models).toHaveLength(1);
      expect(gemRes.json().models[0].id).toBe('gemini-2.5-pro');
      const gemIdx = seenUrls.findIndex((u) => u.includes('generativelanguage.googleapis.com'));
      expect(seenUrls[gemIdx]).not.toContain('AIza-list');
      expect(seenHeaders[gemIdx]['x-goog-api-key']).toBe('AIza-list');

      // Ollama /api/tags fallback when /v1/models returns 404
      const ollamaRes = await app.inject({
        method: 'POST',
        url: '/api/ai/models',
        payload: { provider: { protocol: 'openai', baseUrl: 'http://127.0.0.1:11434' } },
      });
      expect(ollamaRes.statusCode).toBe(200);
      expect(ollamaRes.json().models.map((m: { id: string }) => m.id)).toEqual(['qwen3:14b', 'deepseek-r1:14b']);

      // 401 actionable error diagnosis with code + hint
      const authFail = await app.inject({
        method: 'POST',
        url: '/api/ai/test-connection',
        payload: {
          provider: { protocol: 'openai', baseUrl: 'https://badkey.example.com/v1', model: 'gpt-4o', apiKey: 'bad' },
        },
      });
      expect(authFail.statusCode).toBe(502);
      expect(authFail.json().code).toBe('AUTH_ERROR');
      expect(authFail.json().hint).toContain('API Key');
      expect(authFail.json().upstreamStatus).toBe(401);
    } finally {
      await app.close();
    }
  });

  // Make sure unused import check stays clean and verify real HTTP server SSE end-to-end
  it('handles Anthropic & Gemini native SSE streaming and classifies 402/404/context/network errors accurately', async () => {
    // 1. Anthropic SSE streaming with thinking_delta + signature_delta + text_delta + tool_use input_json_delta
    vi.stubGlobal('fetch', async () =>
      makeSseResponse([
        'event: message_start\ndata: {"type":"message_start","message":{"usage":{"input_tokens":200,"cache_read_input_tokens":800,"output_tokens":0}}}\n\n',
        'event: content_block_start\ndata: {"type":"content_block_start","index":0,"content_block":{"type":"thinking","thinking":""}}\n\n',
        'event: content_block_delta\ndata: {"type":"content_block_delta","index":0,"delta":{"type":"thinking_delta","thinking":"分析表格结构"}}\n\n',
        'event: content_block_delta\ndata: {"type":"content_block_delta","index":0,"delta":{"type":"signature_delta","signature":"sig_stream_1"}}\n\n',
        'event: content_block_start\ndata: {"type":"content_block_start","index":1,"content_block":{"type":"text","text":""}}\n\n',
        'event: content_block_delta\ndata: {"type":"content_block_delta","index":1,"delta":{"type":"text_delta","text":"正在读取数据。"}}\n\n',
        'event: content_block_start\ndata: {"type":"content_block_start","index":2,"content_block":{"type":"tool_use","id":"toolu_s1","name":"sheet_read_range"}}\n\n',
        'event: content_block_delta\ndata: {"type":"content_block_delta","index":2,"delta":{"type":"input_json_delta","partial_json":"{\\"range\\":"}}\n\n',
        'event: content_block_delta\ndata: {"type":"content_block_delta","index":2,"delta":{"type":"input_json_delta","partial_json":"\\"A1:D10\\"}"}}\n\n',
        'event: message_delta\ndata: {"type":"message_delta","delta":{"stop_reason":"tool_use"},"usage":{"output_tokens":95}}\n\n',
      ]),
    );

    const anthReasoning: string[] = [];
    const anthText: string[] = [];
    const anthRes = await callLlmWithTools({
      provider: {
        protocol: 'anthropic',
        baseUrl: 'https://api.anthropic.com/v1',
        model: 'claude-sonnet-4-20250514',
        apiKey: 'sk-ant',
        reasoningEffort: 'low',
      },
      messages: [{ role: 'user', content: '查表' }],
      tools: [{ name: 'sheet_read_range', description: 'read', parameters: { type: 'object', properties: { range: { type: 'string' } } } }],
      timeoutMs: 10_000,
      stream: true,
      callbacks: {
        onReasoningDelta: (d) => anthReasoning.push(d),
        onTextDelta: (d) => anthText.push(d),
      },
    });
    expect(anthReasoning.join('')).toBe('分析表格结构');
    expect(anthText.join('')).toBe('正在读取数据。');
    expect(anthRes.thinkingBlocks).toEqual([{ type: 'thinking', thinking: '分析表格结构', signature: 'sig_stream_1' }]);
    expect(anthRes.toolCalls).toEqual([{ id: 'toolu_s1', name: 'sheet_read_range', arguments: { range: 'A1:D10' } }]);
    expect(anthRes.usage).toMatchObject({ inputTokens: 1000, cachedInputTokens: 800, outputTokens: 95 });

    // 2. Gemini native SSE streaming (:streamGenerateContent?alt=sse)
    let geminiStreamUrl = '';
    vi.stubGlobal('fetch', async (url: string) => {
      geminiStreamUrl = url;
      return makeSseResponse([
        'data: {"candidates":[{"content":{"parts":[{"thought":true,"text":"先核对批注"}]}}]}\n\n',
        'data: {"candidates":[{"content":{"parts":[{"text":"批注已核对完毕。"}]},"finishReason":"STOP"}],"usageMetadata":{"promptTokenCount":150,"candidatesTokenCount":40,"thoughtsTokenCount":20}}\n\n',
      ]);
    });
    const gemReasoning: string[] = [];
    const gemText: string[] = [];
    const gemRes = await callLlmWithTools({
      provider: {
        protocol: 'gemini',
        baseUrl: 'https://generativelanguage.googleapis.com/v1beta',
        model: 'models/gemini-2.5-flash',
        apiKey: 'AIza-stream',
      },
      messages: [{ role: 'user', content: '核对' }],
      tools: [],
      timeoutMs: 10_000,
      stream: true,
      callbacks: {
        onReasoningDelta: (d) => gemReasoning.push(d),
        onTextDelta: (d) => gemText.push(d),
      },
    });
    expect(geminiStreamUrl).toBe(
      'https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:streamGenerateContent?alt=sse',
    );
    expect(gemReasoning.join('')).toBe('先核对批注');
    expect(gemText.join('')).toBe('批注已核对完毕。');
    expect(gemRes.usage).toMatchObject({ inputTokens: 150, outputTokens: 60, reasoningTokens: 20 });

    // 3. Actionable error codes for 402, 404, context_length_exceeded
    const errorMatrix: Array<{ status: number; body: string; expectedCode: string }> = [
      { status: 402, body: '{"error":{"message":"Insufficient balance"}}', expectedCode: 'BILLING_ERROR' },
      { status: 404, body: '{"error":{"message":"Model not found"}}', expectedCode: 'MODEL_NOT_FOUND' },
      { status: 400, body: '{"error":{"message":"maximum context length exceeded"}}', expectedCode: 'CONTEXT_LENGTH' },
    ];
    for (const tc of errorMatrix) {
      vi.stubGlobal('fetch', async () => new Response(tc.body, { status: tc.status }));
      await expect(
        callLlmWithTools({
          provider: { protocol: 'openai', baseUrl: 'https://api.openai.com/v1', model: 'gpt-4o', apiKey: 'sk-x' },
          messages: [{ role: 'user', content: 'hi' }],
          tools: [],
          timeoutMs: 5_000,
        }),
      ).rejects.toMatchObject({ code: tc.expectedCode });
    }
  });

  it('handles real HTTP server SSE streaming and non-SSE JSON fallback cleanly', async () => {
    const server = http.createServer(async (_req, res) => {
      res.writeHead(200, { 'Content-Type': 'application/json' });
      res.end(JSON.stringify({ choices: [{ message: { role: 'assistant', content: 'JSON回退成功' } }] }));
    });
    await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', () => resolve()));
    const addr = server.address();
    const port = typeof addr === 'object' && addr ? addr.port : 0;

    const app = buildApp('doc');
    try {
      const res = await app.inject({
        method: 'POST',
        url: '/api/ai/agent',
        payload: {
          docId: DOC_ID,
          docType: 'doc',
          instruction: '测试回退',
          enabledMcpTools: [],
          stream: true,
          provider: { protocol: 'openai', baseUrl: `http://127.0.0.1:${port}`, model: 'test-model' },
        },
      });
      expect(res.statusCode).toBe(200);
      expect(res.body).toContain('JSON回退成功');
      expect(res.body).toContain('event: result');
      expect(res.body).toContain('event: done');
      expect(LlmError).toBeDefined();
    } finally {
      await app.close();
      await new Promise<void>((resolve) => server.close(() => resolve()));
    }
  });

  it('never sends a broken stream as an actionable preview to the editor', async () => {
    const app = buildApp('doc');
    const partial = JSON.stringify({
      summary: '更新小结',
      wordOperations: [{ op: 'append_markdown', markdown: '未完成的第一段' }],
    }).slice(0, -3);
    const frame = JSON.stringify({
      choices: [{ delta: { tool_calls: [{ index: 0, function: { name: 'stage_plan', arguments: partial } }] } }],
    });
    try {
      for (const tail of ['', 'event: error\ndata: invalid\n\n', 'data: [DONE]\n\n']) {
        vi.stubGlobal('fetch', async () => makeSseResponse(['data: ' + frame + '\n\n', tail]));
        const response = await app.inject({
          method: 'POST',
          url: '/api/ai/agent',
          payload: {
            docId: DOC_ID,
            docType: 'doc',
            instruction: '追加小结',
            enabledMcpTools: [],
            stream: true,
            provider: { protocol: 'openai', baseUrl: 'http://127.0.0.1:11434/v1', model: 'mock-model' },
          },
        });
        expect(response.statusCode).toBe(200);
        expect(response.body).toMatch(/event: error|"outcome":"incomplete"/);
        expect(response.body).not.toContain('"outcome":"preview"');
        expect(response.body).not.toContain('未完成的第一段');
      }
    } finally {
      await app.close();
    }
  });
});
