import http from 'node:http';
import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  callLlmWithRetryAndFallback,
  callLlmWithTools,
  discoverProviderModels,
  getErrorPayload,
  type CallLlmParams,
} from '../llm/client.js';
import { type AiProviderProtocol, LlmError } from '../llm/types.js';

const protocols: AiProviderProtocol[] = ['openai', 'azure', 'openai-responses', 'anthropic', 'gemini'];
const apiKey = 'arbitrary-key-4CN7';
const headerSecret = 'opaque-session-xyz';
const plan = {
  summary: '加入小结',
  wordOperations: [{ op: 'append_markdown', markdown: '第一段\n第二段' }],
};
const toolName = 'stage_plan';

function request(protocol: AiProviderProtocol, baseUrl = 'http://127.0.0.1:11434'): CallLlmParams {
  return {
    provider: { protocol, baseUrl, model: 'test-model', apiKey, customHeaders: { 'X-Tenant': headerSecret } },
    messages: [{ role: 'user', content: '加入小结' }],
    tools: [{ name: toolName, description: 'plan', parameters: { type: 'object' } }],
    stream: true,
    timeoutMs: 2_000,
  };
}

function frame(value: unknown) {
  return 'data: ' + JSON.stringify(value) + '\r\n\r\n';
}

function stream(body: string) {
  return new Response(body, { headers: { 'Content-Type': 'text/event-stream' } });
}

function frames(protocol: AiProviderProtocol) {
  const args = JSON.stringify(plan);
  const parts = [args.slice(0, 20), args.slice(20)];
  if (protocol === 'openai-responses') {
    const item = { type: 'function_call', id: 'item', call_id: 'call', name: toolName };
    return {
      start: frame({ type: 'response.output_item.added', item }),
      chunks: parts.map((delta) => frame({ type: 'response.function_call_arguments.delta', item_id: 'item', delta })),
      stop: frame({ type: 'response.completed', response: { status: 'completed', error: null } }),
      limit: frame({ type: 'response.incomplete', response: { status: 'incomplete' } }),
      error: frame({ type: 'response.failed', response: { status: 'failed', error: { message: headerSecret } } }),
    };
  }
  if (protocol === 'anthropic') {
    const block = { type: 'tool_use', name: toolName, id: 'call', input: {} };
    return {
      start: frame({ type: 'content_block_start', index: 0, content_block: block }),
      chunks: parts.map((part) => frame({
        type: 'content_block_delta', index: 0, delta: { type: 'input_json_delta', partial_json: part },
      })),
      stop: frame({ type: 'message_stop' }),
      limit: frame({ type: 'message_delta', delta: { stop_reason: 'max_tokens' } }),
      error: frame({ type: 'error', error: { type: 'overloaded_error', message: headerSecret } }),
    };
  }
  if (protocol === 'gemini') {
    const parts = [{ functionCall: { name: toolName, args: plan } }];
    return {
      start: frame({ candidates: [{ content: { parts } }] }),
      chunks: [],
      stop: frame({ candidates: [{ finishReason: 'STOP' }] }),
      limit: frame({ candidates: [{ finishReason: 'MAX_TOKENS' }] }),
      error: frame({ error: { code: 500, message: headerSecret } }),
    };
  }
  const delta = (fn: Record<string, unknown>) =>
    frame({ choices: [{ delta: { tool_calls: [{ index: 0, function: fn }] } }] });
  return {
    start: delta({ name: toolName }),
    chunks: parts.map((part) => delta({ arguments: part })),
    stop: frame({ choices: [{ finish_reason: 'tool_calls' }] }),
    limit: frame({ choices: [{ finish_reason: 'length' }] }),
    error: frame({ choices: [{ finish_reason: 'error' }], error: { message: headerSecret } }),
  };
}

async function withServer(listener: http.RequestListener, run: (url: string) => Promise<void>) {
  const server = http.createServer(listener);
  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve));
  try {
    const addr = server.address();
    if (!addr || typeof addr === 'string') throw new Error('No local HTTP port');
    await run('http://127.0.0.1:' + addr.port);
  } finally {
    server.closeAllConnections();
    await new Promise<void>((resolve) => server.close(() => resolve()));
  }
}

afterEach(() => {
  vi.unstubAllGlobals();
});

describe.each(protocols)('%s provider stream integrity', (protocol) => {
  const { start, chunks, stop, limit, error } = frames(protocol);
  const calls = start + chunks.join('');
  const generate = (body: string) => {
    vi.stubGlobal('fetch', async () => stream(body));
    return callLlmWithTools(request(protocol));
  };

  it('reassembles split arguments only after a terminal frame', async () => {
    const turn = await generate(calls + stop);
    expect(turn.toolCalls).toMatchObject([{ name: toolName, arguments: plan }]);
    expect(turn.truncated).toBe(false);
    await expect(generate(calls)).resolves.toMatchObject({ text: '', toolCalls: [], truncated: true });
    await expect(generate(calls + limit)).resolves.toMatchObject({ text: '', toolCalls: [], truncated: true });
    if (chunks.length) {
      await expect(generate(start + chunks[0] + stop)).rejects.toBeInstanceOf(LlmError);
      await expect(generate(start + chunks[0] + limit)).resolves.toMatchObject({
        text: '', toolCalls: [], truncated: true,
      });
    }
  });

  it('rejects provider errors and broken data frames even when followed by a successful stop', async () => {
    for (const bad of [error, 'event: error\ndata: disconnected\n\n', 'data: {"broken":\n\n']) {
      await expect(generate(calls + bad + stop)).rejects.toBeInstanceOf(LlmError);
    }
  });

  it('rejects error envelopes in JSON responses with HTTP 200 for generation and discovery', async () => {
    const attempts: RequestInit[] = [];
    vi.stubGlobal('fetch', async (_url: string, init: RequestInit) => {
      attempts.push(init);
      return Response.json({ error: { message: apiKey } });
    });
    const params = request(protocol);
    await expect(callLlmWithTools(params)).rejects.toBeInstanceOf(LlmError);
    await expect(discoverProviderModels(params)).rejects.toBeInstanceOf(LlmError);
    expect(attempts.map((a) => a.redirect)).toEqual(['error', 'error']);
  });
});

describe('Provider transport', () => {
  it('uses the final Responses tool snapshot exactly once when a proxy omits argument deltas', async () => {
    const item = { type: 'function_call', id: 'item', call_id: 'id', name: toolName, arguments: JSON.stringify(plan) };
    const done = frame({ type: 'response.output_item.done', item });
    const result = frame({ type: 'response.completed', response: { status: 'completed', output: [item] } });
    for (const body of [result, done + result, done + 'data: [DONE]\n\n']) {
      vi.stubGlobal('fetch', async () => stream(body));
      const turn = await callLlmWithTools(request('openai-responses'));
      expect(turn.toolCalls).toEqual([{ id: 'id', name: toolName, arguments: plan }]);
    }
  });

  it('does not concatenate fragments belonging to different calls', async () => {
    const delta = (id: string, args: string) => frame({
      choices: [{ delta: { tool_calls: [{ id, index: 0, function: { name: toolName, arguments: args } }] } }],
    });
    const body = delta('a', '{"summary":') + delta('b', '"bad"}') + 'data: [DONE]\n\n';
    vi.stubGlobal('fetch', async () => stream(body));
    await expect(callLlmWithTools(request('openai'))).rejects.toBeInstanceOf(LlmError);
  });

  it('does not confuse an empty HTTP 200 envelope with a successful connection test', async () => {
    vi.stubGlobal('fetch', async () => Response.json({}));
    await expect(callLlmWithTools({ ...request('openai'), isTestPing: true })).rejects.toBeInstanceOf(LlmError);
  });

  it('does not suppress authentication errors behind local or Azure discovery fallbacks', async () => {
    const fetch = vi.fn(async () => new Response('', { status: 401 }));
    vi.stubGlobal('fetch', fetch);
    for (const protocol of ['azure', 'openai'] as const) {
      await expect(discoverProviderModels(request(protocol))).rejects.toMatchObject({ code: 'AUTH_ERROR' });
    }
    expect(fetch).toHaveBeenCalledTimes(2);
  });

  it('discards blocked responses even if an earlier frame contained a plausible write', async () => {
    const blocked = frames('gemini').start + frame({ candidates: [{ finishReason: 'SAFETY' }] });
    vi.stubGlobal('fetch', async () => stream(blocked));
    await expect(callLlmWithTools(request('gemini'))).rejects.toMatchObject({ code: 'BAD_REQUEST' });
  });

  it('does not echo arbitrary secrets from provider responses or network diagnostics', async () => {
    const marker = apiKey + ' ' + headerSecret;
    const providers = [
      () => Response.json({ error: { message: marker } }, { status: 401 }),
      () => Response.json({ error: { message: marker } }),
      () => stream(frame({ error: { message: marker } })),
      () => stream('event: error\ndata: ' + marker + '\n\n'),
      () => { throw new Error(marker); },
    ];
    for (const provider of providers) {
      vi.stubGlobal('fetch', async () => provider());
      const error = await callLlmWithTools(request('openai')).catch((err: unknown) => err);
      expect(error).toBeInstanceOf(LlmError);
      const payload = JSON.stringify(getErrorPayload(error));
      expect(payload).not.toContain(apiKey);
      expect(payload).not.toContain(headerSecret);
    }
  });

  it('does not recover truncated inline plans through the local text tool fallback', async () => {
    const fetch = vi.fn()
      .mockResolvedValueOnce(new Response('tools are not supported', { status: 400 }))
      .mockResolvedValueOnce(stream(frame({
        choices: [{ delta: { content: JSON.stringify(plan).slice(0, -3) }, finish_reason: 'length' }],
      })));
    vi.stubGlobal('fetch', fetch);
    await expect(callLlmWithTools(request('openai'))).resolves.toMatchObject({
      usedTextToolFallback: true, truncated: true, text: '', toolCalls: [],
    });
    expect(fetch).toHaveBeenCalledTimes(2);
  });

  it('consumes a real HTTP SSE stream and stops at [DONE] without waiting for socket close', async () => {
    const output = '已完成中文测试';
    await withServer((_req, res) => {
      res.writeHead(200, { 'Content-Type': 'text/event-stream; charset=utf-8' });
      res.write(': keepalive\r\n\r\n');
      const event = Buffer.from(frame({ choices: [{ delta: { content: output } }] }));
      const split = event.indexOf(output) + 1;
      res.write(event.subarray(0, split));
      setImmediate(() => {
        res.write(event.subarray(split));
        res.write('data: [DONE]\r\n\r\n');
      });
    }, async (url) => {
      const result = await callLlmWithTools(request('openai', url));
      expect(result.text).toBe(output);
      expect(result.truncated).toBe(false);
    });
  });

  it('never follows redirects with a prompt or provider credentials', async () => {
    let hits = 0;
    await withServer((_req, res) => {
      hits++;
      res.end('{}');
    }, async (target) => {
      await withServer((_req, res) => {
        res.writeHead(307, { Location: target });
        res.end();
      }, async (url) => {
        const params = request('anthropic', url);
        await expect(callLlmWithTools(params)).rejects.toBeInstanceOf(LlmError);
        await expect(discoverProviderModels(params)).rejects.toBeInstanceOf(LlmError);
      });
    });
    expect(hits).toBe(0);
  });

  it('enforces idle timeout on JSON, error bodies and SSE streams with only heartbeats', async () => {
    await withServer((req, res) => {
      if (req.url?.startsWith('/events/')) {
        res.writeHead(200, { 'Content-Type': 'text/event-stream' });
        res.write(': waiting\n\n');
        const timer = setInterval(() => res.write(': ping\n\n'), 10);
        res.once('close', () => clearInterval(timer));
      } else {
        res.writeHead(req.url?.startsWith('/error/') ? 400 : 200, { 'Content-Type': 'application/json' });
        res.write('{"unfinished":');
      }
    }, async (url) => {
      await Promise.all(['json', 'error', 'events'].map(async (path) => {
        const params = request('openai', url + '/' + path);
        await expect(callLlmWithTools({ ...params, timeoutMs: 200 })).rejects.toMatchObject({ code: 'TIMEOUT' });
      }));
    });
  });

  it('aborts during retry delay without sending another request or failing over', async () => {
    const abort = new AbortController();
    const fetch = vi.fn(async () => new Response('', { status: 429, headers: { 'Retry-After': '9' } }));
    vi.stubGlobal('fetch', fetch);
    const { provider, ...params } = request('openai');
    await expect(callLlmWithRetryAndFallback({
      ...params,
      providers: [provider, { ...provider, model: 'backup' }],
      signal: abort.signal,
      onRetry: () => setImmediate(() => abort.abort()),
    })).rejects.toMatchObject({ code: 'ABORTED' });
    expect(fetch).toHaveBeenCalledTimes(1);
  });
});
