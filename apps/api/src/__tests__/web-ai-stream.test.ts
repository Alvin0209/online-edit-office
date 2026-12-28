import { describe, expect, it, vi } from 'vitest';
import { consumeSheetAgentStream } from '../../../web/src/aiAgentStream.js';

function responseFrom(chunks: string[], contentType = 'text/event-stream') {
  let cancelled = false;
  const stream = new ReadableStream<Uint8Array>({
    start(controller) {
      for (const chunk of chunks) controller.enqueue(new TextEncoder().encode(chunk));
      controller.close();
    },
    cancel() {
      cancelled = true;
    },
  });
  return {
    response: new Response(stream, { headers: { 'content-type': contentType } }),
    wasCancelled: () => cancelled,
  };
}

const result = (extra: Record<string, unknown> = {}) => ({
  ok: true,
  model: 'test',
  protocol: 'openai_compatible',
  privacyMode: 'schema_only',
  summary: 'done',
  assistantMessage: 'answer',
  operations: [{ tool: 'set_cells', args: { range: 'A1', values: [['x']] } }],
  diffPreview: null,
  steps: [],
  ...extra,
});

describe('browser AI agent SSE consumer', () => {
  it('accepts result only after done and preserves callbacks', async () => {
    const seen: string[] = [];
    const { response } = responseFrom([
      ': ping\n\n',
      'event: token\ndata: {"delta":"hi","turn":2}\n\n',
      `event: result\ndata: ${JSON.stringify(result())}\n\n`,
      'event: done\ndata: {"ok":true}\n\n',
    ]);
    const output = await consumeSheetAgentStream(response, {
      onToken: (delta, turn) => seen.push(`${delta}:${turn}`),
    });
    expect(output.assistantMessage).toBe('answer');
    expect(seen).toEqual(['hi:2']);
  });

  it('resolves after done without waiting for the connection to close', async () => {
    let cancelled = false;
    const stream = new ReadableStream<Uint8Array>({
      start(controller) {
        controller.enqueue(new TextEncoder().encode(
          `event: result\ndata: ${JSON.stringify(result())}\n\nevent: done\ndata: {"ok":true}\n\n`,
        ));
      },
      cancel() { cancelled = true; },
    });
    const response = new Response(stream, { headers: { 'content-type': 'text/event-stream' } });
    await expect(consumeSheetAgentStream(response)).resolves.toMatchObject({ assistantMessage: 'answer' });
    expect(cancelled).toBe(true);
  });

  it('rejects EOF after a result without a terminal frame', async () => {
    const { response } = responseFrom([`event: result\ndata: ${JSON.stringify(result())}\n\n`]);
    await expect(consumeSheetAgentStream(response)).rejects.toMatchObject({ code: 'AI_STREAM_MISSING_DONE' });
  });

  it('rejects malformed JSON instead of dropping the frame', async () => {
    const { response } = responseFrom(['event: result\ndata: {broken}\n\n']);
    await expect(consumeSheetAgentStream(response)).rejects.toMatchObject({ code: 'AI_STREAM_INVALID_JSON' });
  });

  it('surfaces explicit upstream errors and cancels the reader', async () => {
    let cancelled = false;
    const stream = new ReadableStream<Uint8Array>({
      start(controller) {
        controller.enqueue(new TextEncoder().encode(
          'event: error\ndata: {"code":"UPSTREAM","message":"provider failed"}\n\n',
        ));
      },
      cancel() { cancelled = true; },
    });
    const response = new Response(stream, { headers: { 'content-type': 'text/event-stream' } });
    await expect(consumeSheetAgentStream(response)).rejects.toMatchObject({ code: 'UPSTREAM' });
    expect(cancelled).toBe(true);
  });

  it('treats [DONE] as terminal and strips tools from truncated answers', async () => {
    const { response } = responseFrom([
      `event: result\ndata: ${JSON.stringify(result({ truncated: true }))}\n\n`,
      'data: [DONE]\n\n',
    ]);
    const output = await consumeSheetAgentStream(response);
    expect(output.truncated).toBe(true);
    expect(output.operations).toEqual([]);
    expect(output.diffPreview).toBeNull();
  });

  it('aborts a pending read and rejects with the caller reason', async () => {
    vi.useFakeTimers();
    try {
      let controller!: ReadableStreamDefaultController<Uint8Array>;
      let cancelled = false;
      const stream = new ReadableStream<Uint8Array>({
        start(next) { controller = next; },
        cancel() { cancelled = true; },
      });
      const response = new Response(stream, { headers: { 'content-type': 'text/event-stream' } });
      const abortController = new AbortController();
      const pending = consumeSheetAgentStream(response, {}, abortController.signal, { idleTimeoutMs: 60_000 });
      const reason = new Error('user cancelled');
      abortController.abort(reason);
      await expect(pending).rejects.toBe(reason);
      expect(cancelled).toBe(true);
      controller.error(new Error('late close'));
    } finally {
      vi.useRealTimers();
    }
  });

  it('times out a stalled body read and cancels the reader', async () => {
    vi.useFakeTimers();
    try {
      let cancelled = false;
      const stream = new ReadableStream<Uint8Array>({
        cancel() { cancelled = true; },
      });
      const response = new Response(stream, { headers: { 'content-type': 'text/event-stream' } });
      const pending = consumeSheetAgentStream(response, {}, undefined, { idleTimeoutMs: 1_000 });
      const rejection = expect(pending).rejects.toMatchObject({ code: 'AI_STREAM_TIMEOUT' });
      await vi.advanceTimersByTimeAsync(1_001);
      await rejection;
      expect(cancelled).toBe(true);
    } finally {
      vi.useRealTimers();
    }
  });
});
