import {
  ApiError,
  type AiAgentStreamCallbacks,
  type AiUsageMetrics,
  type SheetAgentResponse,
  type SheetAgentTraceStep,
} from './apiTypes';

export interface SheetAgentStreamOptions {
  /** Maximum time between bytes while the model is still producing a result. */
  idleTimeoutMs?: number;
  /** Once a result is received, limit how long we wait for the terminal frame. */
  resultConfirmationTimeoutMs?: number;
}

const DEFAULT_IDLE_TIMEOUT_MS = 180_000;
const DEFAULT_RESULT_CONFIRMATION_TIMEOUT_MS = 10_000;

type StreamErrorPayload = {
  message: string;
  code?: string;
  hint?: string;
  upstreamStatus?: number;
};

function streamError(message: string, code = 'AI_STREAM_ERROR'): ApiError {
  return new ApiError(message, 502, {
    statusCode: 502,
    code,
    message,
  });
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return value !== null && typeof value === 'object' && !Array.isArray(value);
}

function abortError(signal: AbortSignal): unknown {
  if (signal.reason !== undefined) return signal.reason;
  if (typeof DOMException !== 'undefined') return new DOMException('The operation was aborted', 'AbortError');
  return new Error('The operation was aborted');
}

function sanitizeResult(result: SheetAgentResponse): SheetAgentResponse {
  if (!result.truncated) return result;
  // A truncated answer is useful as read-only text, but any staged tool call
  // could be an incomplete plan. Never expose those operations to auto-apply.
  return {
    ...result,
    operations: [],
    wordOperations: undefined,
    slideOperations: undefined,
    pdfOperations: undefined,
    workspaceActions: undefined,
    selectionReplacement: undefined,
    diffPreview: null,
  };
}

export async function consumeSheetAgentStream(
  response: Response,
  callbacks: AiAgentStreamCallbacks = {},
  signal?: AbortSignal,
  options: SheetAgentStreamOptions = {},
): Promise<SheetAgentResponse> {
  if (!response.body) throw streamError('AI 助手响应缺少数据流', 'AI_STREAM_NO_BODY');

  const idleTimeoutMs = options.idleTimeoutMs ?? DEFAULT_IDLE_TIMEOUT_MS;
  const resultConfirmationTimeoutMs =
    options.resultConfirmationTimeoutMs ?? DEFAULT_RESULT_CONFIRMATION_TIMEOUT_MS;
  const reader = response.body.getReader();
  const decoder = new TextDecoder();
  let buffer = '';
  let finalResult: SheetAgentResponse | null = null;
  let streamErrorPayload: StreamErrorPayload | null = null;
  let terminalSeen = false;
  let resultDeadlineAt: number | null = null;
  let readerCancelPromise: Promise<void> | undefined;

  const cancelReader = (): Promise<void> => {
    if (readerCancelPromise) return readerCancelPromise;
    readerCancelPromise = (async () => {
      try {
        await reader.cancel();
      } catch {
        // The underlying fetch may already have closed the stream.
      }
    })();
    return readerCancelPromise;
  };

  const readWithTimeout = async (): Promise<ReadableStreamReadResult<Uint8Array>> => {
    const deadlineRemaining = resultDeadlineAt === null
      ? idleTimeoutMs
      : Math.max(0, resultDeadlineAt - Date.now());
    if (deadlineRemaining <= 0) {
      await cancelReader();
      throw streamError('AI 助手在返回结果后未确认完成', 'AI_STREAM_MISSING_DONE');
    }
    return new Promise<ReadableStreamReadResult<Uint8Array>>((resolve, reject) => {
      let settled = false;
      const timer = setTimeout(() => {
        if (settled) return;
        settled = true;
        void cancelReader();
        reject(streamError(
          resultDeadlineAt === null ? 'AI 助手响应超时，连接可能已中断' : 'AI 助手在返回结果后未确认完成',
          resultDeadlineAt === null ? 'AI_STREAM_TIMEOUT' : 'AI_STREAM_MISSING_DONE',
        ));
      }, deadlineRemaining);
      const onAbort = () => {
        if (settled) return;
        settled = true;
        clearTimeout(timer);
        void cancelReader();
        reject(abortError(signal!));
      };
      if (signal?.aborted) {
        onAbort();
        return;
      }
      signal?.addEventListener('abort', onAbort, { once: true });
      reader.read().then(
        (value) => {
          if (settled) return;
          settled = true;
          clearTimeout(timer);
          signal?.removeEventListener('abort', onAbort);
          resolve(value);
        },
        (error) => {
          if (settled) return;
          settled = true;
          clearTimeout(timer);
          signal?.removeEventListener('abort', onAbort);
          reject(error);
        },
      );
    });
  };

  const processSseBlock = (block: string) => {
    if (!block.trim()) return;
    let eventName = 'message';
    const dataLines: string[] = [];
    for (const rawLine of block.split(/\r?\n/)) {
      if (!rawLine || rawLine.startsWith(':')) continue;
      if (rawLine.startsWith('event:')) {
        eventName = rawLine.slice(6).trim();
      } else if (rawLine.startsWith('data:')) {
        const data = rawLine.slice(5);
        dataLines.push(data.startsWith(' ') ? data.slice(1) : data);
      }
    }
    if (dataLines.length === 0) return;
    const dataText = dataLines.join('\n').trim();
    if (dataText === '[DONE]') {
      terminalSeen = true;
      return;
    }

    let payload: unknown;
    try {
      payload = JSON.parse(dataText) as unknown;
    } catch {
      throw streamError('AI 助手返回了损坏的流式数据', 'AI_STREAM_INVALID_JSON');
    }

    if (eventName === 'error' || eventName === 'response.failed') {
      const record = isRecord(payload) ? payload : {};
      streamErrorPayload = {
        message: typeof record.message === 'string' ? record.message : 'AI 代理执行失败',
        code: typeof record.code === 'string' ? record.code : undefined,
        hint: typeof record.hint === 'string' ? record.hint : undefined,
        upstreamStatus: typeof record.upstreamStatus === 'number' ? record.upstreamStatus : undefined,
      };
      terminalSeen = true;
      return;
    }
    if (eventName === 'step' && callbacks.onStep && isRecord(payload)) {
      callbacks.onStep(payload as unknown as SheetAgentTraceStep);
      return;
    }
    if (eventName === 'token' && callbacks.onToken && isRecord(payload)) {
      if (typeof payload.delta === 'string' && payload.delta) {
        callbacks.onToken(payload.delta, Number(payload.turn ?? 1) || 1);
      }
      return;
    }
    if (eventName === 'reasoning' && callbacks.onReasoning && isRecord(payload)) {
      if (typeof payload.delta === 'string' && payload.delta) {
        callbacks.onReasoning(payload.delta, Number(payload.turn ?? 1) || 1);
      }
      return;
    }
    if (eventName === 'usage' && callbacks.onUsage && isRecord(payload)) {
      callbacks.onUsage(payload as unknown as AiUsageMetrics);
      return;
    }
    if (eventName === 'result') {
      if (!isRecord(payload) || payload.ok === false) {
        throw streamError('AI 助手返回了无效结果', 'AI_STREAM_INVALID_RESULT');
      }
      if (finalResult) throw streamError('AI 助手重复返回结果', 'AI_STREAM_INVALID_RESULT');
      finalResult = sanitizeResult(payload as unknown as SheetAgentResponse);
      resultDeadlineAt = Date.now() + resultConfirmationTimeoutMs;
      return;
    }

    const terminalEvent = new Set([
      'done', 'complete', 'completed', 'stop', 'finished', 'finish',
      'message_stop', 'response.completed',
    ]).has(eventName);
    if (terminalEvent || (eventName === 'message' && isRecord(payload) && payload.done === true)) {
      if (!isRecord(payload)) {
        throw streamError('AI 助手返回了无效完成信号', 'AI_STREAM_INVALID_DONE');
      }
      if (payload.ok === false) {
        throw streamError('AI 助手未能完成响应', 'AI_STREAM_INCOMPLETE');
      }
      terminalSeen = true;
    }
  };

  try {
    while (!terminalSeen) {
      const { value, done } = await readWithTimeout();
      if (done) break;
      buffer += decoder.decode(value, { stream: true });
      const blocks = buffer.split(/\r?\n\r?\n/);
      buffer = blocks.pop() ?? '';
      for (const block of blocks) {
        processSseBlock(block);
        if (terminalSeen) break;
      }
    }
    buffer += decoder.decode();
    if (!terminalSeen && buffer.trim()) processSseBlock(buffer);
  } catch (error) {
    await cancelReader();
    throw error;
  } finally {
    await cancelReader();
    try {
      reader.releaseLock();
    } catch {
      // Ignore a reader that was already released by the browser.
    }
  }

  const capturedStreamError = streamErrorPayload as StreamErrorPayload | null;
  if (capturedStreamError) {
    const payload = capturedStreamError;
    throw new ApiError(payload.message, payload.upstreamStatus ?? 502, {
      statusCode: payload.upstreamStatus ?? 502,
      code: payload.code ?? 'UNKNOWN',
      message: payload.message,
      hint: payload.hint,
      upstreamStatus: payload.upstreamStatus,
    });
  }
  if (!terminalSeen) {
    throw streamError(
      finalResult ? 'AI 助手连接意外中断，结果未确认完成' : 'AI 助手连接意外中断，未返回结果',
      finalResult ? 'AI_STREAM_MISSING_DONE' : 'AI_STREAM_TRUNCATED',
    );
  }
  if (!finalResult) throw streamError('AI 助手完成信号缺少结果', 'AI_STREAM_MISSING_RESULT');
  return finalResult;
}
