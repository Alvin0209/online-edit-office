import net from 'node:net';
import {
  AI_PROVIDER_PRESETS,
  estimateUsageCostUsd,
  resolveModelCapabilities,
} from './presets.js';
import {
  type AiDiscoverModelsResult,
  type AiDiscoveredModel,
  type AiModelCapabilities,
  type AiProviderConfig,
  type AiProviderProtocol,
  type AiUsageMetrics,
  LlmError,
  type LlmErrorCode,
  type LlmMessage,
  type LlmStreamCallbacks,
  type LlmThinkingBlock,
  type LlmToolCall,
  type LlmToolSchema,
  type LlmTurnResult,
} from './types.js';

// ============================================================================
// SSRF Guard & Smart URL Normalization
// ============================================================================

const BLOCKED_METADATA_HOSTS = new Set([
  'metadata.google.internal',
  'metadata.goog',
  'metadata',
  'instance-data',
  'metadata.azure.internal',
  'metadata.aws.internal',
]);

const FORBIDDEN_CUSTOM_HEADERS = new Set([
  'host',
  'connection',
  'keep-alive',
  'transfer-encoding',
  'te',
  'trailer',
  'upgrade',
  'proxy-authorization',
  'proxy-connection',
  'content-length',
  'content-encoding',
  'cookie',
  'x-forwarded-for',
  'x-forwarded-host',
  'x-real-ip',
]);

function parseIpv4Octets(ip: string): [number, number, number, number] | null {
  const parts = ip.split('.').map((p) => Number(p));
  if (parts.length !== 4 || parts.some((n) => !Number.isInteger(n) || n < 0 || n > 255)) {
    return null;
  }
  return [parts[0], parts[1], parts[2], parts[3]];
}

/** Extracts IPv4 octets from an IPv4-mapped IPv6 address (both dotted and Node URL hex normalized form). */
function extractMappedIpv4(cleanedIpv6: string): [number, number, number, number] | null {
  const dotted = cleanedIpv6.match(/^::ffff:(\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3})$/);
  if (dotted) return parseIpv4Octets(dotted[1]);
  const hex = cleanedIpv6.match(/^::ffff:([0-9a-f]{1,4}):([0-9a-f]{1,4})$/);
  if (hex) {
    const hi = parseInt(hex[1], 16);
    const lo = parseInt(hex[2], 16);
    return [(hi >> 8) & 0xff, hi & 0xff, (lo >> 8) & 0xff, lo & 0xff];
  }
  return null;
}

function isBlockedIpv4Octets([a, b, c, d]: [number, number, number, number]): boolean {
  // Cloud IMDS & IPv4 link-local (AWS/GCP/Azure/OpenStack)
  if (a === 169 && b === 254) return true;
  // Alibaba Cloud ECS metadata
  if (a === 100 && b === 100 && c === 100 && d === 200) return true;
  // Unspecified address
  if (a === 0 && b === 0 && c === 0 && d === 0) return true;
  return false;
}

function isPrivateIpv4Octets([a, b]: [number, number, number, number]): boolean {
  if (a === 127) return true;
  if (a === 10) return true;
  if (a === 172 && b >= 16 && b <= 31) return true;
  if (a === 192 && b === 168) return true;
  return false;
}

export function isBlockedMetadataHost(hostname: string): boolean {
  const cleaned = hostname.trim().toLowerCase().replace(/^\[|\]$/g, '').replace(/\.+$/, '');
  if (!cleaned) return true;
  if (BLOCKED_METADATA_HOSTS.has(cleaned)) return true;

  const ipVer = net.isIP(cleaned);
  if (ipVer === 4) {
    const octets = parseIpv4Octets(cleaned);
    return octets ? isBlockedIpv4Octets(octets) : false;
  }
  if (ipVer === 6) {
    // IPv6 link-local fe80::/10 (fe80..febf) — unconditionally blocked for SSRF protection
    if (/^fe[89ab]/i.test(cleaned)) return true;
    // Unspecified ::
    if (cleaned === '::' || cleaned === '0:0:0:0:0:0:0:0') return true;
    const mapped = extractMappedIpv4(cleaned);
    if (mapped && isBlockedIpv4Octets(mapped)) return true;
  }
  return false;
}

export function isLocalOrPrivateHost(hostname: string): boolean {
  const cleaned = hostname.trim().toLowerCase().replace(/^\[|\]$/g, '').replace(/\.+$/, '');
  if (!cleaned || isBlockedMetadataHost(cleaned)) return false;
  if (cleaned === 'localhost' || cleaned.endsWith('.localhost') || cleaned === 'host.docker.internal') {
    return true;
  }

  const ipVer = net.isIP(cleaned);
  if (ipVer === 4) {
    const octets = parseIpv4Octets(cleaned);
    return octets ? isPrivateIpv4Octets(octets) : false;
  }
  if (ipVer === 6) {
    if (cleaned === '::1' || cleaned === '0:0:0:0:0:0:0:1') return true;
    const mapped = extractMappedIpv4(cleaned);
    if (mapped) return isPrivateIpv4Octets(mapped);
    // Unique local IPv6 fc00::/7 (RFC 4193)
    if (cleaned.startsWith('fc') || cleaned.startsWith('fd')) return true;
  }
  return false;
}

export function parseAndValidateProviderUrl(baseUrl: string): URL {
  let parsed: URL;
  try {
    parsed = new URL(baseUrl.trim());
  } catch {
    throw new LlmError({
      message: '模型服务地址 Base URL 格式无效',
      statusCode: 400,
      code: 'BAD_REQUEST',
      hint: '请检查 Base URL 是否包含完整的 http:// 或 https:// 协议头且不含空格。',
    });
  }
  if (parsed.protocol !== 'http:' && parsed.protocol !== 'https:') {
    throw new LlmError({
      message: '模型服务地址仅支持 http:// 或 https:// 协议',
      statusCode: 400,
      code: 'BAD_REQUEST',
      hint: '请使用合法的 http:// 或 https:// 模型服务地址。',
    });
  }
  if (isBlockedMetadataHost(parsed.hostname)) {
    throw new LlmError({
      message: `安全策略禁止访问云元数据或链路本地地址「${parsed.hostname}」`,
      statusCode: 403,
      code: 'SSRF_BLOCKED',
      hint: '禁止将模型服务地址指向云实例元数据（169.254.0.0/16、metadata.google.internal、fe80::/10 等）地址。',
    });
  }
  return parsed;
}

const OPENAI_HOST_DEFAULT_PATHS: Record<string, string> = {
  'openrouter.ai': '/api/v1',
  'api.groq.com': '/openai/v1',
  'dashscope.aliyuncs.com': '/compatible-mode/v1',
  'open.bigmodel.cn': '/api/paas/v4',
  'generativelanguage.googleapis.com': '/v1beta/openai',
};

export function normalizeBaseUrl(protocol: AiProviderProtocol, rawBaseUrl: string): URL {
  const url = parseAndValidateProviderUrl(rawBaseUrl);
  const cleanPath = url.pathname.replace(/\/+$/, '');
  const host = url.hostname.toLowerCase();

  if (protocol === 'gemini') {
    if (cleanPath.endsWith('/openai')) {
      url.pathname = cleanPath.slice(0, -'/openai'.length) || '/v1beta';
    } else if (!cleanPath) {
      url.pathname = '/v1beta';
    } else {
      url.pathname = cleanPath;
    }
    return url;
  }

  if (protocol === 'anthropic') {
    url.pathname = cleanPath || '/v1';
    return url;
  }

  if (protocol === 'azure') {
    url.pathname = cleanPath || '/';
    return url;
  }

  // OpenAI Chat & OpenAI Responses
  if (!cleanPath) {
    url.pathname = OPENAI_HOST_DEFAULT_PATHS[host] ?? '/v1';
  } else {
    url.pathname = cleanPath;
  }
  return url;
}

export function buildEndpointUrl(
  base: URL,
  suffix: string,
  extraQuery?: Record<string, string>,
): string {
  const target = new URL(base.toString());
  const cleanBasePath = target.pathname.replace(/\/+$/, '');
  const cleanSuffix = suffix.startsWith('/') ? suffix : `/${suffix}`;
  if (!cleanBasePath.endsWith(cleanSuffix)) {
    target.pathname = `${cleanBasePath}${cleanSuffix}`;
  } else {
    target.pathname = cleanBasePath;
  }
  if (extraQuery) {
    for (const [k, v] of Object.entries(extraQuery)) {
      if (v && !target.searchParams.has(k)) {
        target.searchParams.set(k, v);
      }
    }
  }
  return target.toString();
}

export function sanitizeCustomHeaders(
  customHeaders?: Record<string, string>,
): Record<string, string> {
  if (!customHeaders || typeof customHeaders !== 'object') return {};
  const out: Record<string, string> = {};
  for (const [rawKey, rawVal] of Object.entries(customHeaders)) {
    const key = rawKey.trim();
    if (!key || !/^[A-Za-z0-9-]+$/.test(key)) continue;
    if (FORBIDDEN_CUSTOM_HEADERS.has(key.toLowerCase())) continue;
    if (typeof rawVal !== 'string') continue;
    const val = rawVal.trim();
    if (!val || /[\r\n]/.test(val)) continue;
    out[key] = val.slice(0, 1024);
  }
  return out;
}

// ============================================================================
// Actionable Error Classification
// ============================================================================

function parseRetryAfterMs(headers?: Headers): number | undefined {
  const raw = headers?.get('retry-after')?.trim();
  if (!raw) return undefined;
  const asSeconds = Number(raw);
  if (Number.isFinite(asSeconds) && asSeconds >= 0) {
    return Math.min(10_000, Math.max(200, Math.round(asSeconds * 1000)));
  }
  const asDate = Date.parse(raw);
  if (Number.isFinite(asDate)) {
    const delta = asDate - Date.now();
    if (delta > 0) return Math.min(10_000, Math.max(200, delta));
  }
  return undefined;
}

// Never include raw provider diagnostics in client or audit errors. They can
// contain document text, server credentials or arbitrary custom headers.
function invalidProviderResponse(message = '模型服务返回的数据格式无效'): LlmError {
  return new LlmError({
    message,
    statusCode: 502,
    code: 'UNKNOWN',
    hint: '请检查模型服务的协议和接口路径，确认返回完整有效的数据后重试。',
  });
}

function checkProviderPayload(value: unknown, eventName?: string): Record<string, unknown> {
  if (!isPlainJsonObject(value)) throw invalidProviderResponse();
  const response = isPlainJsonObject(value.response) ? value.response : undefined;
  const failure = (type: unknown) =>
    type === 'error' || type === 'response.failed' || type === 'response.cancelled' || type === 'response.canceled';
  const failed = (status: unknown) => status === 'error' || status === 'failed' || status === 'cancelled' || status === 'canceled';
  if (
    failure(eventName) || failure(value.type) || failed(value.status) || failed(response?.status) ||
    value.error || response?.error
  ) {
    throw invalidProviderResponse('模型服务返回错误，已丢弃本次生成的内容');
  }
  return value;
}

async function readProviderJson(response: Response): Promise<Record<string, unknown>> {
  try {
    return checkProviderPayload(await response.json());
  } catch (error) {
    if (error instanceof SyntaxError) throw invalidProviderResponse();
    throw error;
  }
}

export function isToolsUnsupportedMessage(text: string): boolean {
  return /does not support tools|tool[_ ]?use is not supported|tools (?:are|is) not supported|function[_ ]?call(?:ing)? (?:is|are) not supported|unknown field ["']?tools["']?|unrecognized request argument.*tools|unsupported parameter.*tools/i.test(
    text,
  );
}

export function isStreamOptionsUnsupportedMessage(text: string): boolean {
  return /stream_options|include_usage/i.test(text);
}

export function classifyUpstreamHttpError(params: {
  status: number;
  rawBody: string;
  headers?: Headers;
  host: string;
  protocol: AiProviderProtocol;
  model: string;
}): LlmError {
  const { status, rawBody, headers, host, model } = params;
  const retryAfterMs = parseRetryAfterMs(headers);

  if (status === 401) {
    return new LlmError({
      message: 'API Key 认证失败（HTTP 401）',
      statusCode: 502,
      code: 'AUTH_ERROR',
      hint: '请打开「模型设置」核对 API Key 是否正确、无多余空格，并确认密钥未过期或被吊销。',
      upstreamStatus: status,
      retryable: false,
    });
  }
  if (status === 402) {
    return new LlmError({
      message: '模型账户余额不足或额度已用尽（HTTP 402）',
      statusCode: 502,
      code: 'BILLING_ERROR',
      hint: '请前往模型服务商控制台检查账户余额或付费计划，或切换到其他可用模型。',
      upstreamStatus: status,
      retryable: false,
    });
  }
  if (status === 403) {
    return new LlmError({
      message: `无权访问模型「${model}」或地区受限（HTTP 403）`,
      statusCode: 502,
      code: 'PERMISSION_ERROR',
      hint: `请确认当前 API Key 具备调用「${model}」的权限，或检查组织/地区访问策略。`,
      upstreamStatus: status,
      retryable: false,
    });
  }
  if (status === 404) {
    return new LlmError({
      message: `模型「${model}」不存在或接口路径无效（HTTP 404）`,
      statusCode: 502,
      code: 'MODEL_NOT_FOUND',
      hint: '请核对模型名称拼写、Base URL 路径（如 /v1 或 Azure Deployment 名称），可点击「刷新模型列表」选择可用模型。',
      upstreamStatus: status,
      retryable: false,
    });
  }
  if (status === 429) {
    return new LlmError({
      message: '模型服务触发限流（HTTP 429）',
      statusCode: 429,
      code: 'RATE_LIMITED',
      hint: '当前模型请求过于频繁或达到配额上限，请稍后重试，或在「模型设置」中配置备用模型自动切换。',
      upstreamStatus: status,
      retryable: true,
      retryAfterMs,
    });
  }
  if (status === 400 || status === 422) {
    if (isToolsUnsupportedMessage(rawBody)) {
      return new LlmError({
        message: `模型「${model}」不支持原生工具调用（HTTP ${status}）`,
        statusCode: 502,
        code: 'TOOLS_UNSUPPORTED',
        hint: '当前模型不支持原生 Function Calling，系统将尝试以兼容文本模式执行，或请切换支持工具调用的模型。',
        upstreamStatus: status,
        retryable: false,
      });
    }
    if (/context[_ ]length|maximum context|too many tokens|token limit|prompt is too long|exceeds.*context/i.test(rawBody)) {
      return new LlmError({
        message: `输入内容超出模型上下文上限（HTTP ${status}）`,
        statusCode: 400,
        code: 'CONTEXT_LENGTH',
        hint: '建议开启「仅传表头」隐私模式、清空历史上下文，或切换支持 128K/1M 长上下文的模型。',
        upstreamStatus: status,
        retryable: false,
      });
    }
    return new LlmError({
      message: `模型拒绝了请求参数（HTTP ${status}）`,
      statusCode: 502,
      code: 'BAD_REQUEST',
      hint: '请检查所选「协议格式」、模型名称、API Version 与高级参数是否与目标服务商匹配。',
      upstreamStatus: status,
      retryable: false,
    });
  }
  if (status === 408 || status === 500 || status === 502 || status === 503 || status === 504 || status === 529) {
    return new LlmError({
      message: `模型服务（${host}）暂时过载或不可用（HTTP ${status}）`,
      statusCode: 502,
      code: 'UPSTREAM_OVERLOADED',
      hint: '上游服务商正在波动，系统已自动重试；如持续异常请稍后再试或切换至备用模型。',
      upstreamStatus: status,
      retryable: true,
      retryAfterMs,
    });
  }
  return new LlmError({
    message: `模型服务返回异常状态码 HTTP ${status}`,
    statusCode: 502,
    code: 'UNKNOWN',
    hint: '请检查 Base URL、协议格式与服务商状态页。',
    upstreamStatus: status,
    retryable: false,
  });
}

export function classifyUpstreamNetworkError(
  err: unknown,
  host: string,
  abortedByClient: boolean,
): LlmError {
  if (abortedByClient) {
    return new LlmError({
      message: '请求已取消',
      statusCode: 499,
      code: 'ABORTED',
      hint: '已主动停止本次生成。',
      retryable: false,
    });
  }
  if (err instanceof LlmError) return err;
  const e = err as { name?: string; message?: string; code?: string; cause?: { code?: string; message?: string } };
  const causeCode = e?.cause?.code ?? e?.code ?? '';
  const msg = `${e?.message ?? ''} ${e?.cause?.message ?? ''}`.trim();

  if (e?.name === 'TimeoutError' || e?.name === 'AbortError' || causeCode === 'UND_ERR_HEADERS_TIMEOUT' || causeCode === 'UND_ERR_BODY_TIMEOUT') {
    return new LlmError({
      message: `连接或等待模型（${host}）响应超时`,
      statusCode: 504,
      code: 'TIMEOUT',
      hint: '请检查网络连通性、缩短输入范围或切换响应更快的模型。',
      retryable: true,
    });
  }

  if (/unexpected redirect/i.test(msg)) {
    return new LlmError({
      message: '模型服务地址发生重定向，已停止本次请求',
      statusCode: 502,
      code: 'BAD_REQUEST',
      hint: '请将 Base URL 配置为最终服务地址，避免将凭据和文档内容转发到其他地址。',
    });
  }

  if (causeCode === 'ECONNREFUSED' || /ECONNREFUSED/i.test(msg)) {
    const hostname = host.startsWith('[') ? host.slice(1, host.indexOf(']')) : host.split(':')[0];
    const local = isLocalOrPrivateHost(hostname);
    return new LlmError({
      message: `无法连接模型服务（${host}）：连接被拒绝`,
      statusCode: 502,
      code: 'NETWORK_ERROR',
      hint: local
        ? '请确认本机或内网的 Ollama / LM Studio / vLLM 服务已启动，并检查监听端口是否正确。'
        : '目标主机拒绝连接，请核对 Base URL 主机名与端口是否正确。',
      retryable: false,
    });
  }

  if (causeCode === 'ENOTFOUND' || /ENOTFOUND|getaddrinfo/i.test(msg)) {
    return new LlmError({
      message: `无法解析模型域名（${host}）`,
      statusCode: 502,
      code: 'NETWORK_ERROR',
      hint: '请检查 Base URL 域名拼写是否正确，并确认服务端具备正常 DNS / 外网访问能力。',
      retryable: false,
    });
  }

  const isTransientSocket = /ECONNRESET|ETIMEDOUT|EPIPE|UND_ERR_SOCKET|socket hang up/i.test(
    `${causeCode} ${msg}`,
  );
  return new LlmError({
    message: `连接模型服务（${host}）失败`,
    statusCode: 502,
    code: 'NETWORK_ERROR',
    hint: isTransientSocket
      ? '上游网络连接中途断开，请重试或配置备用模型。'
      : '请检查网络代理、TLS 证书与 Base URL 设置。',
    retryable: isTransientSocket,
  });
}

// ============================================================================
// State-Machine JSON Repair, Tool Argument Parsing & Gemini Schema Sanitizer
// ============================================================================

export interface JsonRepairResult {
  parsed: Record<string, unknown> | null;
  repaired: boolean;
  error?: string;
}

function isPlainJsonObject(val: unknown): val is Record<string, unknown> {
  return Boolean(val && typeof val === 'object' && !Array.isArray(val));
}

function mapOuterStructuralChar(ch: string): string {
  switch (ch) {
    case '｛':
      return '{';
    case '｝':
      return '}';
    case '［':
      return '[';
    case '］':
      return ']';
    case '：':
      return ':';
    case '，':
      return ',';
    default:
      return ch;
  }
}

/**
 * State-machine sanitizer that extracts & repairs a JSON object starting at `startIndex`
 * (where `input[startIndex]` is `{` or `｛`). Handles:
 *  - `//` and `/* *\/` comments outside strings
 *  - raw unescaped `\n`, `\r`, `\t`, and control chars inside strings
 *  - invalid backslash escapes inside strings
 *  - outer fullwidth structural punctuation (`｛｝［］：，`) -> ASCII
 *  - single-quoted keys/values and unquoted object keys (`{op:"add_slide"}`)
 *  - Python/JS literal quirks (`True`/`False`/`None`/`undefined`/`NaN`)
 *  - trailing commas before `}` or `]`
 *  - truncated streams (unclosed quotes, trailing colons/commas/dangling keys, unclosed `{`/`[`)
 */
function sanitizeJsonObjectSlice(
  input: string,
  startIndex: number,
): { json: string; endIndex: number } {
  const out: string[] = [];
  const stack: Array<'{' | '['> = [];
  let lastToken: 'start' | '{' | '[' | ',' | ':' | 'key' | 'value' = 'start';
  let lastKeyStartIdx = -1;
  let i = startIndex;

  const isKeyPosition = () =>
    stack.length > 0 && stack[stack.length - 1] === '{' && (lastToken === '{' || lastToken === ',');

  const consumeQuotedString = (quoteKind: '"' | "'" | '“') => {
    const asKey = isKeyPosition();
    if (asKey) lastKeyStartIdx = out.length;
    out.push('"');
    i += 1;

    while (i < input.length) {
      const c = input[i];
      if (c === '\\') {
        if (i + 1 >= input.length) {
          // Dangling escape at EOF — drop it so closing quote is not escaped
          i += 1;
          break;
        }
        const next = input[i + 1];
        if (next === "'" && (quoteKind === "'" || quoteKind === '"')) {
          out.push("'");
          i += 2;
          continue;
        }
        if (next === '"') {
          out.push('\\"');
          i += 2;
          continue;
        }
        if (next === '\\' || next === '/' || next === 'b' || next === 'f' || next === 'n' || next === 'r' || next === 't') {
          out.push('\\', next);
          i += 2;
          continue;
        }
        if (next === 'u') {
          const hex = input.slice(i + 2, i + 6);
          if (/^[0-9a-fA-F]{4}$/.test(hex)) {
            out.push('\\u', hex);
            i += 6;
          } else {
            out.push('\\\\u');
            i += 2;
          }
          continue;
        }
        if (next === '\r' || next === '\n') {
          out.push('\\n');
          i += next === '\r' && input[i + 2] === '\n' ? 3 : 2;
          continue;
        }
        // Escape stray backslash before non-JSON escape chars (e.g. `\_`, `\d`)
        out.push('\\\\', next);
        i += 2;
        continue;
      }

      if (
        (quoteKind === '"' && c === '"') ||
        (quoteKind === "'" && c === "'") ||
        (quoteKind === '“' && (c === '”' || c === '"'))
      ) {
        i += 1;
        break;
      }

      if (c === '"') {
        out.push('\\"');
        i += 1;
        continue;
      }
      if (c === '\r') {
        if (input[i + 1] === '\n') i += 1;
        out.push('\\n');
        i += 1;
        continue;
      }
      if (c === '\n') {
        out.push('\\n');
        i += 1;
        continue;
      }
      if (c === '\t') {
        out.push('\\t');
        i += 1;
        continue;
      }
      const code = c.charCodeAt(0);
      if (code < 0x20) {
        out.push(`\\u${code.toString(16).padStart(4, '0')}`);
        i += 1;
        continue;
      }
      out.push(c);
      i += 1;
    }

    out.push('"');
    lastToken = asKey ? 'key' : 'value';
  };

  const skipWhitespaceAndComments = (pos: number): number => {
    let p = pos;
    while (p < input.length) {
      const ch = input[p];
      if (/\s/.test(ch)) {
        p += 1;
        continue;
      }
      if (ch === '/' && input[p + 1] === '/') {
        p += 2;
        while (p < input.length && input[p] !== '\n') p += 1;
        continue;
      }
      if (ch === '/' && input[p + 1] === '*') {
        p += 2;
        while (p < input.length && !(input[p] === '*' && input[p + 1] === '/')) p += 1;
        if (p < input.length) p += 2;
        continue;
      }
      break;
    }
    return p;
  };

  while (i < input.length) {
    const nextPos = skipWhitespaceAndComments(i);
    if (nextPos !== i) {
      i = nextPos;
      if (i >= input.length) break;
    }

    const rawCh = input[i];
    const ch = mapOuterStructuralChar(rawCh);

    if (ch === '{') {
      stack.push('{');
      out.push('{');
      lastToken = '{';
      i += 1;
      continue;
    }
    if (ch === '[') {
      stack.push('[');
      out.push('[');
      lastToken = '[';
      i += 1;
      continue;
    }
    if (ch === '}' || ch === ']') {
      if (lastToken === ',') {
        while (out.length > 0 && out[out.length - 1] === ',') out.pop();
      } else if (lastToken === ':') {
        out.push('null');
      } else if (ch === '}' && lastToken === 'key' && lastKeyStartIdx >= 0) {
        out.length = lastKeyStartIdx;
        while (out.length > 0 && out[out.length - 1] === ',') out.pop();
      }
      if (stack.length > 0) {
        const expected = stack[stack.length - 1] === '{' ? '}' : ']';
        if (expected === ch) {
          stack.pop();
          out.push(ch);
        } else {
          // Close mismatched inner opener if present
          const openerNeeded = ch === '}' ? '{' : '[';
          const matchIdx = stack.lastIndexOf(openerNeeded);
          if (matchIdx >= 0) {
            while (stack.length > matchIdx) {
              const popped = stack.pop()!;
              out.push(popped === '{' ? '}' : ']');
            }
          } else {
            i += 1;
            continue;
          }
        }
      }
      lastToken = 'value';
      lastKeyStartIdx = -1;
      i += 1;
      if (stack.length === 0) break;
      continue;
    }
    if (ch === ':') {
      out.push(':');
      lastToken = ':';
      lastKeyStartIdx = -1;
      i += 1;
      continue;
    }
    if (ch === ',') {
      if (lastToken === ',' || lastToken === '{' || lastToken === '[') {
        i += 1;
        continue;
      }
      out.push(',');
      lastToken = ',';
      i += 1;
      continue;
    }
    if (rawCh === '"' || rawCh === "'" || rawCh === '“') {
      consumeQuotedString(rawCh);
      continue;
    }

    // Unquoted object key (e.g. `{op: "add_slide", slideIndex: 1}`)
    if (isKeyPosition()) {
      const startKey = i;
      while (i < input.length) {
        const mc = mapOuterStructuralChar(input[i]);
        if (/\s/.test(mc) || mc === ':' || mc === ',' || mc === '}' || mc === ']' || mc === '{' || mc === '[') {
          break;
        }
        i += 1;
      }
      const keyName = input.slice(startKey, i).trim();
      const afterKeyPos = skipWhitespaceAndComments(i);
      if (keyName && afterKeyPos < input.length && mapOuterStructuralChar(input[afterKeyPos]) === ':') {
        lastKeyStartIdx = out.length;
        out.push(JSON.stringify(keyName));
        lastToken = 'key';
        i = afterKeyPos;
        continue;
      }
      if (afterKeyPos >= input.length) {
        // Truncated unquoted key at EOF — let EOF cleanup finish cleanly
        i = input.length;
        break;
      }
      // Unexpected token in key position — guarantee forward progress
      if (i === startKey) i += 1;
      continue;
    }

    // Numeric literal (including optional leading `+`, leading zeros like `01`, or trailing decimal point)
    if (ch === '-' || ch === '+' || (ch >= '0' && ch <= '9')) {
      const numMatch = input.slice(i).match(/^([+-]?)(?:(\d+)(?:\.(\d*))?|\.(\d+))(?:[eE]([+-]?\d+))?/);
      if (numMatch) {
        const [full, sign, intPart, fracPart, leadFrac, expPart] = numMatch;
        const neg = sign === '-' ? '-' : '';
        const cleanInt = intPart !== undefined ? (intPart.replace(/^0+(?=\d)/, '') || '0') : '0';
        const frac = fracPart && fracPart.length > 0 ? `.${fracPart}` : leadFrac ? `.${leadFrac}` : '';
        const exp = expPart ? `e${expPart}` : '';
        out.push(`${neg}${cleanInt}${frac}${exp}`);
        lastToken = 'value';
        i += full.length;
        continue;
      }
      // Stray `-` / `+` at EOF
      if (i + 1 >= input.length) {
        i += 1;
        break;
      }
    }

    // Bare keywords or unquoted identifier values
    const identMatch = input.slice(i).match(/^[A-Za-z_$\u4e00-\u9fff][A-Za-z0-9_$\-\u4e00-\u9fff]*/);
    if (identMatch) {
      const token = identMatch[0];
      const lower = token.toLowerCase();
      i += token.length;
      if (lower === 'true') {
        out.push('true');
        lastToken = 'value';
      } else if (lower === 'false') {
        out.push('false');
        lastToken = 'value';
      } else if (lower === 'null' || lower === 'none' || lower === 'undefined' || lower === 'nan' || lower === 'infinity') {
        out.push('null');
        lastToken = 'value';
      } else if (i >= input.length && ('true'.startsWith(lower) || 'false'.startsWith(lower) || 'null'.startsWith(lower))) {
        out.push('true'.startsWith(lower) ? 'true' : 'false'.startsWith(lower) ? 'false' : 'null');
        lastToken = 'value';
      } else {
        // Tolerate unquoted identifier value (e.g. `{op: add_slide}`)
        out.push(JSON.stringify(token));
        lastToken = 'value';
      }
      continue;
    }

    // Unknown stray byte — skip so we always make progress
    i += 1;
  }

  // EOF truncation balancing
  if (stack.length > 0) {
    if (lastToken === ',') {
      while (out.length > 0 && out[out.length - 1] === ',') out.pop();
    } else if (lastToken === ':') {
      out.push('null');
    } else if (lastToken === 'key' && lastKeyStartIdx >= 0) {
      out.length = lastKeyStartIdx;
      while (out.length > 0 && out[out.length - 1] === ',') out.pop();
    }
    while (stack.length > 0) {
      const opener = stack.pop()!;
      out.push(opener === '{' ? '}' : ']');
    }
  }

  return { json: out.join(''), endIndex: i };
}

function tryUnwrapDoubleEncodedString(raw: string): string | null {
  const s = raw.trim();
  if (s.length < 2) return null;
  const quote = s[0];
  if (quote !== '"' && quote !== "'") return null;

  // Try direct JSON.parse first if double-quoted
  if (quote === '"') {
    try {
      const unwrapped = JSON.parse(s) as unknown;
      if (typeof unwrapped === 'string') return unwrapped;
    } catch {
      // Fall through to manual unescape for truncated/dirty double-encoded strings
    }
  }

  const endIdx = s.endsWith(quote) && !s.endsWith(`\\${quote}`) ? s.length - 1 : s.length;
  const inner = s.slice(1, endIdx);
  if (!inner.includes('{') && !inner.includes('｛')) return null;
  return inner
    .replace(/\\"/g, '"')
    .replace(/\\'/g, "'")
    .replace(/\\n/g, '\n')
    .replace(/\\r/g, '\r')
    .replace(/\\t/g, '\t')
    .replace(/\\\\/g, '\\');
}

/**
 * Zero-dependency state-machine JSON repair & parser for LLM tool calls and structured outputs.
 * Guarantees returning either a plain JS object (`parsed`) or `{ parsed: null, error }`.
 */
export function repairAndParseJsonObject(raw: string): JsonRepairResult {
  if (typeof raw !== 'string') {
    return { parsed: null, repaired: false, error: 'Input is not a string' };
  }
  const stripped = raw.replace(/^[\uFEFF\u200B-\u200D]+|[\uFEFF\u200B-\u200D]+$/g, '').trim();
  if (!stripped) {
    return { parsed: null, repaired: false, error: 'Empty JSON string' };
  }

  // Fast path: strict JSON.parse (also unwraps valid double-encoded JSON strings up to depth 3)
  let lastError = 'Invalid JSON object';
  try {
    let cur: unknown = JSON.parse(stripped);
    let unwrapped = false;
    for (let depth = 0; depth < 3 && typeof cur === 'string'; depth++) {
      const innerRes = repairAndParseJsonObject(cur);
      if (innerRes.parsed) {
        return { parsed: innerRes.parsed, repaired: true };
      }
      unwrapped = true;
      break;
    }
    if (isPlainJsonObject(cur)) {
      return { parsed: cur, repaired: unwrapped || stripped !== raw.trim() };
    }
    lastError = Array.isArray(cur) ? 'Expected JSON object, got array' : `Expected JSON object, got ${typeof cur}`;
  } catch (err) {
    lastError = err instanceof Error ? err.message : 'JSON.parse failed';
  }

  // Gather prioritized candidate regions: markdown code fences -> unwrapped string -> full text
  const candidates: string[] = [];
  const pushCandidate = (c: string | null | undefined) => {
    const trimmed = c?.trim();
    if (trimmed && !candidates.includes(trimmed)) candidates.push(trimmed);
  };

  const closedFenceRe = /```(?:json|jsonc|json5|javascript|js|ts)?\s*([\s\S]*?)```/gi;
  let fm: RegExpExecArray | null;
  while ((fm = closedFenceRe.exec(stripped)) !== null) {
    pushCandidate(fm[1]);
  }
  const openFenceMatch = stripped.match(/```(?:json|jsonc|json5|javascript|js|ts)?\s*([\s\S]+)$/i);
  if (openFenceMatch) {
    pushCandidate(openFenceMatch[1]);
  }
  const unwrappedRoot = tryUnwrapDoubleEncodedString(stripped);
  if (unwrappedRoot) pushCandidate(unwrappedRoot);
  pushCandidate(stripped);

  for (const candidate of candidates) {
    // Check if candidate itself is a valid or double-encoded JSON string
    try {
      const direct = JSON.parse(candidate) as unknown;
      if (isPlainJsonObject(direct)) {
        return { parsed: direct, repaired: true };
      }
      if (typeof direct === 'string') {
        const inner = repairAndParseJsonObject(direct);
        if (inner.parsed) return { parsed: inner.parsed, repaired: true };
      }
    } catch {
      // Proceed to state-machine repair
    }

    const maybeUnwrapped = tryUnwrapDoubleEncodedString(candidate);
    const sources = maybeUnwrapped ? [maybeUnwrapped, candidate] : [candidate];

    for (const src of sources) {
      let searchFrom = 0;
      let attempts = 0;
      while (searchFrom < src.length && attempts < 6) {
        let braceIdx = -1;
        for (let k = searchFrom; k < src.length; k++) {
          if (src[k] === '{' || src[k] === '｛') {
            braceIdx = k;
            break;
          }
        }
        if (braceIdx < 0) break;
        attempts += 1;

        const { json, endIndex } = sanitizeJsonObjectSlice(src, braceIdx);
        try {
          const parsed = JSON.parse(json) as unknown;
          if (isPlainJsonObject(parsed)) {
            return { parsed, repaired: true };
          }
        } catch (err) {
          lastError = err instanceof Error ? err.message : lastError;
        }
        searchFrom = Math.max(braceIdx + 1, endIndex);
      }
    }
  }

  return { parsed: null, repaired: false, error: lastError };
}

export function parseToolArguments(raw: unknown): Record<string, unknown> {
  if (raw === undefined || raw === null) return {};
  if (typeof raw === 'object') {
    if (!Array.isArray(raw)) {
      return raw as Record<string, unknown>;
    }
    return { _parseError: '工具参数必须为 JSON 对象，不能为数组' };
  }
  if (typeof raw === 'string') {
    const trimmed = raw.trim();
    if (!trimmed) return {};
    const repaired = repairAndParseJsonObject(trimmed);
    if (repaired.parsed) {
      return repaired.parsed;
    }
    return {
      _parseError: repaired.error || '无法解析工具参数 JSON 对象',
      _rawArguments: trimmed.slice(0, 500),
    };
  }
  return { _parseError: `工具参数类型无效（${typeof raw}），预期为 JSON 对象` };
}

const GEMINI_UNSUPPORTED_SCHEMA_KEYS = new Set([
  '$schema',
  '$id',
  '$ref',
  '$defs',
  'definitions',
  'additionalProperties',
  'default',
  'examples',
  'title',
  'const',
  'minLength',
  'maxLength',
  'pattern',
  'minItems',
  'maxItems',
  'uniqueItems',
  'propertyNames',
]);

function getGeminiArrayItemProperties(fieldHint?: string): Record<string, unknown> {
  if (fieldHint === 'workspaceActions') {
    return {
      action: { type: 'string', description: 'rename_document|move_document|create_document|create_snapshot' },
      title: { type: 'string', description: 'Optional document title' },
      parentFolderId: { type: 'string', description: 'Optional org folder UUID or null' },
      orgName: { type: 'string', description: 'Optional org department name' },
      docType: { type: 'string', description: 'doc|sheet|slide|pdf' },
      templateId: { type: 'string', description: 'Optional Excel template ID' },
      label: { type: 'string', description: 'Optional snapshot label' },
      description: { type: 'string', description: 'Optional snapshot description' },
    };
  }
  if (fieldHint === 'operations' || fieldHint === 'sheetOperations') {
    return {
      op: {
        type: 'string',
        description:
          'Operation name: write_range|create_styled_table|add_total_row|add_calculated_column|fill_formula|format_range|add_chart|update_chart|delete_chart|auto_fit|set_filter|add_conditional_format|set_cell_note|set_freeze|create_sheet|rename_sheet|delete_sheet|merge_cells|set_column_width|set_row_height|insert_rows|delete_rows|insert_cols|delete_cols|clear_range|sort_range|deduplicate_rows|create_summary_sheet',
      },
      sheetName: { type: 'string', description: 'Target worksheet name' },
      name: { type: 'string', description: 'New sheet name for create_sheet' },
      newName: { type: 'string', description: 'New sheet name for rename_sheet' },
      startCell: { type: 'string', description: 'Top-left A1 cell, e.g. A1' },
      range: { type: 'string', description: 'A1 range, e.g. A1:F10' },
      sourceCell: { type: 'string', description: 'Source A1 cell for fill_formula' },
      targetRange: { type: 'string', description: 'Target A1 range for fill_formula' },
      formula: { type: 'string', description: 'Excel formula starting with =' },
      headers: { type: 'array', items: { type: 'string' }, description: 'Column headers for create_styled_table' },
      header: { type: 'string', description: 'Column header for add_calculated_column' },
      col: { type: 'string', description: 'Column letter, e.g. E' },
      theme: { type: 'string', description: 'Styled table theme: business|ocean|emerald|warm|slate' },
      chartType: { type: 'string', description: 'column|stacked_column|bar|line|area|pie|doughnut|combo|scatter' },
      title: { type: 'string', description: 'Chart or table title' },
      dataRange: { type: 'string', description: 'Chart source A1 range, e.g. A1:D10' },
      categoriesRange: { type: 'string', description: 'Explicit categories A1 range' },
      anchorCell: { type: 'string', description: 'Optional chart anchor cell, e.g. I2' },
      cell: { type: 'string', description: 'Cell reference for set_cell_note' },
      note: { type: 'string', description: 'Review note text for set_cell_note' },
      groupByCol: { type: 'string', description: 'Grouping column letter for create_summary_sheet' },
      targetSheetName: { type: 'string', description: 'Output summary sheet name' },
    };
  }
  if (fieldHint === 'wordOperations') {
    return {
      op: {
        type: 'string',
        description:
          'Operation name: insert_heading|insert_paragraph|insert_callout|insert_list|insert_table|insert_page_break|replace_section|append_markdown|prepend_markdown|insert_after_heading|replace_all_markdown|find_replace|generate_toc|cleanup_empty_lines',
      },
      markdown: { type: 'string', description: 'Markdown content' },
      headingMatch: { type: 'string', description: 'Existing heading substring to match' },
      afterHeading: { type: 'string', description: 'Optional heading substring to insert after' },
      keepHeading: { type: 'boolean', description: 'Keep original heading on replace_section' },
      title: { type: 'string', description: 'Callout title' },
      text: { type: 'string', description: 'Paragraph, heading, or callout text' },
      tone: { type: 'string', description: 'Callout tone: info|warning|success|danger' },
      level: { type: 'integer', description: 'Heading level 1-6' },
      style: { type: 'string', description: 'List style for insert_list: bullet|ordered|task' },
      align: { type: 'string', description: 'Paragraph align: left|center|right|justify' },
      headers: { type: 'array', items: { type: 'string' }, description: 'Table headers' },
      rows: { type: 'array', items: { type: 'array', items: { type: 'string' } }, description: 'Table rows' },
      headerBgColor: { type: 'string', description: 'Optional table header background hex' },
      stripeBgColor: { type: 'string', description: 'Optional table stripe background hex' },
      find: { type: 'string', description: 'Exact text to find' },
      replace: { type: 'string', description: 'Replacement text' },
      replaceAll: { type: 'boolean', description: 'Replace all matches flag' },
    };
  }
  if (fieldHint === 'slideOperations') {
    return {
      op: {
        type: 'string',
        description:
          'Operation name: build_cover_slide|build_dashboard_slide|build_comparison_slide|build_timeline_slide|build_two_column_slide|add_slide|update_slide|add_element|add_chart|add_table|add_shape|add_line|update_element|delete_element|duplicate_slide|delete_slide',
      },
      slideIndex: { type: 'integer', description: '1-based slide index' },
      title: { type: 'string', description: 'Slide or chart title' },
      subtitle: { type: 'string', description: 'Slide subtitle' },
      presenter: { type: 'string', description: 'Cover presenter name' },
      date: { type: 'string', description: 'Cover date text' },
      footer: { type: 'string', description: 'Bottom footnote bar text' },
      conclusion: { type: 'string', description: 'Bottom takeaway banner for comparison slide' },
      bodyText: { type: 'string', description: 'Plain text slide body (omit when placing cards/charts/tables)' },
      notes: { type: 'string', description: 'Speaker notes' },
      theme: { type: 'string', description: 'High-level slide theme: light|dark|executive' },
      elementType: { type: 'string', description: 'title|text|card' },
      elementId: { type: 'string', description: 'Existing element id for update_element/delete_element' },
      content: { type: 'string', description: 'Element or shape text content' },
      chartType: { type: 'string', description: 'col|bar|line|area|pie|doughnut' },
      presetGeom: { type: 'string', description: 'ECMA-376 preset geometry name, e.g. chevron, roundRect' },
      x: { type: 'number', description: 'X coordinate on 960x540 canvas' },
      y: { type: 'number', description: 'Y coordinate on 960x540 canvas' },
      w: { type: 'number', description: 'Width in px' },
      h: { type: 'number', description: 'Height in px' },
      bgColor: { type: 'string', description: 'Background hex color' },
      textColor: { type: 'string', description: 'Text hex color' },
      categories: { type: 'array', items: { type: 'string' }, description: 'Chart category labels' },
      headers: { type: 'array', items: { type: 'string' }, description: 'Table headers' },
      rows: { type: 'array', items: { type: 'array', items: { type: 'string' } }, description: 'Table rows' },
    };
  }
  if (fieldHint === 'pdfOperations') {
    return {
      op: { type: 'string', description: 'add_note|add_highlight|add_underline|add_strikeout|add_rect|add_stamp' },
      page: { type: 'integer', description: '1-based PDF page number' },
      x: { type: 'number', description: 'Normalized 0..1 X coordinate' },
      y: { type: 'number', description: 'Normalized 0..1 Y coordinate' },
      width: { type: 'number', description: 'Normalized 0..1 width' },
      height: { type: 'number', description: 'Normalized 0..1 height' },
      text: { type: 'string', description: 'Review note text or stamp text (e.g. APPROVED / 已审核)' },
      color: { type: 'string', description: 'Hex color, e.g. #FEF08A' },
      opacity: { type: 'number', description: 'Optional 0.05..1 opacity' },
      strokeWidth: { type: 'number', description: 'Optional stroke width for rect/stamp' },
    };
  }
  return {
    op: { type: 'string', description: 'Operation name' },
  };
}

export function sanitizeGeminiSchema(
  schema: Record<string, unknown>,
  fieldHint?: string,
): Record<string, unknown> | undefined {
  const out: Record<string, unknown> = {};

  for (const [key, val] of Object.entries(schema)) {
    if (GEMINI_UNSUPPORTED_SCHEMA_KEYS.has(key) || val === undefined) continue;

    if (key === 'type') {
      if (Array.isArray(val)) {
        const nonNull = val.filter((v) => v !== 'null');
        if (nonNull.length > 0) out.type = String(nonNull[0]);
        if (val.includes('null')) out.nullable = true;
      } else {
        out.type = val;
      }
      continue;
    }

    if (key === 'properties' && val && typeof val === 'object' && !Array.isArray(val)) {
      const sanitizedProps: Record<string, unknown> = {};
      for (const [propName, propSchema] of Object.entries(val as Record<string, unknown>)) {
        if (propSchema && typeof propSchema === 'object' && !Array.isArray(propSchema)) {
          const cleaned = sanitizeGeminiSchema(propSchema as Record<string, unknown>, propName);
          if (cleaned) sanitizedProps[propName] = cleaned;
        }
      }
      if (Object.keys(sanitizedProps).length > 0) {
        out.properties = sanitizedProps;
      }
      continue;
    }

    if (key === 'items' && val && typeof val === 'object' && !Array.isArray(val)) {
      const cleanedItem = sanitizeGeminiSchema(val as Record<string, unknown>, fieldHint);
      if (cleanedItem) {
        // Gemini rejects `{ type: 'object' }` inside array items when `properties` is missing/empty.
        if (cleanedItem.type === 'object' && !cleanedItem.properties) {
          cleanedItem.properties = getGeminiArrayItemProperties(fieldHint);
        }
        out.items = cleanedItem;
      }
      continue;
    }

    if (key === 'required' && Array.isArray(val)) {
      const req = val.filter((x): x is string => typeof x === 'string' && x.length > 0);
      if (req.length > 0) out.required = req;
      continue;
    }

    out[key] = val;
  }

  // If this is a top-level/nested object schema with empty properties, omit properties (and required)
  if (out.type === 'object' && (!out.properties || Object.keys(out.properties as Record<string, unknown>).length === 0)) {
    delete out.properties;
    delete out.required;
  }

  return out;
}

// ============================================================================
// Anthropic Strict Alternation & Non-Empty Block Normalizer
// ============================================================================

type AnthropicBlock = Record<string, unknown>;

export function normalizeAnthropicMessages(
  messages: LlmMessage[],
): Array<{ role: 'user' | 'assistant'; content: AnthropicBlock[] }> {
  const result: Array<{ role: 'user' | 'assistant'; content: AnthropicBlock[] }> = [];

  const pushBlocks = (role: 'user' | 'assistant', blocks: AnthropicBlock[]) => {
    if (blocks.length === 0) return;
    const prev = result[result.length - 1];
    if (prev && prev.role === role) {
      prev.content.push(...blocks);
    } else {
      result.push({ role, content: [...blocks] });
    }
  };

  for (const m of messages) {
    if (m.role === 'system') continue;
    if (m.role === 'user') {
      const text = m.content.trim();
      pushBlocks('user', [{ type: 'text', text: text || '继续' }]);
    } else if (m.role === 'assistant') {
      const blocks: AnthropicBlock[] = [];
      if (m.thinkingBlocks && m.thinkingBlocks.length > 0) {
        for (const tb of m.thinkingBlocks) {
          if (tb.type === 'redacted_thinking' && tb.data) {
            blocks.push({ type: 'redacted_thinking', data: tb.data });
          } else if (tb.type === 'thinking' && tb.thinking) {
            blocks.push({
              type: 'thinking',
              thinking: tb.thinking,
              ...(tb.signature ? { signature: tb.signature } : {}),
            });
          }
        }
      }
      if (m.content && m.content.trim().length > 0) {
        blocks.push({ type: 'text', text: m.content });
      }
      if (m.toolCalls && m.toolCalls.length > 0) {
        for (const tc of m.toolCalls) {
          blocks.push({
            type: 'tool_use',
            id: tc.id,
            name: tc.name,
            input: tc.arguments,
          });
        }
      }
      if (blocks.length > 0) {
        pushBlocks('assistant', blocks);
      }
    } else if (m.role === 'tool') {
      pushBlocks('user', [
        {
          type: 'tool_result',
          tool_use_id: m.toolCallId,
          content: m.content || '{}',
        },
      ]);
    }
  }

  // Anthropic requires the first message to be from role "user"
  if (result.length > 0 && result[0].role !== 'user') {
    result.unshift({ role: 'user', content: [{ type: 'text', text: '请开始处理。' }] });
  }

  return result;
}

// ============================================================================
// Non-Tool-Calling Local Model Text Contract Fallback
// ============================================================================

function buildTextToolContractPrompt(tools: LlmToolSchema[]): string {
  const specs = tools
    .map((t) => {
      const props = (t.parameters.properties as Record<string, { description?: string }> | undefined) ?? {};
      const keys = Object.keys(props);
      const paramHint = keys.length > 0 ? `参数字段: ${keys.join(', ')}` : '无参数: {}';
      return `- ${t.name}: ${t.description} (${paramHint})`;
    })
    .join('\n');

  return [
    '【兼容文本工具调用协议】当前模型接口不支持原生 Function Calling。',
    '如需调用以下任意工具，请在回复中严格输出一个或多个 XML 标签块（JSON 必须合法且双引号闭合）：',
    '<tool_call>{"name":"工具名","arguments":{...}}</tool_call>',
    '可用工具列表：',
    specs,
    '若不需要调用工具，直接用中文自然回复即可。',
  ].join('\n');
}

function convertMessagesForNoTools(messages: LlmMessage[], tools: LlmToolSchema[]): LlmMessage[] {
  const contract = buildTextToolContractPrompt(tools);
  const out: LlmMessage[] = [];
  let appendedToSystem = false;

  for (const m of messages) {
    if (m.role === 'system') {
      if (!appendedToSystem) {
        out.push({ role: 'system', content: `${m.content}\n\n${contract}` });
        appendedToSystem = true;
      } else {
        out.push(m);
      }
    } else if (m.role === 'assistant') {
      const parts: string[] = [];
      if (m.content) parts.push(m.content);
      if (m.toolCalls && m.toolCalls.length > 0) {
        for (const tc of m.toolCalls) {
          parts.push(`<tool_call>${JSON.stringify({ name: tc.name, arguments: tc.arguments })}</tool_call>`);
        }
      }
      out.push({ role: 'assistant', content: parts.join('\n') || '（调用工具）' });
    } else if (m.role === 'tool') {
      out.push({
        role: 'user',
        content: `[工具 ${m.name} 返回结果]\n${m.content}`,
      });
    } else {
      out.push(m);
    }
  }

  if (!appendedToSystem) {
    out.unshift({ role: 'system', content: contract });
  }
  return out;
}

function parseJsonArrayOrObjects(raw: string): Array<Record<string, unknown>> {
  const trimmed = raw.trim();
  if (!trimmed) return [];
  if (trimmed.startsWith('[') || trimmed.startsWith('［')) {
    const wrapped = repairAndParseJsonObject(`{"items":${trimmed}}`);
    if (wrapped.parsed && Array.isArray(wrapped.parsed.items)) {
      return wrapped.parsed.items.filter((item): item is Record<string, unknown> => isPlainJsonObject(item));
    }
  }
  const single = repairAndParseJsonObject(trimmed);
  if (single.parsed) return [single.parsed];
  return [];
}

function findBalancedEnd(src: string, openIdx: number, openChar: '{' | '[', closeChar: '}' | ']'): number {
  let depth = 0;
  let inQuote: '"' | "'" | null = null;
  for (let i = openIdx; i < src.length; i++) {
    const ch = mapOuterStructuralChar(src[i]);
    if (inQuote) {
      if (ch === '\\') {
        i += 1;
        continue;
      }
      if (src[i] === inQuote) inQuote = null;
      continue;
    }
    if (src[i] === '"' || src[i] === "'") {
      inQuote = src[i] as '"' | "'";
      continue;
    }
    if (ch === openChar) depth += 1;
    else if (ch === closeChar) {
      depth -= 1;
      if (depth === 0) return i + 1;
    }
  }
  return src.length;
}

export function parseTextToolCalls(
  rawText: string,
  allowedToolNames?: Set<string>,
): { cleanText: string; toolCalls: LlmToolCall[] } {
  const toolCalls: LlmToolCall[] = [];
  let working = rawText;

  const isAllowedToolName = (name: string): boolean => {
    const clean = name.trim();
    if (!clean) return false;
    if (allowedToolNames) return allowedToolNames.has(clean);
    return /^[A-Za-z_][A-Za-z0-9_-]{1,63}$/.test(clean);
  };

  const extractCallsFromObject = (
    parsed: Record<string, unknown>,
    opts: { allowDirectStagePlan?: boolean; requireExplicitArgs?: boolean } = {},
  ): LlmToolCall[] => {
    const fnObj = isPlainJsonObject(parsed.function) ? parsed.function : null;
    const rawName =
      typeof parsed.name === 'string'
        ? parsed.name
        : typeof fnObj?.name === 'string'
          ? fnObj.name
          : typeof parsed.tool === 'string'
            ? parsed.tool
            : typeof parsed.tool_name === 'string'
              ? parsed.tool_name
              : '';
    const name = rawName.trim();
    const hasExplicitArgs =
      'arguments' in parsed ||
      'parameters' in parsed ||
      'input' in parsed ||
      'args' in parsed ||
      Boolean(fnObj && ('arguments' in fnObj || 'parameters' in fnObj));

    if (name && isAllowedToolName(name) && (!opts.requireExplicitArgs || hasExplicitArgs)) {
      const rawArgs =
        parsed.arguments ??
        parsed.parameters ??
        parsed.input ??
        parsed.args ??
        fnObj?.arguments ??
        fnObj?.parameters ??
        {};
      return [
        {
          id: `txt_tc_${toolCalls.length + 1}`,
          name,
          arguments: parseToolArguments(rawArgs),
        },
      ];
    }

    if (
      opts.allowDirectStagePlan &&
      isAllowedToolName('stage_plan') &&
      (Array.isArray(parsed.operations) ||
        Array.isArray(parsed.sheetOperations) ||
        Array.isArray(parsed.wordOperations) ||
        Array.isArray(parsed.slideOperations) ||
        Array.isArray(parsed.pdfOperations) ||
        Array.isArray(parsed.workspaceActions))
    ) {
      return [
        {
          id: `txt_tc_${toolCalls.length + 1}`,
          name: 'stage_plan',
          arguments: parsed,
        },
      ];
    }
    return [];
  };

  const pushExtracted = (items: Array<Record<string, unknown>>, opts?: { allowDirectStagePlan?: boolean; requireExplicitArgs?: boolean }) => {
    let added = 0;
    for (const item of items) {
      const extracted = extractCallsFromObject(item, opts);
      for (const tc of extracted) {
        toolCalls.push({ ...tc, id: `txt_tc_${toolCalls.length + 1}` });
        added += 1;
      }
    }
    return added;
  };

  // 1. Parse closed <tool_call>...</tool_call> and <function_call>...</function_call> blocks
  const closedXmlRegex = /<(tool_call|function_call)\b[^>]*>\s*([\s\S]*?)\s*<\/\1>/gi;
  working = working.replace(closedXmlRegex, (full, _tag: string, inner: string) => {
    const items = parseJsonArrayOrObjects(inner);
    const added = pushExtracted(items, { allowDirectStagePlan: true });
    return added > 0 ? '' : full;
  });

  // 2. Parse [TOOL_CALLS][...] or [TOOL_CALLS]{...} (Mistral / Qwen / Ollama style)
  const bracketMarkerRe = /\[TOOL_CALLS\]/gi;
  let bm: RegExpExecArray | null;
  const spansToRemove: Array<[number, number]> = [];
  while ((bm = bracketMarkerRe.exec(working)) !== null) {
    let pos = bm.index + bm[0].length;
    while (pos < working.length && /\s/.test(working[pos])) pos += 1;
    if (pos >= working.length) break;
    const ch = mapOuterStructuralChar(working[pos]);
    if (ch !== '[' && ch !== '{') continue;
    const endPos = findBalancedEnd(working, pos, ch as '[' | '{', ch === '[' ? ']' : '}');
    const slice = working.slice(pos, endPos);
    const items = parseJsonArrayOrObjects(slice);
    if (pushExtracted(items, { allowDirectStagePlan: true }) > 0) {
      let removeEnd = endPos;
      const tail = working.slice(endPos).match(/^\s*\[\/TOOL_CALLS\]/i);
      if (tail) removeEnd += tail[0].length;
      spansToRemove.push([bm.index, removeEnd]);
      bracketMarkerRe.lastIndex = removeEnd;
    }
  }
  for (let s = spansToRemove.length - 1; s >= 0; s--) {
    const [start, end] = spansToRemove[s];
    working = `${working.slice(0, start)}${working.slice(end)}`;
  }

  // 3. Parse unclosed <tool_call>{...} or <function_call>{...} (e.g. truncated stream or forgotten closing tag)
  const unclosedXmlRegex = /<(?:tool_call|function_call)\b[^>]*>\s*([\s\S]+)$/i;
  const unclosedMatch = working.match(unclosedXmlRegex);
  if (unclosedMatch && unclosedMatch.index !== undefined) {
    const items = parseJsonArrayOrObjects(unclosedMatch[1]);
    if (pushExtracted(items, { allowDirectStagePlan: true }) > 0) {
      working = working.slice(0, unclosedMatch.index);
    }
  }

  // 4. Fallback: parse ```json ... ``` blocks containing {"name":...,"arguments":...} or direct stage_plan payloads
  if (toolCalls.length === 0) {
    const fenceRegex = /```(?:json|jsonc|json5)?\s*([\s\S]*?)```/gi;
    working = working.replace(fenceRegex, (full, inner: string) => {
      const items = parseJsonArrayOrObjects(inner);
      const added = pushExtracted(items, { allowDirectStagePlan: true });
      return added > 0 ? '' : full;
    });
  }

  // 5. Fallback: bare JSON {"name":"...","arguments":{...}} embedded directly in text
  if (toolCalls.length === 0) {
    let searchFrom = 0;
    let attempts = 0;
    const bareRemovals: Array<[number, number]> = [];
    while (searchFrom < working.length && attempts < 6) {
      let startIdx = -1;
      for (let k = searchFrom; k < working.length; k++) {
        if (working[k] === '{' || working[k] === '｛') {
          startIdx = k;
          break;
        }
      }
      if (startIdx < 0) break;
      attempts += 1;
      const { json, endIndex } = sanitizeJsonObjectSlice(working, startIdx);
      try {
        const parsed = JSON.parse(json) as unknown;
        if (isPlainJsonObject(parsed)) {
          if (pushExtracted([parsed], { allowDirectStagePlan: false, requireExplicitArgs: true }) > 0) {
            bareRemovals.push([startIdx, endIndex]);
          }
        }
      } catch {
        // ignore non-JSON braces in prose
      }
      searchFrom = Math.max(startIdx + 1, endIndex);
    }
    for (let s = bareRemovals.length - 1; s >= 0; s--) {
      const [start, end] = bareRemovals[s];
      working = `${working.slice(0, start)}${working.slice(end)}`;
    }
  }

  return {
    cleanText: working.trim(),
    toolCalls,
  };
}

// ============================================================================
// Idle-Timeout Fetch & Hardened Upstream SSE Reader
// ============================================================================

interface TimeoutSignalHandle {
  signal: AbortSignal;
  resetIdle: () => void;
  wasClientAborted: () => boolean;
  cleanup: () => void;
}

function createIdleAbortHandle(
  timeoutMs: number,
  parentSignal?: AbortSignal,
): TimeoutSignalHandle {
  const controller = new AbortController();
  let clientAborted = Boolean(parentSignal?.aborted);
  let timer: ReturnType<typeof setTimeout> | null = null;

  const arm = () => {
    if (timer) clearTimeout(timer);
    timer = setTimeout(() => {
      controller.abort(new DOMException(`LLM idle timeout after ${timeoutMs}ms`, 'TimeoutError'));
    }, timeoutMs);
  };

  const onParentAbort = () => {
    clientAborted = true;
    controller.abort(parentSignal?.reason ?? new DOMException('Client aborted', 'AbortError'));
  };

  if (parentSignal) {
    if (parentSignal.aborted) {
      onParentAbort();
    } else {
      parentSignal.addEventListener('abort', onParentAbort, { once: true });
    }
  }

  if (!controller.signal.aborted) arm();

  return {
    signal: controller.signal,
    resetIdle: () => {
      if (!controller.signal.aborted) arm();
    },
    wasClientAborted: () => clientAborted || Boolean(parentSignal?.aborted),
    cleanup: () => {
      if (timer) {
        clearTimeout(timer);
        timer = null;
      }
      if (parentSignal) {
        parentSignal.removeEventListener('abort', onParentAbort);
      }
    },
  };
}

async function readSseStream(
  body: ReadableStream<Uint8Array>,
  idle: TimeoutSignalHandle,
  onEvent: (eventName: string, payload: Record<string, unknown>) => boolean | void,
): Promise<{ sawDone: boolean }> {
  const reader = body.getReader();
  const decoder = new TextDecoder('utf-8', { fatal: true });
  let buffer = '';
  let sawDone = false;
  let reachedEof = false;
  const cancel = () => { void reader.cancel().catch(() => undefined); };

  const dispatchBlock = (block: string) => {
    if (!block.trim()) return;
    let eventName = 'message';
    const dataLines: string[] = [];
    for (const line of block.split(/\r?\n/)) {
      if (!line || line.startsWith(':')) continue;
      if (line.startsWith('event:')) {
        eventName = line.slice(6).trim();
      } else if (line.startsWith('data:')) {
        dataLines.push(line.slice(5).replace(/^ /, ''));
      }
    }
    const data = dataLines.join('\n').trim();
    if (eventName === 'error' || eventName === 'response.failed' || eventName === 'response.cancelled') {
      throw invalidProviderResponse('模型流式响应失败，已丢弃本次生成的内容');
    }
    if (!data || eventName === 'ping' || data === 'ping') return;
    if (data === '[DONE]') {
      sawDone = true;
      return;
    }
    let raw: unknown;
    try {
      raw = JSON.parse(data);
    } catch {
      // Dropping a single bad frame can turn two valid fragments into a different write.
      throw invalidProviderResponse('模型流式响应的数据帧损坏，已丢弃本次生成的内容');
    }
    const payload = checkProviderPayload(raw, eventName);
    if (payload.type === 'ping') return;
    idle.resetIdle();
    sawDone = onEvent(eventName, payload) === true;
  };

  idle.signal.addEventListener('abort', cancel, { once: true });
  try {
    idle.signal.throwIfAborted();
    while (!sawDone) {
      const { value, done } = await reader.read();
      idle.signal.throwIfAborted();
      if (done) {
        reachedEof = true;
        buffer += decoder.decode();
        if (buffer.trim()) dispatchBlock(buffer);
        break;
      }
      buffer += decoder.decode(value, { stream: true });
      const blocks = buffer.split(/\r?\n\r?\n/);
      buffer = blocks.pop() ?? '';
      for (const block of blocks) {
        dispatchBlock(block);
        if (sawDone) break;
      }
    }
    return { sawDone };
  } finally {
    idle.signal.removeEventListener('abort', cancel);
    if (!reachedEof) cancel();
    reader.releaseLock();
  }
}

// A completed transport does not guarantee a complete tool argument. Never
// synthesize missing JSON delimiters for native calls assembled from fragments.
function parseStreamArguments(raw: string): Record<string, unknown> {
  if (!raw.trim()) return {};
  let parsed: unknown;
  try {
    parsed = JSON.parse(raw);
    if (typeof parsed === 'string') parsed = JSON.parse(parsed);
  } catch {
    throw invalidProviderResponse('模型返回的工具调用参数不完整，已丢弃本次生成的内容');
  }
  if (!isPlainJsonObject(parsed)) throw invalidProviderResponse();
  return parsed;
}

function finalizeUsage(
  raw: Omit<AiUsageMetrics, 'totalTokens' | 'estimatedCostUsd' | 'model' | 'protocol'>,
  caps: AiModelCapabilities,
  provider: AiProviderConfig,
): AiUsageMetrics {
  const inputTokens = Math.max(0, Math.round(raw.inputTokens || 0));
  const outputTokens = Math.max(0, Math.round(raw.outputTokens || 0));
  const totalTokens = inputTokens + outputTokens;
  const estimatedCostUsd = estimateUsageCostUsd(
    { inputTokens, outputTokens, cachedInputTokens: raw.cachedInputTokens },
    caps,
  );
  return {
    inputTokens,
    outputTokens,
    ...(raw.reasoningTokens ? { reasoningTokens: raw.reasoningTokens } : {}),
    ...(raw.cachedInputTokens ? { cachedInputTokens: raw.cachedInputTokens } : {}),
    ...(raw.cacheCreationTokens ? { cacheCreationTokens: raw.cacheCreationTokens } : {}),
    totalTokens,
    ...(estimatedCostUsd !== undefined ? { estimatedCostUsd } : {}),
    model: provider.model,
    protocol: provider.protocol,
  };
}

// ============================================================================
// Single-Provider Protocol Callers (OpenAI, Azure, Responses, Anthropic, Gemini)
// ============================================================================

export interface CallLlmParams {
  provider: AiProviderConfig;
  messages: LlmMessage[];
  tools: LlmToolSchema[];
  timeoutMs: number;
  maxTokens?: number;
  stream?: boolean;
  isTestPing?: boolean;
  signal?: AbortSignal;
  callbacks?: LlmStreamCallbacks;
}

async function callOpenAiCompatible(
  params: CallLlmParams,
  normalizedBase: URL,
  caps: AiModelCapabilities,
  disableStreamOptions = false,
): Promise<LlmTurnResult> {
  const { provider, messages, tools, timeoutMs, stream, isTestPing, signal, callbacks } = params;
  const isAzure = provider.protocol === 'azure';
  const endpoint = isAzure
    ? buildEndpointUrl(normalizedBase, '/chat/completions', {
        'api-version': provider.apiVersion?.trim() || '2025-01-01-preview',
      })
    : buildEndpointUrl(normalizedBase, '/chat/completions');

  const headers: Record<string, string> = {
    ...sanitizeCustomHeaders(provider.customHeaders),
    'Content-Type': 'application/json',
  };
  if (provider.apiKey) {
    if (isAzure) {
      headers['api-key'] = provider.apiKey;
    } else {
      headers.Authorization = `Bearer ${provider.apiKey}`;
    }
  }

  const oaiMessages = messages.map((m) => {
    if (m.role === 'system') {
      return { role: caps.systemRole, content: m.content };
    }
    if (m.role === 'tool') {
      return { role: 'tool', tool_call_id: m.toolCallId, content: m.content };
    }
    if (m.role === 'assistant') {
      const msg: Record<string, unknown> = {
        role: 'assistant',
        content: m.content || '',
      };
      if (m.reasoningContent) {
        msg.reasoning_content = m.reasoningContent;
      }
      if (m.toolCalls && m.toolCalls.length > 0) {
        msg.tool_calls = m.toolCalls.map((tc) => ({
          id: tc.id,
          type: 'function',
          function: {
            name: tc.name,
            arguments: JSON.stringify(tc.arguments),
          },
        }));
      }
      return msg;
    }
    return { role: 'user', content: m.content };
  });

  const effectiveMaxTokens =
    params.maxTokens ?? provider.maxTokens ?? (isTestPing ? caps.minTestTokens : undefined);

  const body: Record<string, unknown> = {
    model: provider.model,
    messages: oaiMessages,
  };
  if (!caps.omitTemperature) {
    body.temperature = 0.15;
  }
  if (effectiveMaxTokens !== undefined) {
    if (caps.useMaxCompletionTokens) {
      body.max_completion_tokens = effectiveMaxTokens;
    } else {
      body.max_tokens = effectiveMaxTokens;
    }
  }
  if (caps.supportsReasoningEffort && provider.reasoningEffort && !isTestPing) {
    body.reasoning_effort = provider.reasoningEffort;
  }
  if (tools.length > 0) {
    body.tools = tools.map((t) => ({
      type: 'function',
      function: {
        name: t.name,
        description: t.description,
        parameters: t.parameters,
      },
    }));
    body.tool_choice = 'auto';
  }
  if (stream) {
    body.stream = true;
    if (caps.supportsStreamUsage && !disableStreamOptions) {
      body.stream_options = { include_usage: true };
    }
  }

  const idle = createIdleAbortHandle(timeoutMs, signal);
  try {
    const res = await fetch(endpoint, {
      method: 'POST',
      headers,
      body: JSON.stringify(body),
      redirect: 'error',
      signal: idle.signal,
    });
    idle.resetIdle();

    if (!res.ok) {
      const rawBody = await res.text();
      // Auto-strip stream_options once if a legacy OpenAI-compatible proxy rejects it
      if (
        stream &&
        !disableStreamOptions &&
        (res.status === 400 || res.status === 422) &&
        isStreamOptionsUnsupportedMessage(rawBody)
      ) {
        idle.cleanup();
        return callOpenAiCompatible(params, normalizedBase, caps, true);
      }
      throw classifyUpstreamHttpError({
        status: res.status,
        rawBody,
        headers: res.headers,
        host: normalizedBase.host,
        protocol: provider.protocol,
        model: provider.model,
      });
    }

    const contentType = (res.headers.get('content-type') ?? '').toLowerCase();
    if (stream && contentType.includes('text/event-stream') && res.body) {
      let text = '';
      let reasoning = '';
      let finishReason: string | undefined;
      let usage: AiUsageMetrics | undefined;
      const toolSlots = new Map<
        number,
        { id: string; name: string; argsText: string; parsedArgs?: Record<string, unknown> }
      >();

      const streamMeta = await readSseStream(res.body, idle, (_ev, chunk) => {
        const choices = chunk.choices as Array<Record<string, unknown>> | undefined;
        const first = choices?.[0];
        if (first) {
          if (typeof first.finish_reason === 'string' && first.finish_reason) {
            finishReason = first.finish_reason;
          }
          const delta = first.delta as Record<string, unknown> | undefined;
          if (delta) {
            const rDelta =
              typeof delta.reasoning_content === 'string'
                ? delta.reasoning_content
                : typeof delta.reasoning === 'string'
                  ? delta.reasoning
                  : '';
            if (rDelta) {
              reasoning += rDelta;
              callbacks?.onReasoningDelta?.(rDelta);
            }
            if (typeof delta.content === 'string' && delta.content) {
              text += delta.content;
              callbacks?.onTextDelta?.(delta.content);
            }
            const tcDeltas = delta.tool_calls as Array<Record<string, unknown>> | undefined;
            if (Array.isArray(tcDeltas)) {
              for (let i = 0; i < tcDeltas.length; i++) {
                const item = tcDeltas[i];
                const idx = typeof item.index === 'number' ? item.index : i;
                if (!Number.isSafeInteger(idx) || idx < 0) throw invalidProviderResponse();
                let slot = toolSlots.get(idx);
                if (!slot) {
                  slot = { id: '', name: '', argsText: '' };
                  toolSlots.set(idx, slot);
                }
                if (typeof item.id === 'string' && item.id) {
                  if (slot.id && slot.id !== item.id) throw invalidProviderResponse();
                  slot.id = item.id;
                }
                const fn = item.function as Record<string, unknown> | undefined;
                if (fn) {
                  if (typeof fn.name === 'string' && fn.name && slot.name !== fn.name) slot.name += fn.name;
                  if (typeof fn.arguments === 'string' && fn.arguments) {
                    if (slot.parsedArgs && Object.keys(slot.parsedArgs).length) throw invalidProviderResponse();
                    slot.parsedArgs = undefined;
                    slot.argsText += fn.arguments;
                  } else if (isPlainJsonObject(fn.arguments)) {
                    if (slot.argsText || slot.parsedArgs) throw invalidProviderResponse();
                    slot.parsedArgs = fn.arguments;
                  } else if (fn.arguments != null && fn.arguments !== '') {
                    throw invalidProviderResponse();
                  }
                }
              }
            }
          }
        }
        const rawUsage = chunk.usage as Record<string, unknown> | undefined;
        if (rawUsage && typeof rawUsage === 'object') {
          const promptDetails = rawUsage.prompt_tokens_details as Record<string, unknown> | undefined;
          const compDetails = rawUsage.completion_tokens_details as Record<string, unknown> | undefined;
          const cached =
            Number(promptDetails?.cached_tokens ?? rawUsage.prompt_cache_hit_tokens ?? 0) || 0;
          const reasoningToks = Number(compDetails?.reasoning_tokens ?? 0) || 0;
          usage = finalizeUsage(
            {
              inputTokens: Number(rawUsage.prompt_tokens ?? 0) || 0,
              outputTokens: Number(rawUsage.completion_tokens ?? 0) || 0,
              ...(cached ? { cachedInputTokens: cached } : {}),
              ...(reasoningToks ? { reasoningTokens: reasoningToks } : {}),
            },
            caps,
            provider,
          );
        }
      });

      if (!finishReason && !streamMeta.sawDone) {
        return { text: '', toolCalls: [], usage, truncated: true, finishReason: 'eof' };
      }
      if (finishReason === 'length' && toolSlots.size) {
        return { text: '', toolCalls: [], usage, finishReason, truncated: true };
      }
      const slots = Array.from(toolSlots.entries()).sort(([a], [b]) => a - b);
      if (slots.some(([, slot]) => !slot.name)) throw invalidProviderResponse();
      const toolCalls: LlmToolCall[] = slots.map(([idx, slot]) => ({
        id: slot.id || `oai_tc_${idx + 1}`,
        name: slot.name,
        arguments: slot.parsedArgs ?? parseStreamArguments(slot.argsText),
      }));

      return {
        text: text.trim(),
        ...(reasoning.trim() ? { reasoning: reasoning.trim() } : {}),
        toolCalls,
        usage,
        finishReason,
        truncated: finishReason === 'length',
      };
    }

    // Non-streaming JSON response (also serves as seamless fallback when stream:true hits JSON mock/proxy)
    const json = (await readProviderJson(res)) as {
      choices?: Array<{
        finish_reason?: string | null;
        message?: {
          content?: string | null;
          reasoning_content?: string | null;
          reasoning?: string | null;
          tool_calls?: Array<{
            id?: string;
            function?: { name?: string; arguments?: string | Record<string, unknown> };
          }>;
        };
      }>;
      usage?: {
        prompt_tokens?: number;
        completion_tokens?: number;
        prompt_cache_hit_tokens?: number;
        prompt_tokens_details?: { cached_tokens?: number };
        completion_tokens_details?: { reasoning_tokens?: number };
      };
    };

    const choice = json.choices?.[0];
    const msg = choice?.message;
    const text = typeof msg?.content === 'string' ? msg.content.trim() : '';
    const reasoning =
      typeof msg?.reasoning_content === 'string'
        ? msg.reasoning_content.trim()
        : typeof msg?.reasoning === 'string'
          ? msg.reasoning.trim()
          : '';
    if (reasoning) callbacks?.onReasoningDelta?.(reasoning);
    if (text) callbacks?.onTextDelta?.(text);

    const toolCalls: LlmToolCall[] = (msg?.tool_calls ?? [])
      .filter((tc) => Boolean(tc.function?.name))
      .map((tc, idx) => ({
        id: tc.id || `oai_tc_${idx + 1}`,
        name: tc.function!.name!,
        arguments: parseToolArguments(tc.function?.arguments),
      }));

    let usage: AiUsageMetrics | undefined;
    if (json.usage) {
      const cached =
        Number(json.usage.prompt_tokens_details?.cached_tokens ?? json.usage.prompt_cache_hit_tokens ?? 0) || 0;
      const reasoningToks = Number(json.usage.completion_tokens_details?.reasoning_tokens ?? 0) || 0;
      usage = finalizeUsage(
        {
          inputTokens: Number(json.usage.prompt_tokens ?? 0) || 0,
          outputTokens: Number(json.usage.completion_tokens ?? 0) || 0,
          ...(cached ? { cachedInputTokens: cached } : {}),
          ...(reasoningToks ? { reasoningTokens: reasoningToks } : {}),
        },
        caps,
        provider,
      );
    }

    const finishReason = choice?.finish_reason ?? undefined;
    return {
      text,
      ...(reasoning ? { reasoning } : {}),
      toolCalls,
      usage,
      finishReason,
      truncated: finishReason === 'length',
    };
  } catch (err) {
    throw classifyUpstreamNetworkError(err, normalizedBase.host, idle.wasClientAborted());
  } finally {
    idle.cleanup();
  }
}

async function callOpenAiResponses(
  params: CallLlmParams,
  normalizedBase: URL,
  caps: AiModelCapabilities,
): Promise<LlmTurnResult> {
  const { provider, messages, tools, timeoutMs, stream, isTestPing, signal, callbacks } = params;
  const endpoint = buildEndpointUrl(normalizedBase, '/responses');

  const headers: Record<string, string> = {
    ...sanitizeCustomHeaders(provider.customHeaders),
    'Content-Type': 'application/json',
  };
  if (provider.apiKey) headers.Authorization = `Bearer ${provider.apiKey}`;

  const instructions = messages
    .filter((m): m is Extract<LlmMessage, { role: 'system' }> => m.role === 'system')
    .map((m) => m.content)
    .join('\n\n');

  const inputItems: Array<Record<string, unknown>> = [];
  for (const m of messages) {
    if (m.role === 'system') continue;
    if (m.role === 'user') {
      inputItems.push({
        type: 'message',
        role: 'user',
        content: [{ type: 'input_text', text: m.content }],
      });
    } else if (m.role === 'assistant') {
      if (m.content) {
        inputItems.push({
          type: 'message',
          role: 'assistant',
          content: [{ type: 'output_text', text: m.content }],
        });
      }
      if (m.toolCalls) {
        for (const tc of m.toolCalls) {
          inputItems.push({
            type: 'function_call',
            call_id: tc.id,
            name: tc.name,
            arguments: JSON.stringify(tc.arguments),
          });
        }
      }
    } else if (m.role === 'tool') {
      inputItems.push({
        type: 'function_call_output',
        call_id: m.toolCallId,
        output: m.content,
      });
    }
  }

  const effectiveMaxTokens =
    params.maxTokens ?? provider.maxTokens ?? (isTestPing ? caps.minTestTokens : caps.defaultMaxTokens);

  const body: Record<string, unknown> = {
    model: provider.model,
    input: inputItems,
    ...(instructions ? { instructions } : {}),
    ...(effectiveMaxTokens !== undefined ? { max_output_tokens: effectiveMaxTokens } : {}),
  };
  if (!caps.omitTemperature) body.temperature = 0.15;
  if (caps.supportsReasoningEffort && provider.reasoningEffort && !isTestPing) {
    body.reasoning = { effort: provider.reasoningEffort, summary: 'auto' };
  }
  if (tools.length > 0) {
    body.tools = tools.map((t) => ({
      type: 'function',
      name: t.name,
      description: t.description,
      parameters: t.parameters,
    }));
  }
  if (stream) body.stream = true;

  const idle = createIdleAbortHandle(timeoutMs, signal);
  try {
    const res = await fetch(endpoint, {
      method: 'POST',
      headers,
      body: JSON.stringify(body),
      redirect: 'error',
      signal: idle.signal,
    });
    idle.resetIdle();

    if (!res.ok) {
      const rawBody = await res.text();
      throw classifyUpstreamHttpError({
        status: res.status,
        rawBody,
        headers: res.headers,
        host: normalizedBase.host,
        protocol: provider.protocol,
        model: provider.model,
      });
    }

    const contentType = (res.headers.get('content-type') ?? '').toLowerCase();
    if (stream && contentType.includes('text/event-stream') && res.body) {
      let text = '';
      let reasoning = '';
      let finishReason: string | undefined;
      let truncated = false;
      let usage: AiUsageMetrics | undefined;
      const callMap = new Map<string, { callId: string; name: string; argsText: string }>();
      // A proxy may forward only output_item.done, or repeat the call in the
      // completed response. The final snapshot supersedes its deltas.
      const rememberCall = (item: unknown) => {
        if (!isPlainJsonObject(item) || item.type !== 'function_call') return;
        const key = String(item.id ?? item.call_id ?? '');
        if (!key) throw invalidProviderResponse();
        const previous = callMap.get(key);
        if (item.status === 'incomplete') truncated = true;
        callMap.set(key, {
          callId: String(item.call_id ?? previous?.callId ?? key),
          name: String(item.name ?? previous?.name ?? ''),
          argsText: typeof item.arguments === 'string'
            ? item.arguments
            : isPlainJsonObject(item.arguments) ? JSON.stringify(item.arguments) : previous?.argsText ?? '',
        });
      };

      const streamMeta = await readSseStream(res.body, idle, (evName, payload) => {
        const type = String(payload.type ?? evName);
        if (type === 'response.output_text.delta' && typeof payload.delta === 'string') {
          text += payload.delta;
          callbacks?.onTextDelta?.(payload.delta);
        } else if (
          (type === 'response.reasoning_summary_text.delta' || type === 'response.reasoning_text.delta') &&
          typeof payload.delta === 'string'
        ) {
          reasoning += payload.delta;
          callbacks?.onReasoningDelta?.(payload.delta);
        } else if (type === 'response.output_item.added' || type === 'response.output_item.done') {
          rememberCall(payload.item);
        } else if (type === 'response.function_call_arguments.delta' || type === 'response.function_call_arguments.done') {
          const slot = callMap.get(String(payload.item_id ?? ''));
          if (!slot) throw invalidProviderResponse();
          if (type === 'response.function_call_arguments.delta' && typeof payload.delta === 'string') {
            slot.argsText += payload.delta;
          } else if (typeof payload.arguments === 'string') {
            slot.argsText = payload.arguments;
          } else {
            throw invalidProviderResponse();
          }
        } else if (type === 'response.completed' || type === 'response.incomplete') {
          const resp = payload.response as Record<string, unknown> | undefined;
          truncated ||= type === 'response.incomplete' || resp?.status === 'incomplete';
          finishReason = String(resp?.status ?? type);
          if (resp) {
            if (Array.isArray(resp.output)) {
              callMap.clear();
              for (const item of resp.output) rememberCall(item);
            }
            const rawUsage = resp.usage as Record<string, unknown> | undefined;
            if (rawUsage) {
              const inDetails = rawUsage.input_tokens_details as Record<string, unknown> | undefined;
              const outDetails = rawUsage.output_tokens_details as Record<string, unknown> | undefined;
              usage = finalizeUsage(
                {
                  inputTokens: Number(rawUsage.input_tokens ?? 0) || 0,
                  outputTokens: Number(rawUsage.output_tokens ?? 0) || 0,
                  ...(inDetails?.cached_tokens ? { cachedInputTokens: Number(inDetails.cached_tokens) } : {}),
                  ...(outDetails?.reasoning_tokens ? { reasoningTokens: Number(outDetails.reasoning_tokens) } : {}),
                },
                caps,
                provider,
              );
            }
          }
        }
        return type === 'response.completed' || type === 'response.incomplete';
      });

      if (!streamMeta.sawDone) {
        return { text: '', toolCalls: [], usage, truncated: true, finishReason: 'eof' };
      }
      if (truncated && callMap.size) {
        return { text: '', toolCalls: [], usage, finishReason, truncated };
      }
      const slots = Array.from(callMap.values());
      if (slots.some((slot) => !slot.name)) throw invalidProviderResponse();
      const toolCalls: LlmToolCall[] = slots.map((s) => ({
        id: s.callId,
        name: s.name,
        arguments: parseStreamArguments(s.argsText),
      }));

      return {
        text: text.trim(),
        ...(reasoning.trim() ? { reasoning: reasoning.trim() } : {}),
        toolCalls,
        usage,
        finishReason,
        truncated,
      };
    }

    // Non-streaming Responses JSON
    const json = (await readProviderJson(res)) as {
      status?: string;
      output_text?: string;
      output?: Array<{
        type?: string;
        call_id?: string;
        id?: string;
        name?: string;
        arguments?: string | Record<string, unknown>;
        content?: Array<{ type?: string; text?: string }>;
        summary?: Array<{ type?: string; text?: string }>;
      }>;
      usage?: {
        input_tokens?: number;
        output_tokens?: number;
        input_tokens_details?: { cached_tokens?: number };
        output_tokens_details?: { reasoning_tokens?: number };
      };
    };

    const textParts: string[] = [];
    const reasoningParts: string[] = [];
    const toolCalls: LlmToolCall[] = [];

    for (const item of json.output ?? []) {
      if (item.type === 'message') {
        for (const c of item.content ?? []) {
          if ((c.type === 'output_text' || c.type === 'text') && c.text) textParts.push(c.text);
        }
      } else if (item.type === 'reasoning') {
        for (const s of item.summary ?? []) {
          if (s.text) reasoningParts.push(s.text);
        }
      } else if (item.type === 'function_call' && item.name) {
        toolCalls.push({
          id: item.call_id || item.id || `resp_tc_${toolCalls.length + 1}`,
          name: item.name,
          arguments: parseToolArguments(item.arguments),
        });
      }
    }

    const text = (textParts.join('\n') || json.output_text || '').trim();
    const reasoning = reasoningParts.join('\n').trim();
    if (reasoning) callbacks?.onReasoningDelta?.(reasoning);
    if (text) callbacks?.onTextDelta?.(text);

    const usage = json.usage
      ? finalizeUsage(
          {
            inputTokens: Number(json.usage.input_tokens ?? 0) || 0,
            outputTokens: Number(json.usage.output_tokens ?? 0) || 0,
            ...(json.usage.input_tokens_details?.cached_tokens
              ? { cachedInputTokens: Number(json.usage.input_tokens_details.cached_tokens) }
              : {}),
            ...(json.usage.output_tokens_details?.reasoning_tokens
              ? { reasoningTokens: Number(json.usage.output_tokens_details.reasoning_tokens) }
              : {}),
          },
          caps,
          provider,
        )
      : undefined;

    return {
      text,
      ...(reasoning ? { reasoning } : {}),
      toolCalls,
      usage,
      finishReason: json.status,
      truncated: json.status === 'incomplete',
    };
  } catch (err) {
    throw classifyUpstreamNetworkError(err, normalizedBase.host, idle.wasClientAborted());
  } finally {
    idle.cleanup();
  }
}

async function callAnthropic(
  params: CallLlmParams,
  normalizedBase: URL,
  caps: AiModelCapabilities,
): Promise<LlmTurnResult> {
  const { provider, messages, tools, timeoutMs, stream, isTestPing, signal, callbacks } = params;
  const endpoint = buildEndpointUrl(normalizedBase, '/messages');

  const systemParts = messages
    .filter((m): m is Extract<LlmMessage, { role: 'system' }> => m.role === 'system')
    .map((m) => m.content)
    .join('\n\n');

  const anthMessages = normalizeAnthropicMessages(messages);
  const enableCache = provider.enablePromptCache !== false;

  const enableThinking =
    !isTestPing &&
    caps.supportsAnthropicThinking &&
    Boolean(provider.thinkingBudgetTokens || provider.reasoningEffort);

  const thinkingBudget = enableThinking
    ? Math.max(
        1024,
        provider.thinkingBudgetTokens ??
          (provider.reasoningEffort === 'high'
            ? 8192
            : provider.reasoningEffort === 'low'
              ? 2048
              : 4096),
      )
    : 0;

  const requestedMax = params.maxTokens ?? provider.maxTokens ?? (isTestPing ? 64 : 8192);
  const maxTokens = enableThinking
    ? Math.max(requestedMax, thinkingBudget + 4096)
    : isTestPing
      ? Math.max(16, requestedMax)
      : Math.max(8192, requestedMax);

  const headers: Record<string, string> = {
    ...sanitizeCustomHeaders(provider.customHeaders),
    'Content-Type': 'application/json',
    'anthropic-version': '2023-06-01',
  };
  if (provider.apiKey) headers['x-api-key'] = provider.apiKey;

  const body: Record<string, unknown> = {
    model: provider.model,
    max_tokens: maxTokens,
    messages: anthMessages,
  };
  if (enableThinking) {
    // Anthropic forbids setting temperature != 1 when Extended Thinking is enabled
    body.thinking = { type: 'enabled', budget_tokens: thinkingBudget };
  } else {
    body.temperature = 0.15;
  }

  if (systemParts) {
    body.system = enableCache
      ? [{ type: 'text', text: systemParts, cache_control: { type: 'ephemeral' } }]
      : systemParts;
  }
  if (tools.length > 0) {
    body.tools = tools.map((t, idx) => ({
      name: t.name,
      description: t.description,
      input_schema: t.parameters,
      ...(enableCache && idx === tools.length - 1 ? { cache_control: { type: 'ephemeral' } } : {}),
    }));
  }
  if (stream) body.stream = true;

  const idle = createIdleAbortHandle(timeoutMs, signal);
  try {
    const res = await fetch(endpoint, {
      method: 'POST',
      headers,
      body: JSON.stringify(body),
      redirect: 'error',
      signal: idle.signal,
    });
    idle.resetIdle();

    if (!res.ok) {
      const rawBody = await res.text();
      throw classifyUpstreamHttpError({
        status: res.status,
        rawBody,
        headers: res.headers,
        host: normalizedBase.host,
        protocol: provider.protocol,
        model: provider.model,
      });
    }

    const contentType = (res.headers.get('content-type') ?? '').toLowerCase();
    if (stream && contentType.includes('text/event-stream') && res.body) {
      let text = '';
      let reasoning = '';
      let stopReason: string | undefined;
      let inputTokens = 0;
      let outputTokens = 0;
      let cachedInputTokens = 0;
      let cacheCreationTokens = 0;

      const blockStates = new Map<
        number,
        {
          type: string;
          text: string;
          thinking: string;
          signature: string;
          data: string;
          id: string;
          name: string;
          inputJson: string;
        }
      >();

      const streamMeta = await readSseStream(res.body, idle, (evName, payload) => {
        const type = String(payload.type ?? evName);

        if (type === 'message_start') {
          const msg = payload.message as Record<string, unknown> | undefined;
          const u = msg?.usage as Record<string, unknown> | undefined;
          if (u) {
            inputTokens += Number(u.input_tokens ?? 0) || 0;
            cachedInputTokens += Number(u.cache_read_input_tokens ?? 0) || 0;
            cacheCreationTokens += Number(u.cache_creation_input_tokens ?? 0) || 0;
            outputTokens += Number(u.output_tokens ?? 0) || 0;
          }
        } else if (type === 'content_block_start') {
          const idx = Number(payload.index ?? blockStates.size);
          const cb = payload.content_block as Record<string, unknown> | undefined;
          if (!Number.isSafeInteger(idx) || idx < 0 || blockStates.has(idx)) throw invalidProviderResponse();
          if (cb) {
            const initText = typeof cb.text === 'string' ? cb.text : '';
            const initThinking = typeof cb.thinking === 'string' ? cb.thinking : '';
            if (initText) {
              text += initText;
              callbacks?.onTextDelta?.(initText);
            }
            if (initThinking) {
              reasoning += initThinking;
              callbacks?.onReasoningDelta?.(initThinking);
            }
            blockStates.set(idx, {
              type: String(cb.type ?? 'text'),
              text: initText,
              thinking: initThinking,
              signature: typeof cb.signature === 'string' ? cb.signature : '',
              data: typeof cb.data === 'string' ? cb.data : '',
              id: typeof cb.id === 'string' ? cb.id : '',
              name: typeof cb.name === 'string' ? cb.name : '',
              inputJson:
                cb.input && typeof cb.input === 'object' && Object.keys(cb.input as Record<string, unknown>).length > 0
                  ? JSON.stringify(cb.input)
                  : '',
            });
          }
        } else if (type === 'content_block_delta') {
          const idx = Number(payload.index ?? 0);
          const slot = blockStates.get(idx);
          const delta = payload.delta as Record<string, unknown> | undefined;
          if (!slot || !delta) throw invalidProviderResponse();
          const dType = String(delta.type ?? '');
          if (dType === 'text_delta' && typeof delta.text === 'string') {
            slot.text += delta.text;
            text += delta.text;
            callbacks?.onTextDelta?.(delta.text);
          } else if (dType === 'thinking_delta' && typeof delta.thinking === 'string') {
            slot.thinking += delta.thinking;
            reasoning += delta.thinking;
            callbacks?.onReasoningDelta?.(delta.thinking);
          } else if (dType === 'signature_delta' && typeof delta.signature === 'string') {
            slot.signature += delta.signature;
          } else if (dType === 'input_json_delta') {
            if (slot.type !== 'tool_use' || typeof delta.partial_json !== 'string') throw invalidProviderResponse();
            slot.inputJson += delta.partial_json;
          }
        } else if (type === 'message_delta') {
          const delta = payload.delta as Record<string, unknown> | undefined;
          if (typeof delta?.stop_reason === 'string' && delta.stop_reason) {
            stopReason = delta.stop_reason;
          }
          const u = payload.usage as Record<string, unknown> | undefined;
          if (u && typeof u.output_tokens === 'number') {
            outputTokens = Math.max(outputTokens, u.output_tokens);
          }
        }
        return type === 'message_stop';
      });

      if (!stopReason && !streamMeta.sawDone) {
        return { text: '', toolCalls: [], truncated: true, finishReason: 'eof' };
      }
      if (stopReason === 'max_tokens' && Array.from(blockStates.values()).some((slot) => slot.type === 'tool_use')) {
        return { text: '', toolCalls: [], finishReason: stopReason, truncated: true };
      }
      const toolCalls: LlmToolCall[] = [];
      const thinkingBlocks: LlmThinkingBlock[] = [];
      for (const [, slot] of Array.from(blockStates.entries()).sort(([a], [b]) => a - b)) {
        if (slot.type === 'thinking' && slot.thinking) {
          thinkingBlocks.push({
            type: 'thinking',
            thinking: slot.thinking,
            ...(slot.signature ? { signature: slot.signature } : {}),
          });
        } else if (slot.type === 'redacted_thinking' && slot.data) {
          thinkingBlocks.push({ type: 'redacted_thinking', data: slot.data });
        } else if (slot.type === 'tool_use') {
          if (!slot.name) throw invalidProviderResponse();
          toolCalls.push({
            id: slot.id || `anth_tc_${toolCalls.length + 1}`,
            name: slot.name,
            arguments: parseStreamArguments(slot.inputJson),
          });
        }
      }

      const usage =
        inputTokens > 0 || outputTokens > 0 || cachedInputTokens > 0
          ? finalizeUsage(
              {
                // Anthropic counts cache_read_input_tokens separately from input_tokens; include both in total input
                inputTokens: inputTokens + cachedInputTokens + cacheCreationTokens,
                outputTokens,
                ...(cachedInputTokens ? { cachedInputTokens } : {}),
                ...(cacheCreationTokens ? { cacheCreationTokens } : {}),
              },
              caps,
              provider,
            )
          : undefined;

      return {
        text: text.trim(),
        ...(reasoning.trim() ? { reasoning: reasoning.trim() } : {}),
        ...(thinkingBlocks.length > 0 ? { thinkingBlocks } : {}),
        toolCalls,
        usage,
        finishReason: stopReason,
        truncated: stopReason === 'max_tokens',
      };
    }

    // Non-streaming JSON
    const json = (await readProviderJson(res)) as {
      stop_reason?: string;
      content?: Array<{
        type: string;
        text?: string;
        thinking?: string;
        signature?: string;
        data?: string;
        id?: string;
        name?: string;
        input?: Record<string, unknown>;
      }>;
      usage?: {
        input_tokens?: number;
        output_tokens?: number;
        cache_read_input_tokens?: number;
        cache_creation_input_tokens?: number;
      };
    };

    const textParts: string[] = [];
    const reasoningParts: string[] = [];
    const thinkingBlocks: LlmThinkingBlock[] = [];
    const toolCalls: LlmToolCall[] = [];

    for (const block of json.content ?? []) {
      if (block.type === 'thinking' && block.thinking) {
        reasoningParts.push(block.thinking);
        thinkingBlocks.push({
          type: 'thinking',
          thinking: block.thinking,
          ...(block.signature ? { signature: block.signature } : {}),
        });
      } else if (block.type === 'redacted_thinking' && block.data) {
        thinkingBlocks.push({ type: 'redacted_thinking', data: block.data });
      } else if (block.type === 'text' && block.text) {
        textParts.push(block.text);
      } else if (block.type === 'tool_use' && block.name) {
        toolCalls.push({
          id: block.id || `anth_tc_${toolCalls.length + 1}`,
          name: block.name,
          arguments: parseToolArguments(block.input),
        });
      }
    }

    const text = textParts.join('\n').trim();
    const reasoning = reasoningParts.join('\n').trim();
    if (reasoning) callbacks?.onReasoningDelta?.(reasoning);
    if (text) callbacks?.onTextDelta?.(text);

    let usage: AiUsageMetrics | undefined;
    if (json.usage) {
      const cached = Number(json.usage.cache_read_input_tokens ?? 0) || 0;
      const created = Number(json.usage.cache_creation_input_tokens ?? 0) || 0;
      usage = finalizeUsage(
        {
          inputTokens: (Number(json.usage.input_tokens ?? 0) || 0) + cached + created,
          outputTokens: Number(json.usage.output_tokens ?? 0) || 0,
          ...(cached ? { cachedInputTokens: cached } : {}),
          ...(created ? { cacheCreationTokens: created } : {}),
        },
        caps,
        provider,
      );
    }

    return {
      text,
      ...(reasoning ? { reasoning } : {}),
      ...(thinkingBlocks.length > 0 ? { thinkingBlocks } : {}),
      toolCalls,
      usage,
      finishReason: json.stop_reason,
      truncated: json.stop_reason === 'max_tokens',
    };
  } catch (err) {
    throw classifyUpstreamNetworkError(err, normalizedBase.host, idle.wasClientAborted());
  } finally {
    idle.cleanup();
  }
}

async function callGeminiNative(
  params: CallLlmParams,
  normalizedBase: URL,
  caps: AiModelCapabilities,
): Promise<LlmTurnResult> {
  const { provider, messages, tools, timeoutMs, stream, isTestPing, signal, callbacks } = params;

  const systemText = messages
    .filter((m): m is Extract<LlmMessage, { role: 'system' }> => m.role === 'system')
    .map((m) => m.content)
    .join('\n\n');

  const contents: Array<{ role: 'user' | 'model'; parts: Array<Record<string, unknown>> }> = [];
  const pushGeminiParts = (role: 'user' | 'model', parts: Array<Record<string, unknown>>) => {
    if (parts.length === 0) return;
    const prev = contents[contents.length - 1];
    if (prev && prev.role === role) {
      prev.parts.push(...parts);
    } else {
      contents.push({ role, parts: [...parts] });
    }
  };

  for (const m of messages) {
    if (m.role === 'system') continue;
    if (m.role === 'user') {
      pushGeminiParts('user', [{ text: m.content || '继续' }]);
    } else if (m.role === 'assistant') {
      const parts: Array<Record<string, unknown>> = [];
      if (m.content) parts.push({ text: m.content });
      if (m.toolCalls) {
        for (const tc of m.toolCalls) {
          const callPart: Record<string, unknown> = {
            functionCall: { name: tc.name, args: tc.arguments },
          };
          // Round-trip Gemini thinking signature verbatim so multi-turn Gemini 2.5/3 tool calls succeed
          if (tc.thoughtSignature) {
            callPart.thoughtSignature = tc.thoughtSignature;
          }
          parts.push(callPart);
        }
      }
      pushGeminiParts('model', parts);
    } else if (m.role === 'tool') {
      pushGeminiParts('user', [
        {
          functionResponse: {
            name: m.name,
            response: { result: m.content || '{}' },
          },
        },
      ]);
    }
  }

  // SECURITY: API key is sent strictly via x-goog-api-key header, NEVER in URL query string!
  const cleanGeminiModel = provider.model.replace(/^models\//i, '');
  const actionPath = `/models/${encodeURIComponent(cleanGeminiModel)}:${stream ? 'streamGenerateContent' : 'generateContent'}`;
  const endpoint = buildEndpointUrl(normalizedBase, actionPath, stream ? { alt: 'sse' } : undefined);

  const headers: Record<string, string> = {
    ...sanitizeCustomHeaders(provider.customHeaders),
    'Content-Type': 'application/json',
  };
  if (provider.apiKey) headers['x-goog-api-key'] = provider.apiKey;

  const generationConfig: Record<string, unknown> = {
    temperature: 0.15,
    maxOutputTokens:
      params.maxTokens ?? provider.maxTokens ?? (isTestPing ? caps.minTestTokens : caps.defaultMaxTokens),
  };

  if (caps.supportsGeminiThinking && !isTestPing) {
    const thinkingConfig: Record<string, unknown> = { includeThoughts: true };
    if (provider.thinkingBudgetTokens !== undefined) {
      thinkingConfig.thinkingBudget = provider.thinkingBudgetTokens;
    } else if (provider.reasoningEffort) {
      thinkingConfig.thinkingBudget =
        provider.reasoningEffort === 'high'
          ? 8192
          : provider.reasoningEffort === 'low'
            ? 1024
            : 4096;
    }
    generationConfig.thinkingConfig = thinkingConfig;
  }

  const body: Record<string, unknown> = {
    contents,
    generationConfig,
    ...(systemText ? { systemInstruction: { parts: [{ text: systemText }] } } : {}),
  };

  if (tools.length > 0) {
    body.tools = [
      {
        functionDeclarations: tools.map((t) => {
          const sanitized = sanitizeGeminiSchema(t.parameters);
          const hasProps =
            sanitized &&
            sanitized.properties &&
            typeof sanitized.properties === 'object' &&
            Object.keys(sanitized.properties as Record<string, unknown>).length > 0;
          return {
            name: t.name,
            description: t.description,
            ...(hasProps ? { parameters: sanitized } : {}),
          };
        }),
      },
    ];
  }

  const idle = createIdleAbortHandle(timeoutMs, signal);
  try {
    const res = await fetch(endpoint, {
      method: 'POST',
      headers,
      body: JSON.stringify(body),
      redirect: 'error',
      signal: idle.signal,
    });
    idle.resetIdle();

    if (!res.ok) {
      const rawBody = await res.text();
      throw classifyUpstreamHttpError({
        status: res.status,
        rawBody,
        headers: res.headers,
        host: normalizedBase.host,
        protocol: provider.protocol,
        model: provider.model,
      });
    }

    const textParts: string[] = [];
    const reasoningParts: string[] = [];
    const toolCalls: LlmToolCall[] = [];
    let finishReason: string | undefined;
    let usage: AiUsageMetrics | undefined;

    const consumeGeminiPayload = (json: Record<string, unknown>) => {
      if (isPlainJsonObject(json.promptFeedback) && json.promptFeedback.blockReason) {
        throw invalidProviderResponse('Gemini 未通过本次请求，请检查指令内容后重试');
      }
      const candidates = json.candidates as
        | Array<{
            finishReason?: string;
            content?: {
              parts?: Array<{
                text?: string;
                thought?: boolean;
                thoughtSignature?: string;
                functionCall?: { name?: string; args?: Record<string, unknown> };
              }>;
            };
          }>
        | undefined;
      const first = candidates?.[0];
      if (first?.finishReason) finishReason = first.finishReason;

      for (const part of first?.content?.parts ?? []) {
        if (part.thought === true && typeof part.text === 'string' && part.text) {
          reasoningParts.push(part.text);
          callbacks?.onReasoningDelta?.(part.text);
        } else if (typeof part.text === 'string' && part.text) {
          textParts.push(part.text);
          callbacks?.onTextDelta?.(part.text);
        }
        if (part.functionCall?.name) {
          toolCalls.push({
            id: `gem_tc_${toolCalls.length + 1}`,
            name: part.functionCall.name,
            arguments: typeof part.functionCall.args === 'string'
              ? parseStreamArguments(part.functionCall.args)
              : parseToolArguments(part.functionCall.args),
            ...(typeof part.thoughtSignature === 'string' && part.thoughtSignature
              ? { thoughtSignature: part.thoughtSignature }
              : {}),
          });
        }
      }

      const um = json.usageMetadata as Record<string, unknown> | undefined;
      if (um) {
        const thoughts = Number(um.thoughtsTokenCount ?? 0) || 0;
        const cached = Number(um.cachedContentTokenCount ?? 0) || 0;
        usage = finalizeUsage(
          {
            inputTokens: Number(um.promptTokenCount ?? 0) || 0,
            outputTokens: (Number(um.candidatesTokenCount ?? 0) || 0) + thoughts,
            ...(thoughts ? { reasoningTokens: thoughts } : {}),
            ...(cached ? { cachedInputTokens: cached } : {}),
          },
          caps,
          provider,
        );
      }
    };

    const contentType = (res.headers.get('content-type') ?? '').toLowerCase();
    if (stream && contentType.includes('text/event-stream') && res.body) {
      const streamMeta = await readSseStream(res.body, idle, (eventName, payload) => {
        consumeGeminiPayload(payload);
        return eventName === 'done' || payload.done === true || Boolean(finishReason);
      });
      if (!finishReason && !streamMeta.sawDone) {
        return { text: '', toolCalls: [], usage, truncated: true, finishReason: 'eof' };
      }
    } else {
      const json = await readProviderJson(res);
      consumeGeminiPayload(json);
    }

    const text = textParts.join('').trim();
    const reasoning = reasoningParts.join('').trim();

    if (
      finishReason &&
      ['SAFETY', 'RECITATION', 'PROHIBITED_CONTENT', 'BLOCKLIST', 'SPII'].includes(finishReason)
    ) {
      throw new LlmError({
        message: `Gemini 安全策略拦截了本次输出（finishReason=${finishReason}）`,
        statusCode: 502,
        code: 'BAD_REQUEST',
        hint: '请调整指令措辞或开启「仅传表头」减少敏感原文后重试。',
        retryable: false,
      });
    }

    return {
      text,
      ...(reasoning ? { reasoning } : {}),
      toolCalls,
      usage,
      finishReason,
      truncated: finishReason === 'MAX_TOKENS',
    };
  } catch (err) {
    throw classifyUpstreamNetworkError(err, normalizedBase.host, idle.wasClientAborted());
  } finally {
    idle.cleanup();
  }
}

// ============================================================================
// Unified Dispatch + Non-Tool-Calling Fallback + Retry & Fallback Chain
// ============================================================================

function validateTurn(result: LlmTurnResult, isTestPing = false): LlmTurnResult {
  if (isTestPing && !result.text && !result.reasoning && !result.usage?.reasoningTokens) {
    throw invalidProviderResponse('模型服务没有返回可识别的测试结果');
  }
  if (/^(?:error|failed|cancelled|canceled|content_filter|refusal|malformed_function_call|unexpected_tool_call)$/i.test(result.finishReason ?? '')) {
    throw invalidProviderResponse('模型未正常完成本次生成，已丢弃返回的内容');
  }
  // The agent also recognizes inline JSON and text-mode tools. A token limit
  // must never turn a partial plan into an executable preview via JSON repair.
  if (/^(?:length|max_tokens|max_output_tokens|incomplete|model_context_window_exceeded)$/i.test(result.finishReason ?? '')) {
    result.truncated = true;
  }
  if (result.truncated && (result.toolCalls.length || /[{｛]|<(?:tool_call|function_call)>|\[TOOL_CALLS\]/i.test(result.text))) {
    return { ...result, text: '', toolCalls: [] };
  }
  return result;
}

export async function callLlmWithTools(params: CallLlmParams): Promise<LlmTurnResult> {
  const normalizedBase = normalizeBaseUrl(params.provider.protocol, params.provider.baseUrl);
  const caps = resolveModelCapabilities(
    params.provider.protocol,
    normalizedBase.toString(),
    params.provider.model,
  );

  const dispatch = async (callParams: CallLlmParams): Promise<LlmTurnResult> => {
    switch (callParams.provider.protocol) {
      case 'anthropic':
        return callAnthropic(callParams, normalizedBase, caps);
      case 'gemini':
        return callGeminiNative(callParams, normalizedBase, caps);
      case 'openai-responses':
        return callOpenAiResponses(callParams, normalizedBase, caps);
      case 'azure':
      case 'openai':
      default:
        return callOpenAiCompatible(callParams, normalizedBase, caps);
    }
  };

  try {
    return validateTurn(await dispatch(params), params.isTestPing);
  } catch (err) {
    // Auto-fallback for local models (Ollama/LM Studio/vLLM) that reject native `tools` parameter
    if (
      err instanceof LlmError &&
      err.code === 'TOOLS_UNSUPPORTED' &&
      params.tools.length > 0 &&
      !params.isTestPing
    ) {
      const rewrittenMessages = convertMessagesForNoTools(params.messages, params.tools);
      const allowedNames = new Set(params.tools.map((t) => t.name));
      // Buffer text during fallback turn so <tool_call> XML tags aren't streamed raw to the user
      const fallbackRes = validateTurn(await dispatch({
        ...params,
        messages: rewrittenMessages,
        tools: [],
        callbacks: {
          onReasoningDelta: params.callbacks?.onReasoningDelta,
        },
      }));
      if (fallbackRes.truncated) return { ...fallbackRes, usedTextToolFallback: true };
      const parsed = parseTextToolCalls(fallbackRes.text, allowedNames);
      if (parsed.cleanText && parsed.toolCalls.length === 0) {
        params.callbacks?.onTextDelta?.(parsed.cleanText);
      }
      return {
        ...fallbackRes,
        text: parsed.cleanText,
        toolCalls: parsed.toolCalls,
        usedTextToolFallback: true,
      };
    }
    throw err;
  }
}

function abortableSleep(ms: number, signal?: AbortSignal): Promise<void> {
  if (ms <= 0) return Promise.resolve();
  return new Promise((resolve, reject) => {
    if (signal?.aborted) {
      reject(new DOMException('Aborted', 'AbortError'));
      return;
    }
    const timer = setTimeout(() => {
      signal?.removeEventListener('abort', onAbort);
      resolve();
    }, ms);
    const onAbort = () => {
      clearTimeout(timer);
      reject(new DOMException('Aborted', 'AbortError'));
    };
    signal?.addEventListener('abort', onAbort, { once: true });
  });
}

export interface RetryAndFallbackParams extends Omit<CallLlmParams, 'provider'> {
  providers: AiProviderConfig[];
  maxRetries?: number;
  baseRetryDelayMs?: number;
  onRetry?: (info: { provider: AiProviderConfig; attempt: number; error: LlmError; delayMs: number }) => void;
  onFallback?: (info: { from: AiProviderConfig; to: AiProviderConfig; error: LlmError }) => void;
}

export async function callLlmWithRetryAndFallback(params: RetryAndFallbackParams): Promise<{
  result: LlmTurnResult;
  usedProvider: AiProviderConfig;
  usedProviderUrl: URL;
  fallbackUsed: boolean;
}> {
  const {
    providers,
    maxRetries = 2,
    baseRetryDelayMs = 450,
    onRetry,
    onFallback,
    signal,
    callbacks,
    ...rest
  } = params;

  let lastError: unknown;

  for (let pIdx = 0; pIdx < providers.length; pIdx++) {
    const provider = providers[pIdx];
    const providerUrl = normalizeBaseUrl(provider.protocol, provider.baseUrl);
    let emittedAnyDelta = false;

    const trackedCallbacks: LlmStreamCallbacks | undefined = callbacks
      ? {
          onReasoningDelta: callbacks.onReasoningDelta
            ? (d) => {
                emittedAnyDelta = true;
                callbacks.onReasoningDelta!(d);
              }
            : undefined,
          onTextDelta: callbacks.onTextDelta
            ? (d) => {
                emittedAnyDelta = true;
                callbacks.onTextDelta!(d);
              }
            : undefined,
        }
      : undefined;

    for (let attempt = 0; attempt <= maxRetries; attempt++) {
      if (signal?.aborted) {
        throw classifyUpstreamNetworkError(new DOMException('Aborted', 'AbortError'), providerUrl.host, true);
      }

      try {
        const result = await callLlmWithTools({
          ...rest,
          provider,
          signal,
          callbacks: trackedCallbacks,
        });
        return {
          result,
          usedProvider: provider,
          usedProviderUrl: providerUrl,
          fallbackUsed: pIdx > 0,
        };
      } catch (err) {
        const llmErr =
          err instanceof LlmError
            ? err
            : classifyUpstreamNetworkError(err, providerUrl.host, Boolean(signal?.aborted));
        lastError = llmErr;

        // Never retry or failover on explicit client cancel, SSRF block, or after partial tokens streamed
        if (llmErr.code === 'ABORTED' || llmErr.code === 'SSRF_BLOCKED' || emittedAnyDelta) {
          throw llmErr;
        }

        if (llmErr.retryable && attempt < maxRetries) {
          const jitter = Math.round(Math.random() * Math.min(250, baseRetryDelayMs));
          const computedBackoff = Math.min(8_000, Math.round(baseRetryDelayMs * Math.pow(2, attempt) + jitter));
          const delayMs = llmErr.retryAfterMs !== undefined ? Math.min(10_000, llmErr.retryAfterMs) : computedBackoff;
          onRetry?.({ provider, attempt: attempt + 1, error: llmErr, delayMs });
          try {
            await abortableSleep(delayMs, signal);
          } catch {
            throw classifyUpstreamNetworkError(new DOMException('Aborted', 'AbortError'), providerUrl.host, true);
          }
          continue;
        }

        // Move to fallback provider if available
        if (pIdx + 1 < providers.length) {
          onFallback?.({ from: provider, to: providers[pIdx + 1], error: llmErr });
          break;
        }
        throw llmErr;
      }
    }
  }

  throw lastError instanceof Error
    ? lastError
    : new LlmError({
        message: '所有配置的模型均不可用',
        statusCode: 502,
        code: 'UNKNOWN',
        hint: '请检查主模型与备用模型的网络和 API Key 配置。',
      });
}

// ============================================================================
// Live Model Discovery (OpenAI / Anthropic / Gemini / Ollama / LM Studio / Azure)
// ============================================================================

function enrichDiscoveredModel(
  protocol: AiProviderProtocol,
  baseUrl: string,
  raw: { id: string; label?: string; ownedBy?: string; contextWindow?: number },
): AiDiscoveredModel {
  const caps = resolveModelCapabilities(protocol, baseUrl, raw.id);
  return {
    id: raw.id,
    ...(raw.label && raw.label !== raw.id ? { label: raw.label } : {}),
    ...(raw.ownedBy ? { ownedBy: raw.ownedBy } : {}),
    contextWindow: raw.contextWindow ?? caps.contextWindow,
    supportsReasoning: caps.isReasoningModel,
    supportsTools: true,
  };
}

export async function discoverProviderModels(params: {
  provider: AiProviderConfig;
  timeoutMs?: number;
  signal?: AbortSignal;
}): Promise<AiDiscoverModelsResult> {
  const { provider, timeoutMs = 12_000, signal } = params;
  const normalizedBase = normalizeBaseUrl(provider.protocol, provider.baseUrl);
  const customHeaders = sanitizeCustomHeaders(provider.customHeaders);
  const idle = createIdleAbortHandle(timeoutMs, signal);

  try {
    if (provider.protocol === 'azure') {
      const apiVersion = provider.apiVersion?.trim() || '2025-01-01-preview';
      const headers: Record<string, string> = { ...customHeaders };
      if (provider.apiKey) headers['api-key'] = provider.apiKey;
      const endpoint = `${normalizedBase.origin}/openai/deployments?api-version=${encodeURIComponent(apiVersion)}`;
      const res = await fetch(endpoint, { method: 'GET', headers, redirect: 'error', signal: idle.signal });
      if (res.ok) {
        const json = (await readProviderJson(res)) as { data?: Array<{ id?: string; model?: string }> };
        const models = (json.data ?? [])
          .filter((d) => Boolean(d.id))
          .map((d) =>
            enrichDiscoveredModel('azure', normalizedBase.toString(), {
              id: d.id!,
              label: d.model ? `${d.id} (${d.model})` : d.id,
            }),
          );
        if (models.length > 0) return { models, source: 'live' };
      } else if (![403, 404, 405].includes(res.status)) {
        throw classifyUpstreamHttpError({
          status: res.status,
          rawBody: await res.text(),
          headers: res.headers,
          host: normalizedBase.host,
          protocol: provider.protocol,
          model: provider.model,
        });
      } else {
        // Data-plane keys frequently disallow enumerating deployments.
        await res.body?.cancel();
      }
      const azurePreset = AI_PROVIDER_PRESETS.find((p) => p.id === 'azure');
      return {
        models: (azurePreset?.recommendedModels ?? []).map((m) => ({
          id: m.id,
          label: m.label,
          contextWindow: m.contextWindow,
          supportsReasoning: m.supportsReasoning,
          supportsTools: m.supportsTools,
        })),
        source: 'preset',
        note: 'Azure OpenAI 数据面密钥通常不支持自动枚举部署列表，请直接输入您的 Deployment 名称。',
      };
    }

    if (provider.protocol === 'anthropic') {
      const endpoint = buildEndpointUrl(normalizedBase, '/models');
      const headers: Record<string, string> = {
        ...customHeaders,
        'anthropic-version': '2023-06-01',
      };
      if (provider.apiKey) headers['x-api-key'] = provider.apiKey;
      const res = await fetch(endpoint, { method: 'GET', headers, redirect: 'error', signal: idle.signal });
      if (!res.ok) {
        const rawBody = await res.text();
        throw classifyUpstreamHttpError({
          status: res.status,
          rawBody,
          headers: res.headers,
          host: normalizedBase.host,
          protocol: provider.protocol,
          model: provider.model,
        });
      }
      const json = (await readProviderJson(res)) as {
        data?: Array<{ id?: string; display_name?: string }>;
      };
      const models = (json.data ?? [])
        .filter((d) => Boolean(d.id))
        .map((d) =>
          enrichDiscoveredModel('anthropic', normalizedBase.toString(), {
            id: d.id!,
            label: d.display_name,
          }),
        );
      return { models, source: 'live' };
    }

    if (provider.protocol === 'gemini') {
      // SECURITY: x-goog-api-key header only, never ?key= in URL
      const endpoint = buildEndpointUrl(normalizedBase, '/models');
      const headers: Record<string, string> = { ...customHeaders };
      if (provider.apiKey) headers['x-goog-api-key'] = provider.apiKey;
      const res = await fetch(endpoint, { method: 'GET', headers, redirect: 'error', signal: idle.signal });
      if (!res.ok) {
        const rawBody = await res.text();
        throw classifyUpstreamHttpError({
          status: res.status,
          rawBody,
          headers: res.headers,
          host: normalizedBase.host,
          protocol: provider.protocol,
          model: provider.model,
        });
      }
      const json = (await readProviderJson(res)) as {
        models?: Array<{
          name?: string;
          displayName?: string;
          inputTokenLimit?: number;
          supportedGenerationMethods?: string[];
        }>;
      };
      const models = (json.models ?? [])
        .filter(
          (m) =>
            Boolean(m.name) &&
            (!Array.isArray(m.supportedGenerationMethods) ||
              m.supportedGenerationMethods.includes('generateContent')),
        )
        .map((m) => {
          const id = m.name!.replace(/^models\//, '');
          return enrichDiscoveredModel('gemini', normalizedBase.toString(), {
            id,
            label: m.displayName,
            contextWindow: m.inputTokenLimit,
          });
        });
      return { models, source: 'live' };
    }

    // OpenAI / OpenRouter / SiliconFlow / Groq / LM Studio / Ollama (/v1/models + Ollama /api/tags fallback)
    const endpoint = buildEndpointUrl(normalizedBase, '/models');
    const headers: Record<string, string> = { ...customHeaders };
    if (provider.apiKey) headers.Authorization = `Bearer ${provider.apiKey}`;

    const res = await fetch(endpoint, { method: 'GET', headers, redirect: 'error', signal: idle.signal });
    if (res.ok) {
      const json = (await readProviderJson(res)) as {
        data?: Array<{ id?: string; name?: string; owned_by?: string; context_length?: number }>;
        models?: Array<{ name?: string; model?: string }>;
      };
      const items = json.data ?? [];
      if (items.length > 0) {
        const models = items
          .filter((d) => Boolean(d.id))
          .map((d) =>
            enrichDiscoveredModel(provider.protocol, normalizedBase.toString(), {
              id: d.id!,
              label: d.name,
              ownedBy: d.owned_by,
              contextWindow: d.context_length,
            }),
          )
          .sort((a, b) => a.id.localeCompare(b.id));
        return { models, source: 'live' };
      }
      if (Array.isArray(json.models) && json.models.length > 0) {
        const models = json.models
          .map((m) => m.name || m.model || '')
          .filter(Boolean)
          .map((id) => enrichDiscoveredModel(provider.protocol, normalizedBase.toString(), { id }));
        return { models, source: 'live' };
      }
    }

    // Try Ollama's local endpoint only for missing / empty model lists, never on authentication failure.
    if ((res.ok || res.status === 404 || res.status === 405) && isLocalOrPrivateHost(normalizedBase.hostname)) {
      if (!res.ok) await res.body?.cancel();
      const ollamaTagsUrl = `${normalizedBase.origin}/api/tags`;
      try {
        const tagRes = await fetch(ollamaTagsUrl, { method: 'GET', headers: customHeaders, redirect: 'error', signal: idle.signal });
        if (tagRes.ok) {
          const tagJson = (await readProviderJson(tagRes)) as { models?: Array<{ name?: string; model?: string }> };
          const models = (tagJson.models ?? [])
            .map((m) => m.name || m.model || '')
            .filter(Boolean)
            .map((id) => enrichDiscoveredModel(provider.protocol, normalizedBase.toString(), { id }));
          return { models, source: 'live' };
        }
        await tagRes.body?.cancel();
      } catch {
        idle.signal.throwIfAborted();
        // fall through to primary error
      }
    }

    if (!res.ok) {
      throw classifyUpstreamHttpError({
        status: res.status,
        rawBody: res.bodyUsed ? '' : await res.text(),
        headers: res.headers,
        host: normalizedBase.host,
        protocol: provider.protocol,
        model: provider.model,
      });
    }

    return { models: [], source: 'live' };
  } catch (err) {
    throw classifyUpstreamNetworkError(err, normalizedBase.host, idle.wasClientAborted());
  } finally {
    idle.cleanup();
  }
}

export function getErrorPayload(err: unknown): {
  statusCode: number;
  code: LlmErrorCode;
  message: string;
  hint: string;
  upstreamStatus?: number;
} {
  if (err instanceof LlmError) {
    return {
      statusCode: err.statusCode,
      code: err.code,
      message: err.message,
      hint: err.hint,
      ...(err.upstreamStatus !== undefined ? { upstreamStatus: err.upstreamStatus } : {}),
    };
  }
  const e = err as { statusCode?: number; code?: string; message?: string };
  return {
    statusCode: e?.statusCode ?? 502,
    code: 'UNKNOWN',
    message: e?.message || 'AI 服务调用失败',
    hint: '请稍后重试或检查模型设置。',
  };
}
