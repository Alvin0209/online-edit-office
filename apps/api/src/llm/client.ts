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

function extractUpstreamErrorMessage(rawBody: string): string {
  const trimmed = rawBody.trim();
  if (!trimmed) return '';
  try {
    const parsed = JSON.parse(trimmed) as Record<string, unknown>;
    const err = parsed.error as Record<string, unknown> | string | undefined;
    if (typeof err === 'string' && err.trim()) return err.trim().slice(0, 320);
    if (err && typeof err === 'object') {
      if (typeof err.message === 'string' && err.message.trim()) return err.message.trim().slice(0, 320);
      const nested = err.error as Record<string, unknown> | undefined;
      if (nested && typeof nested.message === 'string') return nested.message.trim().slice(0, 320);
    }
    if (typeof parsed.message === 'string' && parsed.message.trim()) {
      return parsed.message.trim().slice(0, 320);
    }
    if (typeof parsed.detail === 'string' && parsed.detail.trim()) {
      return parsed.detail.trim().slice(0, 320);
    }
  } catch {
    // plain text error body
  }
  return trimmed.replace(/\s+/g, ' ').slice(0, 260);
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
  const detail = extractUpstreamErrorMessage(rawBody);
  const retryAfterMs = parseRetryAfterMs(headers);
  const suffix = detail ? `：${detail}` : '';

  if (status === 401) {
    return new LlmError({
      message: `API Key 认证失败（HTTP 401）${suffix}`,
      statusCode: 502,
      code: 'AUTH_ERROR',
      hint: '请打开「模型设置」核对 API Key 是否正确、无多余空格，并确认密钥未过期或被吊销。',
      upstreamStatus: status,
      retryable: false,
    });
  }
  if (status === 402) {
    return new LlmError({
      message: `模型账户余额不足或额度已用尽（HTTP 402）${suffix}`,
      statusCode: 502,
      code: 'BILLING_ERROR',
      hint: '请前往模型服务商控制台检查账户余额或付费计划，或切换到其他可用模型。',
      upstreamStatus: status,
      retryable: false,
    });
  }
  if (status === 403) {
    return new LlmError({
      message: `无权访问模型「${model}」或地区受限（HTTP 403）${suffix}`,
      statusCode: 502,
      code: 'PERMISSION_ERROR',
      hint: `请确认当前 API Key 具备调用「${model}」的权限，或检查组织/地区访问策略。`,
      upstreamStatus: status,
      retryable: false,
    });
  }
  if (status === 404) {
    return new LlmError({
      message: `模型「${model}」不存在或接口路径无效（HTTP 404）${suffix}`,
      statusCode: 502,
      code: 'MODEL_NOT_FOUND',
      hint: '请核对模型名称拼写、Base URL 路径（如 /v1 或 Azure Deployment 名称），可点击「刷新模型列表」选择可用模型。',
      upstreamStatus: status,
      retryable: false,
    });
  }
  if (status === 429) {
    return new LlmError({
      message: `模型服务触发限流（HTTP 429）${suffix}`,
      statusCode: 429,
      code: 'RATE_LIMITED',
      hint: '当前模型请求过于频繁或达到配额上限，请稍后重试，或在「模型设置」中配置备用模型自动切换。',
      upstreamStatus: status,
      retryable: true,
      retryAfterMs,
    });
  }
  if (status === 400 || status === 422) {
    if (isToolsUnsupportedMessage(detail || rawBody)) {
      return new LlmError({
        message: `模型「${model}」不支持原生工具调用（HTTP ${status}）${suffix}`,
        statusCode: 502,
        code: 'TOOLS_UNSUPPORTED',
        hint: '当前模型不支持原生 Function Calling，系统将尝试以兼容文本模式执行，或请切换支持工具调用的模型。',
        upstreamStatus: status,
        retryable: false,
      });
    }
    if (/context[_ ]length|maximum context|too many tokens|token limit|prompt is too long|exceeds.*context/i.test(detail || rawBody)) {
      return new LlmError({
        message: `输入内容超出模型上下文上限（HTTP ${status}）${suffix}`,
        statusCode: 400,
        code: 'CONTEXT_LENGTH',
        hint: '建议开启「仅传表头」隐私模式、清空历史上下文，或切换支持 128K/1M 长上下文的模型。',
        upstreamStatus: status,
        retryable: false,
      });
    }
    return new LlmError({
      message: `模型拒绝了请求参数（HTTP ${status}）${suffix}`,
      statusCode: 502,
      code: 'BAD_REQUEST',
      hint: '请检查所选「协议格式」、模型名称、API Version 与高级参数是否与目标服务商匹配。',
      upstreamStatus: status,
      retryable: false,
    });
  }
  if (status === 408 || status === 500 || status === 502 || status === 503 || status === 504 || status === 529) {
    return new LlmError({
      message: `模型服务（${host}）暂时过载或不可用（HTTP ${status}）${suffix}`,
      statusCode: 502,
      code: 'UPSTREAM_OVERLOADED',
      hint: '上游服务商正在波动，系统已自动重试；如持续异常请稍后再试或切换至备用模型。',
      upstreamStatus: status,
      retryable: true,
      retryAfterMs,
    });
  }
  return new LlmError({
    message: `模型服务返回异常状态码 HTTP ${status}${suffix}`,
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
  if (err instanceof LlmError) return err;
  if (abortedByClient) {
    return new LlmError({
      message: '请求已取消',
      statusCode: 499,
      code: 'ABORTED',
      hint: '已主动停止本次生成。',
      retryable: false,
    });
  }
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

  if (causeCode === 'ECONNREFUSED' || /ECONNREFUSED/i.test(msg)) {
    const local = isLocalOrPrivateHost(host.split(':')[0] ?? host);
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
    message: `连接模型服务（${host}）失败${msg ? `：${msg.slice(0, 180)}` : ''}`,
    statusCode: 502,
    code: 'NETWORK_ERROR',
    hint: isTransientSocket
      ? '上游网络连接中途断开，请重试或配置备用模型。'
      : '请检查网络代理、TLS 证书与 Base URL 设置。',
    retryable: isTransientSocket,
  });
}

// ============================================================================
// Tool Argument Parsing & Gemini Schema Sanitizer
// ============================================================================

export function parseToolArguments(raw: unknown): Record<string, unknown> {
  if (raw && typeof raw === 'object' && !Array.isArray(raw)) {
    return raw as Record<string, unknown>;
  }
  if (typeof raw === 'string') {
    const trimmed = raw.trim();
    if (!trimmed) return {};
    try {
      const parsed = JSON.parse(trimmed) as unknown;
      if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
        return parsed as Record<string, unknown>;
      }
    } catch {
      // Try extracting JSON object slice if trailing junk exists
      const start = trimmed.indexOf('{');
      const end = trimmed.lastIndexOf('}');
      if (start >= 0 && end > start) {
        try {
          const parsed = JSON.parse(trimmed.slice(start, end + 1)) as unknown;
          if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
            return parsed as Record<string, unknown>;
          }
        } catch {
          // ignore
        }
      }
    }
  }
  return {};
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
          cleanedItem.properties =
            fieldHint === 'workspaceActions'
              ? {
                  action: { type: 'string', description: 'Workspace action type' },
                  title: { type: 'string', description: 'Optional document title' },
                  parentFolderId: { type: 'string', description: 'Optional folder UUID' },
                  orgName: { type: 'string', description: 'Optional org node name' },
                  docType: { type: 'string', description: 'Optional document type' },
                  label: { type: 'string', description: 'Optional snapshot label' },
                }
              : {
                  op: { type: 'string', description: 'Operation name' },
                };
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

export function parseTextToolCalls(
  rawText: string,
  allowedToolNames: Set<string>,
): { cleanText: string; toolCalls: LlmToolCall[] } {
  const toolCalls: LlmToolCall[] = [];
  let working = rawText;

  // 1. Parse explicit <tool_call>{...}</tool_call> blocks
  const xmlRegex = /<tool_call>\s*([\s\S]*?)\s*<\/tool_call>/gi;
  working = working.replace(xmlRegex, (_full, inner: string) => {
    const parsed = parseToolArguments(inner);
    const name = typeof parsed.name === 'string' ? parsed.name.trim() : '';
    if (name && allowedToolNames.has(name)) {
      const args = parseToolArguments(parsed.arguments ?? parsed.parameters ?? parsed.input ?? {});
      toolCalls.push({
        id: `txt_tc_${toolCalls.length + 1}`,
        name,
        arguments: args,
      });
      return '';
    }
    return _full;
  });

  // 2. Fallback: parse ```json ... ``` blocks containing {"name":...,"arguments":...} or direct stage_plan payloads
  if (toolCalls.length === 0) {
    const fenceRegex = /```(?:json)?\s*([\s\S]*?)```/gi;
    let match: RegExpExecArray | null;
    while ((match = fenceRegex.exec(working)) !== null) {
      const parsed = parseToolArguments(match[1]);
      if (typeof parsed.name === 'string' && allowedToolNames.has(parsed.name.trim())) {
        toolCalls.push({
          id: `txt_tc_${toolCalls.length + 1}`,
          name: parsed.name.trim(),
          arguments: parseToolArguments(parsed.arguments ?? parsed.parameters ?? {}),
        });
      } else if (
        allowedToolNames.has('stage_plan') &&
        (Array.isArray(parsed.operations) ||
          Array.isArray(parsed.sheetOperations) ||
          Array.isArray(parsed.wordOperations) ||
          Array.isArray(parsed.slideOperations) ||
          Array.isArray(parsed.pdfOperations) ||
          Array.isArray(parsed.workspaceActions))
      ) {
        toolCalls.push({
          id: `txt_tc_${toolCalls.length + 1}`,
          name: 'stage_plan',
          arguments: parsed,
        });
      }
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
  resetIdle: () => void,
  onEvent: (eventName: string, data: string) => void,
): Promise<void> {
  const reader = body.getReader();
  const decoder = new TextDecoder();
  let buffer = '';

  const dispatchBlock = (block: string) => {
    if (!block.trim()) return;
    let eventName = 'message';
    const dataLines: string[] = [];
    for (const rawLine of block.split(/\r?\n/)) {
      if (!rawLine || rawLine.startsWith(':')) continue;
      if (rawLine.startsWith('event:')) {
        eventName = rawLine.slice(6).trim();
      } else if (rawLine.startsWith('data:')) {
        const after = rawLine.slice(5);
        dataLines.push(after.startsWith(' ') ? after.slice(1) : after);
      }
    }
    if (dataLines.length > 0) {
      onEvent(eventName, dataLines.join('\n'));
    }
  };

  try {
    while (true) {
      const { value, done } = await reader.read();
      if (done) break;
      resetIdle();
      buffer += decoder.decode(value, { stream: true });
      const blocks = buffer.split(/\r?\n\r?\n/);
      buffer = blocks.pop() ?? '';
      for (const block of blocks) {
        dispatchBlock(block);
      }
    }
    // Flush trailing bytes & any final frame lacking trailing blank line
    buffer += decoder.decode();
    if (buffer.trim()) {
      dispatchBlock(buffer);
    }
  } finally {
    try {
      reader.releaseLock();
    } catch {
      // ignore
    }
  }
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
      signal: idle.signal,
    });
    idle.resetIdle();

    if (!res.ok) {
      const rawBody = await res.text().catch(() => '');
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

      await readSseStream(res.body, idle.resetIdle, (_ev, data) => {
        if (data === '[DONE]') return;
        let chunk: Record<string, unknown>;
        try {
          chunk = JSON.parse(data) as Record<string, unknown>;
        } catch {
          return;
        }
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
                let slot = toolSlots.get(idx);
                if (!slot) {
                  slot = { id: '', name: '', argsText: '' };
                  toolSlots.set(idx, slot);
                }
                if (typeof item.id === 'string' && item.id) slot.id = item.id;
                const fn = item.function as Record<string, unknown> | undefined;
                if (fn) {
                  if (typeof fn.name === 'string' && fn.name) slot.name += fn.name;
                  if (typeof fn.arguments === 'string') {
                    slot.argsText += fn.arguments;
                  } else if (fn.arguments && typeof fn.arguments === 'object') {
                    slot.parsedArgs = fn.arguments as Record<string, unknown>;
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

      const toolCalls: LlmToolCall[] = Array.from(toolSlots.entries())
        .sort(([a], [b]) => a - b)
        .filter(([, slot]) => Boolean(slot.name))
        .map(([idx, slot]) => ({
          id: slot.id || `oai_tc_${idx + 1}`,
          name: slot.name,
          arguments: slot.parsedArgs ?? parseToolArguments(slot.argsText),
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
    const json = (await res.json()) as {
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
      signal: idle.signal,
    });
    idle.resetIdle();

    if (!res.ok) {
      const rawBody = await res.text().catch(() => '');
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

      await readSseStream(res.body, idle.resetIdle, (evName, data) => {
        if (data === '[DONE]') return;
        let payload: Record<string, unknown>;
        try {
          payload = JSON.parse(data) as Record<string, unknown>;
        } catch {
          return;
        }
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
        } else if (type === 'response.output_item.added') {
          const item = payload.item as Record<string, unknown> | undefined;
          if (item?.type === 'function_call') {
            const key = String(item.id ?? item.call_id ?? `fc_${callMap.size + 1}`);
            callMap.set(key, {
              callId: String(item.call_id ?? item.id ?? key),
              name: String(item.name ?? ''),
              argsText: typeof item.arguments === 'string' ? item.arguments : '',
            });
          }
        } else if (type === 'response.function_call_arguments.delta') {
          const key = String(payload.item_id ?? '');
          const slot = callMap.get(key);
          if (slot && typeof payload.delta === 'string') {
            slot.argsText += payload.delta;
          }
        } else if (type === 'response.function_call_arguments.done') {
          const key = String(payload.item_id ?? '');
          const slot = callMap.get(key);
          if (slot && typeof payload.arguments === 'string') {
            slot.argsText = payload.arguments;
          }
        } else if (type === 'response.completed' || type === 'response.incomplete') {
          const resp = payload.response as Record<string, unknown> | undefined;
          if (resp) {
            finishReason = String(resp.status ?? type);
            const incompleteDetails = resp.incomplete_details as Record<string, unknown> | undefined;
            if (resp.status === 'incomplete' && incompleteDetails?.reason === 'max_output_tokens') {
              truncated = true;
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
      });

      const toolCalls: LlmToolCall[] = Array.from(callMap.values())
        .filter((s) => Boolean(s.name))
        .map((s, idx) => ({
          id: s.callId || `resp_tc_${idx + 1}`,
          name: s.name,
          arguments: parseToolArguments(s.argsText),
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
    const json = (await res.json()) as {
      status?: string;
      incomplete_details?: { reason?: string };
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
      truncated: json.status === 'incomplete' && json.incomplete_details?.reason === 'max_output_tokens',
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
      signal: idle.signal,
    });
    idle.resetIdle();

    if (!res.ok) {
      const rawBody = await res.text().catch(() => '');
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

      await readSseStream(res.body, idle.resetIdle, (evName, data) => {
        if (!data || data === '[DONE]') return;
        let payload: Record<string, unknown>;
        try {
          payload = JSON.parse(data) as Record<string, unknown>;
        } catch {
          return;
        }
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
          if (slot && delta) {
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
            } else if (dType === 'input_json_delta' && typeof delta.partial_json === 'string') {
              slot.inputJson += delta.partial_json;
            }
          }
        } else if (type === 'message_delta') {
          const delta = payload.delta as Record<string, unknown> | undefined;
          if (typeof delta?.stop_reason === 'string') {
            stopReason = delta.stop_reason;
          }
          const u = payload.usage as Record<string, unknown> | undefined;
          if (u && typeof u.output_tokens === 'number') {
            outputTokens = Math.max(outputTokens, u.output_tokens);
          }
        }
      });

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
        } else if (slot.type === 'tool_use' && slot.name) {
          toolCalls.push({
            id: slot.id || `anth_tc_${toolCalls.length + 1}`,
            name: slot.name,
            arguments: parseToolArguments(slot.inputJson),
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
    const json = (await res.json()) as {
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
      signal: idle.signal,
    });
    idle.resetIdle();

    if (!res.ok) {
      const rawBody = await res.text().catch(() => '');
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
            arguments: parseToolArguments(part.functionCall.args),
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
      await readSseStream(res.body, idle.resetIdle, (_ev, data) => {
        if (!data || data === '[DONE]') return;
        try {
          consumeGeminiPayload(JSON.parse(data) as Record<string, unknown>);
        } catch {
          // ignore malformed chunk
        }
      });
    } else {
      const json = (await res.json()) as Record<string, unknown>;
      consumeGeminiPayload(json);
    }

    const text = textParts.join('').trim();
    const reasoning = reasoningParts.join('').trim();

    if (
      !text &&
      toolCalls.length === 0 &&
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
    return await dispatch(params);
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
      const fallbackRes = await dispatch({
        ...params,
        messages: rewrittenMessages,
        tools: [],
        callbacks: {
          onReasoningDelta: params.callbacks?.onReasoningDelta,
        },
      });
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
      try {
        const res = await fetch(endpoint, { method: 'GET', headers, signal: idle.signal });
        if (res.ok) {
          const json = (await res.json()) as { data?: Array<{ id?: string; model?: string }> };
          const models = (json.data ?? [])
            .filter((d) => Boolean(d.id))
            .map((d) =>
              enrichDiscoveredModel('azure', normalizedBase.toString(), {
                id: d.id!,
                label: d.model ? `${d.id} (${d.model})` : d.id,
              }),
            );
          if (models.length > 0) return { models, source: 'live' };
        }
      } catch {
        // Azure data-plane keys frequently disallow listing deployments; fall back gracefully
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
      const res = await fetch(endpoint, { method: 'GET', headers, signal: idle.signal });
      if (!res.ok) {
        const rawBody = await res.text().catch(() => '');
        throw classifyUpstreamHttpError({
          status: res.status,
          rawBody,
          headers: res.headers,
          host: normalizedBase.host,
          protocol: provider.protocol,
          model: provider.model,
        });
      }
      const json = (await res.json()) as {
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
      const res = await fetch(endpoint, { method: 'GET', headers, signal: idle.signal });
      if (!res.ok) {
        const rawBody = await res.text().catch(() => '');
        throw classifyUpstreamHttpError({
          status: res.status,
          rawBody,
          headers: res.headers,
          host: normalizedBase.host,
          protocol: provider.protocol,
          model: provider.model,
        });
      }
      const json = (await res.json()) as {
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

    const res = await fetch(endpoint, { method: 'GET', headers, signal: idle.signal });
    if (res.ok) {
      const json = (await res.json()) as {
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

    // Ollama native fallback: GET <origin>/api/tags when /v1/models fails or returns empty on local host
    if (isLocalOrPrivateHost(normalizedBase.hostname)) {
      const ollamaTagsUrl = `${normalizedBase.origin}/api/tags`;
      try {
        const tagRes = await fetch(ollamaTagsUrl, { method: 'GET', headers: customHeaders, signal: idle.signal });
        if (tagRes.ok) {
          const tagJson = (await tagRes.json()) as { models?: Array<{ name?: string; model?: string }> };
          const models = (tagJson.models ?? [])
            .map((m) => m.name || m.model || '')
            .filter(Boolean)
            .map((id) => enrichDiscoveredModel(provider.protocol, normalizedBase.toString(), { id }));
          return { models, source: 'live' };
        }
      } catch {
        // fall through to primary error
      }
    }

    if (!res.ok) {
      const rawBody = await res.text().catch(() => '');
      throw classifyUpstreamHttpError({
        status: res.status,
        rawBody,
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
