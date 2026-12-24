import net from 'node:net';
import type { FastifyInstance } from 'fastify';
import * as Y from 'yjs';
import {
  type DocRole,
  type DocType,
  type SheetBatchApplyResult,
  type SheetToolOperation,
  applySheetOperations,
  getSheetOverview,
  querySheetCells,
  readSheetRange,
} from '@online-office/shared-schema';

export type AiProviderProtocol = 'openai' | 'anthropic' | 'gemini';

export interface AiProviderConfig {
  protocol: AiProviderProtocol;
  baseUrl: string;
  model: string;
  apiKey?: string;
}

export interface AiProviderPreset {
  id: string;
  label: string;
  protocol: AiProviderProtocol;
  baseUrl: string;
  defaultModel: string;
  requiresKey: boolean;
  isLocal?: boolean;
  hint: string;
}

export const AI_PROVIDER_PRESETS: readonly AiProviderPreset[] = [
  {
    id: 'deepseek',
    label: 'DeepSeek',
    protocol: 'openai',
    baseUrl: 'https://api.deepseek.com/v1',
    defaultModel: 'deepseek-chat',
    requiresKey: true,
    hint: '性价比高，表格公式与中文理解极强',
  },
  {
    id: 'qwen',
    label: '通义千问 (DashScope)',
    protocol: 'openai',
    baseUrl: 'https://dashscope.aliyuncs.com/compatible-mode/v1',
    defaultModel: 'qwen-plus',
    requiresKey: true,
    hint: '阿里云百炼 OpenAI 兼容接口',
  },
  {
    id: 'gemini',
    label: 'Google Gemini',
    protocol: 'openai',
    baseUrl: 'https://generativelanguage.googleapis.com/v1beta/openai',
    defaultModel: 'gemini-2.5-flash',
    requiresKey: true,
    hint: '支持原生长上下文与精准工具调用',
  },
  {
    id: 'openai',
    label: 'OpenAI',
    protocol: 'openai',
    baseUrl: 'https://api.openai.com/v1',
    defaultModel: 'gpt-4o',
    requiresKey: true,
    hint: '标准 OpenAI API 或兼容中转网关',
  },
  {
    id: 'anthropic',
    label: 'Anthropic Claude',
    protocol: 'anthropic',
    baseUrl: 'https://api.anthropic.com/v1',
    defaultModel: 'claude-sonnet-4-20250514',
    requiresKey: true,
    hint: '原生 Messages + Tool Use 协议',
  },
  {
    id: 'zhipu',
    label: '智谱 GLM',
    protocol: 'openai',
    baseUrl: 'https://open.bigmodel.cn/api/paas/v4',
    defaultModel: 'glm-4-plus',
    requiresKey: true,
    hint: '智谱开放平台 OpenAI 兼容接口',
  },
  {
    id: 'kimi',
    label: 'Moonshot Kimi',
    protocol: 'openai',
    baseUrl: 'https://api.moonshot.cn/v1',
    defaultModel: 'moonshot-v1-32k',
    requiresKey: true,
    hint: '月之暗面长上下文接口',
  },
  {
    id: 'ollama',
    label: '本地 Ollama / vLLM (内网)',
    protocol: 'openai',
    baseUrl: 'http://127.0.0.1:11434/v1',
    defaultModel: 'qwen2.5:14b',
    requiresKey: false,
    isLocal: true,
    hint: '100% 内网私有部署，数据不出本机/机房',
  },
];

export interface AiRouteUser {
  id: string;
  email: string;
  name: string;
  avatar_color: string;
}

export interface AiRouteDeps {
  resolveCurrentUser: (userIdHeader?: string) => Promise<AiRouteUser>;
  requireDocRole: (docId: string, userId: string, allowed: DocRole[]) => Promise<DocRole>;
  loadLiveYDoc?: (docId: string) => Promise<{
    ydoc: Y.Doc;
    docId: string;
    docType: DocType;
    docEpoch: number;
    title: string;
  }>;
  recordAudit?: (entry: {
    userId: string;
    source: 'ai_agent';
    toolName: string;
    docId?: string | null;
    summary?: string | null;
    status: 'ok' | 'denied' | 'error';
    latencyMs: number;
  }) => Promise<void>;
}

export interface ProposedCell {
  row: number;
  col: number;
  v?: string | number | boolean | null;
  f?: string;
}

export interface AiProposeRequestBody {
  docId?: string;
  docType?: DocType;
  instruction?: string;
  selectionText?: string;
  selectedCells?: Array<{
    row: number;
    col: number;
    v?: string | number | boolean | null;
    f?: string;
  }>;
  provider?: Partial<AiProviderConfig>;
}

export interface AiProposeResponse {
  mode: 'llm';
  summary: string;
  proposedText?: string;
  proposedCells?: ProposedCell[];
}

export interface SheetAgentRequestBody {
  docId?: string;
  instruction?: string;
  activeSheetName?: string;
  selectedRangeA1?: string;
  privacyMode?: 'full' | 'schema_only';
  stream?: boolean;
  provider?: Partial<AiProviderConfig>;
  /** Optional client-side live state snapshot (used when running against local edits or Demo) */
  yjsStateV2Base64?: string;
}

export interface SheetAgentTraceStep {
  step: number;
  kind: 'tool_call' | 'tool_result' | 'self_fix' | 'final';
  toolName?: string;
  summary: string;
  ok?: boolean;
}

export interface SheetAgentResponse {
  ok: true;
  model: string;
  protocol: AiProviderProtocol;
  privacyMode: 'full' | 'schema_only';
  summary: string;
  assistantMessage: string;
  operations: SheetToolOperation[];
  diffPreview: SheetBatchApplyResult | null;
  steps: SheetAgentTraceStep[];
}

const VALID_DOC_TYPES = new Set<DocType>(['doc', 'sheet', 'slide', 'pdf']);
const VALID_PROTOCOLS = new Set<AiProviderProtocol>(['openai', 'anthropic', 'gemini']);
const MAX_INSTRUCTION_CHARS = 4_000;
const MAX_SELECTION_TEXT_CHARS = 32_000;
const MAX_SELECTED_CELLS = 500;
const MAX_AGENT_TURNS = 6;

function readAiConfig() {
  const enabled =
    process.env.AI_ENABLED === 'true' || process.env.AI_ENABLED === '1';
  const explicitLocalOnly =
    process.env.AI_LOCAL_ONLY === 'true' || process.env.AI_LOCAL_ONLY === '1';
  const localOnly =
    process.env.AI_LOCAL_ONLY !== '0' && process.env.AI_LOCAL_ONLY !== 'false';
  const allowClientByok =
    process.env.AI_ALLOW_CLIENT_BYOK !== '0' && process.env.AI_ALLOW_CLIENT_BYOK !== 'false';
  const rawProtocol = (process.env.AI_PROVIDER_PROTOCOL ?? 'openai').trim().toLowerCase();
  const protocol: AiProviderProtocol = VALID_PROTOCOLS.has(rawProtocol as AiProviderProtocol)
    ? (rawProtocol as AiProviderProtocol)
    : 'openai';
  const baseUrl = (process.env.AI_BASE_URL ?? 'http://127.0.0.1:11434/v1').trim();
  const model = (process.env.AI_MODEL ?? 'qwen2.5:7b').trim();
  const apiKey = (process.env.AI_API_KEY ?? '').trim();
  const timeoutMs = Math.min(
    120_000,
    Math.max(5_000, Number(process.env.AI_TIMEOUT_MS ?? 60_000) || 60_000),
  );
  return {
    enabled,
    localOnly,
    explicitLocalOnly,
    allowClientByok,
    protocol,
    baseUrl,
    model,
    apiKey,
    timeoutMs,
  };
}

function isIpv4LoopbackOrRfc1918(ip: string): boolean {
  const parts = ip.split('.').map((p) => Number(p));
  if (parts.length !== 4 || parts.some((n) => !Number.isInteger(n) || n < 0 || n > 255)) {
    return false;
  }
  const [a, b] = parts;
  if (a === 127) return true;
  if (a === 10) return true;
  if (a === 172 && b >= 16 && b <= 31) return true;
  if (a === 192 && b === 168) return true;
  return false;
}

function isLocalOrPrivateHost(hostname: string): boolean {
  const cleaned = hostname.trim().toLowerCase().replace(/^\[|\]$/g, '');
  if (!cleaned) return false;
  if (cleaned === 'localhost' || cleaned.endsWith('.localhost')) return true;

  const ipVer = net.isIP(cleaned);
  if (ipVer === 4) {
    return isIpv4LoopbackOrRfc1918(cleaned);
  }
  if (ipVer === 6) {
    if (cleaned === '::1' || cleaned === '0:0:0:0:0:0:0:1') return true;
    const v4Mapped = cleaned.match(/^::ffff:(\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3})$/);
    if (v4Mapped) return isIpv4LoopbackOrRfc1918(v4Mapped[1]);
    if (cleaned.startsWith('fc') || cleaned.startsWith('fd')) return true;
    if (/^fe[89ab]/.test(cleaned)) return true;
  }
  return false;
}

function parseProviderUrl(baseUrl: string): URL {
  let parsed: URL;
  try {
    parsed = new URL(baseUrl);
  } catch {
    throw Object.assign(new Error('模型服务地址 Base URL 格式无效'), { statusCode: 400 });
  }
  if (parsed.protocol !== 'http:' && parsed.protocol !== 'https:') {
    throw Object.assign(new Error('模型服务地址仅支持 http:// 或 https:// 协议'), {
      statusCode: 400,
    });
  }
  return parsed;
}

function resolveEffectiveProvider(
  override: Partial<AiProviderConfig> | undefined,
  cfg: ReturnType<typeof readAiConfig>,
): { provider: AiProviderConfig; providerUrl: URL; isByok: boolean } {
  const hasOverride = Boolean(
    override &&
      typeof override.baseUrl === 'string' &&
      override.baseUrl.trim() &&
      typeof override.model === 'string' &&
      override.model.trim(),
  );

  if (hasOverride) {
    if (!cfg.allowClientByok) {
      throw Object.assign(
        new Error('管理员已禁用客户端自定义模型（AI_ALLOW_CLIENT_BYOK=false）'),
        { statusCode: 403 },
      );
    }
    const rawProto = String(override?.protocol ?? 'openai').trim().toLowerCase();
    const protocol: AiProviderProtocol = VALID_PROTOCOLS.has(rawProto as AiProviderProtocol)
      ? (rawProto as AiProviderProtocol)
      : 'openai';
    const baseUrl = override!.baseUrl!.trim();
    const model = override!.model!.trim();
    const apiKey = typeof override?.apiKey === 'string' ? override.apiKey.trim() : '';
    const providerUrl = parseProviderUrl(baseUrl);
    if (cfg.explicitLocalOnly && !isLocalOrPrivateHost(providerUrl.hostname)) {
      throw Object.assign(
        new Error(
          `安全策略 AI_LOCAL_ONLY=true 禁止连接公网模型主机「${providerUrl.hostname}」。如需接入第三方云端模型，请在服务端 .env 配置 AI_LOCAL_ONLY=false`,
        ),
        { statusCode: 403 },
      );
    }
    return {
      provider: { protocol, baseUrl, model, apiKey },
      providerUrl,
      isByok: true,
    };
  }

  if (!cfg.enabled) {
    throw Object.assign(
      new Error('尚未启用服务端默认模型，请在界面配置第三方模型 API Key，或在服务端启用 AI_ENABLED=true'),
      { statusCode: 503 },
    );
  }
  const providerUrl = parseProviderUrl(cfg.baseUrl);
  if (cfg.localOnly && !isLocalOrPrivateHost(providerUrl.hostname)) {
    throw Object.assign(
      new Error(
        `安全策略 AI_LOCAL_ONLY=1 拒绝访问公网模型主机「${providerUrl.hostname}」，请使用本机/RFC1918 内网地址或显式配置 AI_LOCAL_ONLY=0`,
      ),
      { statusCode: 403 },
    );
  }
  return {
    provider: {
      protocol: cfg.protocol,
      baseUrl: cfg.baseUrl,
      model: cfg.model,
      apiKey: cfg.apiKey,
    },
    providerUrl,
    isByok: false,
  };
}

// ============================================================================
// Multi-Protocol Tool-Calling LLM Adapter (Zero External SDKs, Pure MIT)
// ============================================================================

interface LlmToolSchema {
  name: string;
  description: string;
  parameters: Record<string, unknown>;
}

interface LlmToolCall {
  id: string;
  name: string;
  arguments: Record<string, unknown>;
}

type LlmMessage =
  | { role: 'system'; content: string }
  | { role: 'user'; content: string }
  | { role: 'assistant'; content: string; toolCalls?: LlmToolCall[] }
  | { role: 'tool'; toolCallId: string; name: string; content: string };

interface LlmTurnResult {
  text: string;
  toolCalls: LlmToolCall[];
}

function safeParseJsonObj(raw: string): Record<string, unknown> {
  try {
    const parsed = JSON.parse(raw) as unknown;
    if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
      return parsed as Record<string, unknown>;
    }
  } catch {
    // ignore
  }
  return {};
}

async function callLlmWithTools(params: {
  provider: AiProviderConfig;
  messages: LlmMessage[];
  tools: LlmToolSchema[];
  timeoutMs: number;
  maxTokens?: number;
}): Promise<LlmTurnResult> {
  const { provider, messages, tools, timeoutMs } = params;
  const base = provider.baseUrl.replace(/\/+$/, '');

  if (provider.protocol === 'anthropic') {
    const systemParts = messages
      .filter((m): m is Extract<LlmMessage, { role: 'system' }> => m.role === 'system')
      .map((m) => m.content)
      .join('\n\n');

    const anthMessages: Array<{ role: 'user' | 'assistant'; content: unknown }> = [];
    for (const m of messages) {
      if (m.role === 'system') continue;
      if (m.role === 'user') {
        anthMessages.push({ role: 'user', content: m.content });
      } else if (m.role === 'assistant') {
        const blocks: Array<Record<string, unknown>> = [];
        if (m.content) blocks.push({ type: 'text', text: m.content });
        if (m.toolCalls) {
          for (const tc of m.toolCalls) {
            blocks.push({ type: 'tool_use', id: tc.id, name: tc.name, input: tc.arguments });
          }
        }
        anthMessages.push({ role: 'assistant', content: blocks });
      } else if (m.role === 'tool') {
        const resultBlock = {
          type: 'tool_result',
          tool_use_id: m.toolCallId,
          content: m.content,
        };
        const prev = anthMessages[anthMessages.length - 1];
        if (prev && prev.role === 'user' && Array.isArray(prev.content)) {
          (prev.content as unknown[]).push(resultBlock);
        } else {
          anthMessages.push({ role: 'user', content: [resultBlock] });
        }
      }
    }

    const endpoint = base.endsWith('/messages') ? base : `${base}/messages`;
    const headers: Record<string, string> = {
      'Content-Type': 'application/json',
      'anthropic-version': '2023-06-01',
    };
    if (provider.apiKey) headers['x-api-key'] = provider.apiKey;

    const body: Record<string, unknown> = {
      model: provider.model,
      max_tokens: params.maxTokens ?? 4096,
      temperature: 0.15,
      ...(systemParts ? { system: systemParts } : {}),
      messages: anthMessages,
    };
    if (tools.length > 0) {
      body.tools = tools.map((t) => ({
        name: t.name,
        description: t.description,
        input_schema: t.parameters,
      }));
    }

    const res = await fetch(endpoint, {
      method: 'POST',
      headers,
      body: JSON.stringify(body),
      signal: AbortSignal.timeout(timeoutMs),
    });
    if (!res.ok) {
      const errText = (await res.text().catch(() => '')).slice(0, 260);
      throw Object.assign(
        new Error(`Anthropic 模型返回 HTTP ${res.status}${errText ? `: ${errText}` : ''}`),
        { statusCode: 502 },
      );
    }
    const json = (await res.json()) as {
      content?: Array<{ type: string; text?: string; id?: string; name?: string; input?: Record<string, unknown> }>;
    };
    const textParts: string[] = [];
    const toolCalls: LlmToolCall[] = [];
    for (const block of json.content ?? []) {
      if (block.type === 'text' && block.text) textParts.push(block.text);
      if (block.type === 'tool_use' && block.name) {
        toolCalls.push({
          id: block.id || `tc_${toolCalls.length + 1}`,
          name: block.name,
          arguments: block.input ?? {},
        });
      }
    }
    return { text: textParts.join('\n').trim(), toolCalls };
  }

  if (provider.protocol === 'gemini') {
    const systemText = messages
      .filter((m): m is Extract<LlmMessage, { role: 'system' }> => m.role === 'system')
      .map((m) => m.content)
      .join('\n\n');

    const contents: Array<{ role: 'user' | 'model'; parts: Array<Record<string, unknown>> }> = [];
    for (const m of messages) {
      if (m.role === 'system') continue;
      if (m.role === 'user') {
        contents.push({ role: 'user', parts: [{ text: m.content }] });
      } else if (m.role === 'assistant') {
        const parts: Array<Record<string, unknown>> = [];
        if (m.content) parts.push({ text: m.content });
        if (m.toolCalls) {
          for (const tc of m.toolCalls) {
            parts.push({ functionCall: { name: tc.name, args: tc.arguments } });
          }
        }
        contents.push({ role: 'model', parts });
      } else if (m.role === 'tool') {
        const respPart = {
          functionResponse: {
            name: m.name,
            response: { result: m.content },
          },
        };
        const prev = contents[contents.length - 1];
        if (prev && prev.role === 'user' && prev.parts.some((p) => 'functionResponse' in p)) {
          prev.parts.push(respPart);
        } else {
          contents.push({ role: 'user', parts: [respPart] });
        }
      }
    }

    const endpoint = `${base}/models/${encodeURIComponent(provider.model)}:generateContent${
      provider.apiKey ? `?key=${encodeURIComponent(provider.apiKey)}` : ''
    }`;
    const body: Record<string, unknown> = {
      contents,
      generationConfig: { temperature: 0.15, maxOutputTokens: params.maxTokens ?? 4096 },
      ...(systemText ? { systemInstruction: { parts: [{ text: systemText }] } } : {}),
    };
    if (tools.length > 0) {
      body.tools = [
        {
          functionDeclarations: tools.map((t) => ({
            name: t.name,
            description: t.description,
            parameters: t.parameters,
          })),
        },
      ];
    }
    const res = await fetch(endpoint, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(body),
      signal: AbortSignal.timeout(timeoutMs),
    });
    if (!res.ok) {
      const errText = (await res.text().catch(() => '')).slice(0, 260);
      throw Object.assign(
        new Error(`Gemini 模型返回 HTTP ${res.status}${errText ? `: ${errText}` : ''}`),
        { statusCode: 502 },
      );
    }
    const json = (await res.json()) as {
      candidates?: Array<{
        content?: {
          parts?: Array<{ text?: string; functionCall?: { name?: string; args?: Record<string, unknown> } }>;
        };
      }>;
    };
    const parts = json.candidates?.[0]?.content?.parts ?? [];
    const textParts: string[] = [];
    const toolCalls: LlmToolCall[] = [];
    for (const part of parts) {
      if (part.text) textParts.push(part.text);
      if (part.functionCall?.name) {
        toolCalls.push({
          id: `gem_tc_${toolCalls.length + 1}`,
          name: part.functionCall.name,
          arguments: part.functionCall.args ?? {},
        });
      }
    }
    return { text: textParts.join('\n').trim(), toolCalls };
  }

  // Default: OpenAI-Compatible (/chat/completions — works for DeepSeek, Qwen, OpenAI, Gemini OpenAI-compat, Zhipu, Kimi, Ollama, vLLM)
  const endpoint = base.endsWith('/chat/completions') ? base : `${base}/chat/completions`;
  const headers: Record<string, string> = { 'Content-Type': 'application/json' };
  if (provider.apiKey) headers.Authorization = `Bearer ${provider.apiKey}`;

  const oaiMessages = messages.map((m) => {
    if (m.role === 'tool') {
      return { role: 'tool', tool_call_id: m.toolCallId, content: m.content };
    }
    if (m.role === 'assistant' && m.toolCalls && m.toolCalls.length > 0) {
      return {
        role: 'assistant',
        content: m.content || null,
        tool_calls: m.toolCalls.map((tc) => ({
          id: tc.id,
          type: 'function',
          function: {
            name: tc.name,
            arguments: JSON.stringify(tc.arguments),
          },
        })),
      };
    }
    return { role: m.role, content: m.content };
  });

  const body: Record<string, unknown> = {
    model: provider.model,
    temperature: 0.15,
    messages: oaiMessages,
    ...(params.maxTokens ? { max_tokens: params.maxTokens } : {}),
  };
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

  const res = await fetch(endpoint, {
    method: 'POST',
    headers,
    body: JSON.stringify(body),
    signal: AbortSignal.timeout(timeoutMs),
  });
  if (!res.ok) {
    const errText = (await res.text().catch(() => '')).slice(0, 260);
    throw Object.assign(
      new Error(`AI 模型服务返回异常状态码 HTTP ${res.status}${errText ? `: ${errText}` : ''}`),
      { statusCode: 502 },
    );
  }
  const json = (await res.json()) as {
    choices?: Array<{
      message?: {
        content?: string | null;
        tool_calls?: Array<{
          id?: string;
          function?: { name?: string; arguments?: string };
        }>;
      };
    }>;
  };
  const msg = json.choices?.[0]?.message;
  const text = typeof msg?.content === 'string' ? msg.content.trim() : '';
  const toolCalls: LlmToolCall[] = (msg?.tool_calls ?? [])
    .filter((tc) => Boolean(tc.function?.name))
    .map((tc, idx) => ({
      id: tc.id || `oai_tc_${idx + 1}`,
      name: tc.function!.name!,
      arguments: safeParseJsonObj(tc.function?.arguments ?? '{}'),
    }));

  return { text, toolCalls };
}

// ============================================================================
// Spreadsheet ReAct Agent Tool Schemas
// ============================================================================

const SHEET_AGENT_TOOLS: LlmToolSchema[] = [
  {
    name: 'sheet_get_overview',
    description:
      'Inspect all worksheets in the workbook: names, used A1 bounds, inferred column headers & data types, min/max/sum stats, merges, error cells (#REF!/#DIV/0!), and sample rows.',
    parameters: {
      type: 'object',
      properties: {
        sheetName: { type: 'string', description: 'Optional specific sheet name to focus on.' },
        sampleRows: { type: 'integer', description: 'Number of sample rows (1-15, default 6).' },
      },
    },
  },
  {
    name: 'sheet_read_range',
    description:
      'Read exact values and formulas inside an A1 range (e.g. "A1:G30" or "Sheet2!B2:E25"). Use this before making precise edits.',
    parameters: {
      type: 'object',
      properties: {
        sheetName: { type: 'string', description: 'Optional worksheet name (defaults to active sheet).' },
        range: { type: 'string', description: 'A1 range such as "A1:F20".' },
        maxRows: { type: 'integer', description: 'Max rows to return (default 80, max 200).' },
      },
      required: ['range'],
    },
  },
  {
    name: 'sheet_query_cells',
    description:
      'Search cells by keyword, column letter, formula-only, numeric bounds, or formula error cells (#REF!/#DIV/0!/#VALUE!).',
    parameters: {
      type: 'object',
      properties: {
        sheetName: { type: 'string', description: 'Optional worksheet name.' },
        query: { type: 'string', description: 'Case-insensitive substring search in values or formulas.' },
        column: { type: 'string', description: 'Restrict to a column letter like "C".' },
        formulaOnly: { type: 'boolean', description: 'Return only formula cells.' },
        errorsOnly: { type: 'boolean', description: 'Return only cells with Excel errors.' },
        limit: { type: 'integer', description: 'Max matching cells (default 40).' },
      },
    },
  },
  {
    name: 'sheet_stage_operations',
    description:
      'Validate and stage a batch of structured spreadsheet operations (previewed to the user before applying). Prefer Excel formulas over hardcoding computed numbers! Supported op values: write_range, fill_formula, clear_range, format_range, insert_rows, delete_rows, insert_cols, delete_cols, merge_cells, unmerge_cells, set_column_width, set_row_height, set_freeze, create_sheet, rename_sheet, delete_sheet, sort_range, deduplicate_rows, create_summary_sheet.',
    parameters: {
      type: 'object',
      properties: {
        summary: {
          type: 'string',
          description: 'Concise Chinese summary describing what these operations will achieve.',
        },
        operations: {
          type: 'array',
          description:
            'Ordered list of SheetToolOperation objects using A1 notation (1-based rows, letter columns). Examples: {"op":"write_range","startCell":"A10","values":[["合计","=SUM(B2:B9)"]]}, {"op":"fill_formula","sourceCell":"E2","targetRange":"E2:E20","formula":"=C2*D2"}, {"op":"format_range","range":"A1:F1","style":{"bold":true,"bgColor":"#EFF6FF","textColor":"#1E3A8A","align":"center"}}, {"op":"create_summary_sheet","groupByCol":"B","valueCols":["D","E"],"targetSheetName":"分类汇总","aggregation":"SUM"}.',
          items: { type: 'object' },
        },
      },
      required: ['summary', 'operations'],
    },
  },
];

function extractJsonObjectFromLlmText(raw: string): Record<string, unknown> | null {
  const trimmed = raw.trim();
  const fenced = trimmed.match(/```(?:json)?\s*([\s\S]*?)```/i);
  const candidate = fenced ? fenced[1].trim() : trimmed;
  try {
    const parsed = JSON.parse(candidate) as unknown;
    if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
      return parsed as Record<string, unknown>;
    }
  } catch {
    const firstBrace = candidate.indexOf('{');
    const lastBrace = candidate.lastIndexOf('}');
    if (firstBrace >= 0 && lastBrace > firstBrace) {
      try {
        const parsed = JSON.parse(candidate.slice(firstBrace, lastBrace + 1)) as unknown;
        if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
          return parsed as Record<string, unknown>;
        }
      } catch {
        return null;
      }
    }
  }
  return null;
}

function sanitizeProposedCells(input: unknown): ProposedCell[] | undefined {
  if (!Array.isArray(input)) return undefined;
  const cells: ProposedCell[] = [];
  for (const item of input) {
    if (!item || typeof item !== 'object') continue;
    const obj = item as Record<string, unknown>;
    const row = Number(obj.row);
    const col = Number(obj.col);
    if (!Number.isInteger(row) || row < 0 || !Number.isInteger(col) || col < 0) continue;
    const cell: ProposedCell = { row, col };
    if (
      typeof obj.v === 'string' ||
      typeof obj.v === 'number' ||
      typeof obj.v === 'boolean' ||
      obj.v === null
    ) {
      cell.v = obj.v;
    }
    if (typeof obj.f === 'string' && obj.f.trim()) {
      cell.f = obj.f.trim().startsWith('=') ? obj.f.trim() : `=${obj.f.trim()}`;
    }
    if (cell.v !== undefined || cell.f !== undefined) {
      cells.push(cell);
    }
    if (cells.length >= MAX_SELECTED_CELLS) break;
  }
  return cells;
}

/**
 * Registers opt-in BYOK / Local Ollama AI endpoints:
 * - GET  /api/ai/status           (server config + built-in multi-provider preset catalog)
 * - POST /api/ai/test-connection  (verify any third-party LLM API key & endpoint)
 * - POST /api/ai/propose          (legacy single-shot read-only proposal endpoint for Doc/Slide/Sheet)
 * - POST /api/ai/sheet-agent      (multi-turn ReAct Tool-Calling Spreadsheet Agent with SSE & dry-run diff)
 */
export function registerAiRoutes(app: FastifyInstance, deps: AiRouteDeps): void {
  app.get('/api/ai/status', async () => {
    const cfg = readAiConfig();
    let providerHost = '';
    try {
      providerHost = new URL(cfg.baseUrl).host;
    } catch {
      providerHost = 'invalid-url';
    }
    return {
      enabled: cfg.enabled,
      localOnly: cfg.localOnly,
      explicitLocalOnly: cfg.explicitLocalOnly,
      allowClientByok: cfg.allowClientByok,
      protocol: cfg.protocol,
      providerHost,
      model: cfg.model,
      presets: AI_PROVIDER_PRESETS,
    };
  });

  app.post<{ Body: { provider?: Partial<AiProviderConfig> } }>(
    '/api/ai/test-connection',
    { logLevel: 'silent' },
    async (req) => {
      await deps.resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
      const cfg = readAiConfig();
      const { provider, providerUrl } = resolveEffectiveProvider(req.body?.provider, cfg);
      const t0 = Date.now();
      try {
        const res = await callLlmWithTools({
          provider,
          messages: [{ role: 'user', content: 'Reply with OK only.' }],
          tools: [],
          timeoutMs: Math.min(cfg.timeoutMs, 20_000),
          maxTokens: 16,
        });
        return {
          ok: true,
          host: providerUrl.host,
          protocol: provider.protocol,
          model: provider.model,
          latencyMs: Date.now() - t0,
          replyExcerpt: res.text.slice(0, 60) || 'OK',
        };
      } catch (err) {
        const e = err as { statusCode?: number; message?: string; name?: string };
        if (e.name === 'TimeoutError' || e.name === 'AbortError') {
          throw Object.assign(new Error(`连接 ${providerUrl.host} 超时，请检查网络或模型地址`), {
            statusCode: 504,
          });
        }
        throw Object.assign(new Error(e.message || `无法连接 ${providerUrl.host}`), {
          statusCode: e.statusCode ?? 502,
        });
      }
    },
  );

  // ==========================================================================
  // Multi-Turn Tool-Calling Spreadsheet AI Agent (JSON or SSE Stream)
  // ==========================================================================
  app.post<{ Body: SheetAgentRequestBody }>(
    '/api/ai/sheet-agent',
    { logLevel: 'silent' },
    async (req, reply) => {
      const t0 = Date.now();
      const user = await deps.resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
      const docId = typeof req.body?.docId === 'string' ? req.body.docId.trim() : '';
      const instruction =
        typeof req.body?.instruction === 'string' ? req.body.instruction.trim() : '';
      const privacyMode: 'full' | 'schema_only' =
        req.body?.privacyMode === 'schema_only' ? 'schema_only' : 'full';
      const wantStream = Boolean(req.body?.stream);

      if (!docId) {
        throw Object.assign(new Error('缺少文档编号 docId'), { statusCode: 400 });
      }
      if (!instruction) {
        throw Object.assign(new Error('请输入表格 AI 操作指令'), { statusCode: 400 });
      }
      if (instruction.length > MAX_INSTRUCTION_CHARS) {
        throw Object.assign(
          new Error(`指令长度不能超过 ${MAX_INSTRUCTION_CHARS} 字符`),
          { statusCode: 400 },
        );
      }

      await deps.requireDocRole(docId, user.id, ['owner', 'editor']);

      const cfg = readAiConfig();
      const { provider, providerUrl } = resolveEffectiveProvider(req.body?.provider, cfg);

      // Load live Y.Doc (prefer client-provided current state if passed, else live collab/PG state)
      let ydoc: Y.Doc;
      let docTitle = '表格';
      if (typeof req.body?.yjsStateV2Base64 === 'string' && req.body.yjsStateV2Base64.length > 0) {
        ydoc = new Y.Doc();
        const bytes = Buffer.from(req.body.yjsStateV2Base64, 'base64');
        if (bytes.byteLength > 0) Y.applyUpdateV2(ydoc, new Uint8Array(bytes));
      } else if (deps.loadLiveYDoc) {
        const loaded = await deps.loadLiveYDoc(docId);
        if (loaded.docType !== 'sheet') {
          loaded.ydoc.destroy();
          throw Object.assign(new Error('当前文档不是 Excel 表格'), { statusCode: 400 });
        }
        ydoc = loaded.ydoc;
        docTitle = loaded.title;
      } else {
        throw Object.assign(new Error('无法加载实时表格状态'), { statusCode: 500 });
      }

      const sseWrite = (event: string, data: unknown) => {
        if (!wantStream) return;
        try {
          reply.raw.write(`event: ${event}\ndata: ${JSON.stringify(data)}\n\n`);
        } catch {
          // ignore client disconnect
        }
      };

      if (wantStream) {
        reply.hijack();
        reply.raw.writeHead(200, {
          'Content-Type': 'text/event-stream; charset=utf-8',
          'Cache-Control': 'no-cache, no-transform',
          Connection: 'keep-alive',
          'X-Accel-Buffering': 'no',
          'Access-Control-Allow-Origin': req.headers.origin || '*',
        });
      }

      const steps: SheetAgentTraceStep[] = [];
      let stagedOperations: SheetToolOperation[] = [];
      let stagedSummary = '';
      let stagedDiff: SheetBatchApplyResult | null = null;
      let finalAssistantText = '';

      try {
        const rawOverview = getSheetOverview(ydoc, {
          sheetName: req.body?.activeSheetName,
          sampleRows: privacyMode === 'schema_only' ? 1 : 6,
        });
        const initialOverview =
          privacyMode === 'schema_only'
            ? {
                ...rawOverview,
                privacyNotice:
                  'SCHEMA_ONLY PRIVACY MODE: Raw cell values are redacted; propose formulas/structure using column headers and A1 coordinates only.',
                sheets: rawOverview.sheets.map((s) => ({
                  ...s,
                  sampleRows: [],
                  columns: s.columns.map((c) => ({
                    col: c.col,
                    header: c.header,
                    inferredType: c.inferredType,
                    nonEmptyCount: c.nonEmptyCount,
                    sampleValues: [],
                  })),
                })),
              }
            : rawOverview;

        const systemPrompt = [
          'You are an expert enterprise Excel Spreadsheet AI Copilot inside Online Edit Office.',
          'You operate on spreadsheets using standard A1 coordinates (1-based rows like A1, B2:E10, Sheet2!C5). NEVER use 0-based row/col coordinates.',
          'Workflow rules:',
          '1. Inspect the provided workbook overview. If you need exact rows/formulas, call sheet_read_range or sheet_query_cells.',
          '2. Prefer dynamic Excel formulas (=SUM, =AVERAGE, =SUMIF, =COUNTIF, =IF, fill_formula, or create_summary_sheet) instead of hardcoding arithmetic results.',
          '3. Whenever modifying the spreadsheet, ALWAYS call `sheet_stage_operations` with validated operations. If `sheet_stage_operations` returns a validation error, fix the operation and call it again.',
          '4. If the user only asks an analytical question without requesting edits, answer concisely in Chinese without staging edits.',
          '5. Reply in concise, clear Chinese.',
        ].join('\n');

        const userContext = JSON.stringify({
          workbookTitle: docTitle,
          activeSheetName: req.body?.activeSheetName ?? rawOverview.activeSheetName,
          selectedRangeA1: req.body?.selectedRangeA1 ?? null,
          privacyMode,
          overview: initialOverview,
          instruction,
        });

        const messages: LlmMessage[] = [
          { role: 'system', content: systemPrompt },
          { role: 'user', content: userContext },
        ];

        const activeTools =
          privacyMode === 'schema_only'
            ? SHEET_AGENT_TOOLS.filter(
                (t) => t.name === 'sheet_get_overview' || t.name === 'sheet_stage_operations',
              )
            : SHEET_AGENT_TOOLS;

        sseWrite('step', {
          step: 0,
          kind: 'tool_result',
          summary: `已连接 ${provider.model}（${providerUrl.host}），正在分析工作簿「${rawOverview.activeSheetName}」...`,
        });

        for (let turn = 1; turn <= MAX_AGENT_TURNS; turn++) {
          const turnRes = await callLlmWithTools({
            provider,
            messages,
            tools: activeTools,
            timeoutMs: cfg.timeoutMs,
          });

          if (turnRes.text) {
            finalAssistantText = turnRes.text;
          }

          // Fallback: some smaller OpenAI-compatible models output JSON operations directly in text without calling tool_calls
          if (turnRes.toolCalls.length === 0) {
            if (stagedOperations.length === 0 && turnRes.text) {
              const maybeJson = extractJsonObjectFromLlmText(turnRes.text);
              if (maybeJson && Array.isArray(maybeJson.operations) && maybeJson.operations.length > 0) {
                try {
                  const ops = maybeJson.operations as SheetToolOperation[];
                  const diff = applySheetOperations(ydoc, ops, { dryRun: true });
                  stagedOperations = ops;
                  stagedDiff = diff;
                  stagedSummary =
                    typeof maybeJson.summary === 'string' && maybeJson.summary.trim()
                      ? maybeJson.summary.trim()
                      : diff.summaryLines.join('；');
                } catch {
                  // keep text response as answer
                }
              }
            }
            const doneStep: SheetAgentTraceStep = {
              step: turn,
              kind: 'final',
              summary: stagedOperations.length > 0 ? '已完成变更规划与干跑校验' : '已完成分析回答',
              ok: true,
            };
            steps.push(doneStep);
            sseWrite('step', doneStep);
            break;
          }

          messages.push({
            role: 'assistant',
            content: turnRes.text,
            toolCalls: turnRes.toolCalls,
          });

          let stagedSuccessfullyThisTurn = false;

          for (const tc of turnRes.toolCalls) {
            const callStep: SheetAgentTraceStep = {
              step: turn,
              kind: 'tool_call',
              toolName: tc.name,
              summary:
                tc.name === 'sheet_stage_operations'
                  ? `规划表格变更并执行 Dry-Run 校验...`
                  : tc.name === 'sheet_read_range'
                    ? `读取区域 ${String(tc.arguments.range ?? 'A1:Z30')}`
                    : tc.name === 'sheet_query_cells'
                      ? `检索单元格（${String(tc.arguments.query ?? (tc.arguments.errorsOnly ? '公式错误' : '条件筛选'))}）`
                      : `扫描工作簿结构概览`,
            };
            steps.push(callStep);
            sseWrite('step', callStep);

            let toolOutput: unknown;
            let toolOk = true;
            try {
              if (tc.name === 'sheet_get_overview') {
                toolOutput =
                  privacyMode === 'schema_only'
                    ? initialOverview
                    : getSheetOverview(ydoc, {
                        sheetName: typeof tc.arguments.sheetName === 'string' ? tc.arguments.sheetName : undefined,
                        sampleRows: typeof tc.arguments.sampleRows === 'number' ? tc.arguments.sampleRows : 6,
                      });
              } else if (tc.name === 'sheet_read_range') {
                if (privacyMode === 'schema_only') {
                  throw new Error('Schema-Only privacy mode blocks reading raw cell values.');
                }
                toolOutput = readSheetRange(ydoc, {
                  sheetName: typeof tc.arguments.sheetName === 'string' ? tc.arguments.sheetName : undefined,
                  range: typeof tc.arguments.range === 'string' ? tc.arguments.range : 'A1:N40',
                  maxRows: typeof tc.arguments.maxRows === 'number' ? tc.arguments.maxRows : 80,
                });
              } else if (tc.name === 'sheet_query_cells') {
                if (privacyMode === 'schema_only') {
                  throw new Error('Schema-Only privacy mode blocks querying raw cell values.');
                }
                toolOutput = querySheetCells(ydoc, {
                  sheetName: typeof tc.arguments.sheetName === 'string' ? tc.arguments.sheetName : undefined,
                  query: typeof tc.arguments.query === 'string' ? tc.arguments.query : undefined,
                  column: typeof tc.arguments.column === 'string' ? tc.arguments.column : undefined,
                  formulaOnly: Boolean(tc.arguments.formulaOnly),
                  errorsOnly: Boolean(tc.arguments.errorsOnly),
                  limit: typeof tc.arguments.limit === 'number' ? tc.arguments.limit : 40,
                });
              } else if (tc.name === 'sheet_stage_operations') {
                const ops = tc.arguments.operations;
                if (!Array.isArray(ops) || ops.length === 0) {
                  throw new Error('operations must be a non-empty array of SheetToolOperation objects.');
                }
                const diff = applySheetOperations(ydoc, ops as SheetToolOperation[], { dryRun: true });
                stagedOperations = ops as SheetToolOperation[];
                stagedDiff = diff;
                stagedSummary =
                  typeof tc.arguments.summary === 'string' && tc.arguments.summary.trim()
                    ? tc.arguments.summary.trim()
                    : diff.summaryLines.join('；');
                stagedSuccessfullyThisTurn = true;
                toolOutput = {
                  validated: true,
                  operationsApplied: diff.operationsApplied,
                  affectedCellCount: diff.affectedCellCount,
                  affectedRanges: diff.affectedRanges,
                  summaryLines: diff.summaryLines,
                  warnings: diff.warnings,
                };
              } else {
                throw new Error(`Unknown tool: ${tc.name}`);
              }
            } catch (err) {
              toolOk = false;
              toolOutput = {
                error: err instanceof Error ? err.message : String(err),
                hint: 'Fix the parameters or A1 coordinates and retry.',
              };
            }

            const resultStep: SheetAgentTraceStep = {
              step: turn,
              kind: toolOk ? 'tool_result' : 'self_fix',
              toolName: tc.name,
              ok: toolOk,
              summary: toolOk
                ? tc.name === 'sheet_stage_operations' && stagedDiff
                  ? `校验通过：将影响 ${stagedDiff.affectedCellCount} 格（${stagedDiff.affectedRanges.slice(0, 3).join(', ') || '结构调整'}）`
                  : `${tc.name} 执行成功`
                : `${tc.name} 校验未通过，正在让模型自动修正：${String((toolOutput as { error?: string }).error ?? '')}`,
            };
            steps.push(resultStep);
            sseWrite('step', resultStep);

            messages.push({
              role: 'tool',
              toolCallId: tc.id,
              name: tc.name,
              content: JSON.stringify(toolOutput).slice(0, 16_000),
            });
          }

          if (stagedSuccessfullyThisTurn && turn >= 2) {
            // One clean finish without burning extra tokens if already validated
            break;
          }
        }

        const payload: SheetAgentResponse = {
          ok: true,
          model: provider.model,
          protocol: provider.protocol,
          privacyMode,
          summary:
            stagedSummary ||
            (stagedDiff ? stagedDiff.summaryLines.join('；') : 'AI 已完成分析'),
          assistantMessage:
            finalAssistantText ||
            (stagedDiff
              ? `已为你规划 ${stagedOperations.length} 项表格操作：\n${stagedDiff.summaryLines.map((l) => `• ${l}`).join('\n')}`
              : '已完成分析。'),
          operations: stagedOperations,
          diffPreview: stagedDiff,
          steps,
        };

        await deps.recordAudit?.({
          userId: user.id,
          source: 'ai_agent',
          toolName: 'ai_sheet_agent',
          docId,
          summary: `${provider.model}: ${payload.summary}`,
          status: 'ok',
          latencyMs: Date.now() - t0,
        });

        if (wantStream) {
          sseWrite('result', payload);
          sseWrite('done', { ok: true });
          reply.raw.end();
          return;
        }
        return payload;
      } catch (err) {
        const message = err instanceof Error ? err.message : 'AI 表格代理执行失败';
        await deps.recordAudit?.({
          userId: user.id,
          source: 'ai_agent',
          toolName: 'ai_sheet_agent',
          docId,
          summary: message,
          status: 'error',
          latencyMs: Date.now() - t0,
        });
        if (wantStream) {
          sseWrite('error', { message });
          reply.raw.end();
          return;
        }
        throw err;
      } finally {
        ydoc.destroy();
      }
    },
  );

  // ==========================================================================
  // Backward-Compatible Single-Shot Proposal Endpoint (/api/ai/propose)
  // ==========================================================================
  app.post<{ Body: AiProposeRequestBody }>(
    '/api/ai/propose',
    { logLevel: 'silent' },
    async (req): Promise<AiProposeResponse> => {
      const user = await deps.resolveCurrentUser(req.headers['x-user-id'] as string | undefined);
      const docId = typeof req.body?.docId === 'string' ? req.body.docId.trim() : '';
      const docType = req.body?.docType;
      const instruction =
        typeof req.body?.instruction === 'string' ? req.body.instruction.trim() : '';

      if (!docId) {
        throw Object.assign(new Error('缺少文档编号 docId'), { statusCode: 400 });
      }
      if (!docType || !VALID_DOC_TYPES.has(docType)) {
        throw Object.assign(new Error('无效的文档类型 docType'), { statusCode: 400 });
      }
      if (!instruction) {
        throw Object.assign(new Error('请输入 AI 编辑指令 instruction'), { statusCode: 400 });
      }
      if (instruction.length > MAX_INSTRUCTION_CHARS) {
        throw Object.assign(
          new Error(`AI 指令长度不能超过 ${MAX_INSTRUCTION_CHARS} 字符`),
          { statusCode: 400 },
        );
      }

      await deps.requireDocRole(docId, user.id, ['owner', 'editor']);

      const cfg = readAiConfig();
      const { provider, providerUrl } = resolveEffectiveProvider(req.body?.provider, cfg);

      const selectionText =
        typeof req.body?.selectionText === 'string'
          ? req.body.selectionText.slice(0, MAX_SELECTION_TEXT_CHARS)
          : undefined;
      const selectedCells = Array.isArray(req.body?.selectedCells)
        ? req.body.selectedCells.slice(0, MAX_SELECTED_CELLS)
        : undefined;

      const isSheetProposal =
        docType === 'sheet' || (selectedCells !== undefined && selectedCells.length > 0);

      const systemPrompt = isSheetProposal
        ? [
            'You are an enterprise spreadsheet assistant inside a collaborative office suite.',
            'Return ONLY a valid JSON object matching this exact schema without any extra prose:',
            '{"summary":"brief summary of proposed changes","proposedCells":[{"row":0,"col":0,"v":"optional value","f":"optional Excel formula starting with ="}]}',
            'Preserve zero-based row/col indices from the provided selection. Only propose cells that should change.',
          ].join('\n')
        : [
            'You are an enterprise document writing assistant inside a collaborative office suite.',
            'Return ONLY a valid JSON object matching this exact schema without any extra prose:',
            '{"summary":"brief summary of proposed changes","proposedText":"the full replacement text for the selection"}',
            'Match the language and tone of the source content unless the instruction asks otherwise.',
          ].join('\n');

      const userPayload = isSheetProposal
        ? JSON.stringify({
            docType,
            instruction,
            selectedCells: selectedCells ?? [],
            ...(selectionText ? { selectionText } : {}),
          })
        : JSON.stringify({
            docType,
            instruction,
            selectionText: selectionText ?? '',
          });

      let turnRes: LlmTurnResult;
      try {
        turnRes = await callLlmWithTools({
          provider,
          messages: [
            { role: 'system', content: systemPrompt },
            { role: 'user', content: userPayload },
          ],
          tools: [],
          timeoutMs: cfg.timeoutMs,
        });
      } catch (err: unknown) {
        const e = err as { name?: string; message?: string; statusCode?: number };
        console.warn(
          `[api:ai] upstream request failed docId=${docId} docType=${docType} host=${providerUrl.host}: ${e?.name ?? 'Error'}`,
        );
        if (e?.name === 'TimeoutError' || e?.name === 'AbortError') {
          throw Object.assign(new Error('AI 模型响应超时，请稍后重试或缩短选区内容'), {
            statusCode: 504,
          });
        }
        throw Object.assign(
          new Error(e?.message || `无法连接 AI 模型服务（${providerUrl.host}），请检查服务是否启动`),
          { statusCode: e?.statusCode ?? 502 },
        );
      }

      const content = turnRes.text;
      if (!content) {
        throw Object.assign(new Error('AI 模型返回了空建议'), { statusCode: 502 });
      }

      const parsed = extractJsonObjectFromLlmText(content);
      if (parsed) {
        const summary =
          typeof parsed.summary === 'string' && parsed.summary.trim()
            ? parsed.summary.trim()
            : 'AI 已生成修改建议，请确认后应用';
        const proposedText =
          typeof parsed.proposedText === 'string' ? parsed.proposedText : undefined;
        const proposedCells = sanitizeProposedCells(parsed.proposedCells);

        return {
          mode: 'llm',
          summary,
          ...(proposedText !== undefined ? { proposedText } : {}),
          ...(proposedCells !== undefined ? { proposedCells } : {}),
        };
      }

      if (isSheetProposal) {
        return {
          mode: 'llm',
          summary: 'AI 返回了文本说明（未解析出结构化单元格变更）',
          proposedText: content,
          proposedCells: [],
        };
      }
      return {
        mode: 'llm',
        summary: 'AI 已生成修改建议，请确认后应用',
        proposedText: content,
      };
    },
  );
}
