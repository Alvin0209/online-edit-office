import net from 'node:net';
import type { FastifyInstance } from 'fastify';
import type { DocRole, DocType } from '@online-office/shared-schema';

export interface AiRouteUser {
  id: string;
  email: string;
  name: string;
  avatar_color: string;
}

export interface AiRouteDeps {
  resolveCurrentUser: (userIdHeader?: string) => Promise<AiRouteUser>;
  requireDocRole: (docId: string, userId: string, allowed: DocRole[]) => Promise<DocRole>;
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
}

export interface AiProposeResponse {
  mode: 'llm';
  summary: string;
  proposedText?: string;
  proposedCells?: ProposedCell[];
}

const VALID_DOC_TYPES = new Set<DocType>(['doc', 'sheet', 'slide', 'pdf']);
const MAX_INSTRUCTION_CHARS = 4_000;
const MAX_SELECTION_TEXT_CHARS = 32_000;
const MAX_SELECTED_CELLS = 500;

function readAiConfig() {
  const enabled =
    process.env.AI_ENABLED === 'true' || process.env.AI_ENABLED === '1';
  const localOnly =
    process.env.AI_LOCAL_ONLY !== '0' && process.env.AI_LOCAL_ONLY !== 'false';
  const baseUrl = (process.env.AI_BASE_URL ?? 'http://127.0.0.1:11434/v1').trim();
  const model = (process.env.AI_MODEL ?? 'qwen2.5:7b').trim();
  const apiKey = (process.env.AI_API_KEY ?? '').trim();
  const timeoutMs = Math.min(
    120_000,
    Math.max(5_000, Number(process.env.AI_TIMEOUT_MS ?? 45_000) || 45_000),
  );
  return { enabled, localOnly, baseUrl, model, apiKey, timeoutMs };
}

function isIpv4LoopbackOrRfc1918(ip: string): boolean {
  const parts = ip.split('.').map((p) => Number(p));
  if (parts.length !== 4 || parts.some((n) => !Number.isInteger(n) || n < 0 || n > 255)) {
    return false;
  }
  const [a, b] = parts;
  if (a === 127) return true; // 127.0.0.0/8 loopback
  if (a === 10) return true; // 10.0.0.0/8 RFC 1918
  if (a === 172 && b >= 16 && b <= 31) return true; // 172.16.0.0/12 RFC 1918
  if (a === 192 && b === 168) return true; // 192.168.0.0/16 RFC 1918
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
    // IPv4-mapped IPv6 address ::ffff:a.b.c.d
    const v4Mapped = cleaned.match(/^::ffff:(\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3})$/);
    if (v4Mapped) return isIpv4LoopbackOrRfc1918(v4Mapped[1]);
    // Unique local (fc00::/7) and link-local (fe80::/10)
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
    throw Object.assign(new Error('AI_BASE_URL 配置格式无效'), { statusCode: 500 });
  }
  if (parsed.protocol !== 'http:' && parsed.protocol !== 'https:') {
    throw Object.assign(new Error('AI_BASE_URL 仅支持 http:// 或 https:// 协议'), {
      statusCode: 500,
    });
  }
  return parsed;
}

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
 * Registers opt-in BYOK / Local Ollama AI proposal endpoints.
 * Strictly read-only proposal architecture: NEVER mutates PostgreSQL or Y.Doc directly.
 * Clients preview the structured diff and apply changes via undoable CRDT transactions.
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
      providerHost,
      model: cfg.model,
    };
  });

  app.post<{ Body: AiProposeRequestBody }>(
    '/api/ai/propose',
    {
      // Redact request/response document contents from Fastify access logs
      logLevel: 'silent',
    },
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
      if (!cfg.enabled) {
        throw Object.assign(
          new Error('AI 辅助功能默认关闭，请在服务端启用 AI_ENABLED=true 并配置本地或私有化模型地址'),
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

      const endpoint = `${cfg.baseUrl.replace(/\/+$/, '')}/chat/completions`;
      const headers: Record<string, string> = {
        'Content-Type': 'application/json',
      };
      if (cfg.apiKey) {
        headers.Authorization = `Bearer ${cfg.apiKey}`;
      }

      let llmRes: Response;
      try {
        llmRes = await fetch(endpoint, {
          method: 'POST',
          headers,
          body: JSON.stringify({
            model: cfg.model,
            temperature: 0.2,
            messages: [
              { role: 'system', content: systemPrompt },
              { role: 'user', content: userPayload },
            ],
          }),
          signal: AbortSignal.timeout(cfg.timeoutMs),
        });
      } catch (err: unknown) {
        const e = err as { name?: string; message?: string };
        console.warn(
          `[api:ai] upstream request failed docId=${docId} docType=${docType} host=${providerUrl.host}: ${e?.name ?? 'Error'}`,
        );
        if (e?.name === 'TimeoutError' || e?.name === 'AbortError') {
          throw Object.assign(new Error('AI 模型响应超时，请稍后重试或缩短选区内容'), {
            statusCode: 504,
          });
        }
        throw Object.assign(
          new Error(`无法连接 AI 模型服务（${providerUrl.host}），请检查服务是否启动`),
          { statusCode: 502 },
        );
      }

      if (!llmRes.ok) {
        console.warn(
          `[api:ai] upstream HTTP ${llmRes.status} docId=${docId} docType=${docType} host=${providerUrl.host}`,
        );
        throw Object.assign(new Error(`AI 模型服务返回异常状态码 HTTP ${llmRes.status}`), {
          statusCode: 502,
        });
      }

      let rawJson: {
        choices?: Array<{ message?: { content?: string } }>;
      };
      try {
        rawJson = (await llmRes.json()) as {
          choices?: Array<{ message?: { content?: string } }>;
        };
      } catch {
        throw Object.assign(new Error('AI 模型返回了无法解析的 JSON 响应'), { statusCode: 502 });
      }

      const content = rawJson.choices?.[0]?.message?.content;
      if (typeof content !== 'string' || !content.trim()) {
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

      // Graceful fallback when a local model outputs plain text instead of strict JSON
      if (isSheetProposal) {
        return {
          mode: 'llm',
          summary: 'AI 返回了文本说明（未解析出结构化单元格变更）',
          proposedText: content.trim(),
          proposedCells: [],
        };
      }
      return {
        mode: 'llm',
        summary: 'AI 已生成修改建议，请确认后应用',
        proposedText: content.trim(),
      };
    },
  );
}
