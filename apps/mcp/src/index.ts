#!/usr/bin/env node
import readline from 'node:readline';

/**
 * Online Edit Office — Pure-MIT Zero-Dependency Stdio MCP Bridge (v0.7.0)
 *
 * Bridges local stdio MCP clients (Claude Desktop, Cursor, Windsurf, Antigravity)
 * directly to the authoritative Streamable HTTP MCP gateway (`POST /mcp`) exposed by
 * `@online-office/api`, inheriting all 24 live collaborative tools (Excel A1 ops + charts,
 * Word/PPT/PDF batch edits, Comments, Org tree, ACL, Snapshots, Watermarked Preview),
 * Resources, Prompts, strict user-ceiling RBAC, org-folder sandboxing, and PostgreSQL audit logs.
 *
 * Security Red Line (Fail-Closed):
 *  - NEVER silently defaults to an owner/admin user when credentials are missing.
 *  - Set `OFFICE_API_TOKEN` (strongly recommended, minted per-user in Web UI → MCP 令牌)
 *    or explicit `OFFICE_USER_ID` for local development.
 */

const SERVER_NAME = 'online-office-mcp';
const SERVER_VERSION = '0.7.0';
const UUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

const JSONRPC_ERRORS = {
  PARSE_ERROR: -32700,
  INVALID_REQUEST: -32600,
  INTERNAL_ERROR: -32603,
} as const;

interface BridgeConfig {
  mcpEndpoint: string;
  apiToken: string;
  userId: string;
  readOnly: boolean;
  timeoutMs: number;
}

function loadConfig(): BridgeConfig {
  const rawBase = (process.env.OFFICE_API_URL ?? 'http://127.0.0.1:4000').trim().replace(/\/+$/, '');
  const mcpEndpoint = rawBase.endsWith('/mcp') ? rawBase : `${rawBase || 'http://127.0.0.1:4000'}/mcp`;
  const apiToken = (process.env.OFFICE_API_TOKEN ?? '').trim();
  const userId = (process.env.OFFICE_USER_ID ?? '').trim();
  // In dev header mode without a scoped Bearer token, default to read-only unless MCP_READ_ONLY=0 is explicit
  const readOnly = process.env.MCP_READ_ONLY !== '0';
  const parsedTimeout = Number(process.env.OFFICE_API_TIMEOUT_MS);
  const timeoutMs =
    Number.isFinite(parsedTimeout) && parsedTimeout >= 2000 && parsedTimeout <= 180_000
      ? Math.round(parsedTimeout)
      : 30_000;
  return { mcpEndpoint, apiToken, userId, readOnly, timeoutMs };
}

const config = loadConfig();
let sessionId = '';

function logStderr(msg: string): void {
  process.stderr.write(`[${SERVER_NAME}] ${msg}\n`);
}

function writeStdoutJson(payload: unknown): void {
  process.stdout.write(`${JSON.stringify(payload)}\n`);
}

function sendError(id: string | number | null, code: number, message: string): void {
  writeStdoutJson({ jsonrpc: '2.0', id, error: { code, message } });
}

function isPlainObject(v: unknown): v is Record<string, unknown> {
  return Boolean(v && typeof v === 'object' && !Array.isArray(v));
}

function buildAuthHeaders(): Record<string, string> | null {
  const headers: Record<string, string> = {
    'Content-Type': 'application/json',
    Accept: 'application/json',
    'X-Mcp-Source': 'stdio',
  };
  if (sessionId) {
    headers['Mcp-Session-Id'] = sessionId;
  }
  if (config.apiToken) {
    headers.Authorization = `Bearer ${config.apiToken}`;
    return headers;
  }
  if (config.userId && UUID_RE.test(config.userId)) {
    headers['X-User-Id'] = config.userId;
    if (config.readOnly) {
      headers['X-Mcp-Read-Only'] = '1';
    }
    return headers;
  }
  return null;
}

async function forwardToRemoteMcp(rawPayload: Record<string, unknown>, hasId: boolean): Promise<void> {
  const id = hasId ? (rawPayload.id as string | number | null) : null;
  const headers = buildAuthHeaders();
  if (!headers) {
    const errMsg =
      '安全认证失败（防越权默认拒绝）：未配置 OFFICE_API_TOKEN 或有效的 OFFICE_USER_ID。请在云协办公 Web 端点击「MCP 令牌」为当前用户签发最小权限 Token 并设置环境变量 OFFICE_API_TOKEN。';
    if (hasId) {
      sendError(id, JSONRPC_ERRORS.INTERNAL_ERROR, errMsg);
    } else {
      logStderr(errMsg);
    }
    return;
  }

  let res: Response;
  try {
    res = await fetch(config.mcpEndpoint, {
      method: 'POST',
      headers,
      body: JSON.stringify(rawPayload),
      signal: AbortSignal.timeout(config.timeoutMs),
    });
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    if (hasId) {
      sendError(id, JSONRPC_ERRORS.INTERNAL_ERROR, `无法连接 Online Office MCP 网关 (${config.mcpEndpoint}): ${msg}`);
    } else {
      logStderr(`Notification delivery failed: ${msg}`);
    }
    return;
  }

  const nextSid = res.headers.get('mcp-session-id');
  if (nextSid) sessionId = nextSid;

  // Notifications return 202 Accepted with empty body
  if (res.status === 202 || !hasId) {
    return;
  }

  const text = await res.text();
  if (!res.ok) {
    let errMsg = `MCP gateway HTTP ${res.status}`;
    if (text) {
      try {
        const parsed = JSON.parse(text) as { message?: string; error?: { message?: string } | string };
        if (typeof parsed.message === 'string') errMsg = parsed.message;
        else if (typeof parsed.error === 'string') errMsg = parsed.error;
        else if (parsed.error && typeof parsed.error.message === 'string') errMsg = parsed.error.message;
      } catch {
        errMsg = `${errMsg}: ${text.slice(0, 200)}`;
      }
    }
    sendError(id, JSONRPC_ERRORS.INTERNAL_ERROR, errMsg);
    return;
  }

  if (!text.trim()) return;
  try {
    const parsed = JSON.parse(text);
    writeStdoutJson(parsed);
  } catch {
    sendError(id, JSONRPC_ERRORS.INTERNAL_ERROR, 'MCP gateway returned non-JSON response');
  }
}

async function closeRemoteSession(): Promise<void> {
  if (!sessionId) return;
  const headers = buildAuthHeaders();
  if (!headers) return;
  try {
    await fetch(config.mcpEndpoint, {
      method: 'DELETE',
      headers,
      signal: AbortSignal.timeout(3000),
    });
  } catch {
    // ignore shutdown cleanup errors
  }
}

async function processLine(rawLine: string): Promise<void> {
  const line = rawLine.trim();
  if (!line) return;

  let parsed: unknown;
  try {
    parsed = JSON.parse(line);
  } catch {
    sendError(null, JSONRPC_ERRORS.PARSE_ERROR, 'Parse error: invalid JSON');
    return;
  }

  if (!isPlainObject(parsed)) {
    sendError(null, JSONRPC_ERRORS.INVALID_REQUEST, 'Invalid Request: expected a JSON object');
    return;
  }

  const hasId = 'id' in parsed && parsed.id !== undefined;
  const rawId = parsed.id;
  const isValidId = rawId === null || typeof rawId === 'string' || typeof rawId === 'number';
  const id: string | number | null = isValidId ? rawId : null;

  if (parsed.jsonrpc !== '2.0') {
    if (hasId) sendError(id, JSONRPC_ERRORS.INVALID_REQUEST, 'Invalid Request: jsonrpc must be "2.0"');
    return;
  }

  if (typeof parsed.method !== 'string') {
    if ('result' in parsed || 'error' in parsed) return;
    if (hasId) sendError(id, JSONRPC_ERRORS.INVALID_REQUEST, 'Invalid Request: method must be a string');
    return;
  }

  if (hasId && !isValidId) {
    sendError(null, JSONRPC_ERRORS.INVALID_REQUEST, 'Invalid Request: invalid id type');
    return;
  }

  await forwardToRemoteMcp(parsed, hasId);
}

function main(): void {
  process.stdout.on('error', (err: NodeJS.ErrnoException) => {
    if (err.code === 'EPIPE') process.exit(0);
    logStderr(`stdout error: ${err.message}`);
  });

  const authDesc = config.apiToken
    ? 'BearerToken'
    : config.userId && UUID_RE.test(config.userId)
      ? `HeaderUser:${config.userId}:${config.readOnly ? 'RO' : 'RW'}`
      : 'UNCONFIGURED (fail-closed)';
  logStderr(`Started v${SERVER_VERSION} stdio bridge -> ${config.mcpEndpoint} (auth=${authDesc})`);

  const rl = readline.createInterface({
    input: process.stdin,
    crlfDelay: Infinity,
    terminal: false,
  });

  let queue: Promise<void> = Promise.resolve();
  rl.on('line', (line: string) => {
    queue = queue.then(() => processLine(line));
  });
  rl.on('close', () => {
    queue
      .then(() => closeRemoteSession())
      .catch((err) => logStderr(`Shutdown error: ${err instanceof Error ? err.message : String(err)}`));
  });
}

main();
