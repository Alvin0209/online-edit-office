#!/usr/bin/env node
import readline from 'node:readline';

/**
 * Online Edit Office — Pure-MIT Zero-Dependency Stdio MCP Bridge (v0.5.0)
 *
 * Bridges local stdio MCP clients (Claude Desktop, Cursor, Windsurf, Antigravity)
 * directly to the authoritative Streamable HTTP MCP gateway (`POST /mcp`) exposed by
 * `@online-office/api`, inheriting all 20+ live collaborative tools (Excel A1 ops,
 * Word/PPT/PDF edits, Org tree, ACL, Snapshots, Watermarked Preview), Resources,
 * Prompts, Scoped API Token authentication, and PostgreSQL audit logs.
 */

const SERVER_NAME = 'online-office-mcp';
const SERVER_VERSION = '0.5.0';
const DEFAULT_ALICE_USER_ID = '11111111-1111-4111-8111-111111111111';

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
  const userId = (process.env.OFFICE_USER_ID ?? DEFAULT_ALICE_USER_ID).trim() || DEFAULT_ALICE_USER_ID;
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

async function forwardToRemoteMcp(rawPayload: Record<string, unknown>, hasId: boolean): Promise<void> {
  const id = hasId ? (rawPayload.id as string | number | null) : null;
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
  } else {
    headers['X-User-Id'] = config.userId;
    if (config.readOnly) {
      headers['X-Mcp-Read-Only'] = '1';
    }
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

  logStderr(
    `Started v${SERVER_VERSION} stdio bridge -> ${config.mcpEndpoint} (auth=${
      config.apiToken ? 'BearerToken' : `HeaderUser:${config.userId}:${config.readOnly ? 'RO' : 'RW'}`
    })`,
  );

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
    queue.catch((err) => logStderr(`Shutdown error: ${err instanceof Error ? err.message : String(err)}`));
  });
}

main();
