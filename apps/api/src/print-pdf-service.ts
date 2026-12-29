import { spawn, type ChildProcess } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';

export type PrintPaperSize = 'A4' | 'A3' | 'Letter' | 'B5';
export type PrintOrientation = 'portrait' | 'landscape';
export type PrintMarginPreset = 'normal' | 'narrow' | 'wide' | 'none';
export type PrintPageNumberFormat = 'none' | 'simple' | 'of-total';

export interface PrintPdfRenderOptions {
  paperSize: PrintPaperSize;
  orientation: PrintOrientation;
  margins: PrintMarginPreset;
  scale: number;
  printBackground: boolean;
  showHeaderFooter: boolean;
  headerText?: string;
  footerText?: string;
  pageNumberFormat: PrintPageNumberFormat;
  pageRanges?: string;
  preferCSSPageSize?: boolean;
}

export interface PrintCapabilities {
  serverPdfAvailable: boolean;
  engine: 'chromium-cdp' | 'client-fallback';
  browserName: string | null;
}

export const MAX_PRINT_HTML_BYTES = 12 * 1024 * 1024;
const MAX_CONCURRENT_RENDERS = 2;
const BROWSER_STARTUP_TIMEOUT_MS = 12_000;
const RENDER_TIMEOUT_MS = 25_000;
const IDLE_SHUTDOWN_MS = 90_000;
const POST_CONTENT_SETTLE_MS = 120;
const PAGE_RANGES_RE = /^[0-9,\-\s]+$/;

interface BrowserCandidate {
  executablePath: string;
  browserName: string;
}

function inferBrowserName(executablePath: string): string {
  const lower = executablePath.toLowerCase();
  if (lower.includes('msedge') || lower.includes('microsoft edge')) {
    return 'Microsoft Edge';
  }
  if (lower.includes('chromium')) {
    return 'Chromium';
  }
  if (lower.includes('chrome')) {
    return 'Google Chrome';
  }
  return 'Headless Chromium';
}

export function findHeadlessBrowserBinary(): BrowserCandidate | null {
  const envPaths = [
    process.env.PRINT_CHROME_PATH,
    process.env.PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH,
  ];
  for (const rawPath of envPaths) {
    const trimmed = rawPath?.trim();
    if (trimmed && fs.existsSync(trimmed)) {
      return {
        executablePath: trimmed,
        browserName: inferBrowserName(trimmed),
      };
    }
  }

  const candidates: BrowserCandidate[] = [];
  if (process.platform === 'win32') {
    candidates.push(
      {
        executablePath: 'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe',
        browserName: 'Google Chrome',
      },
      {
        executablePath: 'C:\\Program Files (x86)\\Google\\Chrome\\Application\\chrome.exe',
        browserName: 'Google Chrome',
      },
    );
    if (process.env.LOCALAPPDATA) {
      candidates.push({
        executablePath: path.join(
          process.env.LOCALAPPDATA,
          'Google',
          'Chrome',
          'Application',
          'chrome.exe',
        ),
        browserName: 'Google Chrome',
      });
    }
    candidates.push(
      {
        executablePath: 'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe',
        browserName: 'Microsoft Edge',
      },
      {
        executablePath: 'C:\\Program Files\\Microsoft\\Edge\\Application\\msedge.exe',
        browserName: 'Microsoft Edge',
      },
    );
  } else if (process.platform === 'darwin') {
    candidates.push(
      {
        executablePath: '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
        browserName: 'Google Chrome',
      },
      {
        executablePath: '/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge',
        browserName: 'Microsoft Edge',
      },
      {
        executablePath: '/Applications/Chromium.app/Contents/MacOS/Chromium',
        browserName: 'Chromium',
      },
    );
  } else {
    candidates.push(
      { executablePath: '/usr/bin/chromium', browserName: 'Chromium' },
      { executablePath: '/usr/bin/chromium-browser', browserName: 'Chromium' },
      { executablePath: '/usr/bin/google-chrome', browserName: 'Google Chrome' },
      { executablePath: '/usr/bin/google-chrome-stable', browserName: 'Google Chrome' },
    );
  }

  for (const candidate of candidates) {
    try {
      if (fs.existsSync(candidate.executablePath)) {
        return candidate;
      }
    } catch {
      // Ignore permission errors on probe paths
    }
  }

  return null;
}

export function getPrintPdfCapabilities(): PrintCapabilities {
  const binary = findHeadlessBrowserBinary();
  if (!binary) {
    return {
      serverPdfAvailable: false,
      engine: 'client-fallback',
      browserName: null,
    };
  }
  return {
    serverPdfAvailable: true,
    engine: 'chromium-cdp',
    browserName: binary.browserName,
  };
}

function decodeHtmlEntitiesForSchemeCheck(value: string): string {
  return value
    .replace(/&#x([0-9a-f]+);?/gi, (_, hex: string) => {
      const code = Number.parseInt(hex, 16);
      return Number.isFinite(code) ? String.fromCodePoint(code) : '';
    })
    .replace(/&#([0-9]+);?/g, (_, dec: string) => {
      const code = Number.parseInt(dec, 10);
      return Number.isFinite(code) ? String.fromCodePoint(code) : '';
    })
    .replace(/&colon;/gi, ':')
    .replace(/&tab;/gi, '\t')
    .replace(/&newline;/gi, '\n');
}

function hasForbiddenUrlScheme(rawUrl: string): boolean {
  const decoded = decodeHtmlEntitiesForSchemeCheck(rawUrl);
  // Strip ASCII whitespace and control characters that browsers ignore before scheme parsing
  const normalized = decoded.replace(/[\u0000-\u0020]+/g, '').toLowerCase();
  return (
    normalized.startsWith('javascript:') ||
    normalized.startsWith('vbscript:') ||
    normalized.startsWith('file:')
  );
}

function neutralizeCssUrls(cssText: string): string {
  return cssText
    .replace(
      /url\s*\(\s*(?:"([^"]*)"|'([^']*)'|([^)]*))\s*\)/gi,
      (fullMatch, dq: string | undefined, sq: string | undefined, uq: string | undefined) => {
        const raw = dq ?? sq ?? uq ?? '';
        if (hasForbiddenUrlScheme(raw)) {
          return 'url("")';
        }
        return fullMatch;
      },
    )
    .replace(
      /@import\s+(?:"([^"]*)"|'([^']*)')/gi,
      (fullMatch, dq: string | undefined, sq: string | undefined) => {
        const raw = dq ?? sq ?? '';
        if (hasForbiddenUrlScheme(raw)) {
          return '/* blocked-import */';
        }
        return fullMatch;
      },
    );
}

const URL_ATTRIBUTES = new Set([
  'href',
  'src',
  'xlink:href',
  'action',
  'formaction',
  'poster',
  'data',
]);

function sanitizeTagAttributes(rawAttrs: string): string {
  const trimmedEnd = rawAttrs.trimEnd();
  const selfClosing = trimmedEnd.endsWith('/');
  const attrSource = selfClosing ? trimmedEnd.slice(0, -1) : rawAttrs;

  const kept: string[] = [];
  const attrRegex =
    /([^\s"'=<>`/]+)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'=<>`]+)))?/g;

  let match: RegExpExecArray | null;
  while ((match = attrRegex.exec(attrSource)) !== null) {
    const name = match[1];
    const dqVal = match[2];
    const sqVal = match[3];
    const uqVal = match[4];
    const lowerName = name.toLowerCase();

    // Strip all inline event handler attributes (onclick, onerror, onload, etc.)
    if (/^on[a-z]+$/.test(lowerName)) {
      continue;
    }

    const hasValue = dqVal !== undefined || sqVal !== undefined || uqVal !== undefined;
    if (!hasValue) {
      kept.push(name);
      continue;
    }

    let value = dqVal ?? sqVal ?? uqVal ?? '';
    if (URL_ATTRIBUTES.has(lowerName) && hasForbiddenUrlScheme(value)) {
      value = lowerName === 'href' || lowerName === 'xlink:href' ? '#' : '';
    } else if (lowerName === 'style' || /\burl\s*\(/i.test(value)) {
      value = neutralizeCssUrls(value);
    }

    if (sqVal !== undefined) {
      kept.push(`${name}='${value}'`);
    } else {
      kept.push(`${name}="${value.replace(/"/g, '&quot;')}"`);
    }
  }

  const rebuilt = kept.length > 0 ? ` ${kept.join(' ')}` : '';
  return selfClosing ? `${rebuilt} /` : rebuilt;
}

export function sanitizePrintHtml(rawHtml: string): string {
  if (!rawHtml) return '';

  let html = rawHtml;

  // Iteratively strip dangerous elements so nested smuggling patterns cannot survive
  for (let pass = 0; pass < 5; pass += 1) {
    const prev = html;
    html = html
      .replace(/<script\b[^>]*>[\s\S]*?<\/script\s*>/gi, '')
      .replace(/<\/?script\b[^>]*>/gi, '')
      .replace(/<iframe\b[^>]*>[\s\S]*?<\/iframe\s*>/gi, '')
      .replace(/<\/?iframe\b[^>]*>/gi, '')
      .replace(/<object\b[^>]*>[\s\S]*?<\/object\s*>/gi, '')
      .replace(/<\/?object\b[^>]*>/gi, '')
      .replace(/<embed\b[^>]*>/gi, '')
      .replace(/<\/embed\s*>/gi, '')
      .replace(/<applet\b[^>]*>[\s\S]*?<\/applet\s*>/gi, '')
      .replace(/<\/?applet\b[^>]*>/gi, '')
      .replace(/<base\b[^>]*>/gi, '')
      .replace(
        /<meta\b[^>]*http-equiv\s*=\s*(?:"[^"]*refresh[^"]*"|'[^']*refresh[^']*'|[^\s>]*refresh[^\s>]*)[^>]*>/gi,
        '',
      );
    if (html === prev) break;
  }

  // Neutralize dangerous url(...) schemes inside <style> blocks
  html = html.replace(
    /(<style\b[^>]*>)([\s\S]*?)(<\/style\s*>)/gi,
    (_m, openTag: string, cssBody: string, closeTag: string) =>
      `${openTag}${neutralizeCssUrls(cssBody)}${closeTag}`,
  );

  // Sanitize attributes on all opening HTML/SVG elements
  html = html.replace(
    /<([a-zA-Z][a-zA-Z0-9:-]*)((?:"[^"]*"|'[^']*'|[^>"'])*)>/g,
    (_m, tagName: string, attrs: string) => {
      if (!attrs) return `<${tagName}>`;
      return `<${tagName}${sanitizeTagAttributes(attrs)}>`;
    },
  );

  return html;
}

export function resolvePaperDimensionsInches(
  paperSize: PrintPaperSize,
): { width: number; height: number } {
  switch (paperSize) {
    case 'A3':
      return { width: 11.69, height: 16.54 };
    case 'Letter':
      return { width: 8.5, height: 11 };
    case 'B5':
      return { width: 6.93, height: 9.84 };
    case 'A4':
    default:
      return { width: 8.27, height: 11.69 };
  }
}

export function resolveMarginsInches(
  margins: PrintMarginPreset,
  showHeaderFooter: boolean,
): { top: number; bottom: number; left: number; right: number } {
  switch (margins) {
    case 'narrow': {
      const vertical = showHeaderFooter ? 0.58 : 0.5;
      return { top: vertical, bottom: vertical, left: 0.45, right: 0.45 };
    }
    case 'wide':
      return { top: 0.95, bottom: 0.95, left: 1.15, right: 1.15 };
    case 'none': {
      const vertical = showHeaderFooter ? 0.45 : 0;
      return { top: vertical, bottom: vertical, left: 0, right: 0 };
    }
    case 'normal':
    default:
      return { top: 0.78, bottom: 0.78, left: 0.75, right: 0.75 };
  }
}

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

export function buildHeaderFooterTemplates(options: PrintPdfRenderOptions): {
  displayHeaderFooter: boolean;
  headerTemplate: string;
  footerTemplate: string;
} {
  const rawHeader = (options.headerText ?? '').trim();
  const rawFooter = (options.footerText ?? '').trim();

  if (
    !options.showHeaderFooter ||
    (!rawHeader && !rawFooter && options.pageNumberFormat === 'none')
  ) {
    return {
      displayHeaderFooter: false,
      headerTemplate: '<span></span>',
      footerTemplate: '<span></span>',
    };
  }

  const safeHeader = escapeHtml(rawHeader);
  const safeFooter = escapeHtml(rawFooter);

  let pageNumberHtml = '';
  if (options.pageNumberFormat === 'of-total') {
    pageNumberHtml = '第 <span class="pageNumber"></span> 页 / 共 <span class="totalPages"></span> 页';
  } else if (options.pageNumberFormat === 'simple') {
    pageNumberHtml = '第 <span class="pageNumber"></span> 页';
  }

  const baseStyle =
    'width: 100%; font-size: 9px; line-height: 1.4; color: #64748b; padding: 0 18mm; box-sizing: border-box; display: flex; align-items: center; justify-content: space-between; font-family: "PingFang SC", "Microsoft YaHei", system-ui, -apple-system, sans-serif; -webkit-print-color-adjust: exact;';

  const headerTemplate = safeHeader
    ? `<div style="${baseStyle}"><span>${safeHeader}</span><span></span></div>`
    : '<span></span>';

  const footerTemplate =
    safeFooter || pageNumberHtml
      ? `<div style="${baseStyle}"><span>${safeFooter}</span><span style="margin-left: auto; white-space: nowrap;">${pageNumberHtml}</span></div>`
      : '<span></span>';

  return {
    displayHeaderFooter: true,
    headerTemplate,
    footerTemplate,
  };
}

// ============================================================================
// Lightweight Zero-Dependency CDP WebSocket Client (Node >= 22.15 native WS)
// ============================================================================

type CdpEventHandler = (params: Record<string, unknown>, sessionId?: string) => void;

interface PendingCdpCall {
  method: string;
  resolve: (value: unknown) => void;
  reject: (err: Error) => void;
  timer: NodeJS.Timeout;
}

class CdpClient {
  private ws: WebSocket;
  private nextId = 1;
  private closed = false;
  private readonly pending = new Map<number, PendingCdpCall>();
  private readonly sessionListeners = new Map<string, Set<CdpEventHandler>>();
  private readonly closeListeners = new Set<() => void>();

  private constructor(ws: WebSocket) {
    this.ws = ws;

    ws.addEventListener('message', (event) => {
      const raw = typeof event.data === 'string' ? event.data : String(event.data ?? '');
      if (!raw) return;
      let msg: {
        id?: number;
        result?: unknown;
        error?: { code?: number; message?: string };
        method?: string;
        params?: Record<string, unknown>;
        sessionId?: string;
      };
      try {
        msg = JSON.parse(raw);
      } catch {
        return;
      }

      if (typeof msg.id === 'number') {
        const entry = this.pending.get(msg.id);
        if (!entry) return;
        clearTimeout(entry.timer);
        this.pending.delete(msg.id);
        if (msg.error) {
          entry.reject(
            new Error(`CDP ${entry.method} error: ${msg.error.message ?? 'Unknown error'}`),
          );
        } else {
          entry.resolve(msg.result ?? {});
        }
        return;
      }

      if (typeof msg.method === 'string') {
        const key = `${msg.sessionId ?? ''}:${msg.method}`;
        const handlers = this.sessionListeners.get(key);
        if (handlers) {
          for (const handler of handlers) {
            try {
              handler(msg.params ?? {}, msg.sessionId);
            } catch {
              // Isolate listener errors
            }
          }
        }
      }
    });

    const handleClose = () => {
      if (this.closed) return;
      this.closed = true;
      for (const [id, entry] of this.pending.entries()) {
        clearTimeout(entry.timer);
        entry.reject(new Error(`CDP connection closed while awaiting ${entry.method}`));
        this.pending.delete(id);
      }
      this.sessionListeners.clear();
      for (const cb of this.closeListeners) {
        try {
          cb();
        } catch {
          // ignore
        }
      }
      this.closeListeners.clear();
    };

    ws.addEventListener('close', handleClose);
    ws.addEventListener('error', handleClose);
  }

  static async connect(wsUrl: string, timeoutMs = 8_000): Promise<CdpClient> {
    const maxAttempts = 3;
    let lastError: Error | null = null;
    for (let attempt = 1; attempt <= maxAttempts; attempt++) {
      try {
        return await new Promise<CdpClient>((resolve, reject) => {
          const ws = new WebSocket(wsUrl);
          let settled = false;

          const timer = setTimeout(() => {
            if (settled) return;
            settled = true;
            try {
              ws.close();
            } catch {
              // ignore
            }
            reject(new Error('Timed out connecting to headless browser DevTools WebSocket'));
          }, timeoutMs);
          timer.unref();

          ws.addEventListener('open', () => {
            if (settled) return;
            settled = true;
            clearTimeout(timer);
            resolve(new CdpClient(ws));
          });

          ws.addEventListener('error', () => {
            if (settled) return;
            settled = true;
            clearTimeout(timer);
            reject(new Error('Failed to connect to headless browser DevTools WebSocket'));
          });
        });
      } catch (err) {
        lastError = err as Error;
        if (attempt < maxAttempts) {
          await new Promise((r) => setTimeout(r, 80 * attempt));
        }
      }
    }
    throw lastError ?? new Error('Failed to connect to headless browser DevTools WebSocket');
  }

  get isOpen(): boolean {
    return !this.closed && this.ws.readyState === WebSocket.OPEN;
  }

  onClose(cb: () => void): void {
    if (this.closed) {
      cb();
      return;
    }
    this.closeListeners.add(cb);
  }

  onSessionEvent(sessionId: string, method: string, handler: CdpEventHandler): () => void {
    const key = `${sessionId}:${method}`;
    let set = this.sessionListeners.get(key);
    if (!set) {
      set = new Set();
      this.sessionListeners.set(key, set);
    }
    set.add(handler);
    return () => {
      const existing = this.sessionListeners.get(key);
      if (!existing) return;
      existing.delete(handler);
      if (existing.size === 0) {
        this.sessionListeners.delete(key);
      }
    };
  }

  send<T = Record<string, unknown>>(
    method: string,
    params: Record<string, unknown> = {},
    sessionId?: string,
    timeoutMs = 20_000,
  ): Promise<T> {
    if (!this.isOpen) {
      return Promise.reject(new Error(`CDP connection is not open (method=${method})`));
    }
    const id = this.nextId++;
    const payload = sessionId
      ? { id, method, params, sessionId }
      : { id, method, params };

    return new Promise<T>((resolve, reject) => {
      const timer = setTimeout(() => {
        this.pending.delete(id);
        reject(new Error(`CDP ${method} timed out after ${timeoutMs}ms`));
      }, timeoutMs);
      timer.unref();

      this.pending.set(id, {
        method,
        resolve: resolve as (value: unknown) => void,
        reject,
        timer,
      });

      try {
        this.ws.send(JSON.stringify(payload));
      } catch (err) {
        clearTimeout(timer);
        this.pending.delete(id);
        reject(err instanceof Error ? err : new Error(String(err)));
      }
    });
  }

  close(): void {
    if (this.closed) return;
    try {
      this.ws.close();
    } catch {
      // ignore
    }
  }
}

// ============================================================================
// Concurrency Semaphore & Warm Reusable Headless Browser Pool
// ============================================================================

class RenderSemaphore {
  private active = 0;
  private readonly queue: Array<() => void> = [];

  constructor(private readonly maxConcurrent: number) {}

  get activeCount(): number {
    return this.active;
  }

  async acquire(): Promise<void> {
    if (this.active < this.maxConcurrent) {
      this.active += 1;
      return;
    }
    await new Promise<void>((resolve) => {
      this.queue.push(resolve);
    });
  }

  release(): void {
    const next = this.queue.shift();
    if (next) {
      next();
      return;
    }
    this.active = Math.max(0, this.active - 1);
  }
}

interface WarmBrowserHandle {
  child: ChildProcess;
  cdp: CdpClient;
  profileDir: string;
  browserName: string;
}

const renderSemaphore = new RenderSemaphore(MAX_CONCURRENT_RENDERS);
let warmBrowser: WarmBrowserHandle | null = null;
let browserLaunchPromise: Promise<WarmBrowserHandle> | null = null;
let idleShutdownTimer: NodeJS.Timeout | null = null;
let shutdownEpoch = 0;

function clearIdleTimer(): void {
  if (idleShutdownTimer) {
    clearTimeout(idleShutdownTimer);
    idleShutdownTimer = null;
  }
}

function scheduleIdleShutdownIfInactive(): void {
  clearIdleTimer();
  if (renderSemaphore.activeCount > 0 || !warmBrowser) return;
  idleShutdownTimer = setTimeout(() => {
    idleShutdownTimer = null;
    if (renderSemaphore.activeCount === 0) {
      void shutdownPrintPdfBrowser().catch(() => {});
    }
  }, IDLE_SHUTDOWN_MS);
  idleShutdownTimer.unref();
}

function cleanupProfileDir(profileDir: string): void {
  try {
    fs.rmSync(profileDir, {
      recursive: true,
      force: true,
      maxRetries: 5,
      retryDelay: 100,
    });
  } catch {
    // Best-effort cleanup on Windows file locks
  }
}

async function terminateBrowserHandle(handle: WarmBrowserHandle): Promise<void> {
  const { child, cdp, profileDir } = handle;

  const exitPromise =
    child.exitCode !== null || child.killed
      ? Promise.resolve()
      : new Promise<void>((resolve) => {
          const fallbackTimer = setTimeout(() => resolve(), 2_000);
          fallbackTimer.unref();
          child.once('exit', () => {
            clearTimeout(fallbackTimer);
            resolve();
          });
        });

  if (cdp.isOpen) {
    await cdp.send('Browser.close', {}, undefined, 1_500).catch(() => {});
  }
  cdp.close();

  if (child.exitCode === null && !child.killed) {
    try {
      child.kill('SIGTERM');
    } catch {
      // ignore
    }
  }

  await exitPromise;

  if (child.exitCode === null) {
    try {
      child.kill('SIGKILL');
    } catch {
      // ignore
    }
  }

  cleanupProfileDir(profileDir);
}

async function launchWarmBrowser(): Promise<WarmBrowserHandle> {
  const binary = findHeadlessBrowserBinary();
  if (!binary) {
    throw Object.assign(
      new Error('No headless Chromium/Edge binary available for server-side PDF rendering'),
      { code: 'PRINT_ENGINE_UNAVAILABLE', statusCode: 503 },
    );
  }

  const profileDir = fs.mkdtempSync(path.join(os.tmpdir(), 'online-office-print-'));
  const args = [
    '--headless=new',
    '--disable-gpu',
    '--no-sandbox',
    '--disable-dev-shm-usage',
    '--disable-extensions',
    '--disable-background-networking',
    '--disable-sync',
    '--disable-default-apps',
    '--mute-audio',
    '--remote-debugging-port=0',
    `--user-data-dir=${profileDir}`,
    'about:blank',
  ];

  const child = spawn(binary.executablePath, args, {
    stdio: ['ignore', 'ignore', 'pipe'],
    windowsHide: true,
  });

  let wsUrl: string;
  try {
    wsUrl = await new Promise<string>((resolve, reject) => {
      let stderrBuffer = '';
      let settled = false;

      const timer = setTimeout(() => {
        if (settled) return;
        settled = true;
        reject(
          new Error(
            `Headless browser (${binary.browserName}) timed out starting DevTools after ${BROWSER_STARTUP_TIMEOUT_MS}ms`,
          ),
        );
      }, BROWSER_STARTUP_TIMEOUT_MS);
      timer.unref();

      const onData = (chunk: Buffer) => {
        if (settled) return;
        stderrBuffer += chunk.toString('utf8');
        const match = stderrBuffer.match(/DevTools listening on (ws:\/\/[^\s]+)/);
        if (match?.[1]) {
          settled = true;
          clearTimeout(timer);
          child.stderr?.off('data', onData);
          resolve(match[1]);
        }
      };

      child.stderr?.on('data', onData);

      child.once('error', (err) => {
        if (settled) return;
        settled = true;
        clearTimeout(timer);
        reject(err);
      });

      child.once('exit', (code, signal) => {
        if (settled) return;
        settled = true;
        clearTimeout(timer);
        reject(
          new Error(
            `Headless browser exited prematurely (code=${String(code)}, signal=${String(signal)}): ${stderrBuffer.slice(-400)}`,
          ),
        );
      });
    });

    const cdp = await CdpClient.connect(wsUrl);
    const handle: WarmBrowserHandle = {
      child,
      cdp,
      profileDir,
      browserName: binary.browserName,
    };

    const detachIfCurrent = () => {
      if (warmBrowser === handle) {
        warmBrowser = null;
        clearIdleTimer();
      }
      cleanupProfileDir(profileDir);
    };

    child.once('exit', detachIfCurrent);
    cdp.onClose(() => {
      if (warmBrowser === handle) {
        warmBrowser = null;
        clearIdleTimer();
      }
    });

    return handle;
  } catch (err) {
    try {
      child.kill('SIGKILL');
    } catch {
      // ignore
    }
    cleanupProfileDir(profileDir);
    throw err;
  }
}

async function getWarmBrowser(): Promise<WarmBrowserHandle> {
  if (
    warmBrowser &&
    warmBrowser.child.exitCode === null &&
    !warmBrowser.child.killed &&
    warmBrowser.cdp.isOpen
  ) {
    return warmBrowser;
  }

  if (browserLaunchPromise) {
    return browserLaunchPromise;
  }

  const startEpoch = shutdownEpoch;
  const launchWithRetry = async (): Promise<WarmBrowserHandle> => {
    try {
      return await launchWarmBrowser();
    } catch (firstErr) {
      if (shutdownEpoch !== startEpoch) throw firstErr;
      await new Promise((r) => setTimeout(r, 180));
      if (shutdownEpoch !== startEpoch) throw firstErr;
      return launchWarmBrowser();
    }
  };
  const launching = launchWithRetry()
    .then(async (handle) => {
      if (shutdownEpoch !== startEpoch) {
        await terminateBrowserHandle(handle);
        throw new Error('Headless print browser was shut down during startup');
      }
      warmBrowser = handle;
      return handle;
    })
    .finally(() => {
      if (browserLaunchPromise === launching) {
        browserLaunchPromise = null;
      }
    });

  browserLaunchPromise = launching;
  return launching;
}

export async function shutdownPrintPdfBrowser(): Promise<void> {
  shutdownEpoch += 1;
  clearIdleTimer();

  const inflight = browserLaunchPromise;
  const current = warmBrowser;
  warmBrowser = null;

  if (inflight) {
    await inflight.then((handle) => terminateBrowserHandle(handle)).catch(() => {});
  }
  if (current) {
    await terminateBrowserHandle(current);
  }
}

function delay(ms: number, signal?: AbortSignal): Promise<void> {
  return new Promise((resolve, reject) => {
    if (signal?.aborted) {
      reject(signal.reason ?? new Error('Aborted'));
      return;
    }
    const timer = setTimeout(() => {
      signal?.removeEventListener('abort', onAbort);
      resolve();
    }, ms);
    const onAbort = () => {
      clearTimeout(timer);
      reject(signal?.reason ?? new Error('Aborted'));
    };
    signal?.addEventListener('abort', onAbort, { once: true });
  });
}

export async function renderHtmlToPdfBuffer(params: {
  title: string;
  html: string;
  options: PrintPdfRenderOptions;
}): Promise<Buffer> {
  const { html, options } = params;
  if (typeof html !== 'string' || html.trim().length === 0) {
    throw Object.assign(new Error('Print HTML payload must be a non-empty string'), {
      statusCode: 400,
    });
  }
  if (html.length > MAX_PRINT_HTML_BYTES) {
    throw Object.assign(
      new Error(`Print HTML payload exceeds maximum size of ${MAX_PRINT_HTML_BYTES} bytes`),
      { statusCode: 413 },
    );
  }

  await renderSemaphore.acquire();
  clearIdleTimer();

  try {
    let browser = await getWarmBrowser();
    let { cdp } = browser;
    const safeHtml = sanitizePrintHtml(html);

    const paper = resolvePaperDimensionsInches(options.paperSize);
    const margins = resolveMarginsInches(options.margins, options.showHeaderFooter);
    const headerFooter = buildHeaderFooterTemplates(options);
    const scale = Math.max(0.4, Math.min(2, Number(options.scale) || 1));

    const trimmedRanges = (options.pageRanges ?? '').trim();
    const cleanPageRanges =
      trimmedRanges && PAGE_RANGES_RE.test(trimmedRanges) ? trimmedRanges : '';

    let browserContextId: string | undefined;
    let targetId: string | undefined;
    let unsubscribeFetch: (() => void) | undefined;

    const abortController = new AbortController();
    const timeoutError = Object.assign(
      new Error(`PDF rendering timed out after ${RENDER_TIMEOUT_MS}ms`),
      { statusCode: 504 },
    );

    const renderWork = async (): Promise<Buffer> => {
      let ctxRes: { browserContextId: string };
      try {
        ctxRes = await cdp.send<{ browserContextId: string }>(
          'Target.createBrowserContext',
          { disposeOnDetach: true },
          undefined,
          10_000,
        );
      } catch {
        // Warm browser may have died between requests; recycle and respawn once
        if (warmBrowser === browser) {
          warmBrowser = null;
        }
        await terminateBrowserHandle(browser).catch(() => {});
        browser = await getWarmBrowser();
        cdp = browser.cdp;
        ctxRes = await cdp.send<{ browserContextId: string }>(
          'Target.createBrowserContext',
          { disposeOnDetach: true },
          undefined,
          10_000,
        );
      }
      browserContextId = ctxRes.browserContextId;

      const targetRes = await cdp.send<{ targetId: string }>(
        'Target.createTarget',
        { url: 'about:blank', browserContextId },
        undefined,
        10_000,
      );
      targetId = targetRes.targetId;

      const attachRes = await cdp.send<{ sessionId: string }>(
        'Target.attachToTarget',
        { targetId, flatten: true },
        undefined,
        10_000,
      );
      const { sessionId } = attachRes;

      await cdp.send('Page.enable', {}, sessionId, 10_000);
      await cdp.send(
        'Emulation.setScriptExecutionDisabled',
        { value: true },
        sessionId,
        10_000,
      );

      // Register strict SSRF guard BEFORE enabling Fetch interception
      unsubscribeFetch = cdp.onSessionEvent(sessionId, 'Fetch.requestPaused', (evParams) => {
        const requestId = typeof evParams.requestId === 'string' ? evParams.requestId : '';
        if (!requestId) return;
        const reqObj = evParams.request as { url?: unknown } | undefined;
        const url = typeof reqObj?.url === 'string' ? reqObj.url : '';
        const isSafeLocalScheme =
          url.startsWith('data:') ||
          url.startsWith('about:') ||
          url.startsWith('blob:');

        if (isSafeLocalScheme) {
          void cdp.send('Fetch.continueRequest', { requestId }, sessionId, 5_000).catch(() => {});
        } else {
          void cdp
            .send(
              'Fetch.failRequest',
              { requestId, errorReason: 'BlockedByClient' },
              sessionId,
              5_000,
            )
            .catch(() => {});
        }
      });

      await cdp.send(
        'Fetch.enable',
        { patterns: [{ urlPattern: '*' }] },
        sessionId,
        10_000,
      );

      const frameTreeRes = await cdp.send<{ frameTree: { frame: { id: string } } }>(
        'Page.getFrameTree',
        {},
        sessionId,
        10_000,
      );
      const frameId = frameTreeRes.frameTree.frame.id;

      await cdp.send('Page.setDocumentContent', { frameId, html: safeHtml }, sessionId, 15_000);

      // Brief settle window for layout, SVG rasterization, and data-URI image decode
      await delay(POST_CONTENT_SETTLE_MS, abortController.signal);

      const printParams: Record<string, unknown> = {
        landscape: options.orientation === 'landscape',
        displayHeaderFooter: headerFooter.displayHeaderFooter,
        headerTemplate: headerFooter.headerTemplate,
        footerTemplate: headerFooter.footerTemplate,
        printBackground: options.printBackground !== false,
        scale,
        paperWidth: paper.width,
        paperHeight: paper.height,
        marginTop: margins.top,
        marginBottom: margins.bottom,
        marginLeft: margins.left,
        marginRight: margins.right,
        preferCSSPageSize: Boolean(options.preferCSSPageSize),
      };
      if (cleanPageRanges) {
        printParams.pageRanges = cleanPageRanges;
      }

      const pdfRes = await cdp.send<{ data?: string }>(
        'Page.printToPDF',
        printParams,
        sessionId,
        RENDER_TIMEOUT_MS,
      );

      if (!pdfRes.data || typeof pdfRes.data !== 'string') {
        throw new Error('Chromium Page.printToPDF returned an empty payload');
      }

      const pdfBuffer = Buffer.from(pdfRes.data, 'base64');
      if (pdfBuffer.byteLength < 5 || pdfBuffer.subarray(0, 5).toString('ascii') !== '%PDF-') {
        throw new Error('Compiled output is not a valid %PDF- binary stream');
      }

      return pdfBuffer;
    };

    let renderTimer: NodeJS.Timeout | undefined;
    const timeoutPromise = new Promise<never>((_, reject) => {
      renderTimer = setTimeout(() => {
        abortController.abort(timeoutError);
        reject(timeoutError);
      }, RENDER_TIMEOUT_MS);
      renderTimer.unref();
    });

    try {
      return await Promise.race([renderWork(), timeoutPromise]);
    } finally {
      if (renderTimer) clearTimeout(renderTimer);
      unsubscribeFetch?.();
      if (targetId && cdp.isOpen) {
        await cdp.send('Target.closeTarget', { targetId }, undefined, 3_000).catch(() => {});
      }
      if (browserContextId && cdp.isOpen) {
        await cdp
          .send('Target.disposeBrowserContext', { browserContextId }, undefined, 3_000)
          .catch(() => {});
      }
    }
  } finally {
    renderSemaphore.release();
    scheduleIdleShutdownIfInactive();
  }
}
