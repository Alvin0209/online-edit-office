import crypto from 'node:crypto';
import type { FastifyInstance } from 'fastify';
import JSZip from 'jszip';
import * as Y from 'yjs';
import type { DocType, ImportWarning } from '@online-office/shared-schema';
import {
  detectDocTypeFromFileName,
  getFileExtension,
  populateYDocFromUploadedFile,
  stripFileExtension,
} from './file-importer.js';

export type PreviewKind = DocType | 'image';

interface CachedMediaAsset {
  buffer: Buffer;
  mimeType: string;
}

interface PreviewCacheEntry {
  cacheId: string;
  sourceUrl: string;
  previewType: PreviewKind;
  fileName: string;
  extension: string;
  mimeType: string;
  byteSize: number;
  summary: string;
  warnings?: ImportWarning[];
  rawBuffer: Buffer;
  yjsUpdateV2Base64?: string;
  mediaAssets: Map<string, CachedMediaAsset>;
  createdAt: number;
  lastAccessAt: number;
  expiresAt: number;
}

const IMAGE_EXT_MIME: Record<string, string> = {
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.webp': 'image/webp',
  '.gif': 'image/gif',
  '.bmp': 'image/bmp',
  '.svg': 'image/svg+xml',
};

const MIME_TO_EXT: Record<string, string> = {
  'application/pdf': '.pdf',
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document': '.docx',
  'application/vnd.ms-word.document.macroenabled.12': '.docm',
  'application/vnd.openxmlformats-officedocument.wordprocessingml.template': '.dotx',
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': '.xlsx',
  'application/vnd.ms-excel.sheet.macroenabled.12': '.xlsm',
  'application/vnd.openxmlformats-officedocument.spreadsheetml.template': '.xltx',
  'application/vnd.openxmlformats-officedocument.presentationml.presentation': '.pptx',
  'application/vnd.ms-powerpoint.presentation.macroenabled.12': '.pptm',
  'application/vnd.openxmlformats-officedocument.presentationml.template': '.potx',
  'text/csv': '.csv',
  'text/tab-separated-values': '.tsv',
  'text/markdown': '.md',
  'text/html': '.html',
  'text/plain': '.txt',
  'application/json': '.txt',
  'application/xml': '.txt',
  'text/xml': '.txt',
  'image/png': '.png',
  'image/jpeg': '.jpg',
  'image/webp': '.webp',
  'image/gif': '.gif',
  'image/bmp': '.bmp',
  'image/svg+xml': '.svg',
};

const TEXT_FALLBACK_EXTS = new Set(['.json', '.xml', '.log', '.yaml', '.yml', '.ini', '.conf', '.sql', '.js', '.ts', '.java', '.py', '.css']);

function readPreviewConfig() {
  const maxFileMb = Math.max(1, Number(process.env.PREVIEW_MAX_FILE_MB ?? 50));
  const timeoutMs = Math.max(2000, Number(process.env.PREVIEW_FETCH_TIMEOUT_MS ?? 20_000));
  const cacheTtlMs = Math.max(30_000, Number(process.env.PREVIEW_CACHE_TTL_MS ?? 30 * 60 * 1000));
  const maxCacheItems = Math.max(8, Number(process.env.PREVIEW_CACHE_MAX_ITEMS ?? 64));
  const maxCacheBytes = Math.max(32, Number(process.env.PREVIEW_CACHE_MAX_MB ?? 512)) * 1024 * 1024;
  const allowedHosts = (process.env.PREVIEW_ALLOWED_HOSTS ?? '')
    .split(',')
    .map((s) => s.trim().toLowerCase())
    .filter(Boolean);
  const signSecret = (process.env.PREVIEW_SIGN_SECRET ?? '').trim();
  const defaultWatermark = (process.env.PREVIEW_DEFAULT_WATERMARK ?? '').trim();
  const lockWatermark =
    process.env.PREVIEW_LOCK_WATERMARK === '1' ||
    process.env.PREVIEW_LOCK_WATERMARK === 'true';
  return {
    maxFileBytes: maxFileMb * 1024 * 1024,
    timeoutMs,
    cacheTtlMs,
    maxCacheItems,
    maxCacheBytes,
    allowedHosts,
    signSecret,
    defaultWatermark,
    lockWatermark,
  };
}

function decodeBase64Url(input: string): string {
  const normalized = input.replace(/-/g, '+').replace(/_/g, '/');
  const padLen = (4 - (normalized.length % 4)) % 4;
  return Buffer.from(normalized + '='.repeat(padLen), 'base64').toString('utf8');
}

function parseContentDispositionFileName(header: string | null): string | null {
  if (!header) return null;
  // RFC 5987 filename*=UTF-8''...
  const starMatch = header.match(/filename\*\s*=\s*(?:UTF-8''|utf-8'')([^;]+)/i);
  if (starMatch?.[1]) {
    try {
      return decodeURIComponent(starMatch[1].trim().replace(/^["']|["']$/g, ''));
    } catch {
      return starMatch[1].trim().replace(/^["']|["']$/g, '');
    }
  }
  const plainMatch = header.match(/filename\s*=\s*"([^"]+)"|filename\s*=\s*([^;\s]+)/i);
  const raw = plainMatch?.[1] || plainMatch?.[2];
  if (!raw) return null;
  try {
    return decodeURIComponent(raw.trim());
  } catch {
    return raw.trim();
  }
}

function extractUrlPathFileName(parsedUrl: URL): string | null {
  const seg = parsedUrl.pathname.split('/').filter(Boolean).pop();
  if (!seg) return null;
  try {
    return decodeURIComponent(seg);
  } catch {
    return seg;
  }
}

async function sniffExtensionFromBuffer(buf: Buffer): Promise<string | null> {
  if (buf.byteLength < 4) return null;
  // PDF magic %PDF-
  if (buf.subarray(0, 1024).toString('latin1').includes('%PDF-')) return '.pdf';
  // PNG
  if (buf[0] === 0x89 && buf[1] === 0x50 && buf[2] === 0x4e && buf[3] === 0x47) return '.png';
  // JPEG
  if (buf[0] === 0xff && buf[1] === 0xd8 && buf[2] === 0xff) return '.jpg';
  // GIF
  if (buf.subarray(0, 6).toString('ascii').startsWith('GIF8')) return '.gif';
  // WebP
  if (
    buf.byteLength >= 12 &&
    buf.subarray(0, 4).toString('ascii') === 'RIFF' &&
    buf.subarray(8, 12).toString('ascii') === 'WEBP'
  ) {
    return '.webp';
  }
  // BMP
  if (buf[0] === 0x42 && buf[1] === 0x4d) return '.bmp';
  // SVG
  const headUtf8 = buf.subarray(0, 512).toString('utf8').trimStart();
  if (headUtf8.startsWith('<svg') || (headUtf8.startsWith('<?xml') && headUtf8.includes('<svg'))) {
    return '.svg';
  }
  // ZIP -> inspect OOXML internal structure (handles extensionless intranet download URLs!)
  if (buf[0] === 0x50 && buf[1] === 0x4b && (buf[2] === 0x03 || buf[2] === 0x05)) {
    try {
      const zip = await JSZip.loadAsync(buf);
      if (zip.file('word/document.xml')) return '.docx';
      if (zip.file('xl/workbook.xml')) return '.xlsx';
      if (zip.file('ppt/presentation.xml')) return '.pptx';
    } catch {
      // not a valid OOXML archive
    }
  }
  return null;
}

function isAllowedHost(hostname: string, allowList: string[]): boolean {
  if (allowList.length === 0) return true;
  const lower = hostname.toLowerCase();
  return allowList.some((rule) => {
    if (rule.startsWith('*.')) {
      const suffix = rule.slice(1); // ".corp.local"
      return lower.endsWith(suffix) || lower === rule.slice(2);
    }
    return lower === rule;
  });
}

interface PreviewTicket {
  id: string;
  url: string;
  name?: string;
  watermark: string;
  allowDownload: boolean;
  allowPrint: boolean;
  showToolbar?: boolean;
  theme?: 'light' | 'dark';
  headers?: Record<string, string>;
  expiresAt: number;
}

function signHmacHex(secret: string, payload: string): string {
  return crypto.createHmac('sha256', secret).update(payload).digest('hex');
}

function safeEqualHex(a: string, b: string): boolean {
  const ab = Buffer.from(a, 'utf8');
  const bb = Buffer.from(b, 'utf8');
  return ab.length === bb.length && crypto.timingSafeEqual(ab, bb);
}

function verifyOptionalSignature(
  secret: string,
  params: {
    targetUrl: string;
    sign?: string;
    exp?: string;
    watermark?: string;
    download?: string;
    name?: string;
  },
): void {
  if (!secret) return;
  const { targetUrl, sign, exp, watermark = '', download = '1', name = '' } = params;
  if (!sign) {
    throw Object.assign(new Error('缺少预览签名参数 sign（或使用 /api/preview/ticket 签发票据）'), {
      statusCode: 403,
    });
  }
  if (exp) {
    const expSec = Number(exp);
    if (!Number.isFinite(expSec) || Date.now() / 1000 > expSec) {
      throw Object.assign(new Error('预览链接签名已过期'), { statusCode: 403 });
    }
  }
  // Full canonical payload binds watermark, download flag, and filename hint to prevent URL tampering
  const payload = `${targetUrl}|${exp ?? ''}|${watermark}|${download}|${name}`;
  const expected = signHmacHex(secret, payload);
  if (!safeEqualHex(sign, expected)) {
    throw Object.assign(new Error('预览链接签名校验失败（URL 或水印/权限参数可能被篡改）'), {
      statusCode: 403,
    });
  }
}

/**
 * Registers the stateless URL Preview module on any Fastify instance.
 * Has ZERO database / SeaweedFS / Hocuspocus dependencies — runs embedded inside
 * apps/api OR completely standalone via apps/api/src/preview-standalone.ts.
 */
export function registerPreviewRoutes(app: FastifyInstance): void {
  const cache = new Map<string, PreviewCacheEntry>();
  const inFlight = new Map<string, Promise<PreviewCacheEntry>>();
  const tickets = new Map<string, PreviewTicket>();
  const streamKey = crypto.randomBytes(24).toString('hex');

const MAX_TICKETS = 2048;

  const pruneTickets = () => {
    const now = Date.now();
    for (const [k, t] of tickets.entries()) {
      if (t.expiresAt <= now) tickets.delete(k);
    }
    while (tickets.size > MAX_TICKETS) {
      const oldestKey = tickets.keys().next().value;
      if (!oldestKey) break;
      tickets.delete(oldestKey);
    }
  };

  const buildStreamToken = (cacheId: string, allowDownload: boolean): string => {
    const dl = allowDownload ? '1' : '0';
    const exp = Math.floor(Date.now() / 1000) + 3600;
    const key = readPreviewConfig().signSecret || streamKey;
    const sig = signHmacHex(key, `stream|${cacheId}|${dl}|${exp}`).slice(0, 32);
    return `${dl}.${exp}.${sig}`;
  };

  const verifyStreamToken = (
    cacheId: string,
    st?: string,
  ): { valid: boolean; allowDownload: boolean } => {
    if (!st) return { valid: false, allowDownload: false };
    const parts = st.split('.');
    if (parts.length !== 3) return { valid: false, allowDownload: false };
    const [dl, expStr, sig] = parts;
    const exp = Number(expStr);
    if (!Number.isFinite(exp) || Date.now() / 1000 > exp) {
      return { valid: false, allowDownload: false };
    }
    const key = readPreviewConfig().signSecret || streamKey;
    const expected = signHmacHex(key, `stream|${cacheId}|${dl}|${expStr}`).slice(0, 32);
    if (!safeEqualHex(sig, expected)) return { valid: false, allowDownload: false };
    return { valid: true, allowDownload: dl === '1' };
  };

  const totalCacheBytes = () => {
    let sum = 0;
    for (const entry of cache.values()) {
      sum += entry.rawBuffer.byteLength;
      for (const m of entry.mediaAssets.values()) sum += m.buffer.byteLength;
    }
    return sum;
  };

  const pruneCache = () => {
    const cfg = readPreviewConfig();
    const now = Date.now();
    for (const [k, entry] of cache.entries()) {
      if (entry.expiresAt <= now) cache.delete(k);
    }
    while (cache.size > cfg.maxCacheItems || totalCacheBytes() > cfg.maxCacheBytes) {
      let oldestKey: string | null = null;
      let oldestTs = Infinity;
      for (const [k, entry] of cache.entries()) {
        if (entry.lastAccessAt < oldestTs) {
          oldestTs = entry.lastAccessAt;
          oldestKey = k;
        }
      }
      if (!oldestKey) break;
      cache.delete(oldestKey);
    }
  };

  setInterval(pruneCache, 60_000).unref();

  async function resolveAndCachePreview(params: {
    rawUrl: string;
    fileNameHint?: string;
    customHeaders?: Record<string, string>;
    refresh?: boolean;
    sign?: string;
    exp?: string;
    watermarkRaw?: string;
    downloadRaw?: string;
    skipSignatureCheck?: boolean;
  }): Promise<{ entry: PreviewCacheEntry; cached: boolean; elapsedMs: number }> {
    const started = Date.now();
    const cfg = readPreviewConfig();
    const trimmedUrl = params.rawUrl.trim();
    if (!trimmedUrl) {
      throw Object.assign(new Error('请传入需要预览的文件 URL（参数 url 或 urlB64）'), {
        statusCode: 400,
      });
    }

    let parsedUrl: URL;
    try {
      parsedUrl = new URL(trimmedUrl);
    } catch {
      throw Object.assign(new Error('传入的文件 URL 格式无效，仅支持完整的 http:// 或 https:// 地址'), {
        statusCode: 400,
      });
    }

    if (parsedUrl.protocol !== 'http:' && parsedUrl.protocol !== 'https:') {
      throw Object.assign(new Error('仅支持 http:// 或 https:// 协议的文件地址'), {
        statusCode: 400,
      });
    }

    if (!isAllowedHost(parsedUrl.hostname, cfg.allowedHosts)) {
      throw Object.assign(new Error(`目标域名「${parsedUrl.hostname}」不在预览允许白名单内`), {
        statusCode: 403,
      });
    }

    if (!params.skipSignatureCheck) {
      verifyOptionalSignature(cfg.signSecret, {
        targetUrl: trimmedUrl,
        sign: params.sign,
        exp: params.exp,
        watermark: params.watermarkRaw ?? '',
        download: params.downloadRaw ?? '1',
        name: params.fileNameHint ?? '',
      });
    }

    const headersSig = params.customHeaders
      ? Object.entries(params.customHeaders)
          .sort(([a], [b]) => a.localeCompare(b))
          .map(([k, v]) => `${k.toLowerCase()}:${v}`)
          .join('\n')
      : '';
    const cacheId = crypto
      .createHash('sha256')
      .update(`${trimmedUrl}|${params.fileNameHint ?? ''}|${headersSig}`)
      .digest('hex')
      .slice(0, 32);

    const now = Date.now();
    const existing = cache.get(cacheId);
    if (!params.refresh && existing && existing.expiresAt > now) {
      existing.lastAccessAt = now;
      return { entry: existing, cached: true, elapsedMs: Date.now() - started };
    }

    // Deduplicate concurrent requests for the exact same file URL
    let pending = !params.refresh ? inFlight.get(cacheId) : undefined;
    if (!pending) {
      pending = (async (): Promise<PreviewCacheEntry> => {
        const controller = new AbortController();
        const timer = setTimeout(() => controller.abort(), cfg.timeoutMs);

        let res: Response;
        let rawBuffer: Buffer;
        try {
          try {
            const reqHeaders: Record<string, string> = {
              'User-Agent': 'OnlineEditOffice-Preview/0.3',
              ...(params.customHeaders ?? {}),
            };
            res = await fetch(parsedUrl.toString(), {
              method: 'GET',
              headers: reqHeaders,
              redirect: 'follow',
              signal: controller.signal,
            });
          } catch (err: any) {
            if (err?.name === 'AbortError') {
              throw Object.assign(
                new Error(`拉取远程文件超时（>${Math.round(cfg.timeoutMs / 1000)}秒），请检查内网连通性`),
                { statusCode: 504 },
              );
            }
            throw Object.assign(
              new Error(`无法访问目标文件地址：${err?.message || '网络连接失败'}`),
              { statusCode: 502 },
            );
          }

          if (!res.ok) {
            throw Object.assign(
              new Error(`远程文件服务器返回异常状态码 HTTP ${res.status}`),
              { statusCode: res.status === 404 ? 404 : 502 },
            );
          }

          const contentLengthHeader = Number(res.headers.get('content-length') ?? '0');
          if (Number.isFinite(contentLengthHeader) && contentLengthHeader > cfg.maxFileBytes) {
            throw Object.assign(
              new Error(`文件体积超过预览上限（最大支持 ${Math.round(cfg.maxFileBytes / 1024 / 1024)} MB）`),
              { statusCode: 413 },
            );
          }

          // Stream read with hard byte cap AND active timeout across full transfer
          const chunks: Uint8Array[] = [];
          let receivedBytes = 0;
          const reader = res.body?.getReader();
          if (reader) {
            try {
              while (true) {
                const { done, value } = await reader.read();
                if (done) break;
                if (value) {
                  receivedBytes += value.byteLength;
                  if (receivedBytes > cfg.maxFileBytes) {
                    await reader.cancel().catch(() => {});
                    throw Object.assign(
                      new Error(`文件体积超过预览上限（最大支持 ${Math.round(cfg.maxFileBytes / 1024 / 1024)} MB）`),
                      { statusCode: 413 },
                    );
                  }
                  chunks.push(value);
                }
              }
            } catch (err: any) {
              if (err?.name === 'AbortError') {
                throw Object.assign(
                  new Error(`拉取远程文件流超时（>${Math.round(cfg.timeoutMs / 1000)}秒）`),
                  { statusCode: 504 },
                );
              }
              throw err;
            }
          } else {
            const ab = await res.arrayBuffer();
            if (ab.byteLength > cfg.maxFileBytes) {
              throw Object.assign(
                new Error(`文件体积超过预览上限（最大支持 ${Math.round(cfg.maxFileBytes / 1024 / 1024)} MB）`),
                { statusCode: 413 },
              );
            }
            chunks.push(new Uint8Array(ab));
          }

          rawBuffer = Buffer.concat(chunks);
        } finally {
          clearTimeout(timer);
        }
        if (rawBuffer.byteLength === 0) {
          throw Object.assign(new Error('远程文件为空（0 字节），无法预览'), { statusCode: 400 });
        }

        // Smart filename & format detection cascade:
        // 1. explicit name hint -> 2. Content-Disposition -> 3. URL path -> 4. Content-Type -> 5. magic bytes
        const cdName = parseContentDispositionFileName(res.headers.get('content-disposition'));
        const urlName = extractUrlPathFileName(parsedUrl);
        let fileName = (params.fileNameHint || cdName || urlName || '未命名预览文件').trim();
        let ext = getFileExtension(fileName);

        const rawMime = (res.headers.get('content-type') ?? '').split(';')[0].trim().toLowerCase();
        const knownOfficeExts = [
          '.docx', '.docm', '.dotx', '.dotm',
          '.xlsx', '.xlsm', '.xltx', '.xltm',
          '.pptx', '.pptm', '.potx', '.potm',
          '.pdf', '.csv', '.tsv', '.md', '.markdown', '.txt', '.html', '.htm',
        ];
        if (!ext || (!IMAGE_EXT_MIME[ext] && !TEXT_FALLBACK_EXTS.has(ext) && !knownOfficeExts.includes(ext))) {
          const sniffed = await sniffExtensionFromBuffer(rawBuffer);
          if (sniffed) {
            ext = sniffed;
          } else if (MIME_TO_EXT[rawMime]) {
            ext = MIME_TO_EXT[rawMime];
          }
          if (ext && !fileName.toLowerCase().endsWith(ext)) {
            fileName = `${fileName}${ext}`;
          }
        } else if (ext === '.pdf' || ext === '.docx' || ext === '.xlsx' || ext === '.pptx') {
          // Verify actual buffer magic bytes when remote servers mislabel URLs (e.g. HTML error page saved as .pdf)
          const sniffed = await sniffExtensionFromBuffer(rawBuffer);
          if (sniffed && IMAGE_EXT_MIME[sniffed]) {
            ext = sniffed;
          }
        }

        // Treat code/config/log text files cleanly as plain text document preview
        const effectiveFileName = TEXT_FALLBACK_EXTS.has(ext) ? `${stripFileExtension(fileName)}.txt` : fileName;

        const mediaAssets = new Map<string, CachedMediaAsset>();
        const ts = Date.now();

        // Branch 1: Native Image Preview
        if (IMAGE_EXT_MIME[ext]) {
          const entry: PreviewCacheEntry = {
            cacheId,
            sourceUrl: trimmedUrl,
            previewType: 'image',
            fileName,
            extension: ext,
            mimeType: IMAGE_EXT_MIME[ext],
            byteSize: rawBuffer.byteLength,
            summary: `图片预览（${(rawBuffer.byteLength / 1024).toFixed(1)} KB）`,
            rawBuffer,
            mediaAssets,
            createdAt: ts,
            lastAccessAt: ts,
            expiresAt: ts + cfg.cacheTtlMs,
          };
          cache.set(cacheId, entry);
          pruneCache();
          return entry;
        }

        // Branch 2: Office & PDF via existing pure-permissive high-fidelity parser!
        const docType = detectDocTypeFromFileName(effectiveFileName);

        if (docType === 'pdf') {
          const head = rawBuffer.subarray(0, 1024).toString('latin1');
          if (!head.includes('%PDF-')) {
            throw Object.assign(new Error('远程文件不是有效的 PDF 文档'), { statusCode: 400 });
          }
          const entry: PreviewCacheEntry = {
            cacheId,
            sourceUrl: trimmedUrl,
            previewType: 'pdf',
            fileName,
            extension: '.pdf',
            mimeType: 'application/pdf',
            byteSize: rawBuffer.byteLength,
            summary: `PDF 高清流式预览（${(rawBuffer.byteLength / 1024).toFixed(1)} KB）`,
            rawBuffer,
            mediaAssets,
            createdAt: ts,
            lastAccessAt: ts,
            expiresAt: ts + cfg.cacheTtlMs,
          };
          cache.set(cacheId, entry);
          pruneCache();
          return entry;
        }

        // Branch 3: Word (.docx/.md/.txt/.html) / Excel (.xlsx/.csv/.tsv) / PPT (.pptx) -> Y.Doc V2 state
        const ydoc = new Y.Doc();
        const stats = await populateYDocFromUploadedFile({
          ydoc,
          docId: `preview-${cacheId}`,
          docType,
          title: stripFileExtension(fileName) || fileName,
          fileName: effectiveFileName,
          fileBuffer: rawBuffer,
          storeMediaAsset: async ({ buffer, mimeType }) => {
            const sha256 = crypto.createHash('sha256').update(buffer).digest('hex');
            const assetId = sha256.slice(0, 20);
            mediaAssets.set(assetId, { buffer, mimeType });
            return {
              id: assetId,
              sha256,
              objectKey: `preview/${cacheId}/${assetId}`,
              byteSize: buffer.length,
              mimeType,
              url: `/api/preview/asset/${cacheId}/${assetId}`,
            };
          },
        });

        const yjsV2 = Y.encodeStateAsUpdateV2(ydoc);
        const entry: PreviewCacheEntry = {
          cacheId,
          sourceUrl: trimmedUrl,
          previewType: docType,
          fileName,
          extension: ext || stats.extension,
          mimeType: rawMime || 'application/octet-stream',
          byteSize: rawBuffer.byteLength,
          summary: stats.summary,
          warnings: stats.warnings,
          rawBuffer,
          yjsUpdateV2Base64: Buffer.from(yjsV2).toString('base64'),
          mediaAssets,
          createdAt: ts,
          lastAccessAt: ts,
          expiresAt: ts + cfg.cacheTtlMs,
        };
        cache.set(cacheId, entry);
        pruneCache();
        return entry;
      })();

      inFlight.set(cacheId, pending);
      void pending.then(
        () => { inFlight.delete(cacheId); },
        () => { inFlight.delete(cacheId); },
      );
    }

    const entry = await pending;
    return { entry, cached: false, elapsedMs: Date.now() - started };
  }

  function formatPreviewResponse(
    entry: PreviewCacheEntry,
    cached: boolean,
    elapsedMs: number,
    policy?: {
      watermark?: string;
      watermarkLocked?: boolean;
      trustedWatermark?: boolean;
      allowDownload?: boolean;
      allowPrint?: boolean;
      showToolbar?: boolean;
      theme?: 'light' | 'dark';
    },
  ) {
    const cfg = readPreviewConfig();
    const allowDownload = policy?.allowDownload ?? true;
    const allowPrint = policy?.allowPrint ?? allowDownload;
    const watermarkLocked = Boolean(policy?.watermarkLocked || (cfg.lockWatermark && cfg.defaultWatermark));
    const effectiveWatermark =
      cfg.lockWatermark && cfg.defaultWatermark && !policy?.trustedWatermark
        ? cfg.defaultWatermark
        : (policy?.watermark?.trim() || cfg.defaultWatermark || '');
    const st = buildStreamToken(entry.cacheId, allowDownload);
    return {
      ok: true,
      cacheId: entry.cacheId,
      previewType: entry.previewType,
      fileName: entry.fileName,
      extension: entry.extension,
      mimeType: entry.mimeType,
      byteSize: entry.byteSize,
      summary: entry.summary,
      ...(entry.warnings && entry.warnings.length > 0 ? { warnings: entry.warnings } : {}),
      cached,
      elapsedMs,
      fileStreamUrl: `/api/preview/file/${entry.cacheId}?st=${encodeURIComponent(st)}`,
      watermark: effectiveWatermark,
      watermarkLocked,
      allowDownload,
      allowPrint,
      ...(policy?.showToolbar !== undefined ? { showToolbar: policy.showToolbar } : {}),
      ...(policy?.theme ? { theme: policy.theme } : {}),
      ...(entry.yjsUpdateV2Base64 ? { yjsUpdateV2Base64: entry.yjsUpdateV2Base64 } : {}),
    };
  }

  app.get('/api/preview/health', async () => {
    pruneCache();
    return {
      status: 'ok',
      module: 'online-office-preview',
      cachedEntries: cache.size,
      cachedBytes: totalCacheBytes(),
      supportedFormats: [
        '.docx',
        '.md',
        '.txt',
        '.html',
        '.xlsx',
        '.xlsm',
        '.csv',
        '.tsv',
        '.pptx',
        '.pdf',
        '.png',
        '.jpg',
        '.webp',
        '.gif',
        '.bmp',
        '.svg',
      ],
    };
  });

  // Issue an opaque short-lived preview ticket (hides source URL & locks watermark/download/print)
  app.post<{
    Body: {
      url?: string;
      name?: string;
      watermark?: string;
      download?: boolean;
      print?: boolean;
      toolbar?: boolean;
      theme?: 'light' | 'dark';
      ttlSec?: number;
      headers?: Record<string, string>;
    };
  }>('/api/preview/ticket', async (req) => {
    const cfg = readPreviewConfig();
    if (cfg.signSecret) {
      const authHeader = String(req.headers.authorization ?? '');
      const bearer = authHeader.toLowerCase().startsWith('bearer ') ? authHeader.slice(7).trim() : '';
      const provided = String(req.headers['x-preview-secret'] ?? bearer).trim();
      if (!provided || !safeEqualHex(provided, cfg.signSecret)) {
        throw Object.assign(new Error('缺少或无效的预览服务密钥（x-preview-secret / Authorization）'), {
          statusCode: 403,
        });
      }
    }
    const targetUrl = String(req.body?.url ?? '').trim();
    if (!targetUrl) {
      throw Object.assign(new Error('请提供要预览的文件 url'), { statusCode: 400 });
    }
    let parsed: URL;
    try {
      parsed = new URL(targetUrl);
    } catch {
      throw Object.assign(new Error('url 格式无效'), { statusCode: 400 });
    }
    if (parsed.protocol !== 'http:' && parsed.protocol !== 'https:') {
      throw Object.assign(new Error('仅支持 http:// 或 https:// 文件地址'), { statusCode: 400 });
    }
    if (!isAllowedHost(parsed.hostname, cfg.allowedHosts)) {
      throw Object.assign(new Error(`目标域名「${parsed.hostname}」不在预览白名单内`), { statusCode: 403 });
    }
    pruneTickets();
    const ttlSec = Math.min(86_400, Math.max(30, Number(req.body?.ttlSec ?? 300) || 300));
    const id = crypto.randomBytes(18).toString('base64url');
    const expiresAt = Date.now() + ttlSec * 1000;
    const allowDownload = req.body?.download !== false;
    const allowPrint = req.body?.print !== undefined ? Boolean(req.body.print) : allowDownload;
    tickets.set(id, {
      id,
      url: targetUrl,
      name: req.body?.name?.trim() || undefined,
      watermark: (req.body?.watermark ?? '').trim(),
      allowDownload,
      allowPrint,
      showToolbar: req.body?.toolbar !== undefined ? Boolean(req.body.toolbar) : undefined,
      theme: req.body?.theme === 'dark' || req.body?.theme === 'light' ? req.body.theme : undefined,
      headers: req.body?.headers,
      expiresAt,
    });
    return {
      ok: true,
      ticket: id,
      previewPath: `/preview?ticket=${id}`,
      expiresAt,
      ttlSec,
    };
  });

  app.get<{
    Querystring: {
      ticket?: string;
      url?: string;
      urlB64?: string;
      name?: string;
      watermark?: string;
      download?: string;
      print?: string;
      refresh?: string;
      sign?: string;
      exp?: string;
    };
  }>('/api/preview/resolve', async (req) => {
    const ticketId = (req.query.ticket ?? '').trim();
    if (ticketId) {
      pruneTickets();
      const ticket = tickets.get(ticketId);
      if (!ticket || ticket.expiresAt <= Date.now()) {
        throw Object.assign(new Error('预览票据无效或已过期，请从业务系统重新打开'), { statusCode: 403 });
      }
      const { entry, cached, elapsedMs } = await resolveAndCachePreview({
        rawUrl: ticket.url,
        fileNameHint: ticket.name,
        customHeaders: ticket.headers,
        refresh: req.query.refresh === '1' || req.query.refresh === 'true',
        skipSignatureCheck: true,
      });
      return formatPreviewResponse(entry, cached, elapsedMs, {
        watermark: ticket.watermark,
        watermarkLocked: true,
        trustedWatermark: Boolean(readPreviewConfig().signSecret),
        allowDownload: ticket.allowDownload,
        allowPrint: ticket.allowPrint,
        showToolbar: ticket.showToolbar,
        theme: ticket.theme,
      });
    }

    const rawUrl = req.query.urlB64
      ? decodeBase64Url(req.query.urlB64)
      : (req.query.url ?? '');
    const downloadRaw = req.query.download ?? '1';
    const allowDownload = downloadRaw !== '0' && downloadRaw !== 'false';
    const allowPrint =
      req.query.print !== undefined
        ? req.query.print !== '0' && req.query.print !== 'false'
        : allowDownload;
    const { entry, cached, elapsedMs } = await resolveAndCachePreview({
      rawUrl,
      fileNameHint: req.query.name,
      refresh: req.query.refresh === '1' || req.query.refresh === 'true',
      sign: req.query.sign,
      exp: req.query.exp,
      watermarkRaw: req.query.watermark ?? '',
      downloadRaw,
    });
    const cfg = readPreviewConfig();
    return formatPreviewResponse(entry, cached, elapsedMs, {
      watermark: req.query.watermark ?? '',
      watermarkLocked: Boolean(cfg.signSecret),
      allowDownload,
      allowPrint,
    });
  });

  app.post<{
    Body: {
      url?: string;
      urlB64?: string;
      name?: string;
      headers?: Record<string, string>;
      refresh?: boolean;
      sign?: string;
      exp?: string;
    };
  }>('/api/preview/resolve', async (req) => {
    const rawUrl = req.body?.urlB64
      ? decodeBase64Url(req.body.urlB64)
      : (req.body?.url ?? '');
    const bodyAny = req.body as Record<string, unknown> | undefined;
    const wm = typeof bodyAny?.watermark === 'string' ? bodyAny.watermark : '';
    const dlRaw = bodyAny?.download === false || bodyAny?.download === '0' ? '0' : '1';
    const { entry, cached, elapsedMs } = await resolveAndCachePreview({
      rawUrl,
      fileNameHint: req.body?.name,
      customHeaders: req.body?.headers,
      refresh: Boolean(req.body?.refresh),
      sign: req.body?.sign,
      exp: req.body?.exp,
      watermarkRaw: wm,
      downloadRaw: dlRaw,
    });
    return formatPreviewResponse(entry, cached, elapsedMs, {
      watermark: wm,
      watermarkLocked: Boolean(readPreviewConfig().signSecret),
      allowDownload: dlRaw === '1',
    });
  });

  // Stream cached original file (supports HTTP 206 Range for PDF.js + download lock enforcement)
  app.get<{
    Params: { cacheId: string };
    Querystring: { download?: string; st?: string };
  }>('/api/preview/file/:cacheId', async (req, reply) => {
    const cfg = readPreviewConfig();
    const wantsDownload = req.query.download === '1' || req.query.download === 'true';
    const tokenInfo = verifyStreamToken(req.params.cacheId, req.query.st);

    if (cfg.signSecret && !tokenInfo.valid) {
      throw Object.assign(new Error('缺少或无效的文件流凭证'), { statusCode: 403 });
    }
    if (req.query.st !== undefined && !tokenInfo.valid) {
      throw Object.assign(new Error('预览流凭证无效或已过期'), { statusCode: 403 });
    }
    if (wantsDownload && req.query.st !== undefined && !tokenInfo.allowDownload) {
      throw Object.assign(new Error('当前预览链接禁止下载原文件'), { statusCode: 403 });
    }

    const entry = cache.get(req.params.cacheId);
    if (!entry || entry.expiresAt <= Date.now()) {
      throw Object.assign(new Error('预览缓存已过期，请刷新页面重新加载'), { statusCode: 404 });
    }

    // Prevent download-lock bypass by omitting ?download=1 on Office docs (which render via Y.Doc, not raw stream)
    if (
      tokenInfo.valid &&
      !tokenInfo.allowDownload &&
      entry.previewType !== 'pdf' &&
      entry.previewType !== 'image'
    ) {
      throw Object.assign(new Error('当前预览链接禁止直接拉取原始 Office 文件'), { statusCode: 403 });
    }

    entry.lastAccessAt = Date.now();
    const buf = entry.rawBuffer;
    const total = buf.byteLength;

    const effectiveMime = entry.mimeType || 'application/octet-stream';
    const isActiveContent =
      effectiveMime.includes('svg') ||
      effectiveMime.includes('html') ||
      entry.extension === '.svg' ||
      entry.extension === '.html' ||
      entry.extension === '.htm';

    const etag = `"${entry.cacheId}-${total}-${entry.createdAt}"`;
    reply.header('Content-Type', effectiveMime);
    reply.header('X-Content-Type-Options', 'nosniff');
    reply.header('Accept-Ranges', 'bytes');
    reply.header(
      'Access-Control-Expose-Headers',
      'Accept-Ranges, Content-Range, Content-Length, ETag',
    );
    reply.header('ETag', etag);
    reply.header('Cache-Control', 'private, max-age=1800');
    reply.header(
      'Content-Security-Policy',
      isActiveContent ? "default-src 'none'; sandbox; frame-ancestors *" : 'frame-ancestors *',
    );

    if (wantsDownload) {
      reply.header(
        'Content-Disposition',
        `attachment; filename*=UTF-8''${encodeURIComponent(entry.fileName)}`,
      );
    } else {
      reply.header(
        'Content-Disposition',
        `inline; filename*=UTF-8''${encodeURIComponent(entry.fileName)}`,
      );
    }

    const range = req.headers.range;
    if (range) {
      const m = range.match(/^bytes=(\d*)-(\d*)$/);
      if (!m || (!m[1] && !m[2])) {
        reply.code(416).header('Content-Range', `bytes */${total}`);
        return reply.send('');
      }
      let start: number;
      let end: number;
      if (!m[1]) {
        const suffix = Number(m[2]);
        start = Math.max(0, total - suffix);
        end = total - 1;
      } else {
        start = Number(m[1]);
        end = m[2] ? Math.min(Number(m[2]), total - 1) : total - 1;
      }
      if (!Number.isFinite(start) || !Number.isFinite(end) || start < 0 || start >= total || start > end) {
        reply.code(416).header('Content-Range', `bytes */${total}`);
        return reply.send('');
      }
      const chunk = buf.subarray(start, end + 1);
      reply
        .code(206)
        .header('Content-Range', `bytes ${start}-${end}/${total}`)
        .header('Content-Length', chunk.byteLength);
      return reply.send(chunk);
    }

    reply.header('Content-Length', total);
    return reply.send(buf);
  });

  // Serve extracted embedded media images from .docx / .pptx preview cache
  app.get<{
    Params: { cacheId: string; assetId: string };
  }>('/api/preview/asset/:cacheId/:assetId', async (req, reply) => {
    const entry = cache.get(req.params.cacheId);
    if (!entry || entry.expiresAt <= Date.now()) {
      throw Object.assign(new Error('预览图片缓存已过期'), { statusCode: 404 });
    }
    entry.lastAccessAt = Date.now();
    const asset = entry.mediaAssets.get(req.params.assetId);
    if (!asset) {
      throw Object.assign(new Error('图片资源不存在'), { statusCode: 404 });
    }
    reply
      .header('Content-Type', asset.mimeType)
      .header('X-Content-Type-Options', 'nosniff')
      .header(
        'Content-Security-Policy',
        asset.mimeType.includes('svg') ? "default-src 'none'; sandbox" : "default-src 'none'",
      )
      .header('Cache-Control', 'public, max-age=3600, immutable')
      .header('Content-Length', asset.buffer.byteLength);
    return reply.send(asset.buffer);
  });
}
