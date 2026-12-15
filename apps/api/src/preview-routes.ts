import crypto from 'node:crypto';
import type { FastifyInstance } from 'fastify';
import JSZip from 'jszip';
import * as Y from 'yjs';
import type { DocType } from '@online-office/shared-schema';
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
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': '.xlsx',
  'application/vnd.openxmlformats-officedocument.presentationml.presentation': '.pptx',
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
  return {
    maxFileBytes: maxFileMb * 1024 * 1024,
    timeoutMs,
    cacheTtlMs,
    maxCacheItems,
    maxCacheBytes,
    allowedHosts,
    signSecret,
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

function verifyOptionalSignature(
  secret: string,
  targetUrl: string,
  sign?: string,
  exp?: string,
): void {
  if (!secret) return;
  if (!sign) {
    throw Object.assign(new Error('缺少预览签名参数 sign'), { statusCode: 403 });
  }
  if (exp) {
    const expSec = Number(exp);
    if (!Number.isFinite(expSec) || Date.now() / 1000 > expSec) {
      throw Object.assign(new Error('预览链接签名已过期'), { statusCode: 403 });
    }
  }
  const payload = exp ? `${targetUrl}|${exp}` : targetUrl;
  const expected = crypto.createHmac('sha256', secret).update(payload).digest('hex');
  const actualBuf = Buffer.from(sign, 'utf8');
  const expectedBuf = Buffer.from(expected, 'utf8');
  if (actualBuf.length !== expectedBuf.length || !crypto.timingSafeEqual(actualBuf, expectedBuf)) {
    throw Object.assign(new Error('预览链接签名校验失败'), { statusCode: 403 });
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

    verifyOptionalSignature(cfg.signSecret, trimmedUrl, params.sign, params.exp);

    const cacheId = crypto
      .createHash('sha256')
      .update(`${trimmedUrl}|${params.fileNameHint ?? ''}`)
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
        try {
          const reqHeaders: Record<string, string> = {
            'User-Agent': 'OnlineEditOffice-Preview/0.2',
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
        } finally {
          clearTimeout(timer);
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

        // Stream read with hard byte cap (guards against missing Content-Length)
        const chunks: Uint8Array[] = [];
        let receivedBytes = 0;
        const reader = res.body?.getReader();
        if (reader) {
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

        const rawBuffer = Buffer.concat(chunks);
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
        if (!ext || (!IMAGE_EXT_MIME[ext] && !TEXT_FALLBACK_EXTS.has(ext) && !['.docx', '.xlsx', '.pptx', '.pdf', '.csv', '.tsv', '.md', '.markdown', '.txt', '.html', '.htm'].includes(ext))) {
          const sniffed = await sniffExtensionFromBuffer(rawBuffer);
          if (sniffed) {
            ext = sniffed;
          } else if (MIME_TO_EXT[rawMime]) {
            ext = MIME_TO_EXT[rawMime];
          }
          if (ext && !fileName.toLowerCase().endsWith(ext)) {
            fileName = `${fileName}${ext}`;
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
  ) {
    return {
      ok: true,
      cacheId: entry.cacheId,
      previewType: entry.previewType,
      fileName: entry.fileName,
      extension: entry.extension,
      mimeType: entry.mimeType,
      byteSize: entry.byteSize,
      summary: entry.summary,
      cached,
      elapsedMs,
      fileStreamUrl: `/api/preview/file/${entry.cacheId}`,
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
        '.csv',
        '.tsv',
        '.pptx',
        '.pdf',
        '.png',
        '.jpg',
        '.webp',
        '.gif',
        '.svg',
      ],
    };
  });

  app.get<{
    Querystring: {
      url?: string;
      urlB64?: string;
      name?: string;
      refresh?: string;
      sign?: string;
      exp?: string;
    };
  }>('/api/preview/resolve', async (req) => {
    const rawUrl = req.query.urlB64
      ? decodeBase64Url(req.query.urlB64)
      : (req.query.url ?? '');
    const { entry, cached, elapsedMs } = await resolveAndCachePreview({
      rawUrl,
      fileNameHint: req.query.name,
      refresh: req.query.refresh === '1' || req.query.refresh === 'true',
      sign: req.query.sign,
      exp: req.query.exp,
    });
    return formatPreviewResponse(entry, cached, elapsedMs);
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
    const { entry, cached, elapsedMs } = await resolveAndCachePreview({
      rawUrl,
      fileNameHint: req.body?.name,
      customHeaders: req.body?.headers,
      refresh: Boolean(req.body?.refresh),
      sign: req.body?.sign,
      exp: req.body?.exp,
    });
    return formatPreviewResponse(entry, cached, elapsedMs);
  });

  // Stream cached original file (supports HTTP 206 Range for PDF.js + optional download=1)
  app.get<{
    Params: { cacheId: string };
    Querystring: { download?: string };
  }>('/api/preview/file/:cacheId', async (req, reply) => {
    const entry = cache.get(req.params.cacheId);
    if (!entry || entry.expiresAt <= Date.now()) {
      throw Object.assign(new Error('预览缓存已过期，请刷新页面重新加载'), { statusCode: 404 });
    }
    entry.lastAccessAt = Date.now();
    const buf = entry.rawBuffer;
    const total = buf.byteLength;

    reply.header('Content-Type', entry.mimeType || 'application/octet-stream');
    reply.header('Accept-Ranges', 'bytes');
    reply.header('Cache-Control', 'private, max-age=1800');
    reply.header('Content-Security-Policy', 'frame-ancestors *');

    if (req.query.download === '1' || req.query.download === 'true') {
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
      const m = range.match(/bytes=(\d+)-(\d*)/);
      if (m) {
        const start = Number(m[1]);
        const end = m[2] ? Math.min(Number(m[2]), total - 1) : total - 1;
        if (start >= 0 && start < total && start <= end) {
          const chunk = buf.subarray(start, end + 1);
          reply
            .code(206)
            .header('Content-Range', `bytes ${start}-${end}/${total}`)
            .header('Content-Length', chunk.byteLength);
          return reply.send(chunk);
        }
      }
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
      .header('Cache-Control', 'public, max-age=3600, immutable')
      .header('Content-Length', asset.buffer.byteLength);
    return reply.send(asset.buffer);
  });
}
