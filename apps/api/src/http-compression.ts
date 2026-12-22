import { promisify } from 'node:util';
import { brotliCompress, constants as zlibConstants, gzip } from 'node:zlib';
import type { FastifyInstance } from 'fastify';

const gzipAsync = promisify(gzip);
const brotliAsync = promisify(brotliCompress);

const MIN_COMPRESS_BYTES = 2048;

function isCompressibleContentType(contentType: unknown): boolean {
  if (typeof contentType !== 'string') return false;
  const ct = contentType.toLowerCase();
  if (ct.includes('text/event-stream')) return false;
  return (
    ct.includes('application/json') ||
    ct.includes('text/') ||
    ct.includes('application/javascript') ||
    ct.includes('image/svg+xml')
  );
}

function negotiateEncoding(acceptEncodingHeader: string | string[] | undefined): 'br' | 'gzip' | null {
  const raw = Array.isArray(acceptEncodingHeader)
    ? acceptEncodingHeader.join(',')
    : String(acceptEncodingHeader ?? '');
  if (!raw.trim()) return null;

  let brQ: number | null = null;
  let gzipQ: number | null = null;
  let starQ: number | null = null;

  for (const part of raw.split(',')) {
    const segments = part
      .trim()
      .toLowerCase()
      .split(';')
      .map((s) => s.trim())
      .filter(Boolean);
    const token = segments[0];
    if (!token) continue;

    let q = 1;
    for (let i = 1; i < segments.length; i++) {
      const m = segments[i].match(/^q\s*=\s*([0-9.]+)$/);
      if (m) {
        const parsed = Number(m[1]);
        q = Number.isFinite(parsed) ? Math.max(0, Math.min(1, parsed)) : 0;
      }
    }

    if (token === 'br') brQ = q;
    else if (token === 'gzip' || token === 'x-gzip') gzipQ = q;
    else if (token === '*') starQ = q;
  }

  const effBr = brQ !== null ? brQ : (starQ ?? 0);
  const effGzip = gzipQ !== null ? gzipQ : (starQ ?? 0);
  if (effBr <= 0 && effGzip <= 0) return null;
  if (effBr >= effGzip) return effBr > 0 ? 'br' : null;
  return 'gzip';
}

/**
 * Zero-dependency native Node zlib (Brotli / Gzip) response compression hook
 * for Fastify API & standalone preview JSON payloads (>= 2KB).
 */
export function registerHttpCompression(app: FastifyInstance): void {
  app.addHook('onSend', async (req, reply, payload) => {
    if (payload === null || payload === undefined) return payload;
    // Never compress HTTP 206 Partial Content (Range slices) or empty/not-modified responses
    if (
      reply.statusCode === 206 ||
      reply.statusCode === 204 ||
      reply.statusCode === 304 ||
      reply.getHeader('content-range')
    ) {
      return payload;
    }
    if (reply.getHeader('content-encoding')) return payload;
    if (!isCompressibleContentType(reply.getHeader('content-type'))) return payload;

    const chosenEncoding = negotiateEncoding(req.headers['accept-encoding']);
    if (!chosenEncoding) return payload;
    const useBrotli = chosenEncoding === 'br';

    let rawBuffer: Buffer | null = null;
    if (typeof payload === 'string') {
      if (Buffer.byteLength(payload) < MIN_COMPRESS_BYTES) return payload;
      rawBuffer = Buffer.from(payload, 'utf8');
    } else if (Buffer.isBuffer(payload)) {
      if (payload.byteLength < MIN_COMPRESS_BYTES) return payload;
      rawBuffer = payload;
    } else if (payload instanceof Uint8Array) {
      if (payload.byteLength < MIN_COMPRESS_BYTES) return payload;
      rawBuffer = Buffer.from(payload.buffer, payload.byteOffset, payload.byteLength);
    } else {
      return payload;
    }

    try {
      const compressed = useBrotli
        ? await brotliAsync(rawBuffer, {
            params: {
              [zlibConstants.BROTLI_PARAM_QUALITY]: 4,
              [zlibConstants.BROTLI_PARAM_MODE]: zlibConstants.BROTLI_MODE_TEXT,
            },
          })
        : await gzipAsync(rawBuffer, { level: 6 });

      if (compressed.byteLength >= rawBuffer.byteLength) {
        return payload;
      }

      reply.header('Content-Encoding', useBrotli ? 'br' : 'gzip');
      const prevVary = reply.getHeader('vary');
      const varyStr = Array.isArray(prevVary) ? prevVary.join(', ') : String(prevVary ?? '');
      if (!varyStr.toLowerCase().includes('accept-encoding')) {
        reply.header('Vary', varyStr ? `${varyStr}, Accept-Encoding` : 'Accept-Encoding');
      }
      reply.removeHeader('content-length');
      return compressed;
    } catch {
      return payload;
    }
  });
}
