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

/**
 * Zero-dependency native Node zlib (Brotli / Gzip) response compression hook
 * for Fastify API & standalone preview JSON payloads (>= 2KB).
 */
export function registerHttpCompression(app: FastifyInstance): void {
  app.addHook('onSend', async (req, reply, payload) => {
    if (payload === null || payload === undefined) return payload;
    if (reply.getHeader('content-encoding')) return payload;
    if (!isCompressibleContentType(reply.getHeader('content-type'))) return payload;

    const acceptEncoding = String(req.headers['accept-encoding'] ?? '').toLowerCase();
    const useBrotli = acceptEncoding.includes('br');
    const useGzip = !useBrotli && acceptEncoding.includes('gzip');
    if (!useBrotli && !useGzip) return payload;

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
