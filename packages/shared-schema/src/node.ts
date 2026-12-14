import crypto from 'node:crypto';
import zlib from 'node:zlib';
import * as Y from 'yjs';

/**
 * Encodes Y.Doc into Yjs V2 binary format compressed with Node 24 native Zstd.
 * Typically achieves 60%-80% total payload savings over uncompressed V1.
 */
export function encodeYDocSnapshotZstd(doc: Y.Doc): {
  compressed: Buffer;
  stateVector: Buffer;
  sha256: string;
  rawByteSize: number;
} {
  const rawV2 = Y.encodeStateAsUpdateV2(doc);
  const compressed = zlib.zstdCompressSync(rawV2);
  const stateVector = Buffer.from(Y.encodeStateVector(doc));
  const sha256 = crypto.createHash('sha256').update(compressed).digest('hex');
  return {
    compressed,
    stateVector,
    sha256,
    rawByteSize: rawV2.byteLength,
  };
}

export function decodeYDocSnapshot(
  payload: Uint8Array | Buffer,
  encoding: string,
): Uint8Array {
  if (encoding === 'yjs-v2-zstd') {
    return new Uint8Array(zlib.zstdDecompressSync(payload));
  }
  return new Uint8Array(payload);
}

export function sha256Hex(data: Uint8Array | Buffer | string): string {
  return crypto.createHash('sha256').update(data).digest('hex');
}
