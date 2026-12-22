import * as Y from 'yjs';
import { config } from './config.js';
import type { CollabStorage } from './storage.js';

interface RoomWalBuffer {
  docId: string;
  docEpoch: number;
  ydoc: Y.Doc;
  pendingUpdatesV2: Uint8Array[];
  pendingBytes: number;
  actorIds: Set<string>;
  dirtySinceSnapshot: boolean;
  retryAttempt: number;
  flushTimer: ReturnType<typeof setTimeout> | null;
  retryTimer: ReturnType<typeof setTimeout> | null;
  idleCompactTimer: ReturnType<typeof setTimeout> | null;
  flushing: Promise<void>;
}

/**
 * Extracts per-client durable clocks (`clientId -> max(clock + len)`) from a merged Yjs V2 update
 * so clients only show "Saved" once their own local clock has actually committed to PostgreSQL WAL.
 */
export function extractPersistedClocksFromV2(
  mergedV2: Uint8Array,
  ydoc: Y.Doc,
): Record<string, number> {
  const clocks: Record<string, number> = {};
  try {
    const decoded = Y.decodeUpdateV2(mergedV2);
    for (const struct of decoded.structs) {
      const clientKey = String(struct.id.client);
      const nextClock = struct.id.clock + struct.length;
      if ((clocks[clientKey] ?? 0) < nextClock) {
        clocks[clientKey] = nextClock;
      }
    }
    // Also include current state vector clocks for clients that sent delete-only updates
    // so delete-only edits still receive honest persistence acknowledgements.
    if (decoded.ds.clients.size > 0) {
      const sv = Y.decodeStateVector(Y.encodeStateVector(ydoc));
      for (const [clientId, clock] of sv.entries()) {
        const key = String(clientId);
        if ((clocks[key] ?? 0) < clock) {
          clocks[key] = clock;
        }
      }
    }
  } catch {
    // Fallback to current Y.Doc state vector if decode fails
    const sv = Y.decodeStateVector(Y.encodeStateVector(ydoc));
    for (const [clientId, clock] of sv.entries()) {
      clocks[String(clientId)] = clock;
    }
  }
  return clocks;
}

/**
 * Manages two-tier durability per active collaboration room:
 * - L1: Micro-batched V2 WAL writes (500ms or 32KB) with non-destructive retry on transient PG failure
 * - L2: Threshold or idle automatic snapshot compaction (200 WAL batches / 512KB / 5m idle)
 */
export class WalCompactionManager {
  private readonly buffers = new Map<string, RoomWalBuffer>();

  constructor(
    private readonly storage: CollabStorage,
    private readonly onWalSaved?: (
      docId: string,
      seq: bigint,
      persistedClocks: Record<string, number>,
    ) => void,
    private readonly onWalError?: (docId: string, message: string) => void,
  ) {}

  registerRoom(docId: string, docEpoch: number, ydoc: Y.Doc): void {
    const existing = this.buffers.get(docId);
    if (existing) {
      if (existing.ydoc !== ydoc || existing.docEpoch !== docEpoch) {
        if (existing.flushTimer) clearTimeout(existing.flushTimer);
        if (existing.retryTimer) clearTimeout(existing.retryTimer);
        if (existing.idleCompactTimer) clearTimeout(existing.idleCompactTimer);
        existing.docEpoch = docEpoch;
        existing.ydoc = ydoc;
        existing.pendingUpdatesV2 = [];
        existing.pendingBytes = 0;
        existing.actorIds.clear();
        existing.dirtySinceSnapshot = false;
        existing.retryAttempt = 0;
        existing.flushTimer = null;
        existing.retryTimer = null;
        existing.idleCompactTimer = null;
      }
      return;
    }
    this.buffers.set(docId, {
      docId,
      docEpoch,
      ydoc,
      pendingUpdatesV2: [],
      pendingBytes: 0,
      actorIds: new Set(),
      dirtySinceSnapshot: false,
      retryAttempt: 0,
      flushTimer: null,
      retryTimer: null,
      idleCompactTimer: null,
      flushing: Promise.resolve(),
    });
  }

  enqueueUpdate(
    docId: string,
    docEpoch: number,
    ydoc: Y.Doc,
    updateV1: Uint8Array,
    actorId?: string,
  ): void {
    this.registerRoom(docId, docEpoch, ydoc);
    const buf = this.buffers.get(docId)!;
    const v2 = Y.convertUpdateFormatV1ToV2(updateV1);
    buf.pendingUpdatesV2.push(v2);
    buf.pendingBytes += v2.byteLength;
    buf.dirtySinceSnapshot = true;
    if (actorId) buf.actorIds.add(actorId);

    // Reset idle compaction timer
    if (buf.idleCompactTimer) clearTimeout(buf.idleCompactTimer);
    buf.idleCompactTimer = setTimeout(() => {
      void this.flushAndCompact(docId, 'auto_checkpoint').catch((err) => {
        console.error(`[collab:wal] idle compaction failed for ${docId}:`, err);
      });
    }, config.compactIdleMs);

    if (buf.pendingBytes >= config.walBatchMaxBytes) {
      if (buf.flushTimer) {
        clearTimeout(buf.flushTimer);
        buf.flushTimer = null;
      }
      void this.flushWal(docId).catch(() => {
        // Retry timer & error notification already scheduled inside flushWal
      });
    } else if (!buf.flushTimer && !buf.retryTimer) {
      buf.flushTimer = setTimeout(() => {
        buf.flushTimer = null;
        void this.flushWal(docId).catch(() => {
          // Retry timer & error notification already scheduled inside flushWal
        });
      }, config.walBatchIntervalMs);
    }
  }

  async flushWal(docId: string): Promise<void> {
    const buf = this.buffers.get(docId);
    if (!buf) return;

    let flushError: unknown = null;
    buf.flushing = buf.flushing.then(async () => {
      if (buf.flushTimer) {
        clearTimeout(buf.flushTimer);
        buf.flushTimer = null;
      }
      if (buf.retryTimer) {
        clearTimeout(buf.retryTimer);
        buf.retryTimer = null;
      }
      if (buf.pendingUpdatesV2.length === 0) return;

      // Snapshot the batch WITHOUT discarding it until PG commit succeeds
      const batchCount = buf.pendingUpdatesV2.length;
      const batch = buf.pendingUpdatesV2.slice(0, batchCount);
      const batchBytes = batch.reduce((sum, u) => sum + u.byteLength, 0);
      const actors = Array.from(buf.actorIds);

      const mergedV2 = batch.length === 1 ? batch[0] : Y.mergeUpdatesV2(batch);
      try {
        const result = await this.storage.appendWalBatch(
          buf.docId,
          buf.docEpoch,
          mergedV2,
          actors,
        );

        // Commit succeeded (or epoch was superseded -> discard stale epoch batch)
        buf.pendingUpdatesV2.splice(0, batchCount);
        buf.pendingBytes = Math.max(0, buf.pendingBytes - batchBytes);
        for (const actor of actors) {
          buf.actorIds.delete(actor);
        }
        buf.retryAttempt = 0;

        if (!result) {
          // Document epoch moved or soft-deleted; stop trying to persist stale epoch edits
          buf.pendingUpdatesV2 = [];
          buf.pendingBytes = 0;
          buf.actorIds.clear();
          buf.dirtySinceSnapshot = false;
          return;
        }

        const persistedClocks = extractPersistedClocksFromV2(mergedV2, buf.ydoc);
        this.onWalSaved?.(buf.docId, result.seq, persistedClocks);

        if (
          result.uncompactedCount >= config.compactUpdateThreshold ||
          result.uncompactedBytes >= config.compactByteThreshold
        ) {
          const snap = await this.storage.createCompactedSnapshot({
            docId: buf.docId,
            docEpoch: buf.docEpoch,
            ydoc: buf.ydoc,
            kind: 'auto_checkpoint',
            authorIds: actors,
            forceIfDirty: buf.dirtySinceSnapshot,
          });
          if (snap) {
            buf.dirtySinceSnapshot = false;
          }
        }
      } catch (err) {
        flushError = err;
        buf.retryAttempt += 1;
        const delayMs = Math.min(
          config.walRetryMaxMs,
          config.walRetryBaseMs * 2 ** Math.min(buf.retryAttempt - 1, 5),
        );
        const msg = err instanceof Error ? err.message : String(err);
        console.error(
          `[collab:wal] flush failed for ${docId} (attempt=${buf.retryAttempt}, retry in ${delayMs}ms):`,
          err,
        );
        this.onWalError?.(buf.docId, msg);

        // Retain pendingUpdatesV2 intact and schedule exponential-backoff retry
        if (this.buffers.get(docId) === buf && !buf.retryTimer) {
          buf.retryTimer = setTimeout(() => {
            buf.retryTimer = null;
            void this.flushWal(docId).catch(() => {
              // handled recursively
            });
          }, delayMs);
        }
      }
    });

    await buf.flushing;
    if (flushError) {
      throw flushError;
    }
  }

  async flushAndCompact(
    docId: string,
    kind: 'auto_checkpoint' | 'pre_restore_backup' = 'auto_checkpoint',
    createdBy?: string | null,
  ): Promise<{ snapshotId: string; versionNo: number } | null> {
    const buf = this.buffers.get(docId);
    if (!buf) return null;

    await this.flushWal(docId);
    if (buf.idleCompactTimer) {
      clearTimeout(buf.idleCompactTimer);
      buf.idleCompactTimer = null;
    }

    const snap = await this.storage.createCompactedSnapshot({
      docId: buf.docId,
      docEpoch: buf.docEpoch,
      ydoc: buf.ydoc,
      kind,
      createdBy,
      forceIfDirty: buf.dirtySinceSnapshot,
    });
    if (snap) {
      buf.dirtySinceSnapshot = false;
    }
    return snap ? { snapshotId: snap.snapshotId, versionNo: snap.versionNo } : null;
  }

  async flushAll(): Promise<void> {
    const docIds = Array.from(this.buffers.keys());
    await Promise.allSettled(
      docIds.map((docId) =>
        this.flushAndCompact(docId, 'auto_checkpoint').catch((err) => {
          console.error(`[collab:wal] shutdown flush failed for ${docId}:`, err);
        }),
      ),
    );
  }

  dropRoom(docId: string, expectedYDoc?: Y.Doc): void {
    const buf = this.buffers.get(docId);
    if (!buf) return;
    if (expectedYDoc && buf.ydoc !== expectedYDoc) return;
    if (buf.flushTimer) clearTimeout(buf.flushTimer);
    if (buf.retryTimer) clearTimeout(buf.retryTimer);
    if (buf.idleCompactTimer) clearTimeout(buf.idleCompactTimer);
    this.buffers.delete(docId);
  }
}
