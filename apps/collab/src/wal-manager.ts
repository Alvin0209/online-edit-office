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
  flushTimer: ReturnType<typeof setTimeout> | null;
  idleCompactTimer: ReturnType<typeof setTimeout> | null;
  flushing: Promise<void>;
}

/**
 * Manages two-tier persistence per active collaboration room:
 * - L1: Micro-batched V2 WAL writes (500ms or 32KB) cutting DB IOPS by 90%+ with <1s RPO
 * - L2: Threshold or idle automatic snapshot compaction (200 WAL batches / 512KB / 5m idle)
 */
export class WalCompactionManager {
  private readonly buffers = new Map<string, RoomWalBuffer>();

  constructor(
    private readonly storage: CollabStorage,
    private readonly onWalSaved?: (docId: string, seq: bigint) => void,
  ) {}

  registerRoom(docId: string, docEpoch: number, ydoc: Y.Doc): void {
    const existing = this.buffers.get(docId);
    if (existing) {
      existing.docEpoch = docEpoch;
      existing.ydoc = ydoc;
      return;
    }
    this.buffers.set(docId, {
      docId,
      docEpoch,
      ydoc,
      pendingUpdatesV2: [],
      pendingBytes: 0,
      actorIds: new Set(),
      flushTimer: null,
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
    if (actorId) buf.actorIds.add(actorId);

    // Reset idle compaction timer
    if (buf.idleCompactTimer) clearTimeout(buf.idleCompactTimer);
    buf.idleCompactTimer = setTimeout(() => {
      void this.flushAndCompact(docId, 'auto_checkpoint');
    }, config.compactIdleMs);

    if (buf.pendingBytes >= config.walBatchMaxBytes) {
      if (buf.flushTimer) {
        clearTimeout(buf.flushTimer);
        buf.flushTimer = null;
      }
      void this.flushWal(docId);
    } else if (!buf.flushTimer) {
      buf.flushTimer = setTimeout(() => {
        buf.flushTimer = null;
        void this.flushWal(docId);
      }, config.walBatchIntervalMs);
    }
  }

  async flushWal(docId: string): Promise<void> {
    const buf = this.buffers.get(docId);
    if (!buf) return;

    buf.flushing = buf.flushing.then(async () => {
      if (buf.flushTimer) {
        clearTimeout(buf.flushTimer);
        buf.flushTimer = null;
      }
      if (buf.pendingUpdatesV2.length === 0) return;

      const batch = buf.pendingUpdatesV2.splice(0, buf.pendingUpdatesV2.length);
      buf.pendingBytes = 0;
      const actors = Array.from(buf.actorIds);
      buf.actorIds.clear();

      const mergedV2 = batch.length === 1 ? batch[0] : Y.mergeUpdatesV2(batch);
      try {
        const result = await this.storage.appendWalBatch(
          buf.docId,
          buf.docEpoch,
          mergedV2,
          actors,
        );
        if (result) {
          this.onWalSaved?.(buf.docId, result.seq);
        }
        if (
          result &&
          (result.uncompactedCount >= config.compactUpdateThreshold ||
            result.uncompactedBytes >= config.compactByteThreshold)
        ) {
          await this.storage.createCompactedSnapshot({
            docId: buf.docId,
            docEpoch: buf.docEpoch,
            ydoc: buf.ydoc,
            kind: 'auto_checkpoint',
            authorIds: actors,
          });
        }
      } catch (err) {
        console.error(`[collab:wal] flush failed for ${docId}:`, err);
      }
    });

    await buf.flushing;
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
    });
    return snap ? { snapshotId: snap.snapshotId, versionNo: snap.versionNo } : null;
  }

  dropRoom(docId: string): void {
    const buf = this.buffers.get(docId);
    if (!buf) return;
    if (buf.flushTimer) clearTimeout(buf.flushTimer);
    if (buf.idleCompactTimer) clearTimeout(buf.idleCompactTimer);
    this.buffers.delete(docId);
  }
}
