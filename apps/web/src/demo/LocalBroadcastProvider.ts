import * as Y from 'yjs';
import {
  Awareness,
  applyAwarenessUpdate,
  encodeAwarenessUpdate,
  removeAwarenessStates,
} from 'y-protocols/awareness';
import { STATELESS_EVENTS } from '@online-office/shared-schema';

type Listener = (payload: any) => void;

export interface LocalBroadcastProviderOptions {
  docId: string;
  docEpoch: number;
  document: Y.Doc;
  loadInitialState: () => Promise<Uint8Array | null>;
  persistState: (state: Uint8Array) => Promise<void>;
}

interface RoomMessage {
  senderId: number;
  kind: 'yjs-update' | 'sync-req' | 'sync-res' | 'awareness';
  payload: number[];
}

/**
 * Pure browser drop-in replacement for HocuspocusProvider used ONLY in static
 * GitHub Pages Demo Mode (`VITE_DEMO_MODE=true`).
 *
 * - Persists Y.Doc state into browser IndexedDB via callbacks
 * - Syncs Yjs updates & Awareness (live cursors, Excel cell chips, PPT slide peers)
 *   in real time across all open tabs of the same browser via BroadcastChannel
 * - Supports Simulated Offline (`disconnect` / `connect`) and Epoch Rollback signals
 */
export class LocalBroadcastProvider {
  public readonly awareness: Awareness;
  public readonly document: Y.Doc;

  private readonly docId: string;
  private readonly docEpoch: number;
  private readonly loadInitialState: () => Promise<Uint8Array | null>;
  private readonly persistState: (state: Uint8Array) => Promise<void>;

  private readonly listeners = new Map<string, Set<Listener>>();
  private roomChannel: BroadcastChannel | null = null;
  private ctrlChannel: BroadcastChannel | null = null;
  private connected = false;
  private destroyed = false;
  private saveTimer: ReturnType<typeof setTimeout> | null = null;
  private readonly clientId: number;

  constructor(opts: LocalBroadcastProviderOptions) {
    this.docId = opts.docId;
    this.docEpoch = opts.docEpoch;
    this.document = opts.document;
    this.loadInitialState = opts.loadInitialState;
    this.persistState = opts.persistState;
    this.awareness = new Awareness(opts.document);
    this.clientId = opts.document.clientID;

    this.document.on('update', this.handleLocalDocUpdate);
    this.awareness.on('update', this.handleLocalAwarenessUpdate);

    if (typeof BroadcastChannel !== 'undefined') {
      this.ctrlChannel = new BroadcastChannel('online-office-demo-ctrl');
      this.ctrlChannel.onmessage = (ev: MessageEvent) => {
        const msg = ev.data as {
          type?: string;
          docId?: string;
          newEpoch?: number;
          versionNo?: number;
          restoredBy?: string;
        };
        if (msg?.type === 'EPOCH_RESET' && msg.docId === this.docId && msg.newEpoch !== this.docEpoch) {
          this.emit('stateless', {
            payload: JSON.stringify({
              type: STATELESS_EVENTS.EPOCH_RESET,
              newEpoch: msg.newEpoch,
              versionNo: msg.versionNo,
              restoredBy: msg.restoredBy,
            }),
          });
        } else if (msg?.type === 'DOC_DELETED' && msg.docId === this.docId) {
          this.emit('close', { event: { code: 4410, reason: 'deleted' } });
        }
      };
    }

    void this.bootstrap();
  }

  private async bootstrap(): Promise<void> {
    this.emit('status', { status: 'connecting' });
    try {
      const saved = await this.loadInitialState();
      if (!this.destroyed && saved && saved.byteLength > 0) {
        Y.applyUpdate(this.document, saved, 'storage-load');
      }
    } catch (err) {
      console.warn('[demo-provider] initial state load warning:', err);
    }
    if (this.destroyed) return;
    this.connect();
    this.emit('synced', { state: true });
  }

  public on(event: string, fn: Listener): this {
    let set = this.listeners.get(event);
    if (!set) {
      set = new Set();
      this.listeners.set(event, set);
    }
    set.add(fn);
    return this;
  }

  public off(event: string, fn: Listener): this {
    this.listeners.get(event)?.delete(fn);
    return this;
  }

  private emit(event: string, payload: unknown): void {
    const set = this.listeners.get(event);
    if (!set) return;
    for (const fn of Array.from(set)) {
      try {
        fn(payload);
      } catch (err) {
        console.warn('[demo-provider] listener error:', err);
      }
    }
  }

  public connect(): void {
    if (this.destroyed || this.connected) return;
    this.connected = true;
    if (typeof BroadcastChannel !== 'undefined') {
      const ch = new BroadcastChannel(`online-office-demo-room:${this.docId}:epoch-${this.docEpoch}`);
      ch.onmessage = (ev: MessageEvent<RoomMessage>) => this.handleRoomMessage(ev.data);
      this.roomChannel = ch;
      // Request missing deltas from any sibling tabs & announce awareness
      const sv = Y.encodeStateVector(this.document);
      this.postRoom({ senderId: this.clientId, kind: 'sync-req', payload: Array.from(sv) });
      const aw = encodeAwarenessUpdate(this.awareness, [this.clientId]);
      this.postRoom({ senderId: this.clientId, kind: 'awareness', payload: Array.from(aw) });
    }
    this.emit('status', { status: 'connected' });
    this.emit('synced', { state: true });
    // Flush any edits made while simulated offline
    this.schedulePersist();
  }

  public disconnect(): void {
    if (!this.connected) return;
    this.connected = false;
    if (this.roomChannel) {
      this.roomChannel.close();
      this.roomChannel = null;
    }
    this.emit('status', { status: 'disconnected' });
  }

  public destroy(): void {
    if (this.destroyed) return;
    this.destroyed = true;
    if (this.saveTimer) {
      clearTimeout(this.saveTimer);
      this.saveTimer = null;
    }
    // Persist final state snapshot before teardown
    try {
      void this.persistState(Y.encodeStateAsUpdate(this.document));
    } catch {
      // ignore teardown errors
    }
    removeAwarenessStates(this.awareness, [this.clientId], 'local');
    this.document.off('update', this.handleLocalDocUpdate);
    this.awareness.off('update', this.handleLocalAwarenessUpdate);
    this.disconnect();
    if (this.ctrlChannel) {
      this.ctrlChannel.close();
      this.ctrlChannel = null;
    }
    this.awareness.destroy();
    this.listeners.clear();
  }

  private postRoom(msg: RoomMessage): void {
    if (!this.connected || !this.roomChannel) return;
    try {
      this.roomChannel.postMessage(msg);
    } catch {
      // ignore closed channel errors
    }
  }

  private schedulePersist(): void {
    if (this.saveTimer) clearTimeout(this.saveTimer);
    this.saveTimer = setTimeout(async () => {
      this.saveTimer = null;
      if (this.destroyed) return;
      try {
        const snapshot = Y.encodeStateAsUpdate(this.document);
        const sv = Y.decodeStateVector(Y.encodeStateVector(this.document));
        const persistedClocks: Record<string, number> = {};
        sv.forEach((clock, cid) => {
          persistedClocks[String(cid)] = clock;
        });
        await this.persistState(snapshot);
        if (!this.destroyed && this.connected) {
          this.emit('stateless', {
            payload: JSON.stringify({
              type: STATELESS_EVENTS.WAL_SAVED,
              docId: this.docId,
              persistedClocks,
              timestamp: Date.now(),
            }),
          });
        }
      } catch (err) {
        console.warn('[demo-provider] persist warning:', err);
        if (!this.destroyed) {
          this.emit('stateless', {
            payload: JSON.stringify({
              type: STATELESS_EVENTS.WAL_SAVE_FAILED,
              docId: this.docId,
              error: (err as Error).message || 'IndexedDB persist failed',
              timestamp: Date.now(),
            }),
          });
        }
      }
    }, 280);
  }

  private readonly handleLocalDocUpdate = (update: Uint8Array, origin: unknown) => {
    if (this.destroyed) return;
    if (origin === this || origin === 'storage-load') return;
    if (this.connected) {
      this.postRoom({
        senderId: this.clientId,
        kind: 'yjs-update',
        payload: Array.from(update),
      });
    }
    this.schedulePersist();
  };

  private readonly handleLocalAwarenessUpdate = (
    { added, updated, removed }: { added: number[]; updated: number[]; removed: number[] },
    origin: unknown,
  ) => {
    if (this.destroyed || !this.connected || origin === 'remote-bc') return;
    const changed = added.concat(updated, removed);
    if (changed.length === 0) return;
    const enc = encodeAwarenessUpdate(this.awareness, changed);
    this.postRoom({
      senderId: this.clientId,
      kind: 'awareness',
      payload: Array.from(enc),
    });
  };

  private handleRoomMessage(msg: RoomMessage): void {
    if (!msg || msg.senderId === this.clientId || !this.connected || this.destroyed) return;
    const bytes = new Uint8Array(msg.payload);
    if (msg.kind === 'yjs-update' || msg.kind === 'sync-res') {
      Y.applyUpdate(this.document, bytes, this);
    } else if (msg.kind === 'sync-req') {
      const diff = Y.encodeStateAsUpdate(this.document, bytes);
      if (diff.byteLength > 2) {
        this.postRoom({
          senderId: this.clientId,
          kind: 'sync-res',
          payload: Array.from(diff),
        });
      }
      const aw = encodeAwarenessUpdate(this.awareness, [this.clientId]);
      this.postRoom({
        senderId: this.clientId,
        kind: 'awareness',
        payload: Array.from(aw),
      });
    } else if (msg.kind === 'awareness') {
      applyAwarenessUpdate(this.awareness, bytes, 'remote-bc');
    }
  }
}
