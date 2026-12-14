import http from 'node:http';
import {
  Server,
  type afterUnloadDocumentPayload,
  type beforeHandleMessagePayload,
  type onAuthenticatePayload,
  type onChangePayload,
  type onLoadDocumentPayload,
} from '@hocuspocus/server';
import { Redis as ValkeyExtension } from '@hocuspocus/extension-redis';
import { Redis } from 'ioredis';
import jwt from 'jsonwebtoken';
import * as decoding from 'lib0/decoding';
import {
  type CollabJwtPayload,
  type DocRole,
  type DocType,
  STATELESS_EVENTS,
  type StatelessControlMessage,
  WS_CLOSE_CODES,
  validateUpdateForRole,
} from '@online-office/shared-schema';
import { config } from './config.js';
import { CollabStorage } from './storage.js';
import { WalCompactionManager } from './wal-manager.js';

interface ConnectionContext {
  userId: string;
  userName: string;
  avatarColor: string;
  docId: string;
  docType: DocType;
  role: DocRole;
  docEpoch: number;
}

const storage = new CollabStorage();
const walManager = new WalCompactionManager(storage, (docId, seq) => {
  const activeDoc = hocuspocus.documents.get(docId);
  if (!activeDoc) return;
  const msg: StatelessControlMessage = {
    type: STATELESS_EVENTS.WAL_SAVED,
    docId,
    seq: Number(seq),
    timestamp: Date.now(),
  };
  activeDoc.broadcastStateless(JSON.stringify(msg));
});
const frozenDocs = new Set<string>();
const roomEpochs = new Map<string, number>();

/**
 * Extracts raw Yjs V1 update payload from a Hocuspocus wire message if it is a SyncStep2 or SyncUpdate frame.
 */
function extractYjsUpdateFromWireMessage(raw: Uint8Array): Uint8Array | null {
  try {
    const decoder = decoding.createDecoder(raw);
    // Hocuspocus v2 multiplex wire header starts with documentName varString
    decoding.readVarString(decoder);
    const messageType = decoding.readVarUint(decoder);
    // 0 === MessageType.Sync in Hocuspocus / y-protocols
    if (messageType !== 0) return null;
    const syncMessageType = decoding.readVarUint(decoder);
    // 1 === SyncStep2, 2 === SyncUpdate
    if (syncMessageType === 1 || syncMessageType === 2) {
      return decoding.readVarUint8Array(decoder);
    }
    return null;
  } catch {
    return null;
  }
}

const extensions = [];
let valkeySub: Redis | null = null;

if (config.enableValkeyCluster) {
  const parsed = new URL(config.valkeyUrl);
  extensions.push(
    new ValkeyExtension({
      host: parsed.hostname,
      port: Number(parsed.port || 6379),
      options: parsed.password ? { password: parsed.password } : undefined,
      prefix: 'online-office:hp',
    }),
  );
  valkeySub = new Redis(config.valkeyUrl, {
    maxRetriesPerRequest: null,
    lazyConnect: true,
  });
}

const hocuspocus = Server.configure({
  port: config.port,
  name: `collab-node-${process.pid}`,
  // Keep online Y.Doc lean with GC enabled; immutable doc_snapshots handle history!
  yDocOptions: { gc: true, gcFilter: () => true },
  debounce: 60_000, // L1 WAL handles <1s durability; L2 compaction managed explicitly
  maxDebounce: 300_000,
  unloadImmediately: false,
  extensions,

  async onAuthenticate(data: onAuthenticatePayload) {
    const { token, documentName, requestParameters, connection } = data;
    if (!token) {
      throw { code: WS_CLOSE_CODES.ROLE_REVOKED, reason: 'Missing collab JWT' };
    }

    let payload: CollabJwtPayload;
    try {
      payload = jwt.verify(token, config.jwtSecret) as CollabJwtPayload;
    } catch {
      throw { code: WS_CLOSE_CODES.ROLE_REVOKED, reason: 'Invalid or expired JWT' };
    }

    if (payload.docId !== documentName) {
      throw { code: WS_CLOSE_CODES.FORBIDDEN_WRITE, reason: 'Token docId mismatch' };
    }

    const docRecord = await storage.getDocument(documentName);
    if (!docRecord) {
      throw { code: 4404, reason: 'Document not found' };
    }

    // Live ACL check to enforce instant revocation even before short JWT expires
    const liveRole = (await storage.getUserRole(documentName, payload.sub)) as DocRole | null;
    if (!liveRole) {
      throw { code: WS_CLOSE_CODES.ROLE_REVOKED, reason: 'Access revoked' };
    }

    // Anti-ghost-edit Epoch guard: reject stale offline clients from older epochs
    const clientEpochParam = requestParameters.get('epoch');
    const clientEpoch = clientEpochParam ? Number(clientEpochParam) : payload.docEpoch;
    if (Number.isFinite(clientEpoch) && clientEpoch < docRecord.doc_epoch) {
      throw {
        code: WS_CLOSE_CODES.EPOCH_MISMATCH,
        reason: `EPOCH_MISMATCH:${docRecord.doc_epoch}`,
      };
    }

    // Enforce server-side read-only on viewers
    if (liveRole === 'viewer') {
      connection.readOnly = true;
    }

    const ctx: ConnectionContext = {
      userId: payload.sub,
      userName: payload.name,
      avatarColor: payload.avatarColor,
      docId: documentName,
      docType: docRecord.doc_type,
      role: liveRole,
      docEpoch: docRecord.doc_epoch,
    };
    return ctx;
  },

  async onLoadDocument(data: onLoadDocumentPayload) {
    const { documentName, document } = data;
    const { docRecord, loadedUpdates } = await storage.loadDocumentIntoYDoc(
      documentName,
      document,
    );
    roomEpochs.set(documentName, docRecord.doc_epoch);
    walManager.registerRoom(documentName, docRecord.doc_epoch, document);
    console.log(
      `[collab] loaded room=${documentName} epoch=${docRecord.doc_epoch} version=${docRecord.latest_version_no} walReplayed=${loadedUpdates}`,
    );
    return document;
  },

  async beforeHandleMessage(data: beforeHandleMessagePayload) {
    const { documentName, document, update, context } = data;
    const ctx = context as ConnectionContext | undefined;

    if (update.byteLength > config.maxFrameBytes) {
      throw { code: 1009, reason: 'Frame exceeds max size limit' };
    }

    if (frozenDocs.has(documentName)) {
      const yjsUpdate = extractYjsUpdateFromWireMessage(update);
      if (yjsUpdate) {
        throw { code: 4423, reason: 'Document temporarily frozen for version restore' };
      }
    }

    if (!ctx) return;

    // Inspect incoming CRDT write frames before applying to room Y.Doc
    if (ctx.role === 'viewer' || ctx.role === 'commenter') {
      const yjsUpdate = extractYjsUpdateFromWireMessage(update);
      if (yjsUpdate) {
        const verdict = validateUpdateForRole(
          document,
          yjsUpdate,
          ctx.role,
          ctx.docType,
          'v1',
        );
        if (!verdict.allowed) {
          console.warn(
            `[collab:security] blocked unauthorized write by user=${ctx.userId} role=${ctx.role} doc=${documentName}: ${verdict.reason}`,
          );
          throw {
            code: WS_CLOSE_CODES.FORBIDDEN_WRITE,
            reason: verdict.reason ?? 'Forbidden CRDT write',
          };
        }
      }
    }
  },

  async onChange(data: onChangePayload) {
    const { documentName, document, update, context } = data;
    const ctx = context as ConnectionContext | undefined;
    const epoch = roomEpochs.get(documentName) ?? ctx?.docEpoch ?? 1;
    walManager.enqueueUpdate(documentName, epoch, document, update, ctx?.userId);
  },

  async afterUnloadDocument(data: afterUnloadDocumentPayload) {
    const { documentName } = data;
    await walManager.flushAndCompact(documentName, 'auto_checkpoint');
    walManager.dropRoom(documentName);
    roomEpochs.delete(documentName);
    console.log(`[collab] unloaded & compacted room=${documentName}`);
  },
});

async function handleEpochReset(msg: StatelessControlMessage): Promise<void> {
  const { docId, newEpoch, versionNo, restoredBy } = msg;
  const activeDoc = hocuspocus.documents.get(docId);
  if (activeDoc) {
    // Broadcast stateless EPOCH_RESET so connected clients wipe old IndexedDB and reconnect
    activeDoc.broadcastStateless(JSON.stringify(msg));
    // Give clients a brief moment to receive the stateless notice before closing room
    await new Promise((r) => setTimeout(r, 150));
    activeDoc.getConnections().forEach((conn) => {
      conn.close({
        code: WS_CLOSE_CODES.EPOCH_MISMATCH,
        reason: `EPOCH_RESET:${newEpoch ?? ''}:${versionNo ?? ''}:${restoredBy ?? ''}`,
      });
    });
    hocuspocus.unloadDocument(activeDoc);
  }
  walManager.dropRoom(docId);
  frozenDocs.delete(docId);
  if (newEpoch) {
    roomEpochs.set(docId, newEpoch);
  }
  console.log(`[collab] epoch reset processed doc=${docId} newEpoch=${newEpoch}`);
}

/**
 * Lightweight internal control server for deterministic API <-> Collab coordination
 * (flush & freeze before restore, manual named snapshot flush, live role revocation).
 */
const internalServer = http.createServer(async (req, res) => {
  const url = new URL(req.url ?? '/', `http://127.0.0.1:${config.internalPort}`);
  const sendJson = (status: number, body: unknown) => {
    res.writeHead(status, { 'Content-Type': 'application/json' });
    res.end(JSON.stringify(body));
  };

  if (req.method === 'GET' && url.pathname === '/health') {
    return sendJson(200, {
      status: 'ok',
      activeRooms: hocuspocus.documents.size,
      connections: hocuspocus.getConnectionsCount(),
    });
  }

  let bodyText = '';
  for await (const chunk of req) {
    bodyText += chunk;
  }
  const body = bodyText ? (JSON.parse(bodyText) as Record<string, unknown>) : {};

  // POST /internal/docs/:docId/flush
  const flushMatch = url.pathname.match(/^\/internal\/docs\/([^/]+)\/flush$/);
  if (req.method === 'POST' && flushMatch) {
    const docId = flushMatch[1];
    const freeze = Boolean(body.freeze);
    const createBackup = Boolean(body.createBackup);
    const createdBy = typeof body.createdBy === 'string' ? body.createdBy : null;
    if (freeze) frozenDocs.add(docId);

    try {
      let snapshot = null;
      if (createBackup) {
        snapshot = await walManager.flushAndCompact(docId, 'pre_restore_backup', createdBy);
      } else {
        await walManager.flushWal(docId);
      }
      return sendJson(200, { ok: true, snapshot });
    } catch (err) {
      frozenDocs.delete(docId);
      return sendJson(500, { ok: false, error: (err as Error).message });
    }
  }

  // POST /internal/docs/:docId/unfreeze
  const unfreezeMatch = url.pathname.match(/^\/internal\/docs\/([^/]+)\/unfreeze$/);
  if (req.method === 'POST' && unfreezeMatch) {
    frozenDocs.delete(unfreezeMatch[1]);
    return sendJson(200, { ok: true });
  }

  // POST /internal/docs/:docId/epoch-reset
  const resetMatch = url.pathname.match(/^\/internal\/docs\/([^/]+)\/epoch-reset$/);
  if (req.method === 'POST' && resetMatch) {
    const docId = resetMatch[1];
    const msg: StatelessControlMessage = {
      type: STATELESS_EVENTS.EPOCH_RESET,
      docId,
      newEpoch: Number(body.newEpoch),
      versionNo: Number(body.versionNo),
      restoredBy: typeof body.restoredBy === 'string' ? body.restoredBy : undefined,
      timestamp: Date.now(),
    };
    await handleEpochReset(msg);
    return sendJson(200, { ok: true });
  }

  // POST /internal/docs/:docId/revoke-user
  const revokeMatch = url.pathname.match(/^\/internal\/docs\/([^/]+)\/revoke-user$/);
  if (req.method === 'POST' && revokeMatch) {
    const docId = revokeMatch[1];
    const targetUserId = String(body.userId ?? '');
    const activeDoc = hocuspocus.documents.get(docId);
    let kicked = 0;
    if (activeDoc) {
      activeDoc.getConnections().forEach((conn) => {
        const ctx = conn.context as ConnectionContext | undefined;
        if (ctx?.userId === targetUserId) {
          conn.close({ code: WS_CLOSE_CODES.ROLE_REVOKED, reason: 'Role updated or revoked' });
          kicked++;
        }
      });
    }
    return sendJson(200, { ok: true, kicked });
  }

  // POST /internal/docs/:docId/close-room (used when document is moved to trash/deleted)
  const closeMatch = url.pathname.match(/^\/internal\/docs\/([^/]+)\/close-room$/);
  if (req.method === 'POST' && closeMatch) {
    const docId = closeMatch[1];
    const activeDoc = hocuspocus.documents.get(docId);
    if (activeDoc) {
      activeDoc.getConnections().forEach((conn) => {
        conn.close({ code: 4410, reason: 'Document deleted' });
      });
      hocuspocus.unloadDocument(activeDoc);
    }
    walManager.dropRoom(docId);
    roomEpochs.delete(docId);
    return sendJson(200, { ok: true });
  }

  return sendJson(404, { error: 'Not found' });
});

async function bootstrap() {
  if (valkeySub) {
    try {
      await valkeySub.connect();
      await valkeySub.subscribe('online-office:control');
      valkeySub.on('message', (_channel: string, message: string) => {
        try {
          const parsed = JSON.parse(message) as StatelessControlMessage;
          if (parsed.type === STATELESS_EVENTS.EPOCH_RESET) {
            void handleEpochReset(parsed);
          }
        } catch (err) {
          console.error('[collab:control] malformed control message:', err);
        }
      });
      console.log('[collab] subscribed to Valkey control channel');
    } catch (err) {
      console.warn('[collab] Valkey control subscribe warning:', (err as Error).message);
    }
  }

  await hocuspocus.listen();
  internalServer.listen(config.internalPort, '127.0.0.1', () => {
    console.log(
      `[collab] Hocuspocus WS listening on :${config.port}, internal control on 127.0.0.1:${config.internalPort}`,
    );
  });
}

bootstrap().catch((err) => {
  console.error('[collab] fatal startup error:', err);
  process.exit(1);
});

process.on('SIGTERM', async () => {
  for (const docId of hocuspocus.documents.keys()) {
    await walManager.flushAndCompact(docId, 'auto_checkpoint');
  }
  await hocuspocus.destroy();
  internalServer.close();
  await valkeySub?.quit();
  await storage.close();
  process.exit(0);
});
