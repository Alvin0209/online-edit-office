import http from 'node:http';
import * as Y from 'yjs';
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

const HOCUSPOCUS_MSG = {
  SYNC: 0,
  SYNC_REPLY: 4,
  STATELESS: 5,
  BROADCAST_STATELESS: 6,
} as const;

const REDIS_ORIGIN = '__hocuspocus__redis__origin__';
const MAX_INTERNAL_BODY_BYTES = 16 * 1024 * 1024;

const storage = new CollabStorage();
const walManager = new WalCompactionManager(
  storage,
  (docId, seq, persistedClocks) => {
    const activeDoc = hocuspocus.documents.get(docId);
    if (!activeDoc) return;
    const msg: StatelessControlMessage = {
      type: STATELESS_EVENTS.WAL_SAVED,
      docId,
      seq: Number(seq),
      persistedClocks,
      timestamp: Date.now(),
    };
    activeDoc.broadcastStateless(JSON.stringify(msg));
  },
  (docId, errorMessage) => {
    const activeDoc = hocuspocus.documents.get(docId);
    if (!activeDoc) return;
    const msg: StatelessControlMessage = {
      type: STATELESS_EVENTS.WAL_SAVE_FAILED,
      docId,
      error: errorMessage,
      timestamp: Date.now(),
    };
    activeDoc.broadcastStateless(JSON.stringify(msg));
  },
);

/** Map of docId -> freeze expiry timestamp (ms) so a crashed API never freezes a room forever */
const frozenDocs = new Map<string, number>();
const roomEpochs = new Map<string, number>();

function isDocFrozen(docId: string): boolean {
  const expiresAt = frozenDocs.get(docId);
  if (expiresAt === undefined) return false;
  if (Date.now() > expiresAt) {
    frozenDocs.delete(docId);
    return false;
  }
  return true;
}

function freezeDoc(docId: string): void {
  frozenDocs.set(docId, Date.now() + config.freezeTtlMs);
}

interface ParsedWireFrame {
  messageType: number;
  yjsUpdate: Uint8Array | null;
}

/**
 * Inspects a Hocuspocus v2 multiplexed wire frame.
 * Extracts Yjs V1 update bytes for both MessageType.Sync (0) and MessageType.SyncReply (4),
 * and surfaces MessageType.Stateless (5) / BroadcastStateless (6) so clients cannot spoof control events.
 */
function inspectWireMessage(raw: Uint8Array): ParsedWireFrame | null {
  try {
    const decoder = decoding.createDecoder(raw);
    // Hocuspocus v2 multiplex wire header starts with documentName varString
    decoding.readVarString(decoder);
    const messageType = decoding.readVarUint(decoder);
    if (messageType === HOCUSPOCUS_MSG.SYNC || messageType === HOCUSPOCUS_MSG.SYNC_REPLY) {
      const syncMessageType = decoding.readVarUint(decoder);
      // 1 === SyncStep2, 2 === SyncUpdate
      if (syncMessageType === 1 || syncMessageType === 2) {
        return { messageType, yjsUpdate: decoding.readVarUint8Array(decoder) };
      }
      return { messageType, yjsUpdate: null };
    }
    return { messageType, yjsUpdate: null };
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
  stopOnSignals: false,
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

    // Anti-ghost-edit Epoch guard:
    // 1. Signed JWT epoch MUST NOT be behind the database epoch (cannot be bypassed via query string).
    if (!Number.isInteger(payload.docEpoch) || payload.docEpoch < docRecord.doc_epoch) {
      throw {
        code: WS_CLOSE_CODES.EPOCH_MISMATCH,
        reason: `EPOCH_MISMATCH:${docRecord.doc_epoch}`,
      };
    }

    // 2. If query string supplies ?epoch=..., validate it strictly as well.
    const clientEpochParam = requestParameters.get('epoch');
    if (clientEpochParam !== null) {
      const parsedEpoch = Number(clientEpochParam);
      if (!Number.isInteger(parsedEpoch) || parsedEpoch < docRecord.doc_epoch) {
        throw {
          code: WS_CLOSE_CODES.EPOCH_MISMATCH,
          reason: `EPOCH_MISMATCH:${docRecord.doc_epoch}`,
        };
      }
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

    const frame = inspectWireMessage(update);
    if (!frame) {
      throw { code: WS_CLOSE_CODES.FORBIDDEN_WRITE, reason: 'Malformed wire frame' };
    }

    // Never allow client-injected stateless control frames (prevents EPOCH_RESET / WAL_SAVED spoofing)
    if (
      frame.messageType === HOCUSPOCUS_MSG.BROADCAST_STATELESS ||
      frame.messageType === HOCUSPOCUS_MSG.STATELESS
    ) {
      throw {
        code: WS_CLOSE_CODES.FORBIDDEN_WRITE,
        reason: 'Client stateless control broadcasts are forbidden',
      };
    }

    if (isDocFrozen(documentName) && frame.yjsUpdate) {
      throw { code: 4423, reason: 'Document temporarily frozen for version restore' };
    }

    if (!ctx) return;

    // Inspect incoming CRDT write frames (Sync & SyncReply) before applying to room Y.Doc
    if ((ctx.role === 'viewer' || ctx.role === 'commenter') && frame.yjsUpdate) {
      const verdict = validateUpdateForRole(
        document,
        frame.yjsUpdate,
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
  },

  async onChange(data: onChangePayload) {
    const { documentName, document, update, context, transactionOrigin } = data;
    // Skip updates replicated from another collab node via Redis or loaded from storage
    if (transactionOrigin === REDIS_ORIGIN || transactionOrigin === 'storage-load') {
      return;
    }
    const ctx = context as ConnectionContext | undefined;
    const epoch = roomEpochs.get(documentName) ?? ctx?.docEpoch ?? 1;
    walManager.enqueueUpdate(documentName, epoch, document, update, ctx?.userId);
  },

  async afterUnloadDocument(data: afterUnloadDocumentPayload) {
    const { documentName } = data;
    try {
      await walManager.flushAndCompact(documentName, 'auto_checkpoint');
    } catch (err) {
      console.error(`[collab] unload compact failed for room=${documentName}:`, err);
    }
    if (!hocuspocus.documents.has(documentName)) {
      walManager.dropRoom(documentName);
      roomEpochs.delete(documentName);
    }
    console.log(`[collab] unloaded & compacted room=${documentName}`);
  },
});

async function handleEpochReset(msg: StatelessControlMessage): Promise<void> {
  const { docId, newEpoch, versionNo, restoredBy } = msg;
  const activeDoc = hocuspocus.documents.get(docId);
  if (activeDoc) {
    activeDoc.broadcastStateless(JSON.stringify(msg));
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

function handleRevokeUser(docId: string, targetUserId: string): number {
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
  return kicked;
}

function handleCloseRoom(docId: string): void {
  const activeDoc = hocuspocus.documents.get(docId);
  if (activeDoc) {
    activeDoc.getConnections().forEach((conn) => {
      conn.close({ code: 4410, reason: 'Document deleted' });
    });
    hocuspocus.unloadDocument(activeDoc);
  }
  walManager.dropRoom(docId);
  frozenDocs.delete(docId);
  roomEpochs.delete(docId);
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

  if (config.internalAuthSecret) {
    const provided = req.headers['x-internal-secret'];
    if (provided !== config.internalAuthSecret) {
      return sendJson(401, { ok: false, error: 'Unauthorized internal control request' });
    }
  }

  let bodyBytes = 0;
  const chunks: Buffer[] = [];
  for await (const chunk of req) {
    const buf = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk);
    bodyBytes += buf.byteLength;
    if (bodyBytes > MAX_INTERNAL_BODY_BYTES) {
      return sendJson(413, { ok: false, error: 'Payload too large' });
    }
    chunks.push(buf);
  }

  const bodyText = Buffer.concat(chunks).toString('utf8').trim();
  let body: Record<string, unknown> = {};
  if (bodyText) {
    try {
      body = JSON.parse(bodyText) as Record<string, unknown>;
    } catch {
      return sendJson(400, { ok: false, error: 'Invalid JSON body' });
    }
  }

  // POST /internal/docs/:docId/flush
  const flushMatch = url.pathname.match(/^\/internal\/docs\/([^/]+)\/flush$/);
  if (req.method === 'POST' && flushMatch) {
    const docId = flushMatch[1];
    const freeze = Boolean(body.freeze);
    const createBackup = Boolean(body.createBackup);
    const createdBy = typeof body.createdBy === 'string' ? body.createdBy : null;
    if (freeze) freezeDoc(docId);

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
    const kicked = handleRevokeUser(docId, targetUserId);
    return sendJson(200, { ok: true, kicked });
  }

  // GET /internal/docs/:docId/live-state
  const liveStateMatch = url.pathname.match(/^\/internal\/docs\/([^/]+)\/live-state$/);
  if (req.method === 'GET' && liveStateMatch) {
    const docId = decodeURIComponent(liveStateMatch[1]);
    try {
      const docRecord = await storage.getDocument(docId);
      if (!docRecord) {
        return sendJson(404, { ok: false, error: 'Document not found' });
      }
      const activeDoc = hocuspocus.documents.get(docId);
      if (activeDoc) {
        const bytes = Y.encodeStateAsUpdateV2(activeDoc);
        return sendJson(200, {
          ok: true,
          docId,
          docType: docRecord.doc_type,
          docEpoch: docRecord.doc_epoch,
          title: docRecord.title,
          inMemory: true,
          liveConnections: activeDoc.getConnectionsCount(),
          yjsUpdateV2Base64: Buffer.from(bytes).toString('base64'),
        });
      }
      const tempDoc = new Y.Doc();
      try {
        await storage.loadDocumentIntoYDoc(docId, tempDoc);
        const bytes = Y.encodeStateAsUpdateV2(tempDoc);
        return sendJson(200, {
          ok: true,
          docId,
          docType: docRecord.doc_type,
          docEpoch: docRecord.doc_epoch,
          title: docRecord.title,
          inMemory: false,
          liveConnections: 0,
          yjsUpdateV2Base64: Buffer.from(bytes).toString('base64'),
        });
      } finally {
        tempDoc.destroy();
      }
    } catch (err) {
      return sendJson(500, { ok: false, error: (err as Error).message });
    }
  }

  // POST /internal/docs/:docId/apply-update
  const applyUpdateMatch = url.pathname.match(/^\/internal\/docs\/([^/]+)\/apply-update$/);
  if (req.method === 'POST' && applyUpdateMatch) {
    const docId = decodeURIComponent(applyUpdateMatch[1]);
    if (isDocFrozen(docId)) {
      return sendJson(423, { ok: false, error: 'Document temporarily frozen for version restore' });
    }
    const yjsUpdateV2Base64 = typeof body.yjsUpdateV2Base64 === 'string' ? body.yjsUpdateV2Base64 : '';
    const userId = typeof body.userId === 'string' ? body.userId.trim() : '';
    const userName = typeof body.userName === 'string' ? body.userName.trim() : 'AI Agent';
    const origin = typeof body.origin === 'string' && body.origin.trim() ? body.origin.trim() : 'mcp-agent';
    if (!yjsUpdateV2Base64 || !userId) {
      return sendJson(400, { ok: false, error: 'Missing yjsUpdateV2Base64 or userId' });
    }

    try {
      const docRecord = await storage.getDocument(docId);
      if (!docRecord) {
        return sendJson(404, { ok: false, error: 'Document not found' });
      }
      const liveRole = (await storage.getUserRole(docId, userId)) as DocRole | null;
      if (!liveRole) {
        return sendJson(403, { ok: false, error: 'Access revoked or missing ACL' });
      }

      const updateBytes = new Uint8Array(Buffer.from(yjsUpdateV2Base64, 'base64'));
      if (updateBytes.byteLength === 0) {
        return sendJson(400, { ok: false, error: 'Empty Yjs update payload' });
      }

      const ctx: ConnectionContext = {
        userId,
        userName,
        avatarColor: '#7C3AED',
        docId,
        docType: docRecord.doc_type,
        role: liveRole,
        docEpoch: docRecord.doc_epoch,
      };

      const directConn = await hocuspocus.openDirectConnection(docId, ctx);
      try {
        const liveDoc = directConn.document;
        if (!liveDoc) {
          throw new Error('Failed to open direct collab connection');
        }
        if (liveRole === 'viewer' || liveRole === 'commenter') {
          const verdict = validateUpdateForRole(liveDoc, updateBytes, liveRole, docRecord.doc_type, 'v2');
          if (!verdict.allowed) {
            return sendJson(403, {
              ok: false,
              error: verdict.reason ?? 'Forbidden CRDT write for role',
            });
          }
        }
        await directConn.transact((doc) => {
          Y.applyUpdateV2(doc, updateBytes, origin);
        }, origin);
        await walManager.flushWal(docId);

        const activeDoc = hocuspocus.documents.get(docId);
        return sendJson(200, {
          ok: true,
          docId,
          docEpoch: docRecord.doc_epoch,
          bytesApplied: updateBytes.byteLength,
          liveConnections: activeDoc ? activeDoc.getConnectionsCount() : 0,
        });
      } finally {
        await directConn.disconnect();
      }
    } catch (err) {
      return sendJson(500, { ok: false, error: (err as Error).message });
    }
  }

  // POST /internal/docs/:docId/close-room (used when document is moved to trash/deleted)
  const closeMatch = url.pathname.match(/^\/internal\/docs\/([^/]+)\/close-room$/);
  if (req.method === 'POST' && closeMatch) {
    handleCloseRoom(closeMatch[1]);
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
          } else if (parsed.type === STATELESS_EVENTS.ROLE_UPDATED && parsed.userId) {
            handleRevokeUser(parsed.docId, parsed.userId);
          } else if (parsed.type === STATELESS_EVENTS.CLOSE_ROOM) {
            handleCloseRoom(parsed.docId);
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

let shuttingDown = false;
async function gracefulShutdown(signal: string): Promise<void> {
  if (shuttingDown) return;
  shuttingDown = true;
  console.log(`[collab] received ${signal}, flushing active rooms before exit...`);
  try {
    await walManager.flushAll();
    await hocuspocus.destroy();
    await new Promise<void>((resolve) => internalServer.close(() => resolve()));
    await valkeySub?.quit();
    await storage.close();
  } catch (err) {
    console.error('[collab] shutdown error:', err);
  }
  process.exit(0);
}

process.on('SIGTERM', () => void gracefulShutdown('SIGTERM'));
process.on('SIGINT', () => void gracefulShutdown('SIGINT'));
