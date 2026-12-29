import { Suspense, lazy, memo, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import './AiLauncher.css';
import { HocuspocusProvider } from '@hocuspocus/provider';
import { LocalBroadcastProvider } from '../demo/LocalBroadcastProvider';
import {
  IS_DEMO_MODE,
  loadDemoDocYjsState,
  saveDemoDocYjsState,
} from '../demo/localDemoBackend';
import {
  type ImportWarning,
  STATELESS_EVENTS,
  type StatelessControlMessage,
  WS_CLOSE_CODES,
  YDOC_ROOTS,
} from '@online-office/shared-schema';
import { IndexeddbPersistence } from 'y-indexeddb';
import * as Y from 'yjs';
import {
  AlertTriangle,
  ArrowLeft,
  Building2,
  CheckCircle2,
  CloudOff,
  Copy,
  Download,
  History,
  Keyboard,
  Link2,
  Loader2,
  MessageSquare,
  MoreHorizontal,
  PanelLeft,
  Plug,
  Printer,
  Save,
  Shield,
  Sparkles,
  Star,
  Trash2,
  Wifi,
  WifiOff,
  X,
} from 'lucide-react';
import {
  type OpenDocResponse,
  type SnapshotListItem,
  type SnapshotPayloadResponse,
  type WorkspaceUser,
  api,
} from '../api';
import type { ToastTone } from './ToastStack';
import {
  MAX_AI_SELECTION_TEXT,
  normalizeAiSelection,
  type PdfSelectionAnchor,
  type WordSelectionTarget,
} from '../aiSelection';
import type { PrintDocumentSource } from '../print/printEngine';
import { ErrorBoundary } from './ErrorBoundary';
import {
  DOC_TYPE_LABELS,
  DOC_TYPE_SHORT_LABELS,
  ROLE_LABELS,
  SNAPSHOT_KIND_LABELS,
  formatByteSize,
  translateServerReason,
} from '../i18n';
const AclModal = lazy(() => import('./AclModal').then((m) => ({ default: m.AclModal })));
const McpIntegrationModal = lazy(() =>
  import('./McpIntegrationModal').then((m) => ({ default: m.McpIntegrationModal })),
);
const PerfTelemetryHud = lazy(() =>
  import('./PerfTelemetryHud').then((m) => ({ default: m.PerfTelemetryHud })),
);
const CommentsPanel = lazy(() =>
  import('./CommentsPanel').then((m) => ({ default: m.CommentsPanel })),
);
const ConfirmModal = lazy(() =>
  import('./ConfirmModal').then((m) => ({ default: m.ConfirmModal })),
);
const ShortcutsModal = lazy(() =>
  import('./ShortcutsModal').then((m) => ({ default: m.ShortcutsModal })),
);
const SnapshotPreviewModal = lazy(() =>
  import('./SnapshotPreviewModal').then((m) => ({ default: m.SnapshotPreviewModal })),
);
const SmartTransformDrawer = lazy(() =>
  import('./SmartTransformDrawer').then((m) => ({ default: m.SmartTransformDrawer })),
);
const PrintPreviewModal = lazy(() =>
  import('./PrintPreviewModal').then((m) => ({ default: m.PrintPreviewModal })),
);

const DocTipTapPane = lazy(() =>
  import('./DocTipTapPane').then((m) => ({ default: m.DocTipTapPane })),
);
const UniverSheetPane = lazy(() =>
  import('./UniverSheetPane').then((m) => ({ default: m.UniverSheetPane })),
);
const SlideDeckPane = lazy(() =>
  import('./SlideDeckPane').then((m) => ({ default: m.SlideDeckPane })),
);
const PdfAnnotatorPane = lazy(() =>
  import('./PdfAnnotatorPane').then((m) => ({ default: m.PdfAnnotatorPane })),
);

interface OnlinePeer {
  clientId: number;
  name: string;
  color: string;
}

interface CollaborativeWorkspaceProps {
  session: OpenDocResponse;
  workspaceUsers?: WorkspaceUser[];
  isActiveView?: boolean;
  topbarPortalEl?: HTMLElement | null;
  sidebarCollapsed?: boolean;
  onToggleSidebar?: () => void;
  onBackToDrive?: (folderId?: string | null) => void;
  onOpenDocAcl?: () => void;
  onCopyShareLink?: (docId: string, title: string) => void;
  onNotify?: (msg: string, tone?: ToastTone) => void;
  onEpochReloadRequired: (notice: string) => void;
  onDocMetaChanged: () => void;
  onDocDeleted: (docId: string) => void;
  onDocDuplicated: (newDocId: string) => void;
  onOpenExcelTemplates?: () => void;
  onRequestMoveDoc?: (doc: { id: string; title: string; parentFolderId: string | null }) => void;
}

function readLocalYjsClock(ydoc: Y.Doc): number {
  try {
    return Y.decodeStateVector(Y.encodeStateVector(ydoc)).get(ydoc.clientID) ?? 0;
  } catch {
    return 0;
  }
}

function CollaborativeWorkspaceImpl({
  session,
  workspaceUsers = [],
  isActiveView = true,
  topbarPortalEl = null,
  sidebarCollapsed = false,
  onToggleSidebar,
  onBackToDrive,
  onOpenDocAcl,
  onCopyShareLink,
  onNotify,
  onEpochReloadRequired,
  onDocMetaChanged,
  onDocDeleted,
  onDocDuplicated,
  onOpenExcelTemplates,
  onRequestMoveDoc,
}: CollaborativeWorkspaceProps) {
  const { document: docMeta, role, user, collabToken, collabWsUrl } = session;
  const canEditBody = role === 'owner' || role === 'editor';
  const canComment = role === 'owner' || role === 'editor' || role === 'commenter';

  const [status, setStatus] = useState<'connecting' | 'connected' | 'disconnected'>('connecting');
  const [synced, setSynced] = useState(false);
  const [saveState, setSaveState] = useState<'loading' | 'saving' | 'saved' | 'offline_saved' | 'error'>('loading');
  const [saveErrorDetail, setSaveErrorDetail] = useState<string | null>(null);
  const [lastSavedAt, setLastSavedAt] = useState<number>(() =>
    docMeta.updatedAt ? new Date(docMeta.updatedAt).getTime() : Date.now(),
  );
  const [simulatedOffline, setSimulatedOffline] = useState(false);
  const [peers, setPeers] = useState<OnlinePeer[]>([]);
  const [titleDraft, setTitleDraft] = useState(docMeta.title);
  const [isStarred, setIsStarred] = useState(docMeta.isStarred);
  const [activeDrawer, setActiveDrawer] = useState<'history' | 'comments' | 'smart' | null>(null);
  const [snapshots, setSnapshots] = useState<SnapshotListItem[]>([]);
  const [milestoneLabel, setMilestoneLabel] = useState('');
  const [savingMilestone, setSavingMilestone] = useState(false);
  const [previewData, setPreviewData] = useState<SnapshotPayloadResponse | null>(null);
  const [pendingRestoreId, setPendingRestoreId] = useState<string | null>(null);
  const [restoring, setRestoring] = useState(false);
  const [showAcl, setShowAcl] = useState(false);
  const [showMcpModal, setShowMcpModal] = useState(false);
  const aiLauncherRef = useRef<HTMLButtonElement>(null);
  const [activeSheetSelection, setActiveSheetSelection] = useState<{
    sheetId: string;
    sheetName: string;
    rangeA1: string;
  } | null>(null);
  const [activeAiSelection, setActiveAiSelection] = useState<{
    text: string;
    slide?: { slideIndex: number; elementId: string };
    word?: WordSelectionTarget;
    pdf?: PdfSelectionAnchor;
  } | null>(null);
  const [showShortcuts, setShowShortcuts] = useState(false);
  const [printSource, setPrintSource] = useState<PrintDocumentSource | null>(null);
  const printProviderRef = useRef<(() => PrintDocumentSource | null) | null>(null);
  const [showDeleteConfirm, setShowDeleteConfirm] = useState(false);
  const [deleting, setDeleting] = useState(false);
  const [moreMenuOpen, setMoreMenuOpen] = useState(false);
  const [notice, setNotice] = useState<string | null>(null);
  const [openCommentCount, setOpenCommentCount] = useState(0);
  const [pendingAnchorText, setPendingAnchorText] = useState<string | null>(null);
  const [importWarnings, setImportWarnings] = useState<ImportWarning[]>([]);
  const [warningsDismissed, setWarningsDismissed] = useState(false);
  const [warningsExpanded, setWarningsExpanded] = useState(false);
  const [sourceFileName, setSourceFileName] = useState<string | null>(null);

  const moreMenuRef = useRef<HTMLDivElement | null>(null);

  const epochReloadingRef = useRef(false);
  const lastQuickSaveAtRef = useRef(0);
  const noticeTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const persistenceRef = useRef<IndexeddbPersistence | null>(null);
  const statusRef = useRef<'connecting' | 'connected' | 'disconnected'>('connecting');
  const simulatedOfflineRef = useRef(false);
  const lastLocalEditClockRef = useRef(0);
  const lastPersistedClockRef = useRef(0);
  statusRef.current = status;
  simulatedOfflineRef.current = simulatedOffline;

  const showToast = useCallback(
    (msg: string, autoHideMs = 4500) => {
      if (onNotify) {
        const tone: ToastTone =
          msg.includes('失败') || msg.includes('拦截')
            ? 'error'
            : msg.includes('离线') || msg.includes('回滚')
              ? 'warning'
              : msg.includes('已保存') || msg.includes('成功') || msg.includes('恢复') || msg.includes('已创建')
                ? 'success'
                : 'info';
        onNotify(msg, tone);
        return;
      }
      setNotice(msg);
      if (noticeTimerRef.current) clearTimeout(noticeTimerRef.current);
      if (autoHideMs > 0) {
        noticeTimerRef.current = setTimeout(() => setNotice(null), autoHideMs);
      }
    },
    [onNotify],
  );

  // Keep latest parent callbacks in refs so identity changes NEVER destroy the live Y.Doc / HocuspocusProvider
  const onEpochReloadRef = useRef(onEpochReloadRequired);
  onEpochReloadRef.current = onEpochReloadRequired;
  const onDocDeletedRef = useRef(onDocDeleted);
  onDocDeletedRef.current = onDocDeleted;
  const showToastRef = useRef(showToast);
  showToastRef.current = showToast;

  const { ydoc, provider, idbKey } = useMemo(() => {
    const doc = new Y.Doc({ gc: true });
    const key = `online-office:${user.id}:${docMeta.id}:epoch-${docMeta.docEpoch}`;
    if (IS_DEMO_MODE) {
      const lp = new LocalBroadcastProvider({
        docId: docMeta.id,
        docEpoch: docMeta.docEpoch,
        document: doc,
        loadInitialState: () => loadDemoDocYjsState(docMeta.id, docMeta.docEpoch),
        persistState: (state) => saveDemoDocYjsState(docMeta.id, docMeta.docEpoch, state),
      }) as unknown as HocuspocusProvider;
      return { ydoc: doc, provider: lp, idbKey: key };
    }
    const wsUrl = `${collabWsUrl}?epoch=${docMeta.docEpoch}`;
    let usedInitialToken = false;
    const hp = new HocuspocusProvider({
      url: wsUrl,
      name: docMeta.id,
      document: doc,
      token: async () => {
        if (!usedInitialToken) {
          usedInitialToken = true;
          return collabToken;
        }
        try {
          const fresh = await api.refreshCollabToken(user.id, docMeta.id);
          if (fresh.docEpoch !== docMeta.docEpoch || fresh.role !== role) {
            onEpochReloadRef.current('文档版本或权限已变更，正在重新连接最新会话...');
          }
          return fresh.collabToken;
        } catch {
          return collabToken;
        }
      },
      // Disable cross-tab BroadcastChannel syncing so revoked/epoch-mismatched tabs
      // never leak stale updates across tabs, and offline simulation truly isolates this tab.
      broadcast: false,
      preserveConnection: false,
    });
    return { ydoc: doc, provider: hp, idbKey: key };
  }, [user.id, docMeta.id, docMeta.docEpoch, role, collabToken, collabWsUrl]);

  useEffect(() => {
    setTitleDraft(docMeta.title);
    setIsStarred(docMeta.isStarred);
  }, [docMeta.title, docMeta.isStarred]);

  // Destroy provider & Y.Doc ONLY when the document/session identity itself actually changes or unmounts
  useEffect(() => {
    return () => {
      provider.destroy();
      ydoc.destroy();
    };
  }, [provider, ydoc]);

  useEffect(() => {
    if (IS_DEMO_MODE) return;
    const persistence = new IndexeddbPersistence(idbKey, ydoc);
    persistenceRef.current = persistence;
    return () => {
      persistenceRef.current = null;
      void persistence.destroy();
    };
  }, [idbKey, ydoc]);

  // Keep live open comment count in sync even when the Comments drawer is closed,
  // and listen for anchored comment triggers from Word BubbleMenu / PDF text selection!
  useEffect(() => {
    const commentsMap = ydoc.getMap<{ status?: string }>('comments');
    const recount = () => {
      let c = 0;
      commentsMap.forEach((v) => {
        if (v && typeof v === 'object' && v.status === 'open') c++;
      });
      setOpenCommentCount(c);
    };
    recount();
    commentsMap.observe(recount);

    const onAnchorEvent = (e: Event) => {
      const detail = (e as CustomEvent<{ text?: string }>).detail;
      if (detail?.text) {
        setPendingAnchorText(detail.text.slice(0, 120));
        setActiveDrawer('comments');
      }
    };
    window.addEventListener('office:anchor-comment', onAnchorEvent);
    return () => {
      commentsMap.unobserve(recount);
      window.removeEventListener('office:anchor-comment', onAnchorEvent);
    };
  }, [ydoc]);

  const handleAiSelection = useCallback(
    (rawText: string, target?: { slideIndex: number; elementId: string } | WordSelectionTarget | PdfSelectionAnchor) => {
      const text = normalizeAiSelection(rawText);
      if (!text) {
        setActiveAiSelection(null);
        const message = rawText.length > MAX_AI_SELECTION_TEXT
          ? `选中文本超过 ${MAX_AI_SELECTION_TEXT.toLocaleString()} 个字符，请缩小选区后重试。`
          : '选区没有可用文字，请重新选择。';
        if (onNotify) onNotify(message, 'warning');
        else showToast(message);
        return;
      }
      setActiveAiSelection({
        text,
        slide: target && 'slideIndex' in target ? target : undefined,
        word: target && 'isCurrent' in target ? target : undefined,
        pdf: target && 'page' in target ? target : undefined,
      });
      setActiveDrawer('smart');
    },
    [onNotify, showToast],
  );

  useEffect(() => {
    if (activeDrawer !== 'smart' || !isActiveView) setActiveAiSelection(null);
  }, [activeDrawer, isActiveView]);

  // Reset warning banner dismiss/expand state whenever switching documents or epochs
  useEffect(() => {
    setWarningsDismissed(false);
    setWarningsExpanded(false);
  }, [docMeta.id, docMeta.docEpoch, ydoc]);

  // Observe importWarnings & sourceFileName from Y.Doc meta so users see honest OOXML compatibility notices
  useEffect(() => {
    const metaMap = ydoc.getMap<unknown>(YDOC_ROOTS.META);
    const readMeta = () => {
      const rawWarnings = metaMap.get('importWarnings');
      if (Array.isArray(rawWarnings)) {
        const valid = rawWarnings.filter(
          (w): w is ImportWarning =>
            Boolean(w && typeof w === 'object' && typeof (w as ImportWarning).message === 'string'),
        );
        setImportWarnings(valid);
      } else {
        setImportWarnings([]);
      }
      const rawName = metaMap.get('sourceFileName');
      setSourceFileName(typeof rawName === 'string' && rawName.trim() ? rawName.trim() : null);
    };
    readMeta();
    metaMap.observe(readMeta);
    return () => metaMap.unobserve(readMeta);
  }, [ydoc]);

  // Warn user if closing tab during active cloud save or save error window
  useEffect(() => {
    const onBeforeUnload = (e: BeforeUnloadEvent) => {
      if (saveState === 'saving' || saveState === 'error') {
        window.dispatchEvent(new CustomEvent('office:flush-pending'));
        e.preventDefault();
        e.returnValue = '';
      }
    };
    window.addEventListener('beforeunload', onBeforeUnload);
    return () => window.removeEventListener('beforeunload', onBeforeUnload);
  }, [saveState]);

  useEffect(() => {
    epochReloadingRef.current = false;
    lastLocalEditClockRef.current = 0;
    lastPersistedClockRef.current = 0;

    provider.awareness?.setLocalStateField('user', {
      name: user.name,
      color: user.avatarColor,
    });

    const clearLocalCache = async () => {
      try {
        await persistenceRef.current?.clearData();
      } catch {
        // ignore clearData errors
      }
      try {
        indexedDB.deleteDatabase(idbKey);
      } catch {
        // ignore deleteDatabase errors
      }
    };

    const handleOnline = () => {
      if (!simulatedOfflineRef.current) {
        setSaveState('saving');
        setSaveErrorDetail(null);
        provider.connect();
      }
    };
    const handleOffline = () => {
      statusRef.current = 'disconnected';
      setStatus('disconnected');
      setSaveState('offline_saved');
    };
    window.addEventListener('online', handleOnline);
    window.addEventListener('offline', handleOffline);

    const handleStatus = ({ status: s }: { status: string }) => {
      if (s === 'connected' || s === 'connecting' || s === 'disconnected') {
        if (simulatedOfflineRef.current && s !== 'disconnected') return;
        setStatus(s);
        statusRef.current = s;
        if (s === 'disconnected') {
          setSaveState((prev) => (prev === 'error' ? 'error' : 'offline_saved'));
        }
      }
    };
    const handleSynced = ({ state }: { state: boolean }) => {
      setSynced(state);
      if (state && !simulatedOfflineRef.current) {
        // Honest durability: only flip to 'saved' if no un-acknowledged local edits are in flight.
        const hasPendingLocal = lastLocalEditClockRef.current > lastPersistedClockRef.current;
        if (!hasPendingLocal) {
          setSaveState((prev) =>
            prev === 'loading' || prev === 'offline_saved' ? 'saved' : prev,
          );
          setSaveErrorDetail(null);
        } else {
          setSaveState('saving');
        }
      }
    };

    // Track per-client Yjs clock strictly; NEVER fake 'saved' with a blind timer!
    const handleYDocUpdate = (_update: Uint8Array, origin: unknown) => {
      if (
        origin === provider ||
        origin === persistenceRef.current ||
        origin === 'storage-load' ||
        origin === 'system-init'
      ) {
        return;
      }
      const clock = readLocalYjsClock(ydoc);
      if (clock > lastLocalEditClockRef.current) {
        lastLocalEditClockRef.current = clock;
      }
      if (simulatedOfflineRef.current || statusRef.current === 'disconnected' || !navigator.onLine) {
        setSaveState('offline_saved');
        setLastSavedAt(Date.now());
        return;
      }
      setSaveErrorDetail(null);
      setSaveState('saving');
    };
    ydoc.on('update', handleYDocUpdate);

    let lastPeersSig = '';
    const handleAwareness = () => {
      const states = provider.awareness?.getStates();
      if (!states) return;
      const list: OnlinePeer[] = [];
      states.forEach((st, clientId) => {
        const u = st.user as { name?: string; color?: string } | undefined;
        if (u?.name) {
          list.push({ clientId, name: u.name, color: u.color ?? '#2563EB' });
        }
      });
      const sig = list.map((p) => `${p.clientId}:${p.name}:${p.color}`).join('|');
      if (sig !== lastPeersSig) {
        lastPeersSig = sig;
        setPeers(list);
      }
    };

    const triggerEpochReset = (msg: string) => {
      if (epochReloadingRef.current) return;
      epochReloadingRef.current = true;
      provider.disconnect();
      void clearLocalCache().finally(() => {
        onEpochReloadRef.current(msg);
      });
    };

    const handleStateless = ({ payload }: { payload: string }) => {
      try {
        const ctrl = JSON.parse(payload) as StatelessControlMessage;
        if (ctrl.type === STATELESS_EVENTS.WAL_SAVED) {
          const clientKey = String(ydoc.clientID);
          const ackedClock = ctrl.persistedClocks?.[clientKey];
          if (typeof ackedClock === 'number' && ackedClock > lastPersistedClockRef.current) {
            lastPersistedClockRef.current = ackedClock;
          }
          // Only mark saved once the server has durably committed up to our latest local edit clock
          if (
            lastLocalEditClockRef.current === 0 ||
            lastPersistedClockRef.current >= lastLocalEditClockRef.current
          ) {
            setSaveErrorDetail(null);
            setSaveState('saved');
            setLastSavedAt(ctrl.timestamp || Date.now());
          }
        } else if (ctrl.type === STATELESS_EVENTS.WAL_SAVE_FAILED) {
          const errText = ctrl.error || '服务端持久化暂遇异常，正在自动重试';
          setSaveErrorDetail(errText);
          setSaveState('error');
          showToastRef.current(`云端落盘失败，请勿关闭页面：${errText}`, 6500);
        } else if (ctrl.type === STATELESS_EVENTS.EPOCH_RESET) {
          triggerEpochReset(
            `文档已由 ${ctrl.restoredBy ?? '协作者'} 回滚至第 ${ctrl.versionNo ?? '新'} 版（第 ${ctrl.newEpoch ?? '新'} 纪元），已清理旧缓存并同步最新状态。`,
          );
        }
      } catch {
        // ignore non-JSON frames
      }
    };

    const handleClose = ({ event }: { event: { code: number; reason: string } }) => {
      if (event.code === 4410) {
        void clearLocalCache();
        onDocDeletedRef.current(docMeta.id);
      } else if (event.code === WS_CLOSE_CODES.EPOCH_MISMATCH) {
        triggerEpochReset(
          '检测到文档已发生历史版本回滚，已拦截本地旧纪元离线缓存以避免脏数据复活，正在拉取最新状态。',
        );
      } else if (event.code === WS_CLOSE_CODES.ROLE_REVOKED) {
        triggerEpochReset('你的文档权限已更新，正在清理本地缓存并重新校验权限...');
      } else if (event.code === WS_CLOSE_CODES.FORBIDDEN_WRITE) {
        // Clear unauthorized local edits from IndexedDB so reconnect never loops with 4403
        triggerEpochReset(
          `写入已被服务端拦截（${translateServerReason(event.reason)}），已重置未授权的本地改动并重新同步。`,
        );
      }
    };

    const handleAuthFailed = ({ reason }: { reason: string }) => {
      if (reason.includes('EPOCH_MISMATCH')) {
        triggerEpochReset(
          '检测到文档已发生历史版本回滚，已拦截本地旧纪元离线缓存以避免脏数据复活，正在拉取最新状态。',
        );
      } else {
        triggerEpochReset(`权限校验已更新（${translateServerReason(reason)}），正在重新连接...`);
      }
    };

    provider.on('status', handleStatus);
    provider.on('synced', handleSynced);
    if ((provider as unknown as { isSynced?: boolean }).isSynced) {
      handleSynced({ state: true });
    }
    provider.on('stateless', handleStateless);
    provider.on('close', handleClose);
    provider.on('authenticationFailed', handleAuthFailed);
    provider.awareness?.on('change', handleAwareness);
    handleAwareness();

    return () => {
      if (noticeTimerRef.current) clearTimeout(noticeTimerRef.current);
      window.removeEventListener('online', handleOnline);
      window.removeEventListener('offline', handleOffline);
      ydoc.off('update', handleYDocUpdate);
      provider.off('status', handleStatus);
      provider.off('synced', handleSynced);
      provider.off('stateless', handleStateless);
      provider.off('close', handleClose);
      provider.off('authenticationFailed', handleAuthFailed);
      provider.awareness?.off('change', handleAwareness);
    };
  }, [provider, ydoc, idbKey, docMeta.id, user.name, user.avatarColor]);

  const refreshSnapshots = useCallback(async () => {
    try {
      const res = await api.listSnapshots(user.id, docMeta.id);
      setSnapshots(res.snapshots);
    } catch (err) {
      console.error(err);
    }
  }, [user.id, docMeta.id]);

  useEffect(() => {
    void refreshSnapshots();
  }, [refreshSnapshots, docMeta.docEpoch]);

  // Unified Native Desktop Office Keyboard Shortcuts (Capture phase prevents browser Ctrl+S / F1 hijacks!)
  const handleQuickSave = useCallback(async () => {
    // 1. Immediately flush any pending micro-batched edits from Univer/Slide panes
    window.dispatchEvent(new CustomEvent('office:flush-pending'));

    if (!canEditBody) {
      showToast('当前为只读/评论模式，内容已实时保持同步。');
      return;
    }

    if (simulatedOffline || status === 'disconnected') {
      showToast('离线状态下已实时保存至浏览器本地缓存，恢复联网后将自动云端同步。');
      return;
    }

    const now = Date.now();
    if (now - lastQuickSaveAtRef.current < 4000) {
      showToast('所有修改均已实时云端保存（快捷保存已防抖）。');
      return;
    }
    lastQuickSaveAtRef.current = now;

    setSaveState('saving');
    // Brief 60ms yield so flushed Yjs frames reach the collab server before snapshot creation
    await new Promise((r) => setTimeout(r, 60));
    try {
      const res = await api.createNamedSnapshot(
        user.id,
        docMeta.id,
        `快捷保存（${new Date().toLocaleTimeString('zh-CN')}）`,
      );
      lastPersistedClockRef.current = Math.max(
        lastPersistedClockRef.current,
        lastLocalEditClockRef.current,
      );
      setSaveErrorDetail(null);
      setSaveState('saved');
      setLastSavedAt(Date.now());
      showToast(`已保存（第 ${res.versionNo} 版 · ${formatByteSize(res.yjsByteSize)}）`);
      void refreshSnapshots();
      onDocMetaChanged();
    } catch (err) {
      lastQuickSaveAtRef.current = 0;
      const msg = (err as Error).message || '快照保存失败';
      setSaveErrorDetail(msg);
      setSaveState('error');
      showToast(`保存快照失败：${msg}`, 6000);
    }
  }, [canEditBody, simulatedOffline, status, user.id, docMeta.id, refreshSnapshots, onDocMetaChanged, showToast]);

  const handleRegisterPrintProvider = useCallback(
    (providerFn: (() => PrintDocumentSource | null) | null) => {
      printProviderRef.current = providerFn;
    },
    [],
  );

  const handleOpenPrintPreview = useCallback(
    (explicitSource?: PrintDocumentSource | null) => {
      window.dispatchEvent(new CustomEvent('office:flush-pending'));
      const src = explicitSource ?? printProviderRef.current?.() ?? null;
      if (!src) {
        showToast('当前文档仍在加载中，请稍后再打开打印预览');
        return;
      }
      setPrintSource(src);
    },
    [showToast],
  );

  useEffect(() => {
    if (!isActiveView) {
      setMoreMenuOpen(false);
      setShowShortcuts(false);
      setPrintSource(null);
      return;
    }
    const onGlobalKeyDown = (e: KeyboardEvent) => {
      if (!isActiveView) return;
      const mod = e.ctrlKey || e.metaKey;

      // F1 or Ctrl+/ -> Shortcuts Cheat Sheet Modal
      if (e.key === 'F1' || (mod && e.key === '/')) {
        e.preventDefault();
        setShowShortcuts((v) => !v);
        return;
      }

      if (e.key === 'Escape' && showShortcuts) {
        e.preventDefault();
        setShowShortcuts(false);
        return;
      }

      if (!mod) return;
      const key = e.key.toLowerCase();

      // Ctrl+P -> Unified Desktop-Grade Office Print Preview Studio (replaces raw browser webpage print!)
      if (key === 'p' && !e.shiftKey && !e.altKey && !printSource) {
        e.preventDefault();
        e.stopPropagation();
        handleOpenPrintPreview();
        return;
      }

      // Ctrl+S -> Native Office Save Snapshot (strictly blocks browser "Save Webpage" dialog!)
      if (key === 's' && !e.shiftKey && !e.altKey) {
        e.preventDefault();
        e.stopPropagation();
        void handleQuickSave();
        return;
      }

      // Ctrl+Shift+H -> Toggle Version History Drawer
      if (key === 'h' && e.shiftKey && !e.altKey) {
        e.preventDefault();
        setActiveDrawer((prev) => {
          const next = prev === 'history' ? null : 'history';
          if (next === 'history') void refreshSnapshots();
          return next;
        });
        return;
      }

      // Ctrl+Shift+M -> Toggle Comments Drawer
      if (key === 'm' && e.shiftKey && !e.altKey) {
        e.preventDefault();
        setActiveDrawer((prev) => (prev === 'comments' ? null : 'comments'));
      }
    };

    window.addEventListener('keydown', onGlobalKeyDown, { capture: true });
    return () => window.removeEventListener('keydown', onGlobalKeyDown, { capture: true });
  }, [isActiveView, handleQuickSave, handleOpenPrintPreview, printSource, refreshSnapshots, showShortcuts]);

  const handlePdfReplaced = useCallback(() => {
    onEpochReloadRequired('版式文档原件已更新，正在重新加载...');
  }, [onEpochReloadRequired]);

  const toggleOfflineSimulation = () => {
    if (simulatedOffline) {
      simulatedOfflineRef.current = false;
      setSimulatedOffline(false);
      setSaveState('saving');
      setSaveErrorDetail(null);
      provider.connect();
      showToast('网络已恢复，正在增量合并本地离线修改...');
    } else {
      simulatedOfflineRef.current = true;
      statusRef.current = 'disconnected';
      setSimulatedOffline(true);
      setStatus('disconnected');
      setSaveState('offline_saved');
      setLastSavedAt(Date.now());
      provider.disconnect();
      showToast('已切换为离线模拟模式：可继续编辑，改动将实时保存在浏览器本地缓存中。');
    }
  };

  const handleRenameBlur = async () => {
    const trimmed = titleDraft.trim();
    if (!canEditBody || !trimmed || trimmed === docMeta.title) return;
    try {
      await api.updateDoc(user.id, docMeta.id, { title: trimmed });
      onDocMetaChanged();
    } catch (err) {
      setTitleDraft(docMeta.title);
      showToast(`重命名失败：${(err as Error).message}`);
    }
  };

  const handleToggleStar = async () => {
    if (!canEditBody) return;
    const prev = isStarred;
    const next = !prev;
    setIsStarred(next);
    try {
      await api.updateDoc(user.id, docMeta.id, { isStarred: next });
      onDocMetaChanged();
    } catch (err) {
      setIsStarred(prev);
      showToast(`更新收藏状态失败：${(err as Error).message}`);
    }
  };

  const handleDuplicate = async () => {
    try {
      const copy = await api.duplicateDoc(user.id, docMeta.id);
      showToast(`已创建副本「${copy.title}」`);
      onDocDuplicated(copy.id);
    } catch (err) {
      showToast(`复制文档失败：${(err as Error).message}`);
    }
  };

  const handleDownloadSource = async () => {
    try {
      const extMap = { doc: '.docx', sheet: '.xlsx', slide: '.pptx', pdf: '.pdf' } as const;
      const fallback = sourceFileName || `${titleDraft || docMeta.title}${extMap[docMeta.docType]}`;
      await api.downloadSourceFile(user.id, docMeta.id, fallback);
      showToast(`已开始下载导入原件「${fallback}」`);
    } catch (err) {
      showToast(`下载原件失败：${(err as Error).message}`);
    }
  };

  const handleConfirmDelete = async () => {
    setDeleting(true);
    try {
      await api.deleteDoc(user.id, docMeta.id);
      setShowDeleteConfirm(false);
      onDocDeleted(docMeta.id);
    } catch (err) {
      showToast(`删除失败：${(err as Error).message}`);
    } finally {
      setDeleting(false);
    }
  };

  const handleSaveMilestone = async () => {
    if (!canEditBody) return;
    window.dispatchEvent(new CustomEvent('office:flush-pending'));
    setSavingMilestone(true);
    try {
      await new Promise((r) => setTimeout(r, 60));
      const res = await api.createNamedSnapshot(
        user.id,
        docMeta.id,
        milestoneLabel || `里程碑版本 ${new Date().toLocaleTimeString('zh-CN')}`,
      );
      lastPersistedClockRef.current = Math.max(
        lastPersistedClockRef.current,
        lastLocalEditClockRef.current,
      );
      setSaveErrorDetail(null);
      setSaveState('saved');
      setLastSavedAt(Date.now());
      setMilestoneLabel('');
      showToast(`已保存命名版本（第 ${res.versionNo} 版，压缩后 ${formatByteSize(res.yjsByteSize)}）`);
      await refreshSnapshots();
      onDocMetaChanged();
    } catch (err) {
      showToast(`保存里程碑失败：${(err as Error).message}`);
    } finally {
      setSavingMilestone(false);
    }
  };

  const handlePreviewSnapshot = async (snapshotId: string) => {
    try {
      const payload = await api.getSnapshotPayload(user.id, docMeta.id, snapshotId);
      setPreviewData(payload);
    } catch (err) {
      showToast(`加载历史快照预览失败：${(err as Error).message}`);
    }
  };

  const executeRestoreSnapshot = async (snapshotId: string) => {
    setRestoring(true);
    try {
      await api.restoreSnapshot(user.id, docMeta.id, snapshotId);
      setPreviewData(null);
      setPendingRestoreId(null);
    } catch (err) {
      showToast(`回滚失败：${(err as Error).message}`);
    } finally {
      setRestoring(false);
    }
  };

  useEffect(() => {
    if (!moreMenuOpen) return;
    const onPointerDown = (e: MouseEvent) => {
      if (moreMenuRef.current && !moreMenuRef.current.contains(e.target as Node)) {
        setMoreMenuOpen(false);
      }
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setMoreMenuOpen(false);
    };
    window.addEventListener('mousedown', onPointerDown);
    window.addEventListener('keydown', onKeyDown);
    return () => {
      window.removeEventListener('mousedown', onPointerDown);
      window.removeEventListener('keydown', onKeyDown);
    };
  }, [moreMenuOpen]);

  const formattedSaveTime = useMemo(
    () =>
      new Date(lastSavedAt).toLocaleTimeString('zh-CN', {
        hour: '2-digit',
        minute: '2-digit',
      }),
    [lastSavedAt],
  );

  const isPortaledTopbar = Boolean(topbarPortalEl);

  const topbarInnerContent = (
    <>
      <div className="doc-title-group">
        {!isPortaledTopbar && onBackToDrive && (
          <button
            type="button"
            className="back-to-drive-btn"
            onClick={() => onBackToDrive(docMeta.parentFolderId ?? null)}
            title="返回文件空间管理目录与文档"
          >
            <ArrowLeft size={14} />
            <span>文件空间</span>
          </button>
        )}
        {!isPortaledTopbar && onToggleSidebar && (
          <button
            type="button"
            className={`tool-btn sidebar-collapse-btn ${sidebarCollapsed ? 'active' : ''}`}
            onClick={onToggleSidebar}
            title={sidebarCollapsed ? '展开左侧组织导航（Ctrl+\\）' : '收起左侧导航进入沉浸全屏（Ctrl+\\）'}
            aria-label={sidebarCollapsed ? '展开左侧导航栏' : '收起左侧导航栏'}
          >
            <PanelLeft size={16} />
          </button>
        )}
        <span className={`badge type-${docMeta.docType}`}>
          {DOC_TYPE_SHORT_LABELS[docMeta.docType]}
        </span>
        <input
          className="doc-title-input"
          value={titleDraft}
          disabled={!canEditBody}
          onChange={(e) => setTitleDraft(e.target.value)}
          onBlur={handleRenameBlur}
          onKeyDown={(e) => {
            if (e.key === 'Enter') (e.currentTarget as HTMLInputElement).blur();
          }}
          aria-label="文档标题"
        />
        {canEditBody && (
          <button
            type="button"
            className={`tool-btn ${isStarred ? 'star-active' : ''}`}
            onClick={handleToggleStar}
            title={isStarred ? '取消星标收藏' : '添加星标收藏'}
            aria-label={isStarred ? '取消星标收藏' : '添加星标收藏'}
          >
            <Star size={15} fill={isStarred ? '#F59E0B' : 'none'} />
          </button>
        )}
        {canEditBody && onRequestMoveDoc ? (
          <button
            type="button"
            className="org-header-pill clickable"
            onClick={() =>
              onRequestMoveDoc({
                id: docMeta.id,
                title: titleDraft,
                parentFolderId: docMeta.parentFolderId ?? null,
              })
            }
            title={
              docMeta.orgPath && docMeta.orgPath.length > 0
                ? `所属组织：${docMeta.orgPath.join(' / ')}（点击调整）`
                : '未归类文档（点击归档到组织部门）'
            }
          >
            <Building2 size={12} />
            <span>
              {docMeta.orgPath && docMeta.orgPath.length > 0
                ? docMeta.orgPath[docMeta.orgPath.length - 1]
                : '归档到部门'}
            </span>
          </button>
        ) : (
          docMeta.orgPath &&
          docMeta.orgPath.length > 0 && (
            <span className="org-header-pill" title={`所属组织：${docMeta.orgPath.join(' / ')}`}>
              <Building2 size={12} />
              <span>{docMeta.orgPath[docMeta.orgPath.length - 1]}</span>
            </span>
          )
        )}
        <button
          type="button"
          className={`save-status-pill save-${saveState}`}
          disabled={!canEditBody && saveState !== 'error'}
          onClick={() => {
            if (saveState === 'error') {
              setSaveState('saving');
              setSaveErrorDetail(null);
              if (!simulatedOfflineRef.current) provider.connect();
              if (canEditBody) void handleQuickSave();
            } else if (canEditBody) {
              void handleQuickSave();
            }
          }}
          title={
            saveState === 'saved'
              ? `已持久保存至云端（${new Date(lastSavedAt).toLocaleTimeString('zh-CN')} · 第 ${docMeta.docEpoch} 纪元 · ${ROLE_LABELS[role]}），点击或按 Ctrl+S 创建命名快照`
              : saveState === 'saving'
                ? '正在等待云端数据库落盘确认（WAL 确认后将自动变为已保存）…'
                : saveState === 'error'
                  ? `云端保存异常：${saveErrorDetail || '正在自动重试'}（点击立即重试保存）`
                  : saveState === 'offline_saved'
                    ? '当前离线，修改已保存在浏览器本地缓存中，恢复联网后将自动合并同步'
                    : '正在连接协同服务并加载最新内容…'
          }
        >
          {saveState === 'saved' && (
            <>
              <CheckCircle2 size={13} />
              <span>已保存 {formattedSaveTime}</span>
            </>
          )}
          {saveState === 'saving' && (
            <>
              <Loader2 size={13} className="spin-icon" />
              <span>保存中…</span>
            </>
          )}
          {saveState === 'error' && (
            <>
              <AlertTriangle size={13} />
              <span>保存失败 · 点击重试</span>
            </>
          )}
          {saveState === 'offline_saved' && (
            <>
              <CloudOff size={13} />
              <span>离线已缓存</span>
            </>
          )}
          {saveState === 'loading' && (
            <>
              <Loader2 size={13} className="spin-icon" />
              <span>同步中…</span>
            </>
          )}
        </button>
      </div>

      <div className="doc-actions-group">
        <div
          className="peer-stack"
          title={`当前 ${peers.length} 人在线协同${peers.length > 0 ? `：${peers.map((p) => p.name).join('、')}` : ''}`}
        >
          {peers.slice(0, 4).map((p) => (
            <span
              key={p.clientId}
              className="peer-avatar"
              style={{ backgroundColor: p.color }}
              title={p.name}
            >
              {p.name.slice(0, 1)}
            </span>
          ))}
          <span className="peer-count">{peers.length}</span>
        </div>

        {simulatedOffline && (
          <button
            type="button"
            className="btn btn-warning btn-sm"
            onClick={toggleOfflineSimulation}
            title="当前处于离线模拟状态，点击恢复联网并自动合并修改"
          >
            <WifiOff size={14} /> 恢复联网
          </button>
        )}

        {onCopyShareLink && (
          <button
            type="button"
            className="btn btn-primary btn-sm"
            onClick={() => onCopyShareLink(docMeta.id, titleDraft)}
            title="复制直达协作链接发送给同事"
          >
            <Link2 size={14} /> 分享
          </button>
        )}

        <button
          type="button"
          className={`btn btn-sm ${activeDrawer === 'comments' ? 'btn-active' : 'btn-ghost'}`}
          onClick={() => setActiveDrawer(activeDrawer === 'comments' ? null : 'comments')}
          title="协同评论（Ctrl+Shift+M）"
        >
          <MessageSquare size={14} /> 评论
          {openCommentCount > 0 && <span className="btn-count-pill">{openCommentCount}</span>}
        </button>

        <button
          type="button"
          className={`btn btn-sm ${activeDrawer === 'history' ? 'btn-active' : 'btn-ghost'}`}
          onClick={() => {
            const next = activeDrawer === 'history' ? null : 'history';
            setActiveDrawer(next);
            if (next === 'history') void refreshSnapshots();
          }}
          title="版本历史与快照回滚（Ctrl+Shift+H）"
        >
          <History size={14} /> 历史
        </button>

        <div className="topbar-more-wrap" ref={moreMenuRef}>
          <button
            type="button"
            className={`tool-btn topbar-more-btn ${moreMenuOpen ? 'active' : ''}`}
            onClick={() => setMoreMenuOpen((v) => !v)}
            title="更多文档操作（保存快照、权限、复制、快捷键、删除）"
            aria-label="更多文档操作"
            aria-expanded={moreMenuOpen}
          >
            <MoreHorizontal size={17} />
          </button>

          {moreMenuOpen && (
            <div className="topbar-more-popover" role="menu">
              <div className="topbar-more-meta">
                <span className={`badge role-${role}`}>{ROLE_LABELS[role]}</span>
                <span className="muted-text">第 {docMeta.docEpoch} 纪元</span>
              </div>
              {canEditBody && (
                <button
                  type="button"
                  className="topbar-more-item"
                  role="menuitem"
                  onClick={() => {
                    setMoreMenuOpen(false);
                    void handleQuickSave();
                  }}
                >
                  <Save size={14} />
                  <span>保存版本快照</span>
                  <kbd>Ctrl+S</kbd>
                </button>
              )}
              <button
                type="button"
                className="topbar-more-item"
                role="menuitem"
                onClick={() => {
                  setMoreMenuOpen(false);
                  handleOpenPrintPreview();
                }}
              >
                <Printer size={14} />
                <span>打印预览 / 导出 PDF</span>
                <kbd>Ctrl+P</kbd>
              </button>
              <button
                type="button"
                className="topbar-more-item"
                role="menuitem"
                onClick={() => {
                  setMoreMenuOpen(false);
                  if (onOpenDocAcl) onOpenDocAcl();
                  else setShowAcl(true);
                }}
              >
                <Shield size={14} />
                <span>协作成员与权限</span>
              </button>
              <button
                type="button"
                className="topbar-more-item"
                role="menuitem"
                onClick={() => {
                  setMoreMenuOpen(false);
                  void handleDuplicate();
                }}
              >
                <Copy size={14} />
                <span>复制文档副本</span>
              </button>
              {docMeta.baseAssetId && (
                <button
                  type="button"
                  className="topbar-more-item"
                  role="menuitem"
                  onClick={() => {
                    setMoreMenuOpen(false);
                    void handleDownloadSource();
                  }}
                >
                  <Download size={14} />
                  <span>下载导入原件</span>
                </button>
              )}
              <button
                type="button"
                className="topbar-more-item"
                role="menuitem"
                onClick={() => {
                  setMoreMenuOpen(false);
                  setShowMcpModal(true);
                }}
              >
                <Plug size={14} />
                <span>MCP 服务与开放 API 令牌</span>
              </button>
              <button
                type="button"
                className="topbar-more-item"
                role="menuitem"
                onClick={() => {
                  setMoreMenuOpen(false);
                  setShowShortcuts(true);
                }}
              >
                <Keyboard size={14} />
                <span>键盘快捷键</span>
                <kbd>Ctrl+/</kbd>
              </button>
              <div className="topbar-more-divider" />
              <button
                type="button"
                className="topbar-more-item"
                role="menuitem"
                onClick={() => {
                  setMoreMenuOpen(false);
                  toggleOfflineSimulation();
                }}
              >
                {simulatedOffline ? <Wifi size={14} /> : <WifiOff size={14} />}
                <span>{simulatedOffline ? '恢复在线协同' : '离线编辑演练'}</span>
              </button>
              {canEditBody && (
                <>
                  <div className="topbar-more-divider" />
                  <button
                    type="button"
                    className="topbar-more-item danger"
                    role="menuitem"
                    onClick={() => {
                      setMoreMenuOpen(false);
                      setShowDeleteConfirm(true);
                    }}
                  >
                    <Trash2 size={14} />
                    <span>移入回收站</span>
                  </button>
                </>
              )}
            </div>
          )}
        </div>
      </div>
    </>
  );

  return (
    <div className="workspace-main">
      {/* 单行高质感顶部协同状态栏（接入 UnifiedTopbar 时通过 Portal 注入，节省 52px 编辑区高度） */}
      {topbarPortalEl ? (
        createPortal(topbarInnerContent, topbarPortalEl)
      ) : (
        <header className="doc-topbar">{topbarInnerContent}</header>
      )}

      {!warningsDismissed && importWarnings.length > 0 && (
        <div className={`import-warning-banner ${warningsExpanded ? 'is-expanded' : ''}`} role="status">
          <AlertTriangle size={15} className="import-warning-icon" />
          <div className="import-warning-text">
            <strong>导入兼容性提示（{importWarnings.length} 项）：</strong>
            {warningsExpanded || importWarnings.length === 1 ? (
              <ul className="import-warning-list">
                {importWarnings.map((w, idx) => (
                  <li key={`${w.code || 'warn'}-${idx}`}>{w.message}</li>
                ))}
              </ul>
            ) : (
              <span>
                {importWarnings[0].message}
                {' '}
                <button
                  type="button"
                  className="import-warning-toggle"
                  onClick={() => setWarningsExpanded(true)}
                >
                  展开全部 {importWarnings.length} 条
                </button>
              </span>
            )}
            {warningsExpanded && importWarnings.length > 1 && (
              <button
                type="button"
                className="import-warning-toggle"
                onClick={() => setWarningsExpanded(false)}
              >
                收起提示
              </button>
            )}
          </div>
          {docMeta.baseAssetId && (
            <button
              type="button"
              className="btn btn-ghost btn-sm"
              onClick={() => void handleDownloadSource()}
            >
              <Download size={13} /> 下载导入原件
            </button>
          )}
          <button
            type="button"
            className="icon-btn"
            aria-label="关闭导入兼容性提示"
            onClick={() => setWarningsDismissed(true)}
          >
            <X size={14} />
          </button>
        </div>
      )}

      {notice && (
        <div className="toast-banner">
          <span>{notice}</span>
          <button className="btn-link" onClick={() => setNotice(null)}>
            关闭
          </button>
        </div>
      )}

      {/* 主编辑区（四引擎按需懒加载 + 作用域 ErrorBoundary + React.memo 隔离） + 右侧抽屉 */}
      <div className="editor-workspace-body">
        <ErrorBoundary
          key={`editor-eb-${docMeta.id}-${docMeta.docEpoch}`}
          inline
          title={`${DOC_TYPE_LABELS[docMeta.docType]}渲染遇到异常`}
        >
        <Suspense
          fallback={
            <div className="editor-skeleton-stage">
              <div className="skeleton-bar skeleton-toolbar" />
              <div className="skeleton-paper">
                <div className="skeleton-line w-60 h-lg" />
                <div className="skeleton-line w-90" />
                <div className="skeleton-line w-85" />
                <div className="skeleton-line w-70" />
                <div className="skeleton-block" />
              </div>
              <span className="muted-text">正在按需加载{DOC_TYPE_LABELS[docMeta.docType]}引擎...</span>
            </div>
          }
        >
          {docMeta.docType === 'doc' && (
            <DocTipTapPane
              ydoc={ydoc}
              provider={provider}
              docId={docMeta.id}
              docTitle={docMeta.title}
              role={role}
              canEdit={canEditBody}
              userId={user.id}
              userName={user.name}
              userColor={user.avatarColor}
              isActiveView={isActiveView}
              onDocReplaced={(msg) => onEpochReloadRequired(msg)}
              onRegisterPrintProvider={handleRegisterPrintProvider}
              onOpenPrintPreview={handleOpenPrintPreview}
              onNotify={onNotify}
              onOpenAiSelection={IS_DEMO_MODE ? undefined : handleAiSelection}
            />
          )}

          {docMeta.docType === 'sheet' && (
            <UniverSheetPane
              ydoc={ydoc}
              provider={provider}
              docId={docMeta.id}
              docTitle={docMeta.title}
              role={role}
              canEdit={canEditBody}
              userId={user.id}
              userName={user.name}
              userColor={user.avatarColor}
              dataReady={synced}
              isActiveView={isActiveView}
              onOpenTemplates={onOpenExcelTemplates}
              onSheetReplaced={(msg) => onEpochReloadRequired(msg)}
              onSelectionChange={setActiveSheetSelection}
              onRegisterPrintProvider={handleRegisterPrintProvider}
              onOpenPrintPreview={handleOpenPrintPreview}
              onNotify={onNotify}
            />
          )}

          {docMeta.docType === 'slide' && (
            <SlideDeckPane
              ydoc={ydoc}
              provider={provider}
              docId={docMeta.id}
              docTitle={docMeta.title}
              role={role}
              canEdit={canEditBody}
              userId={user.id}
              userName={user.name}
              userColor={user.avatarColor}
              isActiveView={isActiveView}
              onPptReplaced={(msg) => onEpochReloadRequired(msg)}
              onRegisterPrintProvider={handleRegisterPrintProvider}
              onOpenPrintPreview={handleOpenPrintPreview}
              onNotify={onNotify}
              onOpenAiSelection={IS_DEMO_MODE ? undefined : handleAiSelection}
            />
          )}

          {docMeta.docType === 'pdf' && (
            <PdfAnnotatorPane
              ydoc={ydoc}
              docId={docMeta.id}
              docTitle={docMeta.title}
              baseAssetId={docMeta.baseAssetId}
              role={role}
              canAnnotate={canComment}
              canReplaceBase={canEditBody}
              userId={user.id}
              userName={user.name}
              userColor={user.avatarColor}
              isActiveView={isActiveView}
              onPdfReplaced={handlePdfReplaced}
              onOpenAiSelection={!IS_DEMO_MODE && canComment ? handleAiSelection : undefined}
              onRegisterPrintProvider={handleRegisterPrintProvider}
              onOpenPrintPreview={handleOpenPrintPreview}
              onNotify={onNotify}
            />
          )}
        </Suspense>
        </ErrorBoundary>

        {activeDrawer !== 'smart' && (
          <div className="ai-launcher-anchor">
            <button
              ref={aiLauncherRef}
              type="button"
              className="ai-launcher"
              data-suite={docMeta.docType}
              aria-label="AI 助手"
              aria-haspopup="dialog"
              title="打开 AI 助手"
              onClick={() => {
                setActiveAiSelection(null);
                setActiveDrawer('smart');
              }}
            >
              <span className="ai-launcher-icon" aria-hidden="true">
                <Sparkles size={17} strokeWidth={2.1} />
              </span>
              <span className="ai-launcher-label">AI 助手</span>
            </button>
          </div>
        )}

        {activeDrawer === 'smart' && (
          <ErrorBoundary
            key={`ai-eb-${docMeta.id}`}
            inline
            title="AI 助手面板遇到异常"
            onReset={() => setActiveDrawer(null)}
          >
          <Suspense fallback={<div className="ai-launcher-anchor"><span className="ai-launcher" role="status">正在加载 AI 助手…</span></div>}>
            <SmartTransformDrawer
              ydoc={ydoc}
              orgPath={docMeta.orgPath}
              docId={docMeta.id}
              docType={docMeta.docType}
              documentTitle={titleDraft}
              docEpoch={docMeta.docEpoch}
              role={role}
              userId={user.id}
              userName={user.name}
              activeSheetSelection={activeSheetSelection}
              selectedText={activeAiSelection?.text ?? null}
              selectedSlide={activeAiSelection?.slide}
              selectedPdf={activeAiSelection?.pdf}
              wordSelection={activeAiSelection?.word}
              onConsumeSelection={() => setActiveAiSelection(null)}
              onDocumentTitleChanged={(nextTitle) => setTitleDraft(nextTitle)}
              onWorkspaceMutated={onDocMetaChanged}
              onOpenNewDoc={onDocDuplicated}
              onOpenMcpModal={() => setShowMcpModal(true)}
              onClose={() => {
                setActiveAiSelection(null);
                setActiveDrawer(null);
                requestAnimationFrame(() => aiLauncherRef.current?.focus({ preventScroll: true }));
              }}
              onNotify={(msg, tone) => {
                if (onNotify) onNotify(msg, tone);
                else showToast(msg);
              }}
            />
          </Suspense>
          </ErrorBoundary>
        )}

        {(activeDrawer === 'history' || activeDrawer === 'comments') && (
          <aside className="right-drawer">
            <div className="drawer-tabs">
              <button
                className={activeDrawer === 'history' ? 'active' : ''}
                onClick={() => {
                  setActiveDrawer('history');
                  void refreshSnapshots();
                }}
              >
                历史快照（{snapshots.length}）
              </button>
              <button
                className={activeDrawer === 'comments' ? 'active' : ''}
                onClick={() => setActiveDrawer('comments')}
              >
                协同评论
              </button>
            </div>

            {activeDrawer === 'history' ? (
              <div className="drawer-section">
                {canEditBody && (
                  <div className="milestone-creator">
                    <input
                      type="text"
                      placeholder="输入版本名称（如 第一版评审定稿）"
                      value={milestoneLabel}
                      onChange={(e) => setMilestoneLabel(e.target.value)}
                    />
                    <button
                      className="btn btn-primary"
                      disabled={savingMilestone}
                      onClick={handleSaveMilestone}
                    >
                      <Save size={14} />
                      {savingMilestone ? '保存中...' : '保存里程碑'}
                    </button>
                  </div>
                )}

                <div className="snapshot-list">
                  {snapshots.map((snap) => (
                    <div key={snap.id} className="snapshot-card">
                      <div className="snapshot-card-top">
                        <strong>第 {snap.versionNo} 版</strong>
                        <span className={`snap-kind kind-${snap.snapshotKind}`}>
                          {SNAPSHOT_KIND_LABELS[snap.snapshotKind] ?? snap.snapshotKind}
                        </span>
                        <span className="muted-text">第 {snap.docEpoch} 纪元</span>
                      </div>
                      {snap.label && <div className="snapshot-label">{snap.label}</div>}
                      {snap.plainTextExcerpt && (
                        <div className="snapshot-excerpt">{snap.plainTextExcerpt}</div>
                      )}
                      <div className="snapshot-meta">
                        <span>{snap.createdByName ?? '系统自动'}</span>
                        <span>{formatByteSize(snap.yjsByteSize)}</span>
                        <span>{new Date(snap.createdAt).toLocaleTimeString('zh-CN')}</span>
                      </div>
                      <div className="snapshot-actions">
                        <button
                          className="btn-link"
                          onClick={() => handlePreviewSnapshot(snap.id)}
                        >
                          沙箱只读预览
                        </button>
                        {canEditBody && (
                          <button
                            className="btn-link danger"
                            disabled={restoring}
                            onClick={() => setPendingRestoreId(snap.id)}
                          >
                            安全回滚
                          </button>
                        )}
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            ) : (
              <Suspense fallback={<div className="drawer-empty muted-text">正在加载评论面板...</div>}>
              <CommentsPanel
                ydoc={ydoc}
                canComment={canComment}
                currentUser={user}
                workspaceUsers={workspaceUsers}
                pendingAnchorText={pendingAnchorText}
                onClearPendingAnchor={() => setPendingAnchorText(null)}
                onOpenCountChange={setOpenCommentCount}
              />
              </Suspense>
            )}
          </aside>
        )}
      </div>

      <Suspense fallback={null}>
      {previewData && (
        <SnapshotPreviewModal
          preview={previewData}
          canRestore={canEditBody}
          restoring={restoring}
          onClose={() => setPreviewData(null)}
          onRestore={(id) => {
            setPreviewData(null);
            setPendingRestoreId(id);
          }}
        />
      )}

      {showAcl && (
        <AclModal
          docId={docMeta.id}
          docTitle={titleDraft}
          currentUserId={user.id}
          isOwner={role === 'owner'}
          workspaceUsers={workspaceUsers}
          onChanged={onDocMetaChanged}
          onClose={() => setShowAcl(false)}
        />
      )}

      {showMcpModal && (
        <McpIntegrationModal
          userId={user.id}
          userName={user.name}
          onClose={() => setShowMcpModal(false)}
          onNotify={(msg, tone) => {
            if (onNotify) onNotify(msg, tone);
            else showToast(msg);
          }}
        />
      )}

      {showShortcuts && (
        <ShortcutsModal
          activeDocType={docMeta.docType}
          onClose={() => setShowShortcuts(false)}
        />
      )}

      {printSource && (
        <PrintPreviewModal
          source={printSource}
          userId={user.id}
          onClose={() => setPrintSource(null)}
          onNotify={(msg, tone) => {
            if (onNotify) onNotify(msg, tone);
            else showToast(msg);
          }}
        />
      )}

      {showDeleteConfirm && (
        <ConfirmModal
          title="移入回收站"
          description={`确定要将「${titleDraft}」移入回收站吗？移入后在线协作者将断开连接，你随时可以在左侧「回收站」中一键恢复。`}
          confirmLabel="确认移入回收站"
          danger
          busy={deleting}
          onCancel={() => setShowDeleteConfirm(false)}
          onConfirm={handleConfirmDelete}
        />
      )}

      {pendingRestoreId && (
        <ConfirmModal
          title="确认安全回滚历史版本"
          description="回滚前系统会自动对当前内容创建保护点备份，并晋升文档纪元号通知全体在线协作者平滑切换，确保离线旧改动不会覆盖回滚结果。"
          confirmLabel="确认执行安全回滚"
          danger
          busy={restoring}
          onCancel={() => setPendingRestoreId(null)}
          onConfirm={() => void executeRestoreSnapshot(pendingRestoreId)}
        />
      )}

      {typeof window !== 'undefined' &&
        new URLSearchParams(window.location.search).get('perf') === '1' && (
          <PerfTelemetryHud
            ydoc={ydoc}
            docId={docMeta.id}
            docTitle={titleDraft}
            docType={docMeta.docType}
            onlineCount={peers.length}
          />
        )}
      </Suspense>
    </div>
  );
}

export const CollaborativeWorkspace = memo(CollaborativeWorkspaceImpl);
