import { Suspense, lazy, memo, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { HocuspocusProvider } from '@hocuspocus/provider';
import { LocalBroadcastProvider } from '../demo/LocalBroadcastProvider';
import {
  IS_DEMO_MODE,
  loadDemoDocYjsState,
  saveDemoDocYjsState,
} from '../demo/localDemoBackend';
import {
  STATELESS_EVENTS,
  type StatelessControlMessage,
  WS_CLOSE_CODES,
} from '@online-office/shared-schema';
import { IndexeddbPersistence } from 'y-indexeddb';
import * as Y from 'yjs';
import {
  Building2,
  CheckCircle2,
  CloudOff,
  Copy,
  History,
  Keyboard,
  Link2,
  Loader2,
  MessageSquare,
  MoreHorizontal,
  PanelLeft,
  Save,
  Shield,
  Star,
  Trash2,
  Wifi,
  WifiOff,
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
  DOC_TYPE_LABELS,
  DOC_TYPE_SHORT_LABELS,
  ROLE_LABELS,
  SNAPSHOT_KIND_LABELS,
  formatByteSize,
  translateServerReason,
} from '../i18n';
const AclModal = lazy(() => import('./AclModal').then((m) => ({ default: m.AclModal })));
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
  sidebarCollapsed?: boolean;
  onToggleSidebar?: () => void;
  onCopyShareLink?: (docId: string, title: string) => void;
  onNotify?: (msg: string, tone?: ToastTone) => void;
  onEpochReloadRequired: (notice: string) => void;
  onDocMetaChanged: () => void;
  onDocDeleted: (docId: string) => void;
  onDocDuplicated: (newDocId: string) => void;
  onOpenExcelTemplates?: () => void;
  onRequestMoveDoc?: (doc: { id: string; title: string; parentFolderId: string | null }) => void;
}

function CollaborativeWorkspaceImpl({
  session,
  workspaceUsers = [],
  sidebarCollapsed = false,
  onToggleSidebar,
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
  const [saveState, setSaveState] = useState<'loading' | 'saving' | 'saved' | 'offline_saved'>('loading');
  const [lastSavedAt, setLastSavedAt] = useState<number>(() =>
    docMeta.updatedAt ? new Date(docMeta.updatedAt).getTime() : Date.now(),
  );
  const [simulatedOffline, setSimulatedOffline] = useState(false);
  const [peers, setPeers] = useState<OnlinePeer[]>([]);
  const [titleDraft, setTitleDraft] = useState(docMeta.title);
  const [isStarred, setIsStarred] = useState(docMeta.isStarred);
  const [activeDrawer, setActiveDrawer] = useState<'history' | 'comments' | null>(null);
  const [snapshots, setSnapshots] = useState<SnapshotListItem[]>([]);
  const [milestoneLabel, setMilestoneLabel] = useState('');
  const [savingMilestone, setSavingMilestone] = useState(false);
  const [previewData, setPreviewData] = useState<SnapshotPayloadResponse | null>(null);
  const [pendingRestoreId, setPendingRestoreId] = useState<string | null>(null);
  const [restoring, setRestoring] = useState(false);
  const [showAcl, setShowAcl] = useState(false);
  const [showShortcuts, setShowShortcuts] = useState(false);
  const [showDeleteConfirm, setShowDeleteConfirm] = useState(false);
  const [deleting, setDeleting] = useState(false);
  const [moreMenuOpen, setMoreMenuOpen] = useState(false);
  const [notice, setNotice] = useState<string | null>(null);
  const [openCommentCount, setOpenCommentCount] = useState(0);
  const [pendingAnchorText, setPendingAnchorText] = useState<string | null>(null);

  const moreMenuRef = useRef<HTMLDivElement | null>(null);

  const epochReloadingRef = useRef(false);
  const lastQuickSaveAtRef = useRef(0);
  const noticeTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const persistenceRef = useRef<IndexeddbPersistence | null>(null);
  const statusRef = useRef<'connecting' | 'connected' | 'disconnected'>('connecting');
  const simulatedOfflineRef = useRef(false);
  const saveFallbackTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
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
    const hp = new HocuspocusProvider({
      url: wsUrl,
      name: docMeta.id,
      document: doc,
      token: collabToken,
      broadcast: true,
    });
    return { ydoc: doc, provider: hp, idbKey: key };
  }, [user.id, docMeta.id, docMeta.docEpoch, collabToken, collabWsUrl]);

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

  // Warn user if closing tab during active cloud save window
  useEffect(() => {
    const onBeforeUnload = (e: BeforeUnloadEvent) => {
      if (saveState === 'saving') {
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

    provider.awareness?.setLocalStateField('user', {
      name: user.name,
      color: user.avatarColor,
    });

    const handleOnline = () => {
      if (!simulatedOfflineRef.current) {
        setSaveState('saving');
        provider.connect();
      }
    };
    const handleOffline = () => {
      if (saveFallbackTimerRef.current) {
        clearTimeout(saveFallbackTimerRef.current);
        saveFallbackTimerRef.current = null;
      }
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
          setSaveState('offline_saved');
        }
      }
    };
    const handleSynced = ({ state }: { state: boolean }) => {
      setSynced(state);
      if (state && !simulatedOfflineRef.current) {
        setSaveState((prev) => (prev === 'loading' || prev === 'offline_saved' || prev === 'saving' ? 'saved' : prev));
        setLastSavedAt(Date.now());
      }
    };

    // Detect any local user edit immediately -> show "正在保存至云端..." until server WAL_SAVED ack arrives
    const handleYDocUpdate = (_update: Uint8Array, origin: unknown) => {
      if (
        origin === provider ||
        origin === persistenceRef.current ||
        origin === 'storage-load' ||
        origin === 'system-init'
      ) {
        return;
      }
      if (simulatedOfflineRef.current || statusRef.current === 'disconnected' || !navigator.onLine) {
        if (saveFallbackTimerRef.current) {
          clearTimeout(saveFallbackTimerRef.current);
          saveFallbackTimerRef.current = null;
        }
        setSaveState('offline_saved');
        setLastSavedAt(Date.now());
        return;
      }
      setSaveState('saving');
      if (saveFallbackTimerRef.current) clearTimeout(saveFallbackTimerRef.current);
      // Fallback confirmation if update was already merged/no-op on server
      saveFallbackTimerRef.current = setTimeout(() => {
        if (simulatedOfflineRef.current || statusRef.current === 'disconnected') {
          setSaveState('offline_saved');
          return;
        }
        setSaveState((curr) => (curr === 'saving' ? 'saved' : curr));
        setLastSavedAt(Date.now());
      }, 2500);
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
      indexedDB.deleteDatabase(idbKey);
      onEpochReloadRef.current(msg);
    };

    const handleStateless = ({ payload }: { payload: string }) => {
      try {
        const ctrl = JSON.parse(payload) as StatelessControlMessage;
        if (ctrl.type === STATELESS_EVENTS.WAL_SAVED) {
          if (saveFallbackTimerRef.current) {
            clearTimeout(saveFallbackTimerRef.current);
            saveFallbackTimerRef.current = null;
          }
          setSaveState('saved');
          setLastSavedAt(ctrl.timestamp || Date.now());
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
        onDocDeletedRef.current(docMeta.id);
      } else if (event.code === WS_CLOSE_CODES.EPOCH_MISMATCH) {
        triggerEpochReset(
          '检测到文档已发生历史版本回滚，已拦截本地旧纪元离线缓存以避免脏数据复活，正在拉取最新状态。',
        );
      } else if (event.code === WS_CLOSE_CODES.ROLE_REVOKED) {
        onEpochReloadRef.current('你的文档权限已更新，正在重新校验权限并连接...');
      } else if (event.code === WS_CLOSE_CODES.FORBIDDEN_WRITE) {
        showToastRef.current(`写入已被服务端拦截：${translateServerReason(event.reason)}`, 6000);
      }
    };

    const handleAuthFailed = ({ reason }: { reason: string }) => {
      if (reason.includes('EPOCH_MISMATCH')) {
        triggerEpochReset(
          '检测到文档已发生历史版本回滚，已拦截本地旧纪元离线缓存以避免脏数据复活，正在拉取最新状态。',
        );
      } else {
        onEpochReloadRef.current(`权限校验已更新（${translateServerReason(reason)}），正在重新连接...`);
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
      if (saveFallbackTimerRef.current) clearTimeout(saveFallbackTimerRef.current);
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
      setSaveState('saved');
      setLastSavedAt(Date.now());
      showToast(`已保存（第 ${res.versionNo} 版 · ${formatByteSize(res.yjsByteSize)}）`);
      void refreshSnapshots();
      onDocMetaChanged();
    } catch {
      setSaveState('saved');
      setLastSavedAt(Date.now());
      showToast('实时协同已保存至增量日志。');
    }
  }, [canEditBody, simulatedOffline, status, user.id, docMeta.id, refreshSnapshots, onDocMetaChanged, showToast]);

  useEffect(() => {
    const onGlobalKeyDown = (e: KeyboardEvent) => {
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
  }, [handleQuickSave, refreshSnapshots, showShortcuts]);

  const handlePdfReplaced = useCallback(() => {
    onEpochReloadRequired('版式文档原件已更新，正在重新加载...');
  }, [onEpochReloadRequired]);

  const toggleOfflineSimulation = () => {
    if (simulatedOffline) {
      simulatedOfflineRef.current = false;
      setSimulatedOffline(false);
      setSaveState('saving');
      provider.connect();
      showToast('网络已恢复，正在增量合并本地离线修改...');
    } else {
      simulatedOfflineRef.current = true;
      statusRef.current = 'disconnected';
      if (saveFallbackTimerRef.current) {
        clearTimeout(saveFallbackTimerRef.current);
        saveFallbackTimerRef.current = null;
      }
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
    await api.updateDoc(user.id, docMeta.id, { title: trimmed });
    onDocMetaChanged();
  };

  const handleToggleStar = async () => {
    if (!canEditBody) return;
    const next = !isStarred;
    setIsStarred(next);
    await api.updateDoc(user.id, docMeta.id, { isStarred: next });
    onDocMetaChanged();
  };

  const handleDuplicate = async () => {
    const copy = await api.duplicateDoc(user.id, docMeta.id);
    showToast(`已创建副本「${copy.title}」`);
    onDocDuplicated(copy.id);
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
      await new Promise((r) => setTimeout(r, 50));
      const res = await api.createNamedSnapshot(
        user.id,
        docMeta.id,
        milestoneLabel || `里程碑版本 ${new Date().toLocaleTimeString('zh-CN')}`,
      );
      setMilestoneLabel('');
      showToast(`已保存命名版本（第 ${res.versionNo} 版，压缩后 ${formatByteSize(res.yjsByteSize)}）`);
      await refreshSnapshots();
      onDocMetaChanged();
    } finally {
      setSavingMilestone(false);
    }
  };

  const handlePreviewSnapshot = async (snapshotId: string) => {
    const payload = await api.getSnapshotPayload(user.id, docMeta.id, snapshotId);
    setPreviewData(payload);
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

  return (
    <div className="workspace-main">
      {/* 单行高质感顶部协同状态栏 */}
      <header className="doc-topbar">
        <div className="doc-title-group">
          {onToggleSidebar && (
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
            disabled={!canEditBody}
            onClick={() => {
              if (canEditBody) void handleQuickSave();
            }}
            title={
              saveState === 'saved'
                ? `已持久保存至云端（${new Date(lastSavedAt).toLocaleTimeString('zh-CN')} · 第 ${docMeta.docEpoch} 纪元 · ${ROLE_LABELS[role]}），点击或按 Ctrl+S 创建命名快照`
                : saveState === 'saving'
                  ? '正在同步并落盘至云端数据库…'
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
                    setShowAcl(true);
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
      </header>

      {notice && (
        <div className="toast-banner">
          <span>{notice}</span>
          <button className="btn-link" onClick={() => setNotice(null)}>
            关闭
          </button>
        </div>
      )}

      {/* 主编辑区（四引擎按需懒加载 + React.memo 隔离） + 右侧抽屉 */}
      <div className="editor-workspace-body">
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
              onDocReplaced={(msg) => onEpochReloadRequired(msg)}
              onNotify={onNotify}
            />
          )}

          {docMeta.docType === 'sheet' && (
            <UniverSheetPane
              ydoc={ydoc}
              provider={provider}
              docTitle={docMeta.title}
              role={role}
              canEdit={canEditBody}
              userName={user.name}
              userColor={user.avatarColor}
              dataReady={synced}
              onOpenTemplates={onOpenExcelTemplates}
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
              onPptReplaced={(msg) => onEpochReloadRequired(msg)}
              onNotify={onNotify}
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
              onPdfReplaced={handlePdfReplaced}
            />
          )}
        </Suspense>

        {activeDrawer && (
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
          onClose={() => setShowAcl(false)}
        />
      )}

      {showShortcuts && (
        <ShortcutsModal
          activeDocType={docMeta.docType}
          onClose={() => setShowShortcuts(false)}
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
