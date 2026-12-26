import { Suspense, lazy, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type { DocType, ExcelTemplateMeta, OrgNodeDto, OrgNodeType } from '@online-office/shared-schema';
import {
  AlertTriangle,
  ArrowUpDown,
  Building2,
  CheckSquare,
  ChevronRight,
  Command,
  Copy,
  FileSpreadsheet,
  FileText,
  FileType2,
  FolderInput,
  FolderOpen,
  FolderPlus,
  HardDrive,
  LayoutTemplate,
  Link2,
  Moon,
  PanelLeft,
  Pencil,
  Plus,
  Presentation,
  RefreshCw,
  RotateCcw,
  Search,
  Shield,
  ShieldCheck,
  Square,
  Star,
  Sun,
  Trash2,
  UploadCloud,
} from 'lucide-react';
import { IS_DEMO_MODE, resetDemoWorkspace } from './demo/localDemoBackend';
import {
  ApiError,
  type DocListItem,
  type OpenDocResponse,
  type WorkspaceUser,
  api,
  subscribeWorkspaceEvents,
} from './api';
import type { BatchCreatedDoc } from './components/BatchUploadModal';
import { CollaborativeWorkspace } from './components/CollaborativeWorkspace';
import { ContextMenu, type ContextMenuItem } from './components/ContextMenu';
import { FileDrivePage } from './components/FileDrivePage';
import type { MoveConflictState } from './components/MoveDocModal';

const AclModal = lazy(() =>
  import('./components/AclModal').then((m) => ({ default: m.AclModal })),
);
const BatchUploadModal = lazy(() =>
  import('./components/BatchUploadModal').then((m) => ({ default: m.BatchUploadModal })),
);
const CommandPaletteModal = lazy(() =>
  import('./components/CommandPaletteModal').then((m) => ({ default: m.CommandPaletteModal })),
);
const ConfirmModal = lazy(() =>
  import('./components/ConfirmModal').then((m) => ({ default: m.ConfirmModal })),
);
const CreateDocModal = lazy(() =>
  import('./components/CreateDocModal').then((m) => ({ default: m.CreateDocModal })),
);
const ExcelTemplatesModal = lazy(() =>
  import('./components/ExcelTemplatesModal').then((m) => ({ default: m.ExcelTemplatesModal })),
);
const FolderAclModal = lazy(() =>
  import('./components/FolderAclModal').then((m) => ({ default: m.FolderAclModal })),
);
const MoveDocModal = lazy(() =>
  import('./components/MoveDocModal').then((m) => ({ default: m.MoveDocModal })),
);
const OrgNodeCreateModal = lazy(() =>
  import('./components/MoveDocModal').then((m) => ({ default: m.OrgNodeCreateModal })),
);
import {
  type OrgSelection,
  OrgTreePanel,
  getOrgNodeAncestors,
} from './components/OrgTreePanel';
import { type ToastItem, ToastStack, type ToastTone } from './components/ToastStack';
import { DOC_TYPE_LABELS, DOC_TYPE_SHORT_LABELS, ROLE_LABELS, formatRelativeTime } from './i18n';

type FilterTab = 'all' | 'starred' | DocType;
type SortKey = 'updated' | 'title' | 'created';
type ViewMode = 'drive' | 'workspace';

interface UrlRouteState {
  viewMode: ViewMode;
  docId: string | null;
  folder: OrgSelection;
}

function readRouteFromUrl(): UrlRouteState {
  if (typeof window === 'undefined') {
    return { viewMode: 'drive', docId: null, folder: 'all' };
  }
  const params = new URLSearchParams(window.location.search);
  const docId = params.get('doc');
  const viewParam = params.get('view');
  const folderParam = params.get('folder');
  const folder: OrgSelection =
    folderParam === 'unassigned'
      ? 'unassigned'
      : folderParam && folderParam !== 'all'
        ? folderParam
        : 'all';
  if (docId) {
    return { viewMode: 'workspace', docId, folder };
  }
  if (viewParam === 'workspace') {
    return { viewMode: 'workspace', docId: null, folder };
  }
  return { viewMode: 'drive', docId: null, folder };
}

function writeRouteToUrl(
  next: { viewMode: ViewMode; docId?: string | null; folder?: OrgSelection },
  replace = false,
): void {
  if (typeof window === 'undefined') return;
  const url = new URL(window.location.href);
  if (next.viewMode === 'workspace') {
    url.searchParams.delete('folder');
    if (next.docId) {
      url.searchParams.set('doc', next.docId);
      url.searchParams.delete('view');
    } else {
      url.searchParams.delete('doc');
      url.searchParams.set('view', 'workspace');
    }
  } else {
    url.searchParams.delete('doc');
    url.searchParams.set('view', 'drive');
    if (next.folder && next.folder !== 'all') {
      url.searchParams.set('folder', next.folder);
    } else {
      url.searchParams.delete('folder');
    }
  }
  if (url.toString() === window.location.href) return;
  if (replace) window.history.replaceState(next, '', url.toString());
  else window.history.pushState(next, '', url.toString());
}

export function App() {
  const initialRoute = useMemo(() => readRouteFromUrl(), []);
  const [viewMode, setViewMode] = useState<ViewMode>(initialRoute.viewMode);
  const [users, setUsers] = useState<WorkspaceUser[]>([]);
  const [currentUserId, setCurrentUserId] = useState<string>(
    () => localStorage.getItem('office_demo_user') ?? '11111111-1111-4111-8111-111111111111',
  );
  const [scope, setScope] = useState<'active' | 'trash'>('active');
  const [selectedOrg, setSelectedOrg] = useState<OrgSelection>(initialRoute.folder);
  const [includeSubtree, setIncludeSubtree] = useState<boolean>(true);
  const [orgNodes, setOrgNodes] = useState<OrgNodeDto[]>([]);
  const [allOrgDocCount, setAllOrgDocCount] = useState(0);
  const [unassignedDocCount, setUnassignedDocCount] = useState(0);
  const [canCreateRootFolder, setCanCreateRootFolder] = useState(true);
  const [canUploadUnassigned, setCanUploadUnassigned] = useState(true);
  const [filterTab, setFilterTab] = useState<FilterTab>('all');
  const [searchQuery, setSearchQuery] = useState('');
  const [docs, setDocs] = useState<DocListItem[]>([]);
  const [selectedDocId, setSelectedDocId] = useState<string | null>(initialRoute.docId);
  const [activeSession, setActiveSession] = useState<OpenDocResponse | null>(null);
  const [demoResetKey, setDemoResetKey] = useState(0);
  const [toasts, setToasts] = useState<ToastItem[]>([]);
  const [loading, setLoading] = useState(false);
  const [backendError, setBackendError] = useState<string | null>(null);
  const [orgRenameReq, setOrgRenameReq] = useState<{ nodeId: string; seq: number } | null>(null);
  const [folderAclTarget, setFolderAclTarget] = useState<OrgNodeDto | null>(null);
  const [docAclTarget, setDocAclTarget] = useState<{
    docId: string;
    docTitle: string;
    isOwner: boolean;
  } | null>(null);
  const [createDefaultFolderOverride, setCreateDefaultFolderOverride] = useState<
    string | null | undefined
  >(undefined);

  // Commercial Workspace UX: Theme, Resizable & Collapsible Sidebar, Sort, Command Palette, Context Menu
  const [theme, setTheme] = useState<'light' | 'dark'>(() =>
    localStorage.getItem('office_theme') === 'dark' ? 'dark' : 'light',
  );
  const [sidebarCollapsed, setSidebarCollapsed] = useState<boolean>(
    () => localStorage.getItem('office_sidebar_collapsed') === '1',
  );
  const [sidebarWidth, setSidebarWidth] = useState<number>(() => {
    const saved = Number(localStorage.getItem('office_sidebar_width'));
    return Number.isFinite(saved) && saved >= 240 && saved <= 440 ? saved : 276;
  });
  const sidebarWidthRef = useRef(sidebarWidth);
  sidebarWidthRef.current = sidebarWidth;
  const [resizingSidebar, setResizingSidebar] = useState(false);
  const [sortBy, setSortBy] = useState<SortKey>('updated');
  const [commandPaletteOpen, setCommandPaletteOpen] = useState(false);
  const [contextMenu, setContextMenu] = useState<{
    x: number;
    y: number;
    items: ContextMenuItem[];
  } | null>(null);

  const pushToast = useCallback((message: string, tone: ToastTone = 'info', durationMs = 3800) => {
    const id = `toast_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
    setToasts((prev) => [...prev.slice(-3), { id, message, tone }]);
    if (durationMs > 0) {
      window.setTimeout(() => {
        setToasts((prev) => prev.filter((t) => t.id !== id));
      }, durationMs);
    }
  }, []);

  const dismissToast = useCallback((id: string) => {
    setToasts((prev) => prev.filter((t) => t.id !== id));
  }, []);

  // Backward-compatible helper mapping old banner calls straight to non-blocking Toasts
  const setGlobalBanner = useCallback(
    (msg: string | null) => {
      if (!msg) return;
      const tone: ToastTone =
        msg.includes('失败') || msg.includes('无法') || msg.includes('错误')
          ? 'error'
          : msg.includes('已移入') || msg.includes('已彻底') || msg.includes('已删除')
            ? 'warning'
            : 'success';
      pushToast(msg, tone);
    },
    [pushToast],
  );

  // Sync light/dark theme attribute cleanly
  useEffect(() => {
    document.documentElement.setAttribute('data-theme', theme);
    localStorage.setItem('office_theme', theme);
  }, [theme]);

  useEffect(() => {
    localStorage.setItem('office_sidebar_collapsed', sidebarCollapsed ? '1' : '0');
  }, [sidebarCollapsed]);

  // Smooth sidebar drag-resize listener (uses ref so handlers stay attached across frames)
  useEffect(() => {
    if (!resizingSidebar) return;
    const onMove = (e: MouseEvent) => {
      const clamped = Math.max(240, Math.min(440, e.clientX));
      sidebarWidthRef.current = clamped;
      setSidebarWidth(clamped);
    };
    const onUp = () => {
      setResizingSidebar(false);
      localStorage.setItem('office_sidebar_width', String(sidebarWidthRef.current));
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
    return () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
  }, [resizingSidebar]);

  const sortedDocs = useMemo(() => {
    if (scope === 'trash' || sortBy === 'updated') return docs;
    const copy = [...docs];
    if (sortBy === 'title') {
      copy.sort((a, b) => a.title.localeCompare(b.title, 'zh-CN'));
    } else if (sortBy === 'created') {
      copy.sort((a, b) => new Date(b.createdAt).getTime() - new Date(a.createdAt).getTime());
    }
    return copy;
  }, [docs, sortBy, scope]);

  // Batch organize mode
  const [batchSelectMode, setBatchSelectMode] = useState(false);
  const [checkedDocIds, setCheckedDocIds] = useState<Set<string>>(() => new Set());

  // Modals
  const [createModalType, setCreateModalType] = useState<DocType | null>(null);
  const [batchModalOpen, setBatchModalOpen] = useState(false);
  const [excelTemplatesOpen, setExcelTemplatesOpen] = useState(false);
  const [creating, setCreating] = useState(false);
  const [renamingId, setRenamingId] = useState<string | null>(null);
  const [renameDraft, setRenameDraft] = useState('');
  const [orgCreateParent, setOrgCreateParent] = useState<{
    open: boolean;
    parent: OrgNodeDto | null;
  }>({ open: false, parent: null });
  const [orgBusy, setOrgBusy] = useState(false);
  const [moveTarget, setMoveTarget] = useState<{
    docIds: string[];
    title: string;
    subtitle: string;
    initialNodeId: string | null;
    expectedParentFolders: Record<string, string | null>;
    conflict?: MoveConflictState | null;
  } | null>(null);
  const [confirmTarget, setConfirmTarget] = useState<
    | { mode: 'soft_delete' | 'permanent_delete'; doc: DocListItem }
    | { mode: 'delete_org_node'; node: OrgNodeDto }
    | null
  >(null);
  const [confirmBusy, setConfirmBusy] = useState(false);
  const searchInputRef = useRef<HTMLInputElement | null>(null);

  const activeOrgNodeId =
    selectedOrg !== 'all' && selectedOrg !== 'unassigned' ? selectedOrg : null;

  const selectedOrgAncestors = useMemo(
    () => (activeOrgNodeId ? getOrgNodeAncestors(orgNodes, activeOrgNodeId) : []),
    [orgNodes, activeOrgNodeId],
  );

  // Global app-level shortcuts (Ctrl+K command palette, Ctrl+\ toggle sidebar, Ctrl+Alt+N new suite, Ctrl+Shift+F focus search)
  useEffect(() => {
    const onAppKeyDown = (e: KeyboardEvent) => {
      const mod = e.ctrlKey || e.metaKey;
      if (!mod) return;
      const key = e.key.toLowerCase();
      if (!e.altKey && !e.shiftKey && key === 'k') {
        e.preventDefault();
        setCommandPaletteOpen((v) => !v);
      } else if (!e.altKey && !e.shiftKey && e.key === '\\') {
        e.preventDefault();
        setSidebarCollapsed((v) => !v);
      } else if (e.altKey && !e.shiftKey && key === 'n') {
        e.preventDefault();
        setCreateModalType('doc');
      } else if (e.altKey && !e.shiftKey && key === 'u') {
        e.preventDefault();
        setBatchModalOpen(true);
      } else if (e.shiftKey && !e.altKey && key === 'f') {
        e.preventDefault();
        setSidebarCollapsed(false);
        setTimeout(() => {
          searchInputRef.current?.focus();
          searchInputRef.current?.select();
        }, 40);
      }
    };
    window.addEventListener('keydown', onAppKeyDown);
    return () => window.removeEventListener('keydown', onAppKeyDown);
  }, []);

  const viewModeRef = useRef(viewMode);
  viewModeRef.current = viewMode;
  const selectedOrgRef = useRef(selectedOrg);
  selectedOrgRef.current = selectedOrg;

  const navigateToDrive = useCallback(
    (folder?: OrgSelection, opts?: { replace?: boolean; skipHistory?: boolean }) => {
      if (selectedDocRef.current) {
        window.dispatchEvent(new CustomEvent('office:flush-pending'));
      }
      const nextFolder = folder !== undefined ? folder : selectedOrgRef.current;
      setViewMode('drive');
      if (folder !== undefined) {
        setSelectedOrg(folder);
      }
      if (!opts?.skipHistory) {
        writeRouteToUrl({ viewMode: 'drive', folder: nextFolder }, opts?.replace ?? false);
      }
    },
    [],
  );

  const navigateToWorkspace = useCallback(
    (opts?: { replace?: boolean; skipHistory?: boolean }) => {
      setViewMode('workspace');
      if (!opts?.skipHistory) {
        writeRouteToUrl(
          { viewMode: 'workspace', docId: selectedDocRef.current },
          opts?.replace ?? false,
        );
      }
    },
    [],
  );

  const handleSelectOrg = useCallback((sel: OrgSelection) => {
    setSelectedOrg(sel);
    setCheckedDocIds(new Set());
    if (viewModeRef.current === 'drive') {
      writeRouteToUrl({ viewMode: 'drive', folder: sel }, false);
    }
  }, []);

  const loadOrgNodes = useCallback(
    async (uid: string) => {
      try {
        const res = await api.listOrgNodes(uid);
        setOrgNodes(res.nodes);
        setAllOrgDocCount(res.allDocCount);
        setUnassignedDocCount(res.unassignedDocCount);
        setCanCreateRootFolder(res.canCreateRootFolder !== false);
        setCanUploadUnassigned(res.canUploadUnassigned !== false);
        const curSel = selectedOrgRef.current;
        if (
          curSel !== 'all' &&
          curSel !== 'unassigned' &&
          !res.nodes.some((n) => n.id === curSel)
        ) {
          setSelectedOrg('all');
          if (viewModeRef.current === 'drive') {
            writeRouteToUrl({ viewMode: 'drive', folder: 'all' }, true);
            pushToast('当前身份无权访问原目录，已自动返回全部空间', 'info');
          }
        }
      } catch (err) {
        console.warn('[org-nodes] load failed:', err);
      }
    },
    [pushToast],
  );

  const loadDocs = useCallback(
    async (
      uid: string,
      opts?: {
        scope?: 'active' | 'trash';
        filter?: FilterTab;
        q?: string;
        org?: OrgSelection;
        includeSubtree?: boolean;
      },
    ) => {
      const targetScope = opts?.scope ?? scope;
      const targetFilter = opts?.filter ?? filterTab;
      const targetQuery = opts?.q ?? searchQuery;
      const targetOrg = opts?.org ?? selectedOrg;
      const targetSubtree =
        opts?.includeSubtree !== undefined
          ? opts.includeSubtree
          : viewModeRef.current === 'drive'
            ? includeSubtree
            : true;
      const res = await api.listDocs(uid, {
        scope: targetScope,
        docType:
          targetFilter !== 'all' && targetFilter !== 'starred' ? targetFilter : 'all',
        starred: targetFilter === 'starred',
        q: targetQuery,
        orgNodeId: targetScope === 'active' && targetOrg !== 'all' ? targetOrg : undefined,
        includeSubtree: targetSubtree,
      });
      setDocs(res.documents);
      return res.documents;
    },
    [scope, filterTab, searchQuery, selectedOrg, includeSubtree],
  );

  const refreshSidebarAll = useCallback(
    async (
      uid: string,
      opts?: {
        scope?: 'active' | 'trash';
        filter?: FilterTab;
        q?: string;
        org?: OrgSelection;
        includeSubtree?: boolean;
      },
    ) => {
      const [list] = await Promise.all([loadDocs(uid, opts), loadOrgNodes(uid)]);
      return list;
    },
    [loadDocs, loadOrgNodes],
  );

  const openSeqRef = useRef(0);
  const openDocument = useCallback(
    async (uid: string, docId: string, opts?: { skipHistory?: boolean; enterWorkspace?: boolean }) => {
      // Flush any debounced local edits in the currently mounted editor before switching docs
      if (selectedDocRef.current && selectedDocRef.current !== docId) {
        window.dispatchEvent(new CustomEvent('office:flush-pending'));
      }
      const seq = ++openSeqRef.current;
      if (opts?.enterWorkspace) {
        setViewMode('workspace');
      }
      setLoading(true);
      try {
        const session = await api.openDoc(uid, docId);
        if (seq !== openSeqRef.current) return;
        setActiveSession(session);
        setSelectedDocId(docId);
        if (!opts?.skipHistory) {
          writeRouteToUrl({ viewMode: 'workspace', docId }, false);
        }
      } catch (err) {
        if (seq === openSeqRef.current) {
          if (err instanceof ApiError && (err.statusCode === 403 || err.statusCode === 404)) {
            setActiveSession(null);
            setSelectedDocId(null);
            setViewMode('drive');
            writeRouteToUrl({ viewMode: 'drive', folder: 'all' }, true);
            pushToast(
              err.statusCode === 403
                ? '当前身份无权访问该文档，已自动返回文件空间'
                : '该文档不存在或已被移除，已返回文件空间',
              'warning',
            );
          } else {
            setGlobalBanner(`打开文档失败：${(err as Error).message}`);
          }
        }
      } finally {
        if (seq === openSeqRef.current) {
          setLoading(false);
        }
      }
    },
    [pushToast, setGlobalBanner],
  );

  // Real-time multi-tab / multi-user workspace SSE sync (org tree, doc moves, renames, deletes)
  const refreshSidebarRef = useRef(refreshSidebarAll);
  refreshSidebarRef.current = refreshSidebarAll;
  const currentUserRef = useRef(currentUserId);
  currentUserRef.current = currentUserId;
  const selectedDocRef = useRef(selectedDocId);
  selectedDocRef.current = selectedDocId;

  useEffect(() => {
    let debounceTimer: ReturnType<typeof setTimeout> | null = null;
    const scheduleRefresh = () => {
      if (debounceTimer) clearTimeout(debounceTimer);
      debounceTimer = setTimeout(() => {
        debounceTimer = null;
        void refreshSidebarRef.current(currentUserRef.current);
      }, 120);
    };

    const unsubscribe = subscribeWorkspaceEvents((ev) => {
      const isRemote = ev.actorId !== currentUserRef.current;
      if (ev.type === 'doc.moved') {
        const movedIds = ev.docIds ?? (ev.docId ? [ev.docId] : []);
        const activeId = selectedDocRef.current;
        if (activeId && movedIds.includes(activeId)) {
          setActiveSession((prev) => {
            if (!prev || prev.document.id !== activeId) return prev;
            return {
              ...prev,
              document: {
                ...prev.document,
                parentFolderId: ev.parentFolderId ?? null,
                orgPath: ev.orgPath ?? [],
              },
            };
          });
          if (isRemote) {
            const pathLabel =
              ev.orgPath && ev.orgPath.length > 0 ? ev.orgPath.join(' / ') : '未归类文档';
            const docLabel = ev.docTitles?.[0] ? `「${ev.docTitles[0]}」` : '当前文档';
            pushToast(`${docLabel}刚刚被 ${ev.actorName} 移至「${pathLabel}」`, 'info', 4500);
          }
        }
        if (isRemote) scheduleRefresh();
      } else if (ev.type === 'org.changed' || ev.type === 'org.acl.changed') {
        if (isRemote) {
          scheduleRefresh();
          if (ev.action === 'deleted' && ev.nodeName) {
            pushToast(`组织节点「${ev.nodeName}」已被 ${ev.actorName} 删除，列表已自动同步`, 'warning', 4200);
          }
        }
      } else if (
        isRemote &&
        (ev.type === 'doc.created' ||
          ev.type === 'doc.updated' ||
          ev.type === 'doc.deleted' ||
          ev.type === 'doc.restored')
      ) {
        scheduleRefresh();
      }
    });

    return () => {
      if (debounceTimer) clearTimeout(debounceTimer);
      unsubscribe();
    };
  }, [pushToast]);

  // Sync browser Back/Forward navigation with Drive folder and active Workspace document
  useEffect(() => {
    const onPopState = () => {
      const route = readRouteFromUrl();
      setViewMode(route.viewMode);
      if (route.viewMode === 'drive') {
        setSelectedOrg(route.folder);
      } else if (route.docId && route.docId !== selectedDocRef.current) {
        void openDocument(currentUserRef.current, route.docId, { skipHistory: true });
      }
    };
    window.addEventListener('popstate', onPopState);
    return () => window.removeEventListener('popstate', onPopState);
  }, [openDocument]);

  const handleCopyShareLink = useCallback(
    (docId: string, title: string) => {
      const url = new URL(window.location.href);
      url.searchParams.set('doc', docId);
      url.searchParams.delete('view');
      url.searchParams.delete('folder');
      url.searchParams.delete('perf');
      const link = url.toString();
      if (navigator.clipboard?.writeText) {
        navigator.clipboard
          .writeText(link)
          .then(() => pushToast(`已复制「${title}」协作链接，可直接发送给同事打开`, 'success'))
          .catch(() => pushToast(`链接：${link}`, 'info', 6000));
      } else {
        pushToast(`链接：${link}`, 'info', 6000);
      }
    },
    [pushToast],
  );

  const loadUsers = useCallback(async () => {
    try {
      const res = await api.listUsers();
      setUsers(Array.isArray(res.users) ? res.users : []);
      setBackendError(null);
    } catch (err) {
      const msg = (err as Error).message || '后端服务暂不可达';
      setBackendError(msg);
      setGlobalBanner(`无法连接后端服务：${msg}`);
    }
  }, [setGlobalBanner]);

  useEffect(() => {
    void loadUsers();
  }, [loadUsers]);

  useEffect(() => {
    localStorage.setItem('office_demo_user', currentUserId);
    void loadOrgNodes(currentUserId);
  }, [currentUserId, loadOrgNodes]);

  const activeSessionRef = useRef(activeSession);
  activeSessionRef.current = activeSession;

  useEffect(() => {
    localStorage.setItem('office_demo_user', currentUserId);
    // If user identity switched while viewing Trash in Workspace, never leave previous user's session mounted
    if (
      viewMode === 'workspace' &&
      scope === 'trash' &&
      activeSessionRef.current &&
      activeSessionRef.current.user.id !== currentUserId
    ) {
      const openId = activeSessionRef.current.document.id;
      setActiveSession(null);
      void openDocument(currentUserId, openId, { skipHistory: true });
    }
    let cancelled = false;
    const timer = setTimeout(() => {
      loadDocs(currentUserId, {
        scope,
        filter: filterTab,
        q: searchQuery,
        org: selectedOrg,
        includeSubtree: viewMode === 'drive' ? includeSubtree : true,
      })
        .then((list) => {
          if (cancelled || scope === 'trash') {
            return;
          }
          // In File Drive mode, never auto-open list[0] — stay cleanly in File Drive!
          if (viewMode === 'drive') {
            if (activeSessionRef.current && activeSessionRef.current.user.id !== currentUserId) {
              setActiveSession(null);
              setSelectedDocId(null);
            }
            return;
          }
          const desiredDocId = selectedDocRef.current ?? readRouteFromUrl().docId;
          const curSession = activeSessionRef.current;
          if (desiredDocId && list.some((d) => d.id === desiredDocId)) {
            if (curSession?.user.id !== currentUserId || curSession?.document.id !== desiredDocId) {
              void openDocument(currentUserId, desiredDocId, { skipHistory: true });
            }
          } else if (desiredDocId && (!curSession || curSession.user.id !== currentUserId)) {
            // Preserve explicit URL deep-link (?doc=...) and re-auth when switching user
            void openDocument(currentUserId, desiredDocId, { skipHistory: true });
          } else if (list.length > 0 && !curSession) {
            void openDocument(currentUserId, list[0].id, { skipHistory: true });
          } else if (list.length === 0 && filterTab === 'all' && !searchQuery && selectedOrg === 'all') {
            setActiveSession(null);
            setSelectedDocId(null);
          }
        })
        .catch((err) => {
          if (!cancelled) setGlobalBanner(`加载文档列表失败：${(err as Error).message}`);
        });
    }, 120);
    return () => {
      cancelled = true;
      clearTimeout(timer);
    };
  }, [currentUserId, scope, filterTab, searchQuery, selectedOrg, viewMode, includeSubtree]);

  const handleCreateSubmit = async (payload: {
    title: string;
    docType: DocType;
    fileName?: string;
    fileBase64?: string;
    templateId?: string;
    parentFolderId?: string | null;
  }) => {
    setCreating(true);
    try {
      const created = await api.createDoc(currentUserId, payload);
      setCreateModalType(null);
      setCreateDefaultFolderOverride(undefined);
      setExcelTemplatesOpen(false);
      setScope('active');
      setFilterTab('all');
      setSearchQuery('');
      const nextOrg: OrgSelection = created.parentFolderId ?? (selectedOrg === 'unassigned' ? 'unassigned' : 'all');
      setSelectedOrg(nextOrg);
      await refreshSidebarAll(currentUserId, { scope: 'active', filter: 'all', q: '', org: nextOrg });
      await openDocument(currentUserId, created.id, { enterWorkspace: true });
      setGlobalBanner(
        created.importSummary
          ? `已创建${DOC_TYPE_LABELS[created.docType]}「${created.title}」（${created.importSummary}）`
          : `已创建${DOC_TYPE_LABELS[created.docType]}「${created.title}」`,
      );
    } catch (err) {
      setGlobalBanner(`创建失败：${(err as Error).message}`);
    } finally {
      setCreating(false);
    }
  };

  const handleCreateFromExcelTemplate = async (
    tpl: ExcelTemplateMeta,
    customTitle: string,
    parentFolderId: string | null,
  ) => {
    await handleCreateSubmit({
      title: customTitle || tpl.name,
      docType: 'sheet',
      templateId: tpl.id,
      parentFolderId,
    });
  };

  const handleBatchComplete = useCallback(
    async (createdDocs: BatchCreatedDoc[]) => {
      setScope('active');
      setFilterTab('all');
      setSearchQuery('');
      await refreshSidebarAll(currentUserId, { scope: 'active', filter: 'all', q: '' });
      setGlobalBanner(
        `批量上传完成：已成功导入 ${createdDocs.length} 份办公文档（${createdDocs
          .slice(0, 3)
          .map((d) => `「${d.title}」`)
          .join('、')}${createdDocs.length > 3 ? ' 等' : ''}）`,
      );
    },
    [currentUserId, refreshSidebarAll],
  );

  // Organization Tree handlers
  const handleCreateOrgNodeConfirm = async (payload: { name: string; nodeType: OrgNodeType }) => {
    setOrgBusy(true);
    try {
      const res = await api.createOrgNode(currentUserId, {
        name: payload.name,
        parentId: orgCreateParent.parent?.id ?? null,
        nodeType: payload.nodeType,
      });
      setOrgCreateParent({ open: false, parent: null });
      await loadOrgNodes(currentUserId);
      setScope('active');
      setSelectedOrg(res.node.id);
      setGlobalBanner(`已新建组织节点「${res.node.name}」`);
    } catch (err) {
      setGlobalBanner(`新建组织失败：${(err as Error).message}`);
    } finally {
      setOrgBusy(false);
    }
  };

  const handleRenameOrgNode = async (node: OrgNodeDto, nextName: string) => {
    try {
      await api.updateOrgNode(currentUserId, node.id, { name: nextName });
      await refreshSidebarAll(currentUserId);
      if (selectedDocId) void openDocument(currentUserId, selectedDocId);
      setGlobalBanner(`已将「${node.name}」重命名为「${nextName}」`);
    } catch (err) {
      setGlobalBanner(`重命名失败：${(err as Error).message}`);
    }
  };

  const handleMoveDocsConfirm = async (targetNodeId: string | null, forceMove = false) => {
    if (!moveTarget) return;
    setOrgBusy(true);
    try {
      let nextOrgPath: string[] | undefined;
      if (moveTarget.docIds.length === 1) {
        const docId = moveTarget.docIds[0];
        const res = await api.updateDoc(currentUserId, docId, {
          parentFolderId: targetNodeId,
          expectedParentFolderId:
            docId in moveTarget.expectedParentFolders
              ? moveTarget.expectedParentFolders[docId]
              : moveTarget.initialNodeId,
          forceMove,
        });
        nextOrgPath = res.orgPath;
      } else {
        const res = await api.batchMoveDocs(currentUserId, moveTarget.docIds, targetNodeId, {
          expectedParentFolders: moveTarget.expectedParentFolders,
          forceMove,
        });
        nextOrgPath = res.orgPath;
      }
      const targetName =
        nextOrgPath && nextOrgPath.length > 0
          ? nextOrgPath.join(' / ')
          : targetNodeId
            ? getOrgNodeAncestors(orgNodes, targetNodeId)
                .map((n) => n.name)
                .join(' / ')
            : '未归类文档';
      const movedIds = [...moveTarget.docIds];
      const movedCount = movedIds.length;
      setMoveTarget(null);
      setBatchSelectMode(false);
      setCheckedDocIds(new Set());
      if (selectedDocId && movedIds.includes(selectedDocId)) {
        setActiveSession((prev) =>
          prev && movedIds.includes(prev.document.id)
            ? {
                ...prev,
                document: {
                  ...prev.document,
                  parentFolderId: targetNodeId,
                  orgPath:
                    nextOrgPath ??
                    (targetNodeId
                      ? getOrgNodeAncestors(orgNodes, targetNodeId).map((n) => n.name)
                      : []),
                },
              }
            : prev,
        );
      }
      await refreshSidebarAll(currentUserId);
      setGlobalBanner(`已将 ${movedCount} 份文档移动至「${targetName}」`);
    } catch (err) {
      if (err instanceof ApiError && err.statusCode === 409) {
        void refreshSidebarAll(currentUserId);
        if (err.code === 'MOVE_CONFLICT') {
          setMoveTarget((prev) =>
            prev
              ? {
                  ...prev,
                  conflict: {
                    message: err.message,
                    attemptedTargetId: targetNodeId,
                    currentParentFolderId: err.payload?.currentParentFolderId ?? null,
                  },
                }
              : null,
          );
          pushToast(err.message, 'warning', 5200);
          return;
        }
        if (err.code === 'ORG_NODE_DELETED') {
          pushToast(err.message, 'warning', 5200);
          return;
        }
      }
      setGlobalBanner(`移动文档失败：${(err as Error).message}`);
    } finally {
      setOrgBusy(false);
    }
  };

  const handleDropDocToOrg = async (docId: string, targetNodeId: string | null) => {
    const draggedDoc = docs.find((item) => item.id === docId);
    const expectedParentFolderId =
      draggedDoc !== undefined
        ? (draggedDoc.parentFolderId ?? null)
        : activeSession?.document.id === docId
          ? activeSession.document.parentFolderId
          : undefined;
    try {
      const res = await api.moveDoc(currentUserId, docId, targetNodeId, expectedParentFolderId);
      const targetName =
        res.orgPath && res.orgPath.length > 0
          ? res.orgPath.join(' / ')
          : targetNodeId
            ? getOrgNodeAncestors(orgNodes, targetNodeId)
                .map((n) => n.name)
                .join(' / ')
            : '未归类文档';
      if (selectedDocId === docId) {
        setActiveSession((prev) =>
          prev && prev.document.id === docId
            ? {
                ...prev,
                document: {
                  ...prev.document,
                  parentFolderId: targetNodeId,
                  orgPath: res.orgPath ?? [],
                },
              }
            : prev,
        );
      }
      await refreshSidebarAll(currentUserId);
      setGlobalBanner(`已通过拖拽将文档归档至「${targetName}」`);
    } catch (err) {
      if (err instanceof ApiError && err.statusCode === 409) {
        void refreshSidebarAll(currentUserId);
        if (err.code === 'MOVE_CONFLICT') {
          setMoveTarget({
            docIds: [docId],
            title: `移动「${draggedDoc?.title ?? err.payload?.docTitle ?? '文档'}」`,
            subtitle: '检测到其他协作者刚刚变更了该文档的部门归属',
            initialNodeId: err.payload?.currentParentFolderId ?? null,
            expectedParentFolders: { [docId]: expectedParentFolderId ?? null },
            conflict: {
              message: err.message,
              attemptedTargetId: targetNodeId,
              currentParentFolderId: err.payload?.currentParentFolderId ?? null,
            },
          });
          pushToast(err.message, 'warning', 5200);
          return;
        }
        if (err.code === 'ORG_NODE_DELETED') {
          pushToast(err.message, 'warning', 5200);
          return;
        }
      }
      setGlobalBanner(`拖拽归档失败：${(err as Error).message}`);
    }
  };

  const handleSidebarRenameCommit = async (docId: string) => {
    const trimmed = renameDraft.trim();
    setRenamingId(null);
    if (!trimmed) return;
    try {
      await api.updateDoc(currentUserId, docId, { title: trimmed });
      await loadDocs(currentUserId);
      if (selectedDocId === docId) {
        await openDocument(currentUserId, docId);
      }
    } catch (err) {
      setGlobalBanner(`重命名文档失败：${(err as Error).message}`);
    }
  };

  const handleSidebarStar = async (doc: DocListItem) => {
    try {
      await api.updateDoc(currentUserId, doc.id, { isStarred: !doc.isStarred });
      await loadDocs(currentUserId);
    } catch (err) {
      setGlobalBanner(`更新星标状态失败：${(err as Error).message}`);
    }
  };

  const handleRenameDocDirect = async (docId: string, nextTitle: string) => {
    const trimmed = nextTitle.trim();
    if (!trimmed) return;
    try {
      await api.updateDoc(currentUserId, docId, { title: trimmed });
      await loadDocs(currentUserId);
      if (selectedDocId === docId && viewMode === 'workspace') {
        await openDocument(currentUserId, docId, { skipHistory: true });
      }
      pushToast(`已将文档重命名为「${trimmed}」`, 'success');
    } catch (err) {
      setGlobalBanner(`重命名文档失败：${(err as Error).message}`);
    }
  };

  const handleBatchDeleteDocs = async (targetDocs: DocListItem[]) => {
    if (targetDocs.length === 0) return;
    let deletedCount = 0;
    for (const d of targetDocs) {
      try {
        await api.deleteDoc(currentUserId, d.id);
        deletedCount++;
        if (selectedDocId === d.id) {
          setActiveSession(null);
          setSelectedDocId(null);
        }
      } catch (err) {
        pushToast(`删除「${d.title}」失败：${(err as Error).message}`, 'error');
      }
    }
    if (deletedCount > 0) {
      await refreshSidebarAll(currentUserId);
      pushToast(`已将 ${deletedCount} 份文档移入回收站`, 'warning');
    }
  };

  const handleResetDemo = async () => {
    try {
      // Unmount active workspace FIRST so LocalBroadcastProvider.destroy()
      // cannot overwrite freshly reset IndexedDB state on teardown!
      setActiveSession(null);
      setSelectedDocId(null);
      await new Promise((r) => setTimeout(r, 30));
      await resetDemoWorkspace();
      setDemoResetKey((k) => k + 1);
      setSelectedOrg('all');
      setScope('active');
      setFilterTab('all');
      setSearchQuery('');
      const fresh = await refreshSidebarAll(currentUserId, {
        scope: 'active',
        filter: 'all',
        q: '',
        org: 'all',
      });
      if (viewModeRef.current === 'workspace' && fresh[0]) {
        await openDocument(currentUserId, fresh[0].id, { skipHistory: true });
        writeRouteToUrl({ viewMode: 'workspace', docId: fresh[0].id }, true);
      } else {
        writeRouteToUrl({ viewMode: 'drive', folder: 'all' }, true);
      }
      pushToast('演示工作区已重置为初始示例数据', 'success');
    } catch (err) {
      pushToast(`重置演示数据失败：${(err as Error).message}`, 'error');
    }
  };

  const handleSidebarDuplicate = async (doc: DocListItem) => {
    try {
      const copy = await api.duplicateDoc(currentUserId, doc.id);
      await refreshSidebarAll(currentUserId);
      if (viewModeRef.current === 'workspace') {
        await openDocument(currentUserId, copy.id);
      }
      setGlobalBanner(`已复制生成「${copy.title}」`);
    } catch (err) {
      setGlobalBanner(`复制文档失败：${(err as Error).message}`);
    }
  };

  const handleRecoverDoc = async (doc: DocListItem) => {
    try {
      await api.recoverDoc(currentUserId, doc.id);
      await refreshSidebarAll(currentUserId, { scope: 'trash' });
      setGlobalBanner(`已从回收站恢复「${doc.title}」`);
    } catch (err) {
      setGlobalBanner(`恢复文档失败：${(err as Error).message}`);
    }
  };

  const handleConfirmAction = async () => {
    if (!confirmTarget) return;
    setConfirmBusy(true);
    try {
      if (confirmTarget.mode === 'delete_org_node') {
        const res = await api.deleteOrgNode(currentUserId, confirmTarget.node.id);
        const fallback: OrgSelection = res.fallbackParentId ?? 'all';
        if (selectedOrg === confirmTarget.node.id) {
          setSelectedOrg(fallback);
        }
        setConfirmTarget(null);
        await refreshSidebarAll(currentUserId, { org: selectedOrg === confirmTarget.node.id ? fallback : selectedOrg });
        setGlobalBanner(
          res.movedDocCount > 0
            ? `已删除节点「${confirmTarget.node.name}」，其下 ${res.movedDocCount} 份文档已安全保留并移至上级/未归类`
            : `已删除组织节点「${confirmTarget.node.name}」`,
        );
        return;
      }

      const { mode, doc } = confirmTarget;
      if (mode === 'soft_delete') {
        await api.deleteDoc(currentUserId, doc.id);
        setGlobalBanner(`「${doc.title}」已移入回收站`);
        if (selectedDocId === doc.id) {
          setActiveSession(null);
          setSelectedDocId(null);
        }
      } else {
        await api.permanentDeleteDoc(currentUserId, doc.id);
        setGlobalBanner(`已彻底删除「${doc.title}」`);
      }
      setConfirmTarget(null);
      await refreshSidebarAll(currentUserId);
    } catch (err) {
      setGlobalBanner(`操作失败：${(err as Error).message}`);
    } finally {
      setConfirmBusy(false);
    }
  };

  const handleEpochReload = useCallback(
    (msg: string) => {
      setGlobalBanner(msg);
      if (selectedDocId) {
        void loadDocs(currentUserId);
        void openDocument(currentUserId, selectedDocId);
      }
    },
    [currentUserId, selectedDocId, loadDocs, openDocument],
  );

  const handleDocDeletedFromEditor = useCallback(
    (deletedId: string) => {
      setGlobalBanner('文档已移入回收站，可在回收站中随时恢复。');
      if (selectedDocId === deletedId) {
        setActiveSession(null);
        setSelectedDocId(null);
        writeRouteToUrl({ viewMode: viewModeRef.current, docId: null, folder: selectedOrgRef.current }, true);
      }
      void refreshSidebarAll(currentUserId);
    },
    [currentUserId, selectedDocId, refreshSidebarAll],
  );

  const handleDocMetaChanged = useCallback(() => {
    void refreshSidebarAll(currentUserId);
  }, [refreshSidebarAll, currentUserId]);

  const handleDocDuplicated = useCallback(
    (newId: string) => {
      void refreshSidebarAll(currentUserId);
      void openDocument(currentUserId, newId);
    },
    [refreshSidebarAll, openDocument, currentUserId],
  );

  const renderDocIcon = (type: DocType) => {
    if (type === 'doc') return <FileText size={15} className="icon-doc" />;
    if (type === 'sheet') return <FileSpreadsheet size={15} className="icon-sheet" />;
    if (type === 'slide') return <Presentation size={15} className="icon-slide" />;
    return <FileType2 size={15} className="icon-pdf" />;
  };

  return (
    <>
      {viewMode === 'drive' ? (
        <FileDrivePage
          users={users}
          currentUserId={currentUserId}
          onSwitchUser={(uid) => setCurrentUserId(uid)}
          theme={theme}
          onToggleTheme={() => setTheme((t) => (t === 'dark' ? 'light' : 'dark'))}
          orgNodes={orgNodes}
          allOrgDocCount={allOrgDocCount}
          unassignedDocCount={unassignedDocCount}
          canCreateRootFolder={canCreateRootFolder}
          canUploadUnassigned={canUploadUnassigned}
          selectedOrg={selectedOrg}
          onSelectOrg={handleSelectOrg}
          scope={scope}
          onChangeScope={(s) => setScope(s)}
          filterTab={filterTab}
          onChangeFilterTab={(tab) => setFilterTab(tab)}
          includeSubtree={includeSubtree}
          onChangeIncludeSubtree={setIncludeSubtree}
          searchQuery={searchQuery}
          onChangeSearchQuery={setSearchQuery}
          docs={docs}
          loading={loading}
          backendError={backendError}
          hasActiveEditorSession={Boolean(activeSession)}
          onSwitchToWorkspace={() => navigateToWorkspace()}
          onOpenDoc={(docId) => void openDocument(currentUserId, docId, { enterWorkspace: true })}
          onOpenCommandPalette={() => setCommandPaletteOpen(true)}
          onCreateDoc={(docType, targetFolderId) => {
            setCreateDefaultFolderOverride(targetFolderId);
            setCreateModalType(docType);
          }}
          onOpenExcelTemplates={(targetFolderId) => {
            setCreateDefaultFolderOverride(targetFolderId);
            setExcelTemplatesOpen(true);
          }}
          onCreateOrgNode={(parent) => setOrgCreateParent({ open: true, parent })}
          onRenameOrgNode={handleRenameOrgNode}
          onDeleteOrgNode={(node) => setConfirmTarget({ mode: 'delete_org_node', node })}
          onManageFolderAcl={(node) => setFolderAclTarget(node)}
          onManageDocAcl={(doc) =>
            setDocAclTarget({
              docId: doc.id,
              docTitle: doc.title,
              isOwner: doc.role === 'owner',
            })
          }
          onDropDocToOrg={handleDropDocToOrg}
          onRequestMoveDocs={(targetDocs) => {
            if (targetDocs.length === 0) return;
            const expectedParentFolders: Record<string, string | null> = {};
            for (const d of targetDocs) {
              expectedParentFolders[d.id] = d.parentFolderId ?? null;
            }
            setMoveTarget({
              docIds: targetDocs.map((d) => d.id),
              title:
                targetDocs.length === 1
                  ? `移动「${targetDocs[0].title}」`
                  : `批量移动 ${targetDocs.length} 份文档`,
              subtitle: '选择目标部门、小组或子目录完成组织归档',
              initialNodeId: targetDocs[0].parentFolderId ?? activeOrgNodeId,
              expectedParentFolders,
            });
          }}
          onRenameDoc={handleRenameDocDirect}
          onToggleStarDoc={handleSidebarStar}
          onDuplicateDoc={handleSidebarDuplicate}
          onDeleteDoc={(doc) => setConfirmTarget({ mode: 'soft_delete', doc })}
          onBatchDeleteDocs={handleBatchDeleteDocs}
          onRecoverDoc={handleRecoverDoc}
          onPermanentDeleteDoc={(doc) => setConfirmTarget({ mode: 'permanent_delete', doc })}
          onCopyShareLink={handleCopyShareLink}
          onRefreshAll={async () => {
            await refreshSidebarAll(currentUserId);
          }}
          onRetryConnection={() => {
            void loadUsers();
            void refreshSidebarAll(currentUserId);
          }}
          onResetDemo={IS_DEMO_MODE ? handleResetDemo : undefined}
          onNotify={(msg, tone) => pushToast(msg, tone)}
        />
      ) : (
        <div className={`app-shell ${resizingSidebar ? 'resizing-sidebar' : ''}`}>
          {/* 左侧全家桶文档导航栏（支持一键折叠沉浸全屏 + 拖拽调宽） */}
          {!sidebarCollapsed && (
            <aside className="sidebar" style={{ width: sidebarWidth }}>
              <div className="brand-header">
                <div className="brand-logo">
                  <ShieldCheck size={20} />
                  <span>云协办公</span>
                </div>
                <div style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}>
                  <button
                    type="button"
                    className="sidebar-header-icon-btn"
                    onClick={() => setCommandPaletteOpen(true)}
                    title="全局极速搜索与命令面板（Ctrl+K）"
                  >
                    <Command size={13} />
                  </button>
                  <button
                    type="button"
                    className="sidebar-header-icon-btn"
                    onClick={() => setTheme((t) => (t === 'dark' ? 'light' : 'dark'))}
                    title={theme === 'dark' ? '切换明亮浅色主题' : '切换护眼深色主题'}
                  >
                    {theme === 'dark' ? <Sun size={13} /> : <Moon size={13} />}
                  </button>
                  <button
                    type="button"
                    className="sidebar-header-icon-btn"
                    onClick={() => setSidebarCollapsed(true)}
                    title="收起侧边栏进入沉浸编辑（Ctrl+\\）"
                  >
                    <PanelLeft size={13} />
                  </button>
                </div>
              </div>

              {IS_DEMO_MODE && (
                <div className="demo-mode-ribbon">
                  <span>🌐 在线演示版 · 多标签可测协同</span>
                  <button
                    type="button"
                    className="demo-reset-btn"
                    title="清空本地浏览器缓存并还原预置示例文档"
                    onClick={() => void handleResetDemo()}
                  >
                    重置数据
                  </button>
                </div>
              )}

            <div className="user-switcher" title="切换演示协作者身份（多标签可测试多人实时协同）">
              <span
                className="user-switcher-dot"
                style={{
                  backgroundColor:
                    users.find((u) => u.id === currentUserId)?.avatar_color ?? '#3b82f6',
                }}
              />
              <select
                aria-label="切换协作者身份"
                value={currentUserId}
                onChange={(e) => setCurrentUserId(e.target.value)}
              >
                {users.length === 0 ? (
                  <option value={currentUserId}>连接协作者服务…</option>
                ) : (
                  users.map((u) => (
                    <option key={u.id} value={u.id}>
                      {u.name}
                    </option>
                  ))
                )}
              </select>
            </div>

            {/* 视图切换：文件空间 | 文档编辑 */}
            <div className="sidebar-view-switch" role="tablist" aria-label="工作台视图切换">
              <button
                type="button"
                role="tab"
                aria-selected="false"
                onClick={() => navigateToDrive(selectedOrg)}
                title="进入全屏文件空间管理组织目录、权限与批量拖拽上传"
              >
                <HardDrive size={13} /> 文件空间
              </button>
              <button
                type="button"
                role="tab"
                aria-selected="true"
                className="active"
              >
                <FileText size={13} /> 文档编辑
              </button>
            </div>

        {/* 新建全家桶入口 + 外部批量上传 + 快捷引擎/模板入口 */}
        <div className="sidebar-create-block">
          <div className="sidebar-primary-actions">
            <button
              className="btn btn-primary"
              onClick={() => setCreateModalType('doc')}
              title="新建 Word / Excel / PPT / PDF（Ctrl+Alt+N）"
            >
              <Plus size={14} />
              新建文档
            </button>
            <button
              className="btn btn-upload-batch"
              onClick={() => setBatchModalOpen(true)}
              title="批量上传 Word / Excel / PPT / PDF（Ctrl+Alt+U）"
            >
              <UploadCloud size={14} />
              批量上传
            </button>
          </div>
          <div className="quick-suite-row">
            <button title="新建 Word 文档" onClick={() => setCreateModalType('doc')}>
              <FileText size={13} className="icon-doc" /> Word
            </button>
            <button title="新建 Excel 表格" onClick={() => setCreateModalType('sheet')}>
              <FileSpreadsheet size={13} className="icon-sheet" /> Excel
            </button>
            <button title="新建 PPT 演示" onClick={() => setCreateModalType('slide')}>
              <Presentation size={13} className="icon-slide" /> PPT
            </button>
            <button title="新建 PDF 文档" onClick={() => setCreateModalType('pdf')}>
              <FileType2 size={13} className="icon-pdf" /> PDF
            </button>
            <button
              className="quick-tpl-btn"
              title="浏览 10 套开源企业级带公式 Excel 模板"
              onClick={() => setExcelTemplatesOpen(true)}
            >
              <LayoutTemplate size={13} /> 模板
            </button>
          </div>
        </div>

        {/* 空间切换：组织文档 vs 回收站 */}
        <div className="scope-switch">
          <button
            className={scope === 'active' ? 'active' : ''}
            onClick={() => setScope('active')}
          >
            <FolderOpen size={14} /> 组织文档
          </button>
          <button
            className={scope === 'trash' ? 'active' : ''}
            onClick={() => {
              setScope('trash');
              setBatchSelectMode(false);
              setCheckedDocIds(new Set());
            }}
          >
            <Trash2 size={14} /> 回收站
          </button>
        </div>

        {/* 企业组织架构树（支持无限层级、新建/重命名/删除、权限管理与文件拖拽归档） */}
        {scope === 'active' && (
          <OrgTreePanel
            nodes={orgNodes}
            allDocCount={allOrgDocCount}
            unassignedDocCount={unassignedDocCount}
            selectedOrg={selectedOrg}
            canCreateRootFolder={canCreateRootFolder}
            canUploadUnassigned={canUploadUnassigned}
            onSelectOrg={handleSelectOrg}
            onCreateNode={(parent) => setOrgCreateParent({ open: true, parent })}
            onRenameNode={handleRenameOrgNode}
            onDeleteNode={(node) => setConfirmTarget({ mode: 'delete_org_node', node })}
            onManageNodeAcl={(node) => setFolderAclTarget(node)}
            onDropDocToOrg={handleDropDocToOrg}
            onForbiddenDrop={(targetName) =>
              pushToast(`「${targetName}」为只读权限，禁止移入文档`, 'warning')
            }
            renameRequest={orgRenameReq}
            onContextMenuNode={(e, node) => {
              const writable = node.canWrite !== false && !node.isTraverseOnly;
              const manageable = node.canManage !== false && !node.isTraverseOnly;
              setContextMenu({
                x: e.clientX,
                y: e.clientY,
                items: [
                  ...(!node.isTraverseOnly
                    ? [
                        {
                          id: 'org-acl',
                          label: manageable ? '管理目录权限...' : '查看目录权限',
                          icon: <Shield size={14} />,
                          onClick: () => setFolderAclTarget(node),
                        },
                      ]
                    : []),
                  ...(writable
                    ? [
                        {
                          id: 'org-new-doc',
                          label: `在「${node.name}」新建文档`,
                          icon: <Plus size={14} />,
                          dividerBefore: !node.isTraverseOnly,
                          onClick: () => {
                            setSelectedOrg(node.id);
                            setCreateModalType('doc');
                          },
                        },
                        {
                          id: 'org-new-child',
                          label: '新建下级小组 / 目录',
                          icon: <FolderPlus size={14} />,
                          onClick: () => setOrgCreateParent({ open: true, parent: node }),
                        },
                      ]
                    : []),
                  ...(manageable
                    ? [
                        {
                          id: 'org-rename',
                          label: '重命名节点',
                          icon: <Pencil size={14} />,
                          dividerBefore: true,
                          onClick: () => setOrgRenameReq({ nodeId: node.id, seq: Date.now() }),
                        },
                        {
                          id: 'org-delete',
                          label: '删除节点（保留文档）',
                          icon: <Trash2 size={14} />,
                          danger: true,
                          onClick: () => setConfirmTarget({ mode: 'delete_org_node', node }),
                        },
                      ]
                    : []),
                ],
              });
            }}
          />
        )}

        {/* 搜索框 */}
        <div className="sidebar-search">
          <Search size={14} />
          <input
            ref={searchInputRef}
            type="text"
            placeholder={scope === 'trash' ? '搜索回收站文档...' : '搜索当前目录或全局标题（Ctrl+Shift+F）...'}
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
          />
        </div>

        {/* 当前组织路径面包屑 */}
        {scope === 'active' && selectedOrg !== 'all' && (
          <div className="org-breadcrumb-bar">
            <button
              type="button"
              className="org-crumb-btn"
              onClick={() => setSelectedOrg('all')}
            >
              全部
            </button>
            {selectedOrg === 'unassigned' ? (
              <>
                <ChevronRight size={11} className="org-crumb-sep" />
                <span className="org-crumb-current">未归类文档</span>
              </>
            ) : (
              selectedOrgAncestors.map((anc, idx) => {
                const isLast = idx === selectedOrgAncestors.length - 1;
                return (
                  <span key={anc.id} className="org-crumb-seg">
                    <ChevronRight size={11} className="org-crumb-sep" />
                    {isLast ? (
                      <span className="org-crumb-current">{anc.name}</span>
                    ) : (
                      <button
                        type="button"
                        className="org-crumb-btn"
                        onClick={() => setSelectedOrg(anc.id)}
                      >
                        {anc.name}
                      </button>
                    )}
                  </span>
                );
              })
            )}
          </div>
        )}

        {/* 分类筛选胶囊 */}
        {scope === 'active' && (
          <div className="filter-pills">
            {(
              [
                ['all', '全部'],
                ['starred', '收藏'],
                ['doc', 'Word'],
                ['sheet', 'Excel'],
                ['slide', 'PPT'],
                ['pdf', 'PDF'],
              ] as Array<[FilterTab, string]>
            ).map(([key, label]) => (
              <button
                key={key}
                className={filterTab === key ? 'active' : ''}
                onClick={() => setFilterTab(key)}
              >
                {label}
              </button>
            ))}
          </div>
        )}

        <div className="doc-list-header">
          <span>
            {scope === 'trash' ? `回收站（${sortedDocs.length}）` : `文件列表（${sortedDocs.length}）`}
          </span>
          <div style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}>
            {scope === 'active' && sortedDocs.length > 1 && (
              <button
                type="button"
                className="batch-toggle-btn"
                title="切换文件排序方式（最近修改 / 名称 / 创建时间）"
                onClick={() =>
                  setSortBy((s) => (s === 'updated' ? 'title' : s === 'title' ? 'created' : 'updated'))
                }
              >
                <ArrowUpDown size={11} />
                {sortBy === 'updated' ? '最新' : sortBy === 'title' ? '名称' : '创建'}
              </button>
            )}
            {scope === 'active' && sortedDocs.length > 0 && (
              <button
                type="button"
                className={`batch-toggle-btn ${batchSelectMode ? 'active' : ''}`}
                title="勾选多份文档批量归档到指定部门或小组"
                onClick={() => {
                  setBatchSelectMode((v) => !v);
                  setCheckedDocIds(new Set());
                }}
              >
                <FolderInput size={12} /> {batchSelectMode ? '退出' : '归类'}
              </button>
            )}
            <button
              className="icon-btn"
              title="刷新列表"
              onClick={() => void refreshSidebarAll(currentUserId)}
            >
              <RefreshCw size={14} />
            </button>
          </div>
        </div>

        {/* 批量归类操作条 */}
        {scope === 'active' && batchSelectMode && (
          <div className="batch-move-bar">
            <button
              type="button"
              className="batch-bar-link"
              onClick={() => {
                const editableIds = docs
                  .filter((d) => d.role === 'owner' || d.role === 'editor')
                  .map((d) => d.id);
                if (checkedDocIds.size === editableIds.length && editableIds.length > 0) {
                  setCheckedDocIds(new Set());
                } else {
                  setCheckedDocIds(new Set(editableIds));
                }
              }}
            >
              全选可移动 ({checkedDocIds.size})
            </button>
            <button
              type="button"
              className="batch-bar-action"
              disabled={checkedDocIds.size === 0}
              onClick={() => {
                const ids = Array.from(checkedDocIds);
                const expectedParentFolders: Record<string, string | null> = {};
                for (const id of ids) {
                  const found = docs.find((item) => item.id === id);
                  if (found) expectedParentFolders[id] = found.parentFolderId ?? null;
                }
                setMoveTarget({
                  docIds: ids,
                  title: `批量移动 ${ids.length} 份文档`,
                  subtitle: '选择目标部门、小组或子目录，立即完成组织归档',
                  initialNodeId: activeOrgNodeId,
                  expectedParentFolders,
                });
              }}
            >
              <FolderInput size={12} /> 移至部门
            </button>
          </div>
        )}

        <div className="doc-list">
          {sortedDocs.map((d) => {
            const canManage = d.role === 'owner' || d.role === 'editor';
            const isChecked = checkedDocIds.has(d.id);
            return (
              <div
                key={d.id}
                draggable={scope === 'active' && canManage && !batchSelectMode}
                onDragStart={(e) => {
                  e.dataTransfer.setData('application/x-office-doc-id', d.id);
                  e.dataTransfer.effectAllowed = 'move';
                }}
                onContextMenu={(e) => {
                  if (scope !== 'active') return;
                  e.preventDefault();
                  e.stopPropagation();
                  const items: ContextMenuItem[] = [
                    {
                      id: 'doc-open',
                      label: '打开文档',
                      icon: renderDocIcon(d.docType),
                      onClick: () => void openDocument(currentUserId, d.id),
                    },
                    {
                      id: 'doc-link',
                      label: '复制协作链接',
                      icon: <Link2 size={14} />,
                      onClick: () => handleCopyShareLink(d.id, d.title),
                    },
                    {
                      id: 'doc-acl',
                      label: d.role === 'owner' ? '协作成员权限管理' : '查看文档权限',
                      icon: <Shield size={14} />,
                      onClick: () =>
                        setDocAclTarget({
                          docId: d.id,
                          docTitle: d.title,
                          isOwner: d.role === 'owner',
                        }),
                    },
                    ...(canManage
                      ? [
                          {
                            id: 'doc-move',
                            label: '移动到组织部门...',
                            icon: <FolderInput size={14} />,
                            dividerBefore: true,
                            onClick: () =>
                              setMoveTarget({
                                docIds: [d.id],
                                title: `移动「${d.title}」`,
                                subtitle: '选择目标部门、小组或子目录完成组织划分',
                                initialNodeId: d.parentFolderId ?? null,
                                expectedParentFolders: { [d.id]: d.parentFolderId ?? null },
                              }),
                          },
                          {
                            id: 'doc-star',
                            label: d.isStarred ? '取消星标收藏' : '添加星标收藏',
                            icon: <Star size={14} />,
                            onClick: () => void handleSidebarStar(d),
                          },
                          {
                            id: 'doc-rename',
                            label: '重命名',
                            icon: <Pencil size={14} />,
                            onClick: () => {
                              setRenamingId(d.id);
                              setRenameDraft(d.title);
                            },
                          },
                        ]
                      : []),
                    {
                      id: 'doc-dup',
                      label: '复制副本',
                      icon: <Copy size={14} />,
                      onClick: () => void handleSidebarDuplicate(d),
                    },
                    ...(canManage
                      ? [
                          {
                            id: 'doc-del',
                            label: '移入回收站',
                            icon: <Trash2 size={14} />,
                            danger: true,
                            dividerBefore: true,
                            onClick: () => setConfirmTarget({ mode: 'soft_delete', doc: d }),
                          },
                        ]
                      : []),
                  ];
                  setContextMenu({ x: e.clientX, y: e.clientY, items });
                }}
                className={`doc-item ${selectedDocId === d.id && scope === 'active' ? 'selected' : ''} ${isChecked ? 'batch-checked' : ''}`}
                onClick={() => {
                  if (scope === 'active' && batchSelectMode) {
                    if (!canManage) return;
                    setCheckedDocIds((prev) => {
                      const next = new Set(prev);
                      if (next.has(d.id)) next.delete(d.id);
                      else next.add(d.id);
                      return next;
                    });
                    return;
                  }
                  if (scope === 'active' && renamingId !== d.id) {
                    void openDocument(currentUserId, d.id);
                  }
                }}
              >
                <div className="doc-item-top-row">
                  <div className="doc-item-title">
                    {scope === 'active' && batchSelectMode && (
                      <span className={`batch-check-icon ${canManage ? '' : 'disabled'}`}>
                        {isChecked ? <CheckSquare size={14} /> : <Square size={14} />}
                      </span>
                    )}
                    {renderDocIcon(d.docType)}
                    {renamingId === d.id ? (
                      <input
                        className="inline-rename-input"
                        autoFocus
                        value={renameDraft}
                        onClick={(e) => e.stopPropagation()}
                        onChange={(e) => setRenameDraft(e.target.value)}
                        onBlur={() => void handleSidebarRenameCommit(d.id)}
                        onKeyDown={(e) => {
                          if (e.key === 'Enter') void handleSidebarRenameCommit(d.id);
                          if (e.key === 'Escape') setRenamingId(null);
                        }}
                      />
                    ) : (
                      <span className="truncate-title" title={d.title}>
                        {d.title}
                      </span>
                    )}
                    {!batchSelectMode && scope === 'active' && d.isStarred && (
                      <Star size={11} className="doc-starred-indicator" fill="#F59E0B" color="#F59E0B" />
                    )}
                  </div>

                  {/* 悬浮快捷操作（静默隐藏，释放完整文档标题宽度） */}
                  {!batchSelectMode && (
                    <div className="doc-item-actions" onClick={(e) => e.stopPropagation()}>
                      {scope === 'active' ? (
                        <>
                          {canManage && (
                            <button
                              className="mini-icon-btn"
                              title="移动到组织部门 / 目录"
                              onClick={() =>
                                setMoveTarget({
                                  docIds: [d.id],
                                  title: `移动「${d.title}」`,
                                  subtitle: '选择目标部门、小组或子目录完成组织划分',
                                  initialNodeId: d.parentFolderId ?? null,
                                  expectedParentFolders: { [d.id]: d.parentFolderId ?? null },
                                })
                              }
                            >
                              <FolderInput size={12} />
                            </button>
                          )}
                          {canManage && (
                            <button
                              className={`mini-icon-btn ${d.isStarred ? 'starred' : ''}`}
                              title={d.isStarred ? '取消收藏' : '星标收藏'}
                              onClick={() => void handleSidebarStar(d)}
                            >
                              <Star size={12} fill={d.isStarred ? '#F59E0B' : 'none'} />
                            </button>
                          )}
                          {canManage && (
                            <button
                              className="mini-icon-btn"
                              title="重命名"
                              onClick={() => {
                                setRenamingId(d.id);
                                setRenameDraft(d.title);
                              }}
                            >
                              <Pencil size={12} />
                            </button>
                          )}
                          <button
                            className="mini-icon-btn"
                            title="复制副本"
                            onClick={() => void handleSidebarDuplicate(d)}
                          >
                            <Copy size={12} />
                          </button>
                          {canManage && (
                            <button
                              className="mini-icon-btn danger"
                              title="移入回收站"
                              onClick={() =>
                                setConfirmTarget({ mode: 'soft_delete', doc: d })
                              }
                            >
                              <Trash2 size={12} />
                            </button>
                          )}
                        </>
                      ) : (
                        <>
                          {canManage && (
                            <button
                              className="mini-icon-btn recover"
                              title="恢复文档"
                              onClick={() => void handleRecoverDoc(d)}
                            >
                              <RotateCcw size={12} />
                            </button>
                          )}
                          {d.role === 'owner' && (
                            <button
                              className="mini-icon-btn danger"
                              title="彻底删除"
                              onClick={() =>
                                setConfirmTarget({ mode: 'permanent_delete', doc: d })
                              }
                            >
                              <Trash2 size={12} />
                            </button>
                          )}
                        </>
                      )}
                    </div>
                  )}
                </div>

                {scope === 'active' && d.orgPath && d.orgPath.length > 0 && (
                  <div className="doc-item-org-tag" title={`组织路径：${d.orgPath.join(' / ')}`}>
                    <Building2 size={10} />
                    <span>{d.orgPath.join(' / ')}</span>
                  </div>
                )}

                <div className="doc-item-meta">
                  <span className="meta-left-tags">
                    <span className={`mini-type type-${d.docType}`}>
                      {DOC_TYPE_SHORT_LABELS[d.docType]}
                    </span>
                    <span className={`mini-role role-${d.role}`}>
                      {ROLE_LABELS[d.role]}
                    </span>
                  </span>
                  <span
                    className="doc-item-time"
                    title={`最后更新：${new Date(d.updatedAt).toLocaleString('zh-CN')} · 第 ${d.docEpoch} 纪元 · 第 ${d.latestVersionNo} 版`}
                  >
                    {formatRelativeTime(d.updatedAt)} · v{d.latestVersionNo}
                  </span>
                </div>
              </div>
            );
          })}
          {sortedDocs.length === 0 && (
            <div className="empty-hint">
              {scope === 'trash'
                ? '回收站为空'
                : activeOrgNodeId
                  ? '该组织目录下暂无文档，可点击上方新建，或直接从其他目录拖拽文件到此节点'
                  : '暂无匹配文件，点击上方按钮新建'}
            </div>
          )}
        </div>
        </aside>
      )}

      {/* 左侧栏无级调宽拖拽手柄 */}
      {!sidebarCollapsed && (
        <div
          className="sidebar-resizer"
          title="左右拖动调整导航栏宽度"
          onMouseDown={(e) => {
            e.preventDefault();
            setResizingSidebar(true);
          }}
        />
      )}

      {/* 主工作区 */}
      <main className="main-stage">
        {backendError && !activeSession ? (
          <div className="empty-stage backend-offline-stage" role="alert">
            <div className="fatal-error-icon">
              <AlertTriangle size={24} />
            </div>
            <h2>暂时无法连接到协同后端服务</h2>
            <p className="muted-text">
              请确认数据库（PostgreSQL）与 API 服务已启动，随后点击下方按钮重新连接。
            </p>
            <code className="backend-error-code">{backendError}</code>
            <div className="empty-suite-actions">
              <button
                type="button"
                className="btn btn-primary"
                onClick={() => {
                  void loadUsers();
                  void refreshSidebarAll(currentUserId);
                }}
              >
                <RefreshCw size={15} /> 重新连接服务
              </button>
              <a className="btn btn-ghost" href="/preview">
                打开独立 URL 预览服务
              </a>
            </div>
          </div>
        ) : loading && !activeSession ? (
          <div className="editor-skeleton-stage">
            <div className="skeleton-bar skeleton-toolbar" />
            <div className="skeleton-paper">
              <div className="skeleton-line w-60 h-lg" />
              <div className="skeleton-line w-90" />
              <div className="skeleton-line w-85" />
              <div className="skeleton-line w-70" />
              <div className="skeleton-block" />
            </div>
            <span className="muted-text">正在建立实时协同会话...</span>
          </div>
        ) : activeSession ? (
          <CollaborativeWorkspace
            key={`${activeSession.document.id}:${activeSession.document.docEpoch}:${activeSession.document.baseAssetId ?? ''}:${activeSession.user.id}:${activeSession.role}:${demoResetKey}`}
            session={activeSession}
            workspaceUsers={users}
            sidebarCollapsed={sidebarCollapsed}
            onToggleSidebar={() => setSidebarCollapsed((v) => !v)}
            onBackToDrive={(folderId) => {
              const targetFolder: OrgSelection =
                folderId && orgNodes.some((n) => n.id === folderId) ? folderId : 'all';
              navigateToDrive(targetFolder);
            }}
            onOpenDocAcl={() =>
              setDocAclTarget({
                docId: activeSession.document.id,
                docTitle: activeSession.document.title,
                isOwner: activeSession.role === 'owner',
              })
            }
            onCopyShareLink={handleCopyShareLink}
            onNotify={(msg, tone) => pushToast(msg, tone)}
            onEpochReloadRequired={handleEpochReload}
            onDocMetaChanged={handleDocMetaChanged}
            onDocDeleted={handleDocDeletedFromEditor}
            onDocDuplicated={handleDocDuplicated}
            onOpenExcelTemplates={() => setExcelTemplatesOpen(true)}
            onRequestMoveDoc={(doc) =>
              setMoveTarget({
                docIds: [doc.id],
                title: `移动「${doc.title}」`,
                subtitle: '选择目标部门、小组或子目录完成组织划分',
                initialNodeId: doc.parentFolderId,
                expectedParentFolders: { [doc.id]: doc.parentFolderId ?? null },
              })
            }
          />
        ) : (
          <div className="empty-stage">
            {sidebarCollapsed && (
              <button
                type="button"
                className="btn btn-ghost btn-sm"
                style={{ position: 'absolute', top: 14, left: 14 }}
                onClick={() => setSidebarCollapsed(false)}
              >
                <PanelLeft size={14} /> 展开导航栏
              </button>
            )}
            <h2>选择一个文件，或新建办公全家桶开始多人协同</h2>
            <p className="muted-text">
              已全面支持「Word 文档、Excel 表格、PPT 演示、PDF 文档」四大协同引擎与组织架构划分，按 Ctrl+K 随时呼出全局指挥台。
            </p>
            <div className="empty-suite-actions">
              <button className="btn btn-primary" onClick={() => setCreateModalType('doc')}>
                <FileText size={16} /> 新建 Word 文档
              </button>
              <button className="btn btn-ghost" onClick={() => setCreateModalType('sheet')}>
                <FileSpreadsheet size={16} /> 新建 Excel 表格
              </button>
              <button className="btn btn-ghost" onClick={() => setCreateModalType('slide')}>
                <Presentation size={16} /> 新建 PPT 演示
              </button>
              <button className="btn btn-ghost" onClick={() => setCreateModalType('pdf')}>
                <FileType2 size={16} /> 新建 PDF 文档
              </button>
              <button className="btn btn-ghost" onClick={() => setBatchModalOpen(true)}>
                <UploadCloud size={16} /> 批量上传本地文件
              </button>
            </div>
          </div>
        )}
      </main>
        </div>
      )}

      {/* 右上角非侵入式玻璃态悬浮通知栈 */}
      <ToastStack toasts={toasts} onDismiss={dismissToast} />

      <Suspense fallback={null}>
      {/* Ctrl+K 全局极速命令面板 */}
      {commandPaletteOpen && (
        <CommandPaletteModal
          docs={docs}
          currentUserId={currentUserId}
          orgNodes={orgNodes}
          theme={theme}
          sidebarCollapsed={sidebarCollapsed}
          onClose={() => setCommandPaletteOpen(false)}
          onOpenDoc={(docId) => void openDocument(currentUserId, docId, { enterWorkspace: true })}
          onSelectOrg={(orgNodeId) => {
            setScope('active');
            handleSelectOrg(orgNodeId);
            setSidebarCollapsed(false);
          }}
          onCreateDoc={(t) => setCreateModalType(t)}
          onOpenExcelTemplates={() => setExcelTemplatesOpen(true)}
          onOpenBatchUpload={() => setBatchModalOpen(true)}
          onToggleTheme={() => setTheme((t) => (t === 'dark' ? 'light' : 'dark'))}
          onToggleSidebar={() => setSidebarCollapsed((v) => !v)}
        />
      )}

      {/* 桌面级右键上下文菜单 */}
      {contextMenu && (
        <ContextMenu
          x={contextMenu.x}
          y={contextMenu.y}
          items={contextMenu.items}
          onClose={() => setContextMenu(null)}
        />
      )}

      {createModalType && (
        <CreateDocModal
          initialType={createModalType}
          creating={creating}
          orgNodes={orgNodes}
          defaultOrgNodeId={
            createDefaultFolderOverride !== undefined
              ? createDefaultFolderOverride
              : activeOrgNodeId
          }
          onClose={() => {
            setCreateModalType(null);
            setCreateDefaultFolderOverride(undefined);
          }}
          onOpenExcelTemplates={() => setExcelTemplatesOpen(true)}
          onCreate={handleCreateSubmit}
        />
      )}

      {excelTemplatesOpen && (
        <ExcelTemplatesModal
          creating={creating}
          orgNodes={orgNodes}
          defaultOrgNodeId={
            createDefaultFolderOverride !== undefined
              ? createDefaultFolderOverride
              : activeOrgNodeId
          }
          onClose={() => {
            setExcelTemplatesOpen(false);
            setCreateDefaultFolderOverride(undefined);
          }}
          onSelectTemplate={handleCreateFromExcelTemplate}
        />
      )}

      {batchModalOpen && (
        <BatchUploadModal
          userId={currentUserId}
          orgNodes={orgNodes}
          defaultOrgNodeId={activeOrgNodeId}
          onClose={() => setBatchModalOpen(false)}
          onBatchComplete={handleBatchComplete}
          onOpenDoc={(docId) => void openDocument(currentUserId, docId, { enterWorkspace: true })}
        />
      )}

      {orgCreateParent.open && (
        <OrgNodeCreateModal
          parentNode={orgCreateParent.parent}
          parentPathLabel={
            orgCreateParent.parent
              ? getOrgNodeAncestors(orgNodes, orgCreateParent.parent.id)
                  .map((n) => n.name)
                  .join(' / ')
              : ''
          }
          busy={orgBusy}
          onCancel={() => setOrgCreateParent({ open: false, parent: null })}
          onConfirm={handleCreateOrgNodeConfirm}
        />
      )}

      {moveTarget && (
        <MoveDocModal
          title={moveTarget.title}
          subtitle={moveTarget.subtitle}
          nodes={orgNodes}
          initialNodeId={moveTarget.initialNodeId}
          busy={orgBusy}
          conflict={moveTarget.conflict ?? null}
          onCancel={() => setMoveTarget(null)}
          onAdoptLatest={() => {
            setMoveTarget(null);
            void refreshSidebarAll(currentUserId);
            if (selectedDocId) void openDocument(currentUserId, selectedDocId, { skipHistory: true });
            pushToast('已同步最新部门归属', 'info');
          }}
          onConfirm={handleMoveDocsConfirm}
        />
      )}

      {docAclTarget && (
        <AclModal
          docId={docAclTarget.docId}
          docTitle={docAclTarget.docTitle}
          currentUserId={currentUserId}
          isOwner={docAclTarget.isOwner}
          workspaceUsers={users}
          onChanged={() => {
            void refreshSidebarAll(currentUserId);
          }}
          onClose={() => setDocAclTarget(null)}
        />
      )}

      {folderAclTarget && (
        <FolderAclModal
          node={folderAclTarget}
          currentUserId={currentUserId}
          workspaceUsers={users}
          onChanged={() => {
            void refreshSidebarAll(currentUserId);
          }}
          onClose={() => setFolderAclTarget(null)}
        />
      )}

      {confirmTarget && (
        <ConfirmModal
          title={
            confirmTarget.mode === 'delete_org_node'
              ? `确认删除组织节点「${confirmTarget.node.name}」`
              : confirmTarget.mode === 'soft_delete'
                ? '确认移入回收站'
                : '确认彻底删除'
          }
          description={
            confirmTarget.mode === 'delete_org_node'
              ? `删除「${confirmTarget.node.name}」及其子目录节点后，里面的所有文档都不会被删除，会自动安全保留并移至上级目录或未归类文档。`
              : confirmTarget.mode === 'soft_delete'
                ? `确定要将「${confirmTarget.doc.title}」移入回收站吗？移入后可在回收站中恢复。`
                : `确定要彻底删除「${confirmTarget.doc.title}」吗？该操作会清除所有历史快照且不可恢复！`
          }
          confirmLabel={
            confirmTarget.mode === 'delete_org_node'
              ? '确认删除节点'
              : confirmTarget.mode === 'soft_delete'
                ? '移入回收站'
                : '确认彻底删除'
          }
          danger
          busy={confirmBusy}
          onCancel={() => setConfirmTarget(null)}
          onConfirm={() => void handleConfirmAction()}
        />
      )}
      </Suspense>
    </>
  );
}
