import { Suspense, lazy, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type { DocType, ExcelTemplateMeta, OrgNodeDto, OrgNodeType } from '@online-office/shared-schema';
import {
  AlertTriangle,
  ArrowRight,
  Clock,
  FileSpreadsheet,
  FileText,
  FileType2,
  HardDrive,
  LayoutTemplate,
  Presentation,
  RefreshCw,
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
import {
  FileDrivePage,
  type FileDrivePageHandle,
} from './components/FileDrivePage';
import type { MoveConflictState } from './components/MoveDocModal';
import { type OrgSelection, getOrgNodeAncestors } from './components/OrgTreePanel';
import { type ToastItem, ToastStack, type ToastTone } from './components/ToastStack';
import { UnifiedSidebar } from './components/UnifiedSidebar';
import { type ActiveEditorSummary, UnifiedTopbar } from './components/UnifiedTopbar';
import { DOC_TYPE_LABELS, DOC_TYPE_SHORT_LABELS, formatRelativeTime } from './i18n';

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

type FilterTab = 'all' | 'starred' | DocType;
type SortKey = 'updated' | 'title' | 'created';
type ViewMode = 'drive' | 'workspace';

interface UrlRouteState {
  viewMode: ViewMode;
  docId: string | null;
  folder: OrgSelection;
}

interface RecentDocRecord {
  docId: string;
  openedAt: number;
}

function readRecentRecords(userId: string): RecentDocRecord[] {
  try {
    const raw = localStorage.getItem(`office_recent_docs_v1:${userId}`);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    return parsed.filter(
      (x): x is RecentDocRecord =>
        x && typeof x.docId === 'string' && typeof x.openedAt === 'number',
    );
  } catch {
    return [];
  }
}

function writeRecentRecords(userId: string, records: RecentDocRecord[]): void {
  try {
    localStorage.setItem(`office_recent_docs_v1:${userId}`, JSON.stringify(records.slice(0, 12)));
  } catch {
    // ignore quota errors
  }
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

function setElementInert(el: HTMLElement | null, inert: boolean): void {
  if (!el) return;
  (el as HTMLElement & { inert?: boolean }).inert = inert;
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
  const [expandedOrgIds, setExpandedOrgIds] = useState<Set<string>>(
    () =>
      new Set([
        'a0000000-0000-4000-8000-000000000100',
        'a0000000-0000-4000-8000-000000000101',
        'a0000000-0000-4000-8000-000000000200',
        'a0000000-0000-4000-8000-000000000300',
      ]),
  );
  const [allOrgDocCount, setAllOrgDocCount] = useState(0);
  const [unassignedDocCount, setUnassignedDocCount] = useState(0);
  const [canCreateRootFolder, setCanCreateRootFolder] = useState(true);
  const [canUploadUnassigned, setCanUploadUnassigned] = useState(true);
  const [filterTab, setFilterTab] = useState<FilterTab>('all');
  const [searchQuery, setSearchQuery] = useState('');
  const [docs, setDocs] = useState<DocListItem[]>([]);
  const [selectedDocId, setSelectedDocId] = useState<string | null>(initialRoute.docId);
  const [activeSession, setActiveSession] = useState<OpenDocResponse | null>(null);
  const [recentRecords, setRecentRecords] = useState<RecentDocRecord[]>(() =>
    readRecentRecords(
      localStorage.getItem('office_demo_user') ?? '11111111-1111-4111-8111-111111111111',
    ),
  );
  const [demoResetKey, setDemoResetKey] = useState(0);
  const [toasts, setToasts] = useState<ToastItem[]>([]);
  const [driveLoading, setDriveLoading] = useState(true);
  const [docOpening, setDocOpening] = useState(false);
  const [backendError, setBackendError] = useState<string | null>(null);
  const [folderAclTarget, setFolderAclTarget] = useState<OrgNodeDto | null>(null);
  const [docAclTarget, setDocAclTarget] = useState<{
    docId: string;
    docTitle: string;
    isOwner: boolean;
  } | null>(null);
  const [createDefaultFolderOverride, setCreateDefaultFolderOverride] = useState<
    string | null | undefined
  >(undefined);

  // Unified Shell UX state (persistent across Drive and Workspace!)
  const [theme, setTheme] = useState<'light' | 'dark'>(() =>
    localStorage.getItem('office_theme') === 'dark' ? 'dark' : 'light',
  );
  const [sidebarCollapsed, setSidebarCollapsed] = useState<boolean>(
    () => localStorage.getItem('office_sidebar_collapsed') === '1',
  );
  const [sidebarWidth, setSidebarWidth] = useState<number>(() => {
    const saved = Number(localStorage.getItem('office_sidebar_width'));
    return Number.isFinite(saved) && saved >= 228 && saved <= 380 ? saved : 260;
  });
  const sidebarWidthRef = useRef(sidebarWidth);
  sidebarWidthRef.current = sidebarWidth;
  const [resizingSidebar, setResizingSidebar] = useState(false);
  const [sortBy, setSortBy] = useState<SortKey>('updated');
  const [commandPaletteOpen, setCommandPaletteOpen] = useState(false);
  const [draggingDocIds, setDraggingDocIds] = useState<string[] | null>(null);
  const [workspacePortalEl, setWorkspacePortalEl] = useState<HTMLDivElement | null>(null);

  // Modals
  const [createModalType, setCreateModalType] = useState<DocType | null>(null);
  const [batchModalOpen, setBatchModalOpen] = useState(false);
  const [excelTemplatesOpen, setExcelTemplatesOpen] = useState(false);
  const [creating, setCreating] = useState(false);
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

  // Refs
  const fileDriveRef = useRef<FileDrivePageHandle | null>(null);
  const sidebarSearchInputRef = useRef<HTMLInputElement | null>(null);
  const driveStageRef = useRef<HTMLDivElement | null>(null);
  const workspaceStageRef = useRef<HTMLDivElement | null>(null);

  const toastTimersRef = useRef<Map<string, ReturnType<typeof setTimeout>>>(new Map());

  useEffect(() => {
    return () => {
      for (const timer of toastTimersRef.current.values()) clearTimeout(timer);
      toastTimersRef.current.clear();
    };
  }, []);

  const dismissToast = useCallback((id: string) => {
    const t = toastTimersRef.current.get(id);
    if (t) {
      clearTimeout(t);
      toastTimersRef.current.delete(id);
    }
    setToasts((prev) => prev.filter((item) => item.id !== id));
  }, []);

  const pushToast = useCallback(
    (message: string, tone: ToastTone = 'info', durationMs = 3800) => {
      const id = `toast_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
      let activeId = id;
      setToasts((prev) => {
        const dup = prev.find((item) => item.message === message && item.tone === tone);
        if (dup) {
          activeId = dup.id;
          return prev;
        }
        const trimmed = prev.slice(-3);
        // Clean up timer for any evicted toast
        for (const item of prev) {
          if (!trimmed.includes(item)) {
            const oldTimer = toastTimersRef.current.get(item.id);
            if (oldTimer) {
              clearTimeout(oldTimer);
              toastTimersRef.current.delete(item.id);
            }
          }
        }
        return [...trimmed, { id, message, tone }];
      });
      const existingTimer = toastTimersRef.current.get(activeId);
      if (existingTimer) clearTimeout(existingTimer);
      if (durationMs > 0) {
        const timer = setTimeout(() => {
          toastTimersRef.current.delete(activeId);
          setToasts((prev) => prev.filter((t) => t.id !== activeId));
        }, durationMs);
        toastTimersRef.current.set(activeId, timer);
      }
    },
    [],
  );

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
    // Notify active canvas engines (Univer / PDF.js) once sidebar collapse animation finishes
    const timer = window.setTimeout(() => {
      window.dispatchEvent(new Event('resize'));
    }, 220);
    return () => window.clearTimeout(timer);
  }, [sidebarCollapsed]);

  // Keep native `inert` synced on inactive keep-alive stage panes
  useEffect(() => {
    setElementInert(driveStageRef.current, viewMode !== 'drive');
    setElementInert(workspaceStageRef.current, viewMode !== 'workspace');
    if (viewMode === 'workspace') {
      window.requestAnimationFrame(() => {
        window.dispatchEvent(new Event('resize'));
      });
    }
  }, [viewMode]);

  // Reload per-user recent doc records when switching user
  useEffect(() => {
    setRecentRecords(readRecentRecords(currentUserId));
  }, [currentUserId]);

  const recordRecentDoc = useCallback((uid: string, docId: string) => {
    setRecentRecords((prev) => {
      const next: RecentDocRecord[] = [
        { docId, openedAt: Date.now() },
        ...prev.filter((r) => r.docId !== docId),
      ].slice(0, 12);
      writeRecentRecords(uid, next);
      return next;
    });
  }, []);

  // Smooth sidebar drag-resize listener
  useEffect(() => {
    if (!resizingSidebar) return;
    const onMove = (e: MouseEvent) => {
      const clamped = Math.max(228, Math.min(380, e.clientX));
      sidebarWidthRef.current = clamped;
      setSidebarWidth(clamped);
    };
    const onUp = () => {
      setResizingSidebar(false);
      localStorage.setItem('office_sidebar_width', String(sidebarWidthRef.current));
      window.dispatchEvent(new Event('resize'));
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

  const recentDocs = useMemo(() => {
    const byId = new Map(docs.map((d) => [d.id, d]));
    const resolved: Array<{ doc: DocListItem; openedAt: number }> = [];
    for (const rec of recentRecords) {
      const found = byId.get(rec.docId);
      if (found) resolved.push({ doc: found, openedAt: rec.openedAt });
    }
    return resolved;
  }, [docs, recentRecords]);

  const activeEditorDoc = useMemo<ActiveEditorSummary | null>(() => {
    if (!activeSession) return null;
    return {
      id: activeSession.document.id,
      title: activeSession.document.title,
      docType: activeSession.document.docType,
    };
  }, [activeSession]);

  const activeOrgNodeId =
    selectedOrg !== 'all' && selectedOrg !== 'unassigned' ? selectedOrg : null;

  // Auto-expand ancestor path in unified org tree when navigating into a deep folder
  useEffect(() => {
    if (!activeOrgNodeId) return;
    const ancestors = getOrgNodeAncestors(orgNodes, activeOrgNodeId);
    if (ancestors.length <= 1) return;
    setExpandedOrgIds((prev) => {
      let changed = false;
      const next = new Set(prev);
      for (let i = 0; i < ancestors.length - 1; i++) {
        if (!next.has(ancestors[i].id)) {
          next.add(ancestors[i].id);
          changed = true;
        }
      }
      return changed ? next : prev;
    });
  }, [orgNodes, activeOrgNodeId]);

  const handleToggleExpandOrg = useCallback((nodeId: string) => {
    setExpandedOrgIds((prev) => {
      const next = new Set(prev);
      if (next.has(nodeId)) next.delete(nodeId);
      else next.add(nodeId);
      return next;
    });
  }, []);

  const handleAutoExpandOrg = useCallback((nodeId: string) => {
    setExpandedOrgIds((prev) => {
      if (prev.has(nodeId)) return prev;
      const next = new Set(prev);
      next.add(nodeId);
      return next;
    });
  }, []);

  const viewModeRef = useRef(viewMode);
  viewModeRef.current = viewMode;
  const selectedOrgRef = useRef(selectedOrg);
  selectedOrgRef.current = selectedOrg;
  const selectedDocRef = useRef(selectedDocId);
  selectedDocRef.current = selectedDocId;
  const currentUserRef = useRef(currentUserId);
  currentUserRef.current = currentUserId;
  const activeSessionRef = useRef(activeSession);
  activeSessionRef.current = activeSession;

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

  // Global app-level shortcuts: Ctrl+K, Ctrl+\, Alt+1/Ctrl+1, Alt+2/Ctrl+2, Ctrl+Alt+N/U, Ctrl+Shift+F
  useEffect(() => {
    const onAppKeyDown = (e: KeyboardEvent) => {
      if (e.isComposing || e.keyCode === 229) return;
      const mod = e.ctrlKey || e.metaKey;
      const key = e.key.toLowerCase();

      // Mode switching: Alt+1/2 (browser-tab safe) or Ctrl+1/2
      const isAltSwitch = e.altKey && !mod && !e.shiftKey;
      const isModSwitch = mod && !e.altKey && !e.shiftKey;
      if ((isAltSwitch || isModSwitch) && (e.code === 'Digit1' || e.code === 'Digit2')) {
        if (isAltSwitch) {
          const activeEl = document.activeElement;
          if (
            activeEl instanceof HTMLElement &&
            (activeEl.isContentEditable ||
              activeEl.tagName === 'INPUT' ||
              activeEl.tagName === 'TEXTAREA')
          ) {
            return;
          }
        }
        e.preventDefault();
        if (e.code === 'Digit1') {
          navigateToDrive();
        } else {
          navigateToWorkspace();
        }
        return;
      }

      if (!mod) return;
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
        if (viewModeRef.current === 'drive') {
          fileDriveRef.current?.focusSearch();
        } else {
          setSidebarCollapsed(false);
          window.setTimeout(() => {
            sidebarSearchInputRef.current?.focus();
            sidebarSearchInputRef.current?.select();
          }, 60);
        }
      }
    };
    window.addEventListener('keydown', onAppKeyDown);
    return () => window.removeEventListener('keydown', onAppKeyDown);
  }, [navigateToDrive, navigateToWorkspace]);

  const handleSelectOrg = useCallback((sel: OrgSelection) => {
    setSelectedOrg(sel);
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
      setDriveLoading(false);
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
  const inFlightOpenKeyRef = useRef<string | null>(null);
  const openDocument = useCallback(
    async (uid: string, docId: string, opts?: { skipHistory?: boolean; enterWorkspace?: boolean }) => {
      const openKey = `${uid}:${docId}`;
      if (inFlightOpenKeyRef.current === openKey) {
        if (opts?.enterWorkspace) setViewMode('workspace');
        return;
      }
      if (selectedDocRef.current && selectedDocRef.current !== docId) {
        window.dispatchEvent(new CustomEvent('office:flush-pending'));
      }
      const seq = ++openSeqRef.current;
      inFlightOpenKeyRef.current = openKey;
      if (opts?.enterWorkspace) {
        setViewMode('workspace');
      }
      setDocOpening(true);
      try {
        const session = await api.openDoc(uid, docId);
        if (seq !== openSeqRef.current) return;
        setActiveSession(session);
        setSelectedDocId(docId);
        recordRecentDoc(uid, docId);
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
          inFlightOpenKeyRef.current = null;
          setDocOpening(false);
        }
      }
    },
    [pushToast, setGlobalBanner, recordRecentDoc],
  );

  // Real-time multi-tab / multi-user workspace SSE sync
  const refreshSidebarRef = useRef(refreshSidebarAll);
  refreshSidebarRef.current = refreshSidebarAll;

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
      // The live API intentionally sends only a generic refresh hint. Demo mode
      // may still include actor metadata, so retain its richer local UX when it
      // is available without depending on it for synchronization.
      const isRemote = Boolean(ev.actorId && ev.actorId !== currentUserRef.current);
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
            pushToast(
              `组织节点「${ev.nodeName}」已被 ${ev.actorName} 删除，列表已自动同步`,
              'warning',
              4200,
            );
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
      // Live API events contain no document metadata for cross-user isolation.
      // Refresh the current user's own view for every hint instead.
      if (!isRemote || !ev.actorId) scheduleRefresh();
    });

    return () => {
      if (debounceTimer) clearTimeout(debounceTimer);
      unsubscribe();
    };
  }, [pushToast]);

  // Browser Back/Forward sync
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

  useEffect(() => {
    localStorage.setItem('office_demo_user', currentUserId);
    // If user identity switched while viewing an active session, re-auth or clear cleanly
    if (
      activeSessionRef.current &&
      activeSessionRef.current.user.id !== currentUserId
    ) {
      if (viewMode === 'workspace') {
        const openId = activeSessionRef.current.document.id;
        setActiveSession(null);
        void openDocument(currentUserId, openId, { skipHistory: true });
      } else {
        setActiveSession(null);
        setSelectedDocId(null);
      }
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
          if (cancelled || scope === 'trash' || viewMode === 'drive') {
            return;
          }
          // Only open explicit URL deep-link (?doc=...) or re-auth existing selectedDocId.
          // Never blindly hijack workspace entry with list[0]!
          const desiredDocId = selectedDocRef.current ?? readRouteFromUrl().docId;
          const curSession = activeSessionRef.current;
          if (desiredDocId && list.some((d) => d.id === desiredDocId)) {
            if (curSession?.user.id !== currentUserId || curSession?.document.id !== desiredDocId) {
              void openDocument(currentUserId, desiredDocId, { skipHistory: true });
            }
          } else if (desiredDocId && (!curSession || curSession.user.id !== currentUserId)) {
            void openDocument(currentUserId, desiredDocId, { skipHistory: true });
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
  }, [currentUserId, scope, filterTab, searchQuery, selectedOrg, viewMode, includeSubtree, loadDocs, openDocument, setGlobalBanner]);

  const handleCreateSubmit = async (payload: {
    title: string;
    docType: DocType;
    file?: File;
    fileName?: string;
    fileBase64?: string;
    templateId?: string;
    parentFolderId?: string | null;
  }) => {
    setCreating(true);
    try {
      const created = payload.file
        ? await api.importDocumentFile(currentUserId, payload.file, {
            title: payload.title,
            docType: payload.docType,
            parentFolderId: payload.parentFolderId ?? null,
          })
        : await api.createDoc(currentUserId, payload);
      setCreateModalType(null);
      setCreateDefaultFolderOverride(undefined);
      setExcelTemplatesOpen(false);
      setScope('active');
      setFilterTab('all');
      setSearchQuery('');
      const nextOrg: OrgSelection =
        created.parentFolderId ?? (selectedOrg === 'unassigned' ? 'unassigned' : 'all');
      setSelectedOrg(nextOrg);
      await refreshSidebarAll(currentUserId, { scope: 'active', filter: 'all', q: '', org: nextOrg });
      await openDocument(currentUserId, created.id, { enterWorkspace: true });
      const warnSuffix =
        created.importWarnings && created.importWarnings.length > 0
          ? `（含 ${created.importWarnings.length} 条兼容性提示）`
          : '';
      setGlobalBanner(
        created.importSummary
          ? `已创建${DOC_TYPE_LABELS[created.docType]}「${created.title}」（${created.importSummary}）${warnSuffix}`
          : `已创建${DOC_TYPE_LABELS[created.docType]}「${created.title}」${warnSuffix}`,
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
    [currentUserId, refreshSidebarAll, setGlobalBanner],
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
      if (selectedDocId) void openDocument(currentUserId, selectedDocId, { skipHistory: true });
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

  // Multi-doc & Single-doc Drag-to-Org Handler (used by both FileDrivePage and UnifiedSidebar)
  const handleDropDocsToOrg = async (docIds: string[], targetNodeId: string | null) => {
    const uniqueIds = Array.from(new Set(docIds)).filter(Boolean);
    if (uniqueIds.length === 0) return;

    if (uniqueIds.length > 1) {
      const expectedParentFolders: Record<string, string | null> = {};
      for (const id of uniqueIds) {
        const found = docs.find((item) => item.id === id);
        if (found) expectedParentFolders[id] = found.parentFolderId ?? null;
      }
      try {
        const res = await api.batchMoveDocs(currentUserId, uniqueIds, targetNodeId, {
          expectedParentFolders,
        });
        const targetName =
          res.orgPath && res.orgPath.length > 0
            ? res.orgPath.join(' / ')
            : targetNodeId
              ? getOrgNodeAncestors(orgNodes, targetNodeId)
                  .map((n) => n.name)
                  .join(' / ')
              : '未归类文档';
        if (selectedDocId && uniqueIds.includes(selectedDocId)) {
          setActiveSession((prev) =>
            prev && uniqueIds.includes(prev.document.id)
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
        setGlobalBanner(`已通过拖拽将 ${uniqueIds.length} 份文档归档至「${targetName}」`);
      } catch (err) {
        if (err instanceof ApiError && err.statusCode === 409 && err.code === 'MOVE_CONFLICT') {
          void refreshSidebarAll(currentUserId);
          setMoveTarget({
            docIds: uniqueIds,
            title: `批量移动 ${uniqueIds.length} 份文档`,
            subtitle: '检测到其他协作者刚刚变更了部分文档的部门归属',
            initialNodeId: err.payload?.currentParentFolderId ?? null,
            expectedParentFolders,
            conflict: {
              message: err.message,
              attemptedTargetId: targetNodeId,
              currentParentFolderId: err.payload?.currentParentFolderId ?? null,
            },
          });
          pushToast(err.message, 'warning', 5200);
          return;
        }
        setGlobalBanner(`拖拽归档失败：${(err as Error).message}`);
      }
      return;
    }

    const docId = uniqueIds[0];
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

  const handleUploadFilesToFolder = useCallback(
    (files: FileList | File[], targetNodeId: string | null, targetName: string) => {
      fileDriveRef.current?.enqueueExternalFiles(files, targetNodeId, targetName);
      if (viewModeRef.current === 'workspace') {
        pushToast(`已加入后台导入队列（按 Alt+1 切至文件空间可查看进度）`, 'info');
      }
    },
    [pushToast],
  );

  const handleSidebarOpenUpload = useCallback((targetFolderId?: string | null) => {
    if (viewModeRef.current === 'drive') {
      fileDriveRef.current?.triggerFilePicker(targetFolderId);
    } else {
      setBatchModalOpen(true);
    }
  }, []);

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
      if (selectedDocId === docId) {
        setActiveSession((prev) =>
          prev && prev.document.id === docId
            ? { ...prev, document: { ...prev.document, title: trimmed } }
            : prev,
        );
      }
      pushToast(`已将文档重命名为「${trimmed}」`, 'success');
    } catch (err) {
      setGlobalBanner(`重命名文档失败：${(err as Error).message}`);
    }
  };

  const handleBatchDeleteDocs = async (targetDocs: DocListItem[]) => {
    if (targetDocs.length === 0) return;
    let deletedCount = 0;
    const failedTitles: string[] = [];
    for (const d of targetDocs) {
      try {
        await api.deleteDoc(currentUserId, d.id);
        deletedCount++;
        if (selectedDocId === d.id) {
          setActiveSession(null);
          setSelectedDocId(null);
        }
      } catch {
        failedTitles.push(d.title);
      }
    }
    if (deletedCount > 0) {
      await refreshSidebarAll(currentUserId);
      pushToast(`已将 ${deletedCount} 份文档移入回收站`, 'warning');
    }
    if (failedTitles.length > 0) {
      pushToast(
        failedTitles.length === 1
          ? `删除「${failedTitles[0]}」失败，请检查文档权限`
          : `有 ${failedTitles.length} 份文档删除失败（如「${failedTitles[0]}」等），请检查权限`,
        'error',
      );
    }
  };

  const handleResetDemo = async () => {
    try {
      setActiveSession(null);
      setSelectedDocId(null);
      await new Promise((r) => setTimeout(r, 30));
      await resetDemoWorkspace();
      setDemoResetKey((k) => k + 1);
      setSelectedOrg('all');
      setScope('active');
      setFilterTab('all');
      setSearchQuery('');
      setRecentRecords([]);
      writeRecentRecords(currentUserId, []);
      await refreshSidebarAll(currentUserId, {
        scope: 'active',
        filter: 'all',
        q: '',
        org: 'all',
      });
      if (viewModeRef.current === 'workspace') {
        writeRouteToUrl({ viewMode: 'workspace', docId: null }, true);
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

  const handleRequestMoveDocs = useCallback(
    (targetDocs: DocListItem[]) => {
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
    },
    [activeOrgNodeId],
  );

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
        await refreshSidebarAll(currentUserId, {
          org: selectedOrg === confirmTarget.node.id ? fallback : selectedOrg,
        });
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
        void openDocument(currentUserId, selectedDocId, { skipHistory: true });
      }
    },
    [currentUserId, selectedDocId, loadDocs, openDocument, setGlobalBanner],
  );

  const handleDocDeletedFromEditor = useCallback(
    (deletedId: string) => {
      setGlobalBanner('文档已移入回收站，可在回收站中随时恢复。');
      if (selectedDocId === deletedId) {
        setActiveSession(null);
        setSelectedDocId(null);
        writeRouteToUrl(
          { viewMode: viewModeRef.current, docId: null, folder: selectedOrgRef.current },
          true,
        );
      }
      void refreshSidebarAll(currentUserId);
    },
    [currentUserId, selectedDocId, refreshSidebarAll, setGlobalBanner],
  );

  const handleDocMetaChanged = useCallback(() => {
    void refreshSidebarAll(currentUserId);
  }, [refreshSidebarAll, currentUserId]);

  const handleDocDuplicated = useCallback(
    (newId: string) => {
      void refreshSidebarAll(currentUserId);
      void openDocument(currentUserId, newId, { enterWorkspace: true });
    },
    [refreshSidebarAll, openDocument, currentUserId],
  );

  const hubSuggestedDocs = useMemo(() => {
    if (recentDocs.length > 0) return recentDocs.slice(0, 4).map((r) => r.doc);
    return sortedDocs.slice(0, 4);
  }, [recentDocs, sortedDocs]);

  const renderDocIcon = (type: DocType, size = 16) => {
    if (type === 'doc') return <FileText size={size} className="icon-doc" />;
    if (type === 'sheet') return <FileSpreadsheet size={size} className="icon-sheet" />;
    if (type === 'slide') return <Presentation size={size} className="icon-slide" />;
    return <FileType2 size={size} className="icon-pdf" />;
  };

  return (
    <div className={`unified-shell ${resizingSidebar ? 'resizing-sidebar' : ''}`}>
      {/* 1. Single Persistent 52px Unified Topbar */}
      <UnifiedTopbar
        viewMode={viewMode}
        sidebarCollapsed={sidebarCollapsed}
        onToggleSidebar={() => setSidebarCollapsed((v) => !v)}
        onSelectMode={(mode) => {
          if (mode === 'drive') navigateToDrive();
          else navigateToWorkspace();
        }}
        activeEditorDoc={activeEditorDoc}
        users={users}
        currentUserId={currentUserId}
        onSwitchUser={(uid) => setCurrentUserId(uid)}
        theme={theme}
        onToggleTheme={() => setTheme((t) => (t === 'dark' ? 'light' : 'dark'))}
        onOpenCommandPalette={() => setCommandPaletteOpen(true)}
        onResetDemo={IS_DEMO_MODE ? handleResetDemo : undefined}
        onWorkspacePortalRef={setWorkspacePortalEl}
      />

      {/* 2. Unified Body: Persistent Adaptive Left Sidebar + Keep-Alive Dual Stage */}
      <div className="unified-shell-body">
        <UnifiedSidebar
          viewMode={viewMode}
          width={sidebarWidth}
          collapsed={sidebarCollapsed}
          isDraggingInternalDoc={Boolean(draggingDocIds && draggingDocIds.length > 0)}
          draggingDocIds={draggingDocIds ?? undefined}
          orgNodes={orgNodes}
          expandedIds={expandedOrgIds}
          onToggleExpand={handleToggleExpandOrg}
          onAutoExpandNode={handleAutoExpandOrg}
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
          searchQuery={searchQuery}
          onChangeSearchQuery={setSearchQuery}
          searchInputRef={sidebarSearchInputRef}
          docs={sortedDocs}
          sortBy={sortBy}
          onCycleSort={() =>
            setSortBy((s) => (s === 'updated' ? 'title' : s === 'title' ? 'created' : 'updated'))
          }
          selectedDocId={selectedDocId}
          activeEditorDoc={activeEditorDoc}
          onResumeEditor={() => navigateToWorkspace()}
          onOpenDoc={(docId) => void openDocument(currentUserId, docId, { enterWorkspace: true })}
          onCreateDoc={(docType, targetFolderId) => {
            setCreateDefaultFolderOverride(targetFolderId);
            setCreateModalType(docType);
          }}
          onOpenExcelTemplates={(targetFolderId) => {
            setCreateDefaultFolderOverride(targetFolderId);
            setExcelTemplatesOpen(true);
          }}
          onOpenUpload={handleSidebarOpenUpload}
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
          onDropDocsToOrg={handleDropDocsToOrg}
          onUploadFilesToFolder={handleUploadFilesToFolder}
          onRequestMoveDocs={handleRequestMoveDocs}
          onRenameDoc={handleRenameDocDirect}
          onToggleStarDoc={handleSidebarStar}
          onDuplicateDoc={handleSidebarDuplicate}
          onDeleteDoc={(doc) => setConfirmTarget({ mode: 'soft_delete', doc })}
          onRecoverDoc={handleRecoverDoc}
          onPermanentDeleteDoc={(doc) => setConfirmTarget({ mode: 'permanent_delete', doc })}
          onCopyShareLink={handleCopyShareLink}
          onRefreshAll={async () => {
            await refreshSidebarAll(currentUserId);
          }}
          onNotify={(msg, tone) => pushToast(msg, tone)}
          onDraggingDocsChange={setDraggingDocIds}
        />

        {/* Sidebar Drag Resizer */}
        {!sidebarCollapsed && (
          <div
            className="shell-sidebar-resizer"
            title="左右拖动调整导航栏宽度"
            onMouseDown={(e) => {
              e.preventDefault();
              setResizingSidebar(true);
            }}
          />
        )}

        {/* Keep-Alive Dual-Stage Host (visibility: hidden + inert prevents Univer/PDF 0x0 collapse) */}
        <div className="unified-stage-host">
          {/* Stage 1: File Drive */}
          <div
            ref={driveStageRef}
            className={`shell-stage-pane ${viewMode === 'drive' ? 'is-active' : 'is-hidden'}`}
            data-view="drive"
            aria-hidden={viewMode !== 'drive'}
          >
            <FileDrivePage
              ref={fileDriveRef}
              isActiveView={viewMode === 'drive'}
              currentUserId={currentUserId}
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
              recentDocs={recentDocs}
              activeEditorDocId={activeEditorDoc?.id ?? null}
              isDraggingInternalDoc={Boolean(draggingDocIds && draggingDocIds.length > 0)}
              onDraggingDocsChange={setDraggingDocIds}
              loading={driveLoading}
              backendError={backendError}
              onOpenDoc={(docId) =>
                void openDocument(currentUserId, docId, { enterWorkspace: true })
              }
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
              onDropDocsToOrg={handleDropDocsToOrg}
              onRequestMoveDocs={handleRequestMoveDocs}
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
              onNotify={(msg, tone) => pushToast(msg, tone)}
            />
          </div>

          {/* Stage 2: Collaborative Editor Workspace (kept alive once a session is open) */}
          <div
            ref={workspaceStageRef}
            className={`shell-stage-pane ${viewMode === 'workspace' ? 'is-active' : 'is-hidden'}`}
            data-view="workspace"
            aria-hidden={viewMode !== 'workspace'}
          >
            <main className="main-stage">
              {docOpening && activeSession && (
                <div className="doc-opening-bar" role="progressbar" aria-label="正在切换文档" />
              )}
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
              ) : docOpening && !activeSession ? (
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
                  isActiveView={viewMode === 'workspace'}
                  topbarPortalEl={workspacePortalEl}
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
                /* Refined Editor Quick-Start Hub (no blind list[0] hijack!) */
                <div className="editor-hub-stage">
                  <div className="editor-hub-inner">
                    <div className="editor-hub-hero">
                      <span className="editor-hub-eyebrow">协同编辑工作台</span>
                      <h2>选择一个文档续编，或创建全新办公文档</h2>
                      <p>
                        Word · Excel · PPT · PDF 全家桶基于 Yjs CRDT 实时协同；按 <kbd>⌘K</kbd>{' '}
                        极速检索，或随时按 <kbd>Alt+1</kbd> 切回文件空间管理目录。
                      </p>
                    </div>

                    <div className="editor-hub-suite-grid">
                      <button
                        type="button"
                        className="editor-hub-suite-tile"
                        data-doc-type="doc"
                        onClick={() => setCreateModalType('doc')}
                      >
                        <div className="editor-hub-tile-icon">
                          <FileText size={18} />
                        </div>
                        <strong>新建 Word 文档</strong>
                        <span>A4 排版 · 实时大纲</span>
                      </button>
                      <button
                        type="button"
                        className="editor-hub-suite-tile"
                        data-doc-type="sheet"
                        onClick={() => setCreateModalType('sheet')}
                      >
                        <div className="editor-hub-tile-icon">
                          <FileSpreadsheet size={18} />
                        </div>
                        <strong>新建 Excel 表格</strong>
                        <span>独立公式引擎 · 协同计算</span>
                      </button>
                      <button
                        type="button"
                        className="editor-hub-suite-tile"
                        data-doc-type="slide"
                        onClick={() => setCreateModalType('slide')}
                      >
                        <div className="editor-hub-tile-icon">
                          <Presentation size={18} />
                        </div>
                        <strong>新建 PPT 演示</strong>
                        <span>矢量画布 · 磁吸排版</span>
                      </button>
                      <button
                        type="button"
                        className="editor-hub-suite-tile"
                        data-doc-type="pdf"
                        onClick={() => setCreateModalType('pdf')}
                      >
                        <div className="editor-hub-tile-icon">
                          <FileType2 size={18} />
                        </div>
                        <strong>新建 PDF 批注</strong>
                        <span>连续阅读 · 划选批注</span>
                      </button>
                    </div>

                    <div className="editor-hub-secondary-bar">
                      <button
                        type="button"
                        className="btn btn-ghost btn-sm"
                        onClick={() => setExcelTemplatesOpen(true)}
                      >
                        <LayoutTemplate size={14} style={{ color: '#059669' }} /> 10 套 Excel 模板
                      </button>
                      <button
                        type="button"
                        className="btn btn-ghost btn-sm"
                        onClick={() => setBatchModalOpen(true)}
                      >
                        <UploadCloud size={14} /> 批量上传本地文件
                      </button>
                      <button
                        type="button"
                        className="btn btn-ghost btn-sm"
                        onClick={() => navigateToDrive()}
                      >
                        <HardDrive size={14} /> 返回文件空间浏览目录
                      </button>
                    </div>

                    {hubSuggestedDocs.length > 0 && (
                      <div className="editor-hub-recent">
                        <div className="editor-hub-recent-header">
                          <Clock size={13} />
                          <span>{recentDocs.length > 0 ? '最近访问文档' : '快速打开最近更新'}</span>
                        </div>
                        <div className="editor-hub-recent-list">
                          {hubSuggestedDocs.map((doc) => (
                            <button
                              key={doc.id}
                              type="button"
                              className="editor-hub-doc-row"
                              onClick={() =>
                                void openDocument(currentUserId, doc.id, { enterWorkspace: true })
                              }
                            >
                              <span className="editor-hub-doc-icon" data-doc-type={doc.docType}>
                                {renderDocIcon(doc.docType, 15)}
                              </span>
                              <span className="editor-hub-doc-main">
                                <strong>{doc.title}</strong>
                                <small>
                                  {DOC_TYPE_SHORT_LABELS[doc.docType]}
                                  {doc.orgPath.length > 0 ? ` · ${doc.orgPath.join(' / ')}` : ''}
                                  {' · '}
                                  {formatRelativeTime(doc.updatedAt)}
                                </small>
                              </span>
                              <ArrowRight size={14} className="editor-hub-doc-arrow" />
                            </button>
                          ))}
                        </div>
                      </div>
                    )}
                  </div>
                </div>
              )}
            </main>
          </div>
        </div>
      </div>

      {/* Non-blocking Floating Glass Toast Stack */}
      <ToastStack toasts={toasts} onDismiss={dismissToast} />

      <Suspense fallback={null}>
        {commandPaletteOpen && (
          <CommandPaletteModal
            docs={docs}
            currentUserId={currentUserId}
            orgNodes={orgNodes}
            theme={theme}
            sidebarCollapsed={sidebarCollapsed}
            viewMode={viewMode}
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
            onSwitchToDrive={() => navigateToDrive()}
            onSwitchToWorkspace={() => navigateToWorkspace()}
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
    </div>
  );
}
