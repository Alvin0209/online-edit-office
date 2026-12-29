import {
  forwardRef,
  useCallback,
  useEffect,
  useImperativeHandle,
  useMemo,
  useRef,
  useState,
} from 'react';
import type { DocType, ImportWarning, OrgNodeDto } from '@online-office/shared-schema';
import {
  AlertCircle,
  AlertTriangle,
  ArrowUpDown,
  Building2,
  Check,
  CheckCircle2,
  CheckSquare,
  ChevronDown,
  ChevronRight,
  ChevronUp,
  Clock,
  Copy,
  ExternalLink,
  FileSpreadsheet,
  FileText,
  FileType2,
  Folder,
  FolderInput,
  FolderOpen,
  FolderPlus,
  HardDrive,
  Inbox,
  Info,
  Layers,
  LayoutGrid,
  LayoutTemplate,
  Link2,
  List,
  Loader2,
  Lock,
  Pencil,
  Plus,
  Presentation,
  RefreshCw,
  RotateCcw,
  RotateCw,
  Search,
  Shield,
  Square,
  Star,
  Trash2,
  UploadCloud,
  Users,
  X,
} from 'lucide-react';
import { type DocListItem, api } from '../api';
import {
  ALL_SUPPORTED_ACCEPT,
  formatFileSize,
  stripExtension,
  validateUploadFile,
} from '../fileUploadUtils';
import { ROLE_LABELS, formatRelativeTime } from '../i18n';
import { ContextMenu, type ContextMenuItem } from './ContextMenu';
import {
  ORG_NODE_TYPE_LABELS,
  type OrgSelection,
  getOrgNodeAncestors,
} from './OrgTreePanel';
import type { ToastTone } from './ToastStack';
import { DriveEmptyState } from './drive/DriveEmptyState';
import { DriveFileCard } from './drive/DriveFileCard';
import { DriveFileTable } from './drive/DriveFileTable';
import { DriveFolderCard } from './drive/DriveFolderCard';
import {
  DriveInspectorDrawer,
  type DriveInspectorTarget,
} from './drive/DriveInspectorDrawer';

type DriveLayoutMode = 'grid' | 'list';
type DriveSortKey = 'updated' | 'title' | 'created' | 'type';
export type DriveFilterTab = 'all' | 'starred' | DocType;

interface DriveUploadTask {
  id: string;
  file: File | null;
  fileName: string;
  fileSize: number;
  docType: DocType | null;
  targetFolderId: string | null;
  targetFolderName: string;
  status: 'queued' | 'uploading' | 'success' | 'error';
  progressPct?: number;
  message?: string;
  warnings?: ImportWarning[];
  createdDocId?: string;
  createdTitle?: string;
}

type DropTargetKind = 'canvas' | 'folder-card' | 'breadcrumb';
type DropPermState = 'allowed' | 'forbidden' | 'same-folder';
type DragPayloadKind = 'external-files' | 'internal-docs';

interface HoveredDropTarget {
  kind: DropTargetKind;
  key: string;
  targetNodeId: string | null;
  targetName: string;
  state: DropPermState;
  reason?: string;
  payloadKind: DragPayloadKind;
  itemCount: number;
}

interface CrumbMenuState {
  key: string;
  activeChildId: string | 'unassigned' | null;
  items: OrgNodeDto[];
  includeUnassigned?: boolean;
}

export interface FileDrivePageHandle {
  enqueueExternalFiles: (
    files: FileList | File[],
    targetFolderId: string | null,
    targetFolderName: string,
  ) => void;
  focusSearch: () => void;
  triggerFilePicker: (targetFolderId?: string | null) => void;
}

export interface FileDrivePageProps {
  isActiveView: boolean;
  currentUserId: string;
  orgNodes: OrgNodeDto[];
  allOrgDocCount: number;
  unassignedDocCount: number;
  canCreateRootFolder: boolean;
  canUploadUnassigned: boolean;
  selectedOrg: OrgSelection;
  onSelectOrg: (sel: OrgSelection) => void;
  scope: 'active' | 'trash';
  onChangeScope: (scope: 'active' | 'trash') => void;
  filterTab: DriveFilterTab;
  onChangeFilterTab: (tab: DriveFilterTab) => void;
  includeSubtree: boolean;
  onChangeIncludeSubtree: (val: boolean) => void;
  searchQuery: string;
  onChangeSearchQuery: (q: string) => void;
  docs: DocListItem[];
  recentDocs: Array<{ doc: DocListItem; openedAt: number }>;
  activeEditorDocId: string | null;
  isDraggingInternalDoc: boolean;
  onDraggingDocsChange: (docIds: string[] | null) => void;
  loading?: boolean;
  backendError?: string | null;
  onOpenDoc: (docId: string) => void;
  onCreateDoc: (docType: DocType, targetFolderId?: string | null) => void;
  onOpenExcelTemplates: (targetFolderId?: string | null) => void;
  onCreateOrgNode: (parent: OrgNodeDto | null) => void;
  onRenameOrgNode: (node: OrgNodeDto, nextName: string) => Promise<void>;
  onDeleteOrgNode: (node: OrgNodeDto) => void;
  onManageFolderAcl: (node: OrgNodeDto) => void;
  onManageDocAcl: (doc: DocListItem) => void;
  onDropDocsToOrg: (docIds: string[], targetNodeId: string | null) => Promise<void>;
  onRequestMoveDocs: (docs: DocListItem[]) => void;
  onRenameDoc: (docId: string, nextTitle: string) => Promise<void>;
  onToggleStarDoc: (doc: DocListItem) => Promise<void>;
  onDuplicateDoc: (doc: DocListItem) => Promise<void>;
  onDeleteDoc: (doc: DocListItem) => void;
  onBatchDeleteDocs: (docs: DocListItem[]) => Promise<void>;
  onRecoverDoc: (doc: DocListItem) => Promise<void>;
  onPermanentDeleteDoc: (doc: DocListItem) => void;
  onCopyShareLink: (docId: string, title: string) => void;
  onRefreshAll: () => Promise<void>;
  onRetryConnection: () => void;
  onNotify: (msg: string, tone?: ToastTone) => void;
}

const UPLOAD_CONCURRENCY = 3;

function renderOrgIcon(nodeType: OrgNodeDto['nodeType'], size = 14) {
  if (nodeType === 'department') return <Building2 size={size} className="drive-org-icon department" />;
  if (nodeType === 'team') return <Users size={size} className="drive-org-icon team" />;
  return <Folder size={size} className="drive-org-icon folder" />;
}

function renderDocIcon(docType: DocType, size = 15) {
  if (docType === 'doc') return <FileText size={size} className="icon-doc" />;
  if (docType === 'sheet') return <FileSpreadsheet size={size} className="icon-sheet" />;
  if (docType === 'slide') return <Presentation size={size} className="icon-slide" />;
  return <FileType2 size={size} className="icon-pdf" />;
}

function getGridColumnCount(el: HTMLElement | null): number {
  if (!el) return 1;
  const cols = window.getComputedStyle(el).gridTemplateColumns;
  if (!cols || cols === 'none') return 1;
  const count = cols.trim().split(/\s+/).filter(Boolean).length;
  return Math.max(1, count);
}

function isEditableElement(el: Element | null): boolean {
  if (!el || !(el instanceof HTMLElement)) return false;
  if (el.isContentEditable) return true;
  const tag = el.tagName;
  return tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT';
}

export const FileDrivePage = forwardRef<FileDrivePageHandle, FileDrivePageProps>(
  function FileDrivePageImpl(
    {
      isActiveView,
      currentUserId,
      orgNodes,
      allOrgDocCount,
      unassignedDocCount,
      canCreateRootFolder,
      canUploadUnassigned,
      selectedOrg,
      onSelectOrg,
      scope,
      onChangeScope,
      filterTab,
      onChangeFilterTab,
      includeSubtree,
      onChangeIncludeSubtree,
      searchQuery,
      onChangeSearchQuery,
      docs,
      recentDocs,
      activeEditorDocId,
      isDraggingInternalDoc,
      onDraggingDocsChange,
      loading = false,
      backendError = null,
      onOpenDoc,
      onCreateDoc,
      onOpenExcelTemplates,
      onCreateOrgNode,
      onRenameOrgNode,
      onDeleteOrgNode,
      onManageFolderAcl,
      onManageDocAcl,
      onDropDocsToOrg,
      onRequestMoveDocs,
      onRenameDoc,
      onToggleStarDoc,
      onDuplicateDoc,
      onDeleteDoc,
      onBatchDeleteDocs,
      onRecoverDoc,
      onPermanentDeleteDoc,
      onCopyShareLink,
      onRefreshAll,
      onRetryConnection,
      onNotify,
    },
    ref,
  ) {
    const [layoutMode, setLayoutMode] = useState<DriveLayoutMode>(() =>
      localStorage.getItem('office_drive_layout') === 'list' ? 'list' : 'grid',
    );
    const [sortBy, setSortBy] = useState<DriveSortKey>('updated');
    const [recentCollapsed, setRecentCollapsed] = useState<boolean>(
      () => localStorage.getItem('office_drive_recent_collapsed') === '1',
    );
    const [inspectorOpen, setInspectorOpen] = useState<boolean>(false);
    const [inspectedRef, setInspectedRef] = useState<{ kind: 'doc' | 'folder'; id: string } | null>(
      null,
    );
    const [checkedDocIds, setCheckedDocIds] = useState<Set<string>>(() => new Set());
    const [focusedItem, setFocusedItem] = useState<{ kind: 'folder' | 'doc'; id: string } | null>(
      null,
    );
    const [newDocMenuOpen, setNewDocMenuOpen] = useState(false);
    const [openCrumbMenu, setOpenCrumbMenu] = useState<CrumbMenuState | null>(null);
    const [crumbHighlightIdx, setCrumbHighlightIdx] = useState(0);
    const [canvasScrolled, setCanvasScrolled] = useState(false);
    const [searchFocused, setSearchFocused] = useState(false);

    // Inline Rename State
    const [renamingFolderId, setRenamingFolderId] = useState<string | null>(null);
    const [folderRenameDraft, setFolderRenameDraft] = useState('');
    const [renamingDocId, setRenamingDocId] = useState<string | null>(null);
    const [docRenameDraft, setDocRenameDraft] = useState('');

    // Context Menu
    const [contextMenu, setContextMenu] = useState<{
      x: number;
      y: number;
      items: ContextMenuItem[];
    } | null>(null);

    // Unified Single-Source Drag-and-Drop Engine
    const draggingDocsRef = useRef<DocListItem[]>([]);
    const [dragGhostInfo, setDragGhostInfo] = useState<{
      label: string;
      count: number;
      docType: DocType;
    } | null>(null);
    const [hoveredDropTarget, setHoveredDropTarget] = useState<HoveredDropTarget | null>(null);
    const [rejectedDropKey, setRejectedDropKey] = useState<string | null>(null);
    const rejectedTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
    const cursorPillRef = useRef<HTMLDivElement | null>(null);
    const dragGhostRef = useRef<HTMLDivElement | null>(null);
    const cursorPosRef = useRef<{ x: number; y: number; rafId: number | null }>({
      x: -999,
      y: -999,
      rafId: null,
    });

    // Non-Blocking 3-Way Concurrent Upload Queue Tray
    const [uploadTasks, setUploadTasks] = useState<DriveUploadTask[]>([]);
    const [uploadTrayCollapsed, setUploadTrayCollapsed] = useState(false);
    const activeUploadWorkersRef = useRef(0);
    const inFlightTaskIdsRef = useRef<Set<string>>(new Set());
    const uploadTasksRef = useRef<DriveUploadTask[]>([]);
    uploadTasksRef.current = uploadTasks;
    const uploadInputRef = useRef<HTMLInputElement | null>(null);
    const pendingUploadTargetRef = useRef<{ folderId: string | null; folderName: string } | null>(
      null,
    );

    // Layout & DOM Refs
    const canvasRef = useRef<HTMLElement | null>(null);
    const searchInputRef = useRef<HTMLInputElement | null>(null);
    const newDocMenuRef = useRef<HTMLDivElement | null>(null);
    const crumbBarRef = useRef<HTMLElement | null>(null);
    const foldersGridRef = useRef<HTMLDivElement | null>(null);
    const filesGridRef = useRef<HTMLDivElement | null>(null);
    const lastAnchorDocIndexRef = useRef<number | null>(null);

    const currentUserIdRef = useRef(currentUserId);
    currentUserIdRef.current = currentUserId;
    const isActiveViewRef = useRef(isActiveView);
    isActiveViewRef.current = isActiveView;

    useEffect(() => {
      localStorage.setItem('office_drive_layout', layoutMode);
    }, [layoutMode]);

    useEffect(() => {
      localStorage.setItem('office_drive_recent_collapsed', recentCollapsed ? '1' : '0');
    }, [recentCollapsed]);

    useEffect(() => {
      setCheckedDocIds(new Set());
      setOpenCrumbMenu(null);
      lastAnchorDocIndexRef.current = null;
    }, [selectedOrg, scope, filterTab, currentUserId]);

    // Close New-Doc Popover on outside click / Esc
    useEffect(() => {
      if (!newDocMenuOpen) return;
      const onDown = (e: MouseEvent) => {
        if (newDocMenuRef.current && !newDocMenuRef.current.contains(e.target as Node)) {
          setNewDocMenuOpen(false);
        }
      };
      const onKey = (e: KeyboardEvent) => {
        if (e.key === 'Escape') setNewDocMenuOpen(false);
      };
      window.addEventListener('mousedown', onDown);
      window.addEventListener('keydown', onKey);
      return () => {
        window.removeEventListener('mousedown', onDown);
        window.removeEventListener('keydown', onKey);
      };
    }, [newDocMenuOpen]);

    // Close Breadcrumb Sibling Menu on outside click
    useEffect(() => {
      if (!openCrumbMenu) return;
      const onDown = (e: MouseEvent) => {
        if (crumbBarRef.current && !crumbBarRef.current.contains(e.target as Node)) {
          setOpenCrumbMenu(null);
        }
      };
      window.addEventListener('mousedown', onDown);
      return () => window.removeEventListener('mousedown', onDown);
    }, [openCrumbMenu]);

    // Indexed org hierarchy helpers
    const orgById = useMemo(() => new Map(orgNodes.map((n) => [n.id, n])), [orgNodes]);

    const childrenByParent = useMemo(() => {
      const map = new Map<string | null, OrgNodeDto[]>();
      for (const n of orgNodes) {
        const key = n.parentId ?? null;
        const arr = map.get(key) ?? [];
        arr.push(n);
        map.set(key, arr);
      }
      return map;
    }, [orgNodes]);

    const activeFolderId =
      scope === 'active' && selectedOrg !== 'all' && selectedOrg !== 'unassigned'
        ? selectedOrg
        : null;

    const activeFolder = activeFolderId ? (orgById.get(activeFolderId) ?? null) : null;

    const breadcrumbs = useMemo(
      () => (activeFolderId ? getOrgNodeAncestors(orgNodes, activeFolderId) : []),
      [orgNodes, activeFolderId],
    );

    const visibleFolders = useMemo(() => {
      if (scope !== 'active' || filterTab === 'starred' || selectedOrg === 'unassigned') {
        return [];
      }
      const base =
        selectedOrg === 'all'
          ? (childrenByParent.get(null) ?? [])
          : (childrenByParent.get(selectedOrg) ?? []);
      const q = searchQuery.trim().toLowerCase();
      if (!q) return base;
      return base.filter((f) => f.name.toLowerCase().includes(q));
    }, [scope, filterTab, selectedOrg, childrenByParent, searchQuery]);

    const sortedDocs = useMemo(() => {
      const copy = [...docs];
      if (sortBy === 'title') {
        copy.sort((a, b) => a.title.localeCompare(b.title, 'zh-CN'));
      } else if (sortBy === 'created') {
        copy.sort((a, b) => new Date(b.createdAt).getTime() - new Date(a.createdAt).getTime());
      } else if (sortBy === 'type') {
        copy.sort(
          (a, b) =>
            a.docType.localeCompare(b.docType) ||
            new Date(b.updatedAt).getTime() - new Date(a.updatedAt).getTime(),
        );
      } else {
        copy.sort((a, b) => new Date(b.updatedAt).getTime() - new Date(a.updatedAt).getTime());
      }
      return copy;
    }, [docs, sortBy]);

    // Quick-Access Recent Strip items (visible at Drive root when unfiltered)
    const showRecentStrip =
      scope === 'active' &&
      selectedOrg === 'all' &&
      filterTab === 'all' &&
      !searchQuery.trim() &&
      docs.length > 0;

    const quickAccessItems = useMemo(() => {
      if (!showRecentStrip) return { items: [] as Array<{ doc: DocListItem; label: string }>, fromHistory: false };
      if (recentDocs.length > 0) {
        return {
          items: recentDocs.slice(0, 4).map((entry) => ({
            doc: entry.doc,
            label: `访问于 ${formatRelativeTime(new Date(entry.openedAt).toISOString())}`,
          })),
          fromHistory: true,
        };
      }
      const topRecent = [...docs]
        .sort((a, b) => new Date(b.updatedAt).getTime() - new Date(a.updatedAt).getTime())
        .slice(0, 4);
      return {
        items: topRecent.map((d) => ({
          doc: d,
          label: `更新于 ${formatRelativeTime(d.updatedAt)}`,
        })),
        fromHistory: false,
      };
    }, [showRecentStrip, recentDocs, docs]);

    // Active filter count for instant clear-all chip
    const activeFilterCount =
      (searchQuery.trim() ? 1 : 0) +
      (scope === 'active' && filterTab !== 'all' ? 1 : 0) +
      (scope === 'active' && activeFolder && !includeSubtree ? 1 : 0);

    const handleClearAllFilters = useCallback(() => {
      onChangeSearchQuery('');
      if (scope === 'active') {
        onChangeFilterTab('all');
        if (activeFolder && !includeSubtree) onChangeIncludeSubtree(true);
      }
    }, [scope, activeFolder, includeSubtree, onChangeSearchQuery, onChangeFilterTab, onChangeIncludeSubtree]);

    // Current canvas permission assessment
    const currentTargetStatus = useMemo(() => {
      if (scope === 'trash') {
        return {
          canWrite: false,
          canCreateSubfolder: false,
          targetFolderId: null as string | null,
          targetName: '回收站',
          reason: '回收站为只读状态，请切换回正常空间后再新建或上传文件',
        };
      }
      if (activeFolder) {
        const writable = activeFolder.canWrite !== false && !activeFolder.isTraverseOnly;
        return {
          canWrite: writable,
          canCreateSubfolder: writable,
          targetFolderId: activeFolder.id,
          targetName: activeFolder.name,
          reason: activeFolder.isTraverseOnly
            ? `「${activeFolder.name}」仅路径可见，请进入下级有权限的目录`
            : `「${activeFolder.name}」为只读权限，禁止上传或写入文件`,
        };
      }
      const targetName = selectedOrg === 'unassigned' ? '未归类文件' : '未归类文件（根目录）';
      return {
        canWrite: canUploadUnassigned,
        canCreateSubfolder: selectedOrg === 'all' ? canCreateRootFolder : false,
        targetFolderId: null as string | null,
        targetName,
        reason:
          selectedOrg === 'unassigned'
            ? '当前身份对「未归类文件」为只读权限，禁止上传文件'
            : '当前身份无法在根目录直接上传，请先进入您有编辑权限的部门目录',
      };
    }, [scope, activeFolder, selectedOrg, canUploadUnassigned, canCreateRootFolder]);

    const evaluateDropTarget = useCallback(
      (targetNodeId: string | null): { allowed: boolean; name: string; reason: string } => {
        if (scope === 'trash') {
          return { allowed: false, name: '回收站', reason: '无法向回收站上传或移入文件' };
        }
        if (targetNodeId === null) {
          return {
            allowed: canUploadUnassigned,
            name: '未归类文件',
            reason: '当前身份对「未归类文件」为只读权限，禁止上传或移入文件',
          };
        }
        const node = orgById.get(targetNodeId);
        if (!node) {
          return { allowed: false, name: '目标目录', reason: '目标目录不存在或无权访问' };
        }
        const allowed = node.canWrite !== false && !node.isTraverseOnly;
        return {
          allowed,
          name: node.name,
          reason: node.isTraverseOnly
            ? `「${node.name}」仅路径可见，请拖入下级有写入权限的目录`
            : `「${node.name}」为只读权限，禁止写入文件`,
        };
      },
      [scope, canUploadUnassigned, orgById],
    );

    // ============================================================================
    // Non-Blocking 3-Way Concurrent Upload Queue Scheduler
    // ============================================================================
    const refreshTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
    const bgBatchToastRef = useRef<{
      count: number;
      lastTitle: string;
      folderName: string;
      timer: ReturnType<typeof setTimeout> | null;
    }>({ count: 0, lastTitle: '', folderName: '', timer: null });

    const scheduleRefreshAfterUpload = useCallback(() => {
      if (refreshTimerRef.current) clearTimeout(refreshTimerRef.current);
      refreshTimerRef.current = setTimeout(() => {
        refreshTimerRef.current = null;
        void onRefreshAll();
      }, 180);
    }, [onRefreshAll]);

    useEffect(() => {
      return () => {
        if (refreshTimerRef.current) clearTimeout(refreshTimerRef.current);
        if (rejectedTimerRef.current) clearTimeout(rejectedTimerRef.current);
        if (bgBatchToastRef.current.timer) clearTimeout(bgBatchToastRef.current.timer);
      };
    }, []);

    const notifyBackgroundUploadSuccess = useCallback(
      (title: string, folderName: string) => {
        const acc = bgBatchToastRef.current;
        acc.count += 1;
        acc.lastTitle = title;
        acc.folderName = folderName;
        if (acc.timer) clearTimeout(acc.timer);
        acc.timer = setTimeout(() => {
          const total = acc.count;
          const last = acc.lastTitle;
          const folder = acc.folderName;
          acc.count = 0;
          acc.timer = null;
          if (total === 1) {
            onNotify(`后台导入完成：「${last}」已保存至「${folder}」`, 'success');
          } else if (total > 1) {
            onNotify(`后台批量导入完成：共 ${total} 份文档已保存至「${folder}」等目录`, 'success');
          }
        }, 650);
      },
      [onNotify],
    );

    const pumpUploadQueue = useCallback(() => {
      while (activeUploadWorkersRef.current < UPLOAD_CONCURRENCY) {
        const nextTask = uploadTasksRef.current.find(
          (t) => t.status === 'queued' && t.file && !inFlightTaskIdsRef.current.has(t.id),
        );
        if (!nextTask || !nextTask.file) break;

        const fileToUpload = nextTask.file;
        inFlightTaskIdsRef.current.add(nextTask.id);
        activeUploadWorkersRef.current += 1;

        setUploadTasks((prev) =>
          prev.map((t) =>
            t.id === nextTask.id
              ? { ...t, status: 'uploading', progressPct: 2, message: '正在上传...' }
              : t,
          ),
        );

        void (async () => {
          try {
            const res = await api.importDocumentFile(
              currentUserIdRef.current,
              fileToUpload,
              {
                title: stripExtension(nextTask.fileName),
                docType: nextTask.docType ?? undefined,
                parentFolderId: nextTask.targetFolderId,
              },
              (pct, phase) => {
                setUploadTasks((prev) =>
                  prev.map((t) =>
                    t.id === nextTask.id && t.status === 'uploading'
                      ? {
                          ...t,
                          progressPct: pct,
                          message: phase === 'uploading' ? `上传中 ${pct}%` : '服务端解析中...',
                        }
                      : t,
                  ),
                );
              },
            );
            setUploadTasks((prev) =>
              prev.map((t) =>
                t.id === nextTask.id
                  ? {
                      ...t,
                      // Release File reference after successful upload so memory stays bounded
                      file: null,
                      status: 'success',
                      progressPct: 100,
                      message: res.importSummary || '导入成功',
                      warnings: res.importWarnings,
                      createdDocId: res.id,
                      createdTitle: res.title,
                    }
                  : t,
              ),
            );
            if (!isActiveViewRef.current) {
              notifyBackgroundUploadSuccess(res.title, nextTask.targetFolderName);
            }
            scheduleRefreshAfterUpload();
          } catch (err) {
            setUploadTasks((prev) =>
              prev.map((t) =>
                t.id === nextTask.id
                  ? {
                      ...t,
                      status: 'error',
                      progressPct: undefined,
                      message: (err as Error).message || '导入失败',
                    }
                  : t,
              ),
            );
          } finally {
            inFlightTaskIdsRef.current.delete(nextTask.id);
            activeUploadWorkersRef.current = Math.max(0, activeUploadWorkersRef.current - 1);
            pumpUploadQueue();
          }
        })();
      }
    }, [scheduleRefreshAfterUpload, notifyBackgroundUploadSuccess]);

    const enqueueFilesForUpload = useCallback(
      (files: FileList | File[], targetFolderId: string | null, targetFolderName: string) => {
        const list = Array.from(files);
        if (list.length === 0) return;

        const check = evaluateDropTarget(targetFolderId);
        if (!check.allowed) {
          onNotify(check.reason, 'warning');
          return;
        }

        const newTasks: DriveUploadTask[] = list.map((file, idx) => {
          const id = `upl_${Date.now()}_${idx}_${Math.random().toString(36).slice(2, 6)}`;
          const checked = validateUploadFile(file);
          if (!checked.ok) {
            return {
              id,
              file: null,
              fileName: file.name,
              fileSize: file.size,
              docType: null,
              targetFolderId,
              targetFolderName,
              status: 'error',
              message: checked.error,
            };
          }
          return {
            id,
            file,
            fileName: file.name,
            fileSize: file.size,
            docType: checked.docType,
            targetFolderId,
            targetFolderName,
            status: 'queued',
            message: '等待上传...',
          };
        });

        setUploadTrayCollapsed(false);
        setUploadTasks((prev) => {
          const combined = [...newTasks, ...prev];
          // Never drop queued/uploading tasks! Only trim completed/failed history beyond 40 total entries.
          const active = combined.filter((t) => t.status === 'queued' || t.status === 'uploading');
          const done = combined.filter((t) => t.status !== 'queued' && t.status !== 'uploading');
          const maxDone = Math.max(0, 40 - active.length);
          const merged = [...active, ...done.slice(0, maxDone)];
          uploadTasksRef.current = merged;
          return merged;
        });

        const validCount = newTasks.filter((t) => t.status === 'queued').length;
        if (validCount > 0) {
          onNotify(`已加入上传队列：${validCount} 份文件将导入至「${targetFolderName}」`, 'info');
        }
        queueMicrotask(() => pumpUploadQueue());
      },
      [evaluateDropTarget, onNotify, pumpUploadQueue],
    );

    const handleRetryUploadTask = (taskId: string) => {
      setUploadTasks((prev) => {
        const next = prev.map((t) =>
          t.id === taskId && t.docType && t.file
            ? { ...t, status: 'queued' as const, progressPct: undefined, message: '重新排队导入...' }
            : t,
        );
        uploadTasksRef.current = next;
        return next;
      });
      queueMicrotask(() => pumpUploadQueue());
    };

    const handleRetryAllFailed = () => {
      setUploadTasks((prev) => {
        const next = prev.map((t) =>
          t.status === 'error' && t.docType && t.file
            ? { ...t, status: 'queued' as const, progressPct: undefined, message: '重新排队导入...' }
            : t,
        );
        uploadTasksRef.current = next;
        return next;
      });
      queueMicrotask(() => pumpUploadQueue());
    };

    const handleDismissUploadTask = (taskId: string) => {
      setUploadTasks((prev) => {
        const next = prev.filter((t) => t.id !== taskId);
        uploadTasksRef.current = next;
        return next;
      });
    };

    const handleClearCompletedUploads = () => {
      setUploadTasks((prev) => {
        const next = prev.filter((t) => t.status !== 'success');
        uploadTasksRef.current = next;
        return next;
      });
    };

    // Imperative handle exposed to App.tsx (for UnifiedSidebar drops / Ctrl+Shift+F / Upload button)
    useImperativeHandle(
      ref,
      () => ({
        enqueueExternalFiles: enqueueFilesForUpload,
        focusSearch: () => {
          searchInputRef.current?.focus();
          searchInputRef.current?.select();
        },
        triggerFilePicker: (targetFolderId?: string | null) => {
          const resolvedId =
            targetFolderId !== undefined ? targetFolderId : currentTargetStatus.targetFolderId;
          const check = evaluateDropTarget(resolvedId);
          if (!check.allowed) {
            onNotify(check.reason, 'warning');
            return;
          }
          pendingUploadTargetRef.current = { folderId: resolvedId, folderName: check.name };
          uploadInputRef.current?.click();
        },
      }),
      [enqueueFilesForUpload, currentTargetStatus.targetFolderId, evaluateDropTarget, onNotify],
    );

    // ============================================================================
    // Unified Single-Source Drag-and-Drop Engine (Zero Overlay Strobe Flicker)
    // ============================================================================
    const updateDragCursorPosition = useCallback((clientX: number, clientY: number) => {
      cursorPosRef.current.x = clientX;
      cursorPosRef.current.y = clientY;
      if (cursorPosRef.current.rafId !== null) return;
      cursorPosRef.current.rafId = window.requestAnimationFrame(() => {
        cursorPosRef.current.rafId = null;
        const el = cursorPillRef.current;
        if (!el) return;
        const pillW = el.offsetWidth || 220;
        const pillH = el.offsetHeight || 36;
        const x =
          cursorPosRef.current.x + pillW + 20 > window.innerWidth
            ? Math.max(12, cursorPosRef.current.x - pillW - 14)
            : cursorPosRef.current.x + 16;
        const y =
          cursorPosRef.current.y + pillH + 24 > window.innerHeight
            ? Math.max(12, cursorPosRef.current.y - pillH - 12)
            : cursorPosRef.current.y + 18;
        el.style.transform = `translate3d(${x}px, ${y}px, 0)`;
      });
    }, []);

    const clearDragState = useCallback(() => {
      draggingDocsRef.current = [];
      setHoveredDropTarget(null);
      setDragGhostInfo(null);
      onDraggingDocsChange(null);
      if (cursorPosRef.current.rafId !== null) {
        window.cancelAnimationFrame(cursorPosRef.current.rafId);
        cursorPosRef.current.rafId = null;
      }
    }, [onDraggingDocsChange]);

    // Global leak-proof cleanup when drag exits browser window or ends anywhere
    useEffect(() => {
      const onGlobalEnd = () => clearDragState();
      const onDocLeave = (e: DragEvent) => {
        if (e.relatedTarget === null) {
          setHoveredDropTarget(null);
        }
      };
      window.addEventListener('dragend', onGlobalEnd);
      window.addEventListener('blur', onGlobalEnd);
      document.addEventListener('dragleave', onDocLeave);
      return () => {
        window.removeEventListener('dragend', onGlobalEnd);
        window.removeEventListener('blur', onGlobalEnd);
        document.removeEventListener('dragleave', onDocLeave);
      };
    }, [clearDragState]);

    const classifyDragPayload = (
      e: React.DragEvent,
    ): { kind: DragPayloadKind; itemCount: number } | null => {
      if (draggingDocsRef.current.length > 0) {
        return { kind: 'internal-docs', itemCount: draggingDocsRef.current.length };
      }
      const types = Array.from(e.dataTransfer.types);
      if (
        types.includes('application/x-office-doc-ids') ||
        types.includes('application/x-office-doc-id')
      ) {
        return { kind: 'internal-docs', itemCount: 1 };
      }
      if (types.includes('Files')) {
        const count = e.dataTransfer.items?.length || 1;
        return { kind: 'external-files', itemCount: count };
      }
      return null;
    };

    const triggerRejectedShake = (key: string) => {
      setRejectedDropKey(key);
      if (rejectedTimerRef.current) clearTimeout(rejectedTimerRef.current);
      rejectedTimerRef.current = setTimeout(() => {
        setRejectedDropKey(null);
      }, 400);
    };

    const buildHoveredTarget = (
      kind: DropTargetKind,
      key: string,
      targetNodeId: string | null,
      payload: { kind: DragPayloadKind; itemCount: number },
    ): HoveredDropTarget => {
      const check = evaluateDropTarget(targetNodeId);
      if (
        payload.kind === 'internal-docs' &&
        draggingDocsRef.current.length > 0 &&
        draggingDocsRef.current.every((d) => (d.parentFolderId ?? null) === targetNodeId)
      ) {
        return {
          kind,
          key,
          targetNodeId,
          targetName: check.name,
          state: 'same-folder',
          payloadKind: payload.kind,
          itemCount: payload.itemCount,
        };
      }
      return {
        kind,
        key,
        targetNodeId,
        targetName: check.name,
        state: check.allowed ? 'allowed' : 'forbidden',
        reason: check.allowed ? undefined : check.reason,
        payloadKind: payload.kind,
        itemCount: payload.itemCount,
      };
    };

    const handleCanvasDragEnter = (e: React.DragEvent) => {
      const payload = classifyDragPayload(e);
      if (!payload || payload.kind !== 'external-files') return;
      e.preventDefault();
      // Never override an active specific folder-card or breadcrumb target
      setHoveredDropTarget((prev) => {
        if (prev && prev.kind !== 'canvas') return prev;
        return {
          kind: 'canvas',
          key: 'canvas',
          targetNodeId: currentTargetStatus.targetFolderId,
          targetName: currentTargetStatus.targetName,
          state: currentTargetStatus.canWrite ? 'allowed' : 'forbidden',
          reason: currentTargetStatus.canWrite ? undefined : currentTargetStatus.reason,
          payloadKind: 'external-files',
          itemCount: payload.itemCount,
        };
      });
    };

    const handleCanvasDragOver = (e: React.DragEvent) => {
      const payload = classifyDragPayload(e);
      if (!payload || payload.kind !== 'external-files') return;
      e.preventDefault();
      e.dataTransfer.dropEffect = currentTargetStatus.canWrite ? 'copy' : 'none';
      setHoveredDropTarget((prev) => {
        if (prev && prev.kind !== 'canvas') return prev;
        if (
          prev?.kind === 'canvas' &&
          prev.targetNodeId === currentTargetStatus.targetFolderId &&
          prev.state === (currentTargetStatus.canWrite ? 'allowed' : 'forbidden')
        ) {
          return prev;
        }
        return {
          kind: 'canvas',
          key: 'canvas',
          targetNodeId: currentTargetStatus.targetFolderId,
          targetName: currentTargetStatus.targetName,
          state: currentTargetStatus.canWrite ? 'allowed' : 'forbidden',
          reason: currentTargetStatus.canWrite ? undefined : currentTargetStatus.reason,
          payloadKind: 'external-files',
          itemCount: payload.itemCount,
        };
      });
    };

    const handleCanvasDragLeave = (e: React.DragEvent) => {
      if (e.relatedTarget instanceof Node && e.currentTarget.contains(e.relatedTarget)) {
        return;
      }
      setHoveredDropTarget((prev) => (prev?.kind === 'canvas' ? null : prev));
    };

    const handleCanvasDrop = (e: React.DragEvent) => {
      const payload = classifyDragPayload(e);
      setHoveredDropTarget(null);
      if (!payload || payload.kind !== 'external-files') return;
      e.preventDefault();
      if (!currentTargetStatus.canWrite) {
        onNotify(currentTargetStatus.reason, 'warning');
        return;
      }
      if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
        enqueueFilesForUpload(
          e.dataTransfer.files,
          currentTargetStatus.targetFolderId,
          currentTargetStatus.targetName,
        );
      }
    };

    const handleTargetDragEnter = (
      e: React.DragEvent,
      kind: Exclude<DropTargetKind, 'canvas'>,
      key: string,
      targetNodeId: string | null,
    ) => {
      const payload = classifyDragPayload(e);
      if (!payload) return;
      e.preventDefault();
      e.stopPropagation(); // CRITICAL: prevents bubbling to <main> canvas overlay!
      updateDragCursorPosition(e.clientX, e.clientY);
      setHoveredDropTarget(buildHoveredTarget(kind, key, targetNodeId, payload));
    };

    const handleTargetDragOver = (
      e: React.DragEvent,
      kind: Exclude<DropTargetKind, 'canvas'>,
      key: string,
      targetNodeId: string | null,
    ) => {
      const payload = classifyDragPayload(e);
      if (!payload) return;
      e.preventDefault();
      e.stopPropagation();
      updateDragCursorPosition(e.clientX, e.clientY);
      const next = buildHoveredTarget(kind, key, targetNodeId, payload);
      e.dataTransfer.dropEffect =
        next.state === 'allowed' ? (payload.kind === 'external-files' ? 'copy' : 'move') : 'none';
      setHoveredDropTarget((prev) =>
        prev?.key === next.key &&
        prev.state === next.state &&
        prev.payloadKind === next.payloadKind &&
        prev.itemCount === next.itemCount
          ? prev
          : next,
      );
    };

    const handleTargetDragLeave = (e: React.DragEvent, key: string) => {
      // Ignore pointer entering nested icons/labels inside the same card or breadcrumb
      if (e.relatedTarget instanceof Node && e.currentTarget.contains(e.relatedTarget)) {
        return;
      }
      setHoveredDropTarget((prev) => (prev?.key === key ? null : prev));
    };

    const handleTargetDrop = (
      e: React.DragEvent,
      key: string,
      targetNodeId: string | null,
      targetName: string,
    ) => {
      e.preventDefault();
      e.stopPropagation();

      const check = evaluateDropTarget(targetNodeId);
      const activeDragging = draggingDocsRef.current;

      // Check internal docs payload (multi-doc or single-doc)
      let docIds: string[] = [];
      if (activeDragging.length > 0) {
        docIds = activeDragging.map((d) => d.id);
      } else {
        const rawIds = e.dataTransfer.getData('application/x-office-doc-ids');
        if (rawIds) {
          try {
            const parsed = JSON.parse(rawIds);
            if (Array.isArray(parsed)) docIds = parsed.filter((x): x is string => typeof x === 'string');
          } catch {
            // ignore
          }
        }
        if (docIds.length === 0) {
          const single = e.dataTransfer.getData('application/x-office-doc-id');
          if (single) docIds = [single];
        }
      }

      if (docIds.length > 0) {
        const alreadyInTarget =
          activeDragging.length > 0 &&
          activeDragging.every((d) => (d.parentFolderId ?? null) === targetNodeId);
        clearDragState();
        if (alreadyInTarget) {
          onNotify(`所选文档已在「${targetName}」中`, 'info');
          return;
        }
        if (!check.allowed) {
          triggerRejectedShake(key);
          onNotify(`「${targetName}」为只读权限，无法将文档移入该目录`, 'warning');
          return;
        }
        void onDropDocsToOrg(docIds, targetNodeId);
        return;
      }

      setHoveredDropTarget(null);
      if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
        if (!check.allowed) {
          triggerRejectedShake(key);
          onNotify(check.reason, 'warning');
          return;
        }
        enqueueFilesForUpload(e.dataTransfer.files, targetNodeId, targetName);
      }
    };

    // Multi-doc drag start with crisp compact ghost
    const handleDocDragStart = (e: React.DragEvent, doc: DocListItem) => {
      const canEditDoc = doc.role === 'owner' || doc.role === 'editor';
      if (scope !== 'active' || !canEditDoc) {
        e.preventDefault();
        return;
      }
      const draggedList =
        checkedDocIds.has(doc.id) && checkedDocIds.size > 1
          ? sortedDocs.filter(
              (d) => checkedDocIds.has(d.id) && (d.role === 'owner' || d.role === 'editor'),
            )
          : [doc];
      const ids = draggedList.map((d) => d.id);
      draggingDocsRef.current = draggedList;
      onDraggingDocsChange(ids);
      setDragGhostInfo({
        label: draggedList.length > 1 ? `移动 ${draggedList.length} 份文档` : doc.title,
        count: draggedList.length,
        docType: doc.docType,
      });
      e.dataTransfer.setData('application/x-office-doc-ids', JSON.stringify(ids));
      e.dataTransfer.setData('application/x-office-doc-id', ids[0]);
      e.dataTransfer.effectAllowed = 'move';
      if (dragGhostRef.current) {
        dragGhostRef.current.textContent =
          draggedList.length > 1 ? `移动 ${draggedList.length} 份文档` : doc.title;
        e.dataTransfer.setDragImage(dragGhostRef.current, 16, 16);
      }
    };

    const handleDocDragEnd = () => {
      clearDragState();
    };

    // ============================================================================
    // Inline Rename, Selection & Click Semantics
    // ============================================================================
    const commitFolderRename = async (folder: OrgNodeDto) => {
      const trimmed = folderRenameDraft.trim();
      setRenamingFolderId(null);
      if (!trimmed || trimmed === folder.name) return;
      await onRenameOrgNode(folder, trimmed);
    };

    const commitDocRename = async (doc: DocListItem) => {
      const trimmed = docRenameDraft.trim();
      setRenamingDocId(null);
      if (!trimmed || trimmed === doc.title) return;
      await onRenameDoc(doc.id, trimmed);
    };

    const toggleDocChecked = useCallback((docId: string) => {
      setCheckedDocIds((prev) => {
        const next = new Set(prev);
        if (next.has(docId)) next.delete(docId);
        else next.add(docId);
        return next;
      });
    }, []);

    const editableDocs = useMemo(
      () => sortedDocs.filter((d) => d.role === 'owner' || d.role === 'editor'),
      [sortedDocs],
    );

    const selectedDocsList = useMemo(
      () => sortedDocs.filter((d) => checkedDocIds.has(d.id)),
      [sortedDocs, checkedDocIds],
    );

    const allEditableChecked =
      editableDocs.length > 0 && checkedDocIds.size === editableDocs.length;

    const handleToggleSelectAllEditable = useCallback(() => {
      if (allEditableChecked) {
        setCheckedDocIds(new Set());
      } else {
        setCheckedDocIds(new Set(editableDocs.map((d) => d.id)));
      }
    }, [allEditableChecked, editableDocs]);

    const handleDocClick = (e: React.MouseEvent, doc: DocListItem, idx: number) => {
      if (renamingDocId === doc.id) return;
      const canEditDoc = doc.role === 'owner' || doc.role === 'editor';
      setFocusedItem({ kind: 'doc', id: doc.id });
      if (inspectorOpen) {
        setInspectedRef({ kind: 'doc', id: doc.id });
      }

      if (scope === 'active' && e.shiftKey && lastAnchorDocIndexRef.current !== null) {
        e.preventDefault();
        const start = Math.min(lastAnchorDocIndexRef.current, idx);
        const end = Math.max(lastAnchorDocIndexRef.current, idx);
        setCheckedDocIds((prev) => {
          const next = new Set(prev);
          for (let i = start; i <= end; i++) {
            const d = sortedDocs[i];
            if (d && (d.role === 'owner' || d.role === 'editor')) {
              next.add(d.id);
            }
          }
          return next;
        });
        return;
      }

      if (scope === 'active' && (e.ctrlKey || e.metaKey || checkedDocIds.size > 0)) {
        if (!canEditDoc) return;
        e.preventDefault();
        lastAnchorDocIndexRef.current = idx;
        toggleDocChecked(doc.id);
        return;
      }

      lastAnchorDocIndexRef.current = idx;
      if (scope === 'active') {
        onOpenDoc(doc.id);
      }
    };

    // Resolved Quick Inspector Target (follows explicit inspect click, focused item, or active folder)
    const resolvedInspectorTarget = useMemo<DriveInspectorTarget | null>(() => {
      if (!inspectorOpen) return null;
      const refItem = inspectedRef ?? focusedItem;
      if (refItem?.kind === 'doc') {
        const doc = docs.find((d) => d.id === refItem.id);
        if (doc) return { kind: 'doc', doc };
      }
      if (refItem?.kind === 'folder') {
        const folder = orgById.get(refItem.id);
        if (folder) {
          return {
            kind: 'folder',
            folder,
            subFolderCount: (childrenByParent.get(folder.id) ?? []).length,
          };
        }
      }
      if (activeFolder) {
        return {
          kind: 'folder',
          folder: activeFolder,
          subFolderCount: (childrenByParent.get(activeFolder.id) ?? []).length,
        };
      }
      return null;
    }, [inspectorOpen, inspectedRef, focusedItem, docs, orgById, childrenByParent, activeFolder]);

    const handleInspectFolder = (folder: OrgNodeDto) => {
      setInspectedRef({ kind: 'folder', id: folder.id });
      setFocusedItem({ kind: 'folder', id: folder.id });
      setInspectorOpen(true);
    };

    const handleInspectDoc = (doc: DocListItem) => {
      setInspectedRef({ kind: 'doc', id: doc.id });
      setFocusedItem({ kind: 'doc', id: doc.id });
      setInspectorOpen(true);
    };

    // ============================================================================
    // 2D Spatial Keyboard Navigation Engine inside File Drive
    // ============================================================================
    useEffect(() => {
      if (!isActiveView) return;

      const onKeyDown = (e: KeyboardEvent) => {
        if (e.isComposing || e.keyCode === 229) return;
        // Skip if a modal dialog is open on top of the app
        if (document.querySelector('.modal-backdrop, .command-palette-backdrop')) return;

        // Crumb dropdown keyboard navigation
        if (openCrumbMenu) {
          const total = openCrumbMenu.items.length + (openCrumbMenu.includeUnassigned ? 1 : 0);
          if (e.key === 'Escape') {
            e.preventDefault();
            setOpenCrumbMenu(null);
            return;
          }
          if (e.key === 'ArrowDown' && total > 0) {
            e.preventDefault();
            setCrumbHighlightIdx((i) => (i + 1) % total);
            return;
          }
          if (e.key === 'ArrowUp' && total > 0) {
            e.preventDefault();
            setCrumbHighlightIdx((i) => (i - 1 + total) % total);
            return;
          }
          if (e.key === 'Enter' && total > 0) {
            e.preventDefault();
            if (crumbHighlightIdx < openCrumbMenu.items.length) {
              const target = openCrumbMenu.items[crumbHighlightIdx];
              onChangeScope('active');
              onSelectOrg(target.id);
            } else if (openCrumbMenu.includeUnassigned) {
              onChangeScope('active');
              onSelectOrg('unassigned');
            }
            setOpenCrumbMenu(null);
            return;
          }
          return;
        }

        // Layered Escape handling
        if (e.key === 'Escape') {
          if (contextMenu) {
            setContextMenu(null);
            return;
          }
          if (newDocMenuOpen) {
            setNewDocMenuOpen(false);
            return;
          }
          if (renamingFolderId || renamingDocId) {
            setRenamingFolderId(null);
            setRenamingDocId(null);
            return;
          }
          if (document.activeElement === searchInputRef.current) {
            if (searchQuery) {
              onChangeSearchQuery('');
            } else {
              searchInputRef.current?.blur();
            }
            return;
          }
          if (checkedDocIds.size > 0) {
            setCheckedDocIds(new Set());
            return;
          }
          if (inspectorOpen) {
            setInspectorOpen(false);
            return;
          }
          if (focusedItem) {
            setFocusedItem(null);
          }
          return;
        }

        // Skip navigation hotkeys while typing or renaming
        if (
          renamingFolderId ||
          renamingDocId ||
          contextMenu ||
          newDocMenuOpen ||
          isEditableElement(document.activeElement)
        ) {
          return;
        }

        const mod = e.ctrlKey || e.metaKey;

        // `/` -> focus Drive filter search
        if (!mod && !e.altKey && e.key === '/') {
          e.preventDefault();
          searchInputRef.current?.focus();
          searchInputRef.current?.select();
          return;
        }

        // `i` or `Ctrl/Cmd+I` -> toggle Quick Inspector Drawer
        if (!e.altKey && !e.shiftKey && e.key.toLowerCase() === 'i') {
          e.preventDefault();
          setInspectorOpen((v) => !v);
          return;
        }

        // `Ctrl/Cmd+A` -> select all editable docs
        if (mod && !e.altKey && !e.shiftKey && e.key.toLowerCase() === 'a') {
          if (scope === 'active' && editableDocs.length > 0) {
            e.preventDefault();
            setCheckedDocIds(new Set(editableDocs.map((d) => d.id)));
          }
          return;
        }

        // `Backspace` -> step up to parent folder and restore focus onto exited folder
        if (!mod && !e.altKey && e.key === 'Backspace') {
          if (scope === 'trash') {
            e.preventDefault();
            onChangeScope('active');
            onSelectOrg('all');
            return;
          }
          if (activeFolder) {
            e.preventDefault();
            const exitedId = activeFolder.id;
            const parentSel: OrgSelection = activeFolder.parentId ?? 'all';
            onSelectOrg(parentSel);
            setFocusedItem({ kind: 'folder', id: exitedId });
            return;
          }
          if (selectedOrg === 'unassigned' || filterTab === 'starred') {
            e.preventDefault();
            onChangeFilterTab('all');
            onSelectOrg('all');
          }
          return;
        }

        // Build unified items index for 2D navigation
        const fCount = visibleFolders.length;
        const dCount = sortedDocs.length;
        if (fCount === 0 && dCount === 0) return;

        const focusTarget = (next: { kind: 'folder' | 'doc'; id: string }) => {
          setFocusedItem(next);
          if (inspectorOpen) setInspectedRef(next);
          window.requestAnimationFrame(() => {
            const el = canvasRef.current?.querySelector('[data-kbd-focused="true"]');
            el?.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
          });
        };

        if (e.key === 'Enter' && focusedItem) {
          e.preventDefault();
          if (focusedItem.kind === 'folder') {
            onChangeScope('active');
            onSelectOrg(focusedItem.id);
          } else if (scope === 'active') {
            onOpenDoc(focusedItem.id);
          }
          return;
        }

        if (e.key === ' ' && focusedItem?.kind === 'doc' && scope === 'active') {
          const doc = sortedDocs.find((d) => d.id === focusedItem.id);
          if (doc && (doc.role === 'owner' || doc.role === 'editor')) {
            e.preventDefault();
            toggleDocChecked(doc.id);
          }
          return;
        }

        if (e.key === 'F2' && focusedItem && scope === 'active') {
          if (focusedItem.kind === 'folder') {
            const folder = visibleFolders.find((f) => f.id === focusedItem.id);
            if (folder && folder.canManage === true && !folder.isTraverseOnly) {
              e.preventDefault();
              setRenamingFolderId(folder.id);
              setFolderRenameDraft(folder.name);
            }
          } else {
            const doc = sortedDocs.find((d) => d.id === focusedItem.id);
            if (doc && (doc.role === 'owner' || doc.role === 'editor')) {
              e.preventDefault();
              setRenamingDocId(doc.id);
              setDocRenameDraft(doc.title);
            }
          }
          return;
        }

        if (
          !mod &&
          !e.altKey &&
          (e.key === 'ArrowRight' ||
            e.key === 'ArrowLeft' ||
            e.key === 'ArrowDown' ||
            e.key === 'ArrowUp')
        ) {
          e.preventDefault();
          const folderCols = getGridColumnCount(foldersGridRef.current);
          const fileCols = layoutMode === 'grid' ? getGridColumnCount(filesGridRef.current) : 1;

          // If nothing focused yet, focus first item
          if (!focusedItem) {
            if (fCount > 0) focusTarget({ kind: 'folder', id: visibleFolders[0].id });
            else if (dCount > 0) focusTarget({ kind: 'doc', id: sortedDocs[0].id });
            return;
          }

          if (focusedItem.kind === 'folder') {
            const idx = visibleFolders.findIndex((f) => f.id === focusedItem.id);
            if (idx < 0) {
              if (fCount > 0) focusTarget({ kind: 'folder', id: visibleFolders[0].id });
              else if (dCount > 0) focusTarget({ kind: 'doc', id: sortedDocs[0].id });
              return;
            }
            if (e.key === 'ArrowRight') {
              if (idx + 1 < fCount) focusTarget({ kind: 'folder', id: visibleFolders[idx + 1].id });
              else if (dCount > 0) focusTarget({ kind: 'doc', id: sortedDocs[0].id });
            } else if (e.key === 'ArrowLeft') {
              if (idx > 0) focusTarget({ kind: 'folder', id: visibleFolders[idx - 1].id });
            } else if (e.key === 'ArrowDown') {
              if (idx + folderCols < fCount) {
                focusTarget({ kind: 'folder', id: visibleFolders[idx + folderCols].id });
              } else if (dCount > 0) {
                const col = idx % folderCols;
                const docIdx = layoutMode === 'grid' ? Math.min(col, dCount - 1) : 0;
                focusTarget({ kind: 'doc', id: sortedDocs[docIdx].id });
              }
            } else if (e.key === 'ArrowUp') {
              if (idx - folderCols >= 0) {
                focusTarget({ kind: 'folder', id: visibleFolders[idx - folderCols].id });
              }
            }
            return;
          }

          // Currently focused on a doc
          const idx = sortedDocs.findIndex((d) => d.id === focusedItem.id);
          if (idx < 0) {
            if (dCount > 0) focusTarget({ kind: 'doc', id: sortedDocs[0].id });
            else if (fCount > 0) focusTarget({ kind: 'folder', id: visibleFolders[0].id });
            return;
          }
          if (e.key === 'ArrowRight') {
            if (idx + 1 < dCount) focusTarget({ kind: 'doc', id: sortedDocs[idx + 1].id });
          } else if (e.key === 'ArrowLeft') {
            if (idx > 0) focusTarget({ kind: 'doc', id: sortedDocs[idx - 1].id });
            else if (fCount > 0) focusTarget({ kind: 'folder', id: visibleFolders[fCount - 1].id });
          } else if (e.key === 'ArrowDown') {
            if (idx + fileCols < dCount) {
              focusTarget({ kind: 'doc', id: sortedDocs[idx + fileCols].id });
            }
          } else if (e.key === 'ArrowUp') {
            if (idx - fileCols >= 0) {
              focusTarget({ kind: 'doc', id: sortedDocs[idx - fileCols].id });
            } else if (fCount > 0) {
              const col = layoutMode === 'grid' ? idx % fileCols : 0;
              const lastRowStart = Math.floor((fCount - 1) / folderCols) * folderCols;
              const folderIdx = Math.min(lastRowStart + col, fCount - 1);
              focusTarget({ kind: 'folder', id: visibleFolders[folderIdx].id });
            }
          }
        }
      };

      window.addEventListener('keydown', onKeyDown);
      return () => window.removeEventListener('keydown', onKeyDown);
    }, [
      isActiveView,
      openCrumbMenu,
      crumbHighlightIdx,
      contextMenu,
      newDocMenuOpen,
      renamingFolderId,
      renamingDocId,
      searchQuery,
      checkedDocIds,
      inspectorOpen,
      focusedItem,
      scope,
      activeFolder,
      selectedOrg,
      filterTab,
      visibleFolders,
      sortedDocs,
      editableDocs,
      layoutMode,
      onChangeScope,
      onSelectOrg,
      onChangeFilterTab,
      onChangeSearchQuery,
      onOpenDoc,
      toggleDocChecked,
    ]);

    // ============================================================================
    // Context Menu Builders
    // ============================================================================
    const openFolderContextMenu = (e: React.MouseEvent, folder: OrgNodeDto) => {
      e.preventDefault();
      e.stopPropagation();
      const writable = folder.canWrite !== false && !folder.isTraverseOnly;
      const manageable = folder.canManage === true && !folder.isTraverseOnly;
      const items: ContextMenuItem[] = [
        {
          id: 'folder-open',
          label: `进入「${folder.name}」`,
          icon: <FolderOpen size={14} />,
          onClick: () => {
            onChangeScope('active');
            onSelectOrg(folder.id);
          },
        },
        {
          id: 'folder-inspect',
          label: '查看详情与成员权限',
          icon: <Info size={14} />,
          onClick: () => handleInspectFolder(folder),
        },
        ...(!folder.isTraverseOnly
          ? [
              {
                id: 'folder-acl',
                label: manageable ? '目录权限管理...' : '查看目录权限',
                icon: <Shield size={14} />,
                onClick: () => onManageFolderAcl(folder),
              },
            ]
          : []),
        ...(writable
          ? [
              {
                id: 'folder-new-doc',
                label: '在此新建文档',
                icon: <Plus size={14} />,
                dividerBefore: true,
                onClick: () => onCreateDoc('doc', folder.id),
              },
              {
                id: 'folder-new-sub',
                label: '新建下级小组 / 目录',
                icon: <FolderPlus size={14} />,
                onClick: () => onCreateOrgNode(folder),
              },
            ]
          : []),
        ...(manageable
          ? [
              {
                id: 'folder-rename',
                label: '重命名目录',
                icon: <Pencil size={14} />,
                dividerBefore: true,
                onClick: () => {
                  setRenamingFolderId(folder.id);
                  setFolderRenameDraft(folder.name);
                },
              },
              {
                id: 'folder-delete',
                label: '删除目录（文档自动保留）',
                icon: <Trash2 size={14} />,
                danger: true,
                onClick: () => onDeleteOrgNode(folder),
              },
            ]
          : []),
      ];
      setContextMenu({ x: e.clientX, y: e.clientY, items });
    };

    const openDocContextMenu = (e: React.MouseEvent, doc: DocListItem) => {
      e.preventDefault();
      e.stopPropagation();
      const canEditDoc = doc.role === 'owner' || doc.role === 'editor';
      if (scope === 'trash') {
        const items: ContextMenuItem[] = [
          ...(canEditDoc
            ? [
                {
                  id: 'trash-recover',
                  label: '恢复文档',
                  icon: <RotateCcw size={14} />,
                  onClick: () => void onRecoverDoc(doc),
                },
              ]
            : []),
          ...(doc.role === 'owner'
            ? [
                {
                  id: 'trash-perm-del',
                  label: '彻底删除（不可恢复）',
                  icon: <Trash2 size={14} />,
                  danger: true,
                  onClick: () => onPermanentDeleteDoc(doc),
                },
              ]
            : []),
        ];
        if (items.length > 0) setContextMenu({ x: e.clientX, y: e.clientY, items });
        return;
      }

      const items: ContextMenuItem[] = [
        {
          id: 'doc-open',
          label: '打开协作编辑',
          icon: <ExternalLink size={14} />,
          onClick: () => onOpenDoc(doc.id),
        },
        {
          id: 'doc-inspect',
          label: '右侧快速预览',
          icon: <Info size={14} />,
          onClick: () => handleInspectDoc(doc),
        },
        {
          id: 'doc-link',
          label: '复制协作链接',
          icon: <Link2 size={14} />,
          onClick: () => onCopyShareLink(doc.id, doc.title),
        },
        {
          id: 'doc-acl',
          label: doc.role === 'owner' ? '文档权限管理...' : '查看文档权限',
          icon: <Shield size={14} />,
          onClick: () => onManageDocAcl(doc),
        },
        ...(canEditDoc
          ? [
              {
                id: 'doc-move',
                label: '移动到其他目录...',
                icon: <FolderInput size={14} />,
                dividerBefore: true,
                onClick: () => onRequestMoveDocs([doc]),
              },
              {
                id: 'doc-star',
                label: doc.isStarred ? '取消星标收藏' : '添加星标收藏',
                icon: <Star size={14} />,
                onClick: () => void onToggleStarDoc(doc),
              },
              {
                id: 'doc-rename',
                label: '重命名',
                icon: <Pencil size={14} />,
                onClick: () => {
                  setRenamingDocId(doc.id);
                  setDocRenameDraft(doc.title);
                },
              },
            ]
          : []),
        {
          id: 'doc-dup',
          label: '复制副本',
          icon: <Copy size={14} />,
          onClick: () => void onDuplicateDoc(doc),
        },
        ...(canEditDoc
          ? [
              {
                id: 'doc-del',
                label: '移入回收站',
                icon: <Trash2 size={14} />,
                danger: true,
                dividerBefore: true,
                onClick: () => onDeleteDoc(doc),
              },
            ]
          : []),
      ];
      setContextMenu({ x: e.clientX, y: e.clientY, items });
    };

    // ============================================================================
    // Upload Summary Metrics
    // ============================================================================
    const uploadStats = useMemo(() => {
      const total = uploadTasks.length;
      const uploading = uploadTasks.filter((t) => t.status === 'uploading').length;
      const queued = uploadTasks.filter((t) => t.status === 'queued').length;
      const success = uploadTasks.filter((t) => t.status === 'success').length;
      const error = uploadTasks.filter((t) => t.status === 'error').length;
      const retryableErrors = uploadTasks.filter((t) => t.status === 'error' && t.docType).length;
      const finished = success + error;
      const active = uploading + queued;
      // Weighted progress so large single-file uploads feel alive instead of sitting at 0%
      const pct =
        total > 0
          ? Math.min(100, Math.round(((finished + uploading * 0.42) / total) * 100))
          : 0;
      return { total, uploading, queued, success, error, retryableErrors, finished, active, pct };
    }, [uploadTasks]);

    // Header Title & Permission Descriptor
    const headerDescriptor = useMemo(() => {
      if (scope === 'trash') {
        return {
          title: '回收站',
          meta: `${sortedDocs.length} 份已删除文档`,
          roleDot: null as string | null,
          roleText: null as string | null,
          readonlyHint: false,
        };
      }
      if (filterTab === 'starred' && selectedOrg === 'all') {
        return {
          title: '星标收藏',
          meta: `${sortedDocs.length} 份常用文档`,
          roleDot: null as string | null,
          roleText: null as string | null,
          readonlyHint: false,
        };
      }
      if (selectedOrg === 'unassigned') {
        return {
          title: '未归类文件',
          meta: `${sortedDocs.length} 份文档`,
          roleDot: canUploadUnassigned ? 'editor' : 'viewer',
          roleText: canUploadUnassigned ? '可上传归档' : '仅查看',
          readonlyHint: !canUploadUnassigned,
        };
      }
      if (activeFolder) {
        const writable = activeFolder.canWrite !== false && !activeFolder.isTraverseOnly;
        const roleKey = activeFolder.isTraverseOnly
          ? 'traverse'
          : (activeFolder.myRole ?? (writable ? 'editor' : 'viewer'));
        const roleText = activeFolder.isTraverseOnly
          ? '路径导航'
          : activeFolder.myRole
            ? ROLE_LABELS[activeFolder.myRole]
            : writable
              ? '可写入'
              : '仅查看';
        const subCount = (childrenByParent.get(activeFolder.id) ?? []).length;
        const parts: string[] = [ORG_NODE_TYPE_LABELS[activeFolder.nodeType]];
        if (subCount > 0) parts.push(`${subCount} 子目录`);
        parts.push(`${sortedDocs.length} 份文档`);
        return {
          title: activeFolder.name,
          meta: parts.join(' · '),
          roleDot: roleKey,
          roleText,
          readonlyHint: !writable,
        };
      }
      return {
        title: '全部空间',
        meta: `${visibleFolders.length} 个顶级部门 · ${allOrgDocCount} 份文档`,
        roleDot: canUploadUnassigned ? 'editor' : 'viewer',
        roleText: canUploadUnassigned ? '组织空间 · 可拖拽导入' : '请进入有写权限的部门上传',
        readonlyHint: !canUploadUnassigned,
      };
    }, [
      scope,
      filterTab,
      selectedOrg,
      activeFolder,
      canUploadUnassigned,
      childrenByParent,
      visibleFolders.length,
      allOrgDocCount,
      sortedDocs.length,
    ]);

    const openCrumbDropdown = (
      key: string,
      items: OrgNodeDto[],
      activeChildId: string | 'unassigned' | null,
      includeUnassigned = false,
    ) => {
      if (openCrumbMenu?.key === key) {
        setOpenCrumbMenu(null);
        return;
      }
      setCrumbHighlightIdx(0);
      setOpenCrumbMenu({ key, items, activeChildId, includeUnassigned });
    };

    const renderCrumbDropdown = (menuKey: string) => {
      if (!openCrumbMenu || openCrumbMenu.key !== menuKey) return null;
      return (
        <div className="drive-crumb-menu" role="menu">
          {openCrumbMenu.items.map((node, idx) => {
            const isCurrent = openCrumbMenu.activeChildId === node.id;
            const writable = node.canWrite !== false && !node.isTraverseOnly;
            return (
              <button
                key={node.id}
                type="button"
                role="menuitem"
                className={`drive-crumb-menu-item ${isCurrent ? 'is-current' : ''} ${crumbHighlightIdx === idx ? 'is-highlighted' : ''}`}
                onMouseEnter={() => setCrumbHighlightIdx(idx)}
                onClick={() => {
                  onChangeScope('active');
                  onSelectOrg(node.id);
                  setOpenCrumbMenu(null);
                }}
              >
                {renderOrgIcon(node.nodeType, 14)}
                <span className="drive-crumb-menu-name">{node.name}</span>
                {!writable && <Lock size={11} className="drive-crumb-menu-lock" />}
                <span className="drive-crumb-menu-count">{node.totalDocCount}</span>
                {isCurrent && <Check size={13} className="drive-crumb-menu-check" />}
              </button>
            );
          })}
          {openCrumbMenu.includeUnassigned && (
            <>
              {openCrumbMenu.items.length > 0 && <div className="drive-crumb-menu-divider" />}
              <button
                type="button"
                role="menuitem"
                className={`drive-crumb-menu-item ${openCrumbMenu.activeChildId === 'unassigned' ? 'is-current' : ''} ${crumbHighlightIdx === openCrumbMenu.items.length ? 'is-highlighted' : ''}`}
                onMouseEnter={() => setCrumbHighlightIdx(openCrumbMenu.items.length)}
                onClick={() => {
                  onChangeScope('active');
                  onSelectOrg('unassigned');
                  setOpenCrumbMenu(null);
                }}
              >
                <Inbox size={14} className="drive-org-icon unassigned" />
                <span className="drive-crumb-menu-name">未归类文件</span>
                <span className="drive-crumb-menu-count">{unassignedDocCount}</span>
                {openCrumbMenu.activeChildId === 'unassigned' && (
                  <Check size={13} className="drive-crumb-menu-check" />
                )}
              </button>
            </>
          )}
        </div>
      );
    };

    const rootFolders = childrenByParent.get(null) ?? [];
    const activeChildren = activeFolder ? (childrenByParent.get(activeFolder.id) ?? []) : [];

    // Breadcrumb overflow folding when depth > 4
    const foldedBreadcrumbs = useMemo(() => {
      if (breadcrumbs.length <= 4) {
        return {
          head: breadcrumbs,
          middle: [] as OrgNodeDto[],
          tail: [] as OrgNodeDto[],
        };
      }
      return {
        head: breadcrumbs.slice(0, 1),
        middle: breadcrumbs.slice(1, -2),
        tail: breadcrumbs.slice(-2),
      };
    }, [breadcrumbs]);

    const showFullCanvasOverlay =
      hoveredDropTarget?.kind === 'canvas' && hoveredDropTarget.payloadKind === 'external-files';

    const showCursorPill =
      hoveredDropTarget !== null && hoveredDropTarget.kind !== 'canvas';

    const emptyVariant: 'writable' | 'readonly' | 'filtered' | 'trash' =
      scope === 'trash'
        ? 'trash'
        : activeFilterCount > 0
          ? 'filtered'
          : currentTargetStatus.canWrite
            ? 'writable'
            : 'readonly';

    return (
      <div className="drive-page-root">
        {/* Hidden OS file upload input */}
        <input
          ref={uploadInputRef}
          type="file"
          multiple
          accept={ALL_SUPPORTED_ACCEPT}
          style={{ display: 'none' }}
          onChange={(e) => {
            const target = pendingUploadTargetRef.current ?? {
              folderId: currentTargetStatus.targetFolderId,
              folderName: currentTargetStatus.targetName,
            };
            pendingUploadTargetRef.current = null;
            if (e.target.files && e.target.files.length > 0) {
              enqueueFilesForUpload(e.target.files, target.folderId, target.folderName);
            }
            e.target.value = '';
          }}
        />

        {/* Off-screen compact drag ghost for internal multi/single doc drags */}
        <div
          ref={dragGhostRef}
          className="drive-drag-ghost"
          aria-hidden="true"
        >
          {dragGhostInfo?.label ?? '移动文档'}
        </div>

        {/* Main Scrollable Drive Canvas */}
        <div className={`drive-stage-split${inspectorOpen ? ' has-inspector' : ''}`}>
          <main
            ref={canvasRef}
            className="drive-canvas"
            onScroll={(e) => {
              const scrolled = e.currentTarget.scrollTop > 10;
              if (scrolled !== canvasScrolled) setCanvasScrolled(scrolled);
            }}
            onDragEnter={handleCanvasDragEnter}
            onDragOver={handleCanvasDragOver}
            onDragLeave={handleCanvasDragLeave}
            onDrop={handleCanvasDrop}
          >
            {/* Full-canvas OS Drag Overlay — strictly suppressed when hovering specific folder cards or breadcrumbs */}
            {showFullCanvasOverlay && hoveredDropTarget && (
              <div className={`drive-drop-overlay ${hoveredDropTarget.state}`}>
                <div className="drive-drop-overlay-card">
                  {hoveredDropTarget.state === 'allowed' ? (
                    <>
                      <div className="drive-drop-overlay-icon allowed">
                        <UploadCloud size={30} />
                      </div>
                      <h3>松开鼠标，立即导入至「{hoveredDropTarget.targetName}」</h3>
                      <p>
                        支持 Word (.docx) · Excel (.xlsx/.csv) · PPT (.pptx) · PDF · Markdown，三路并发导入
                      </p>
                    </>
                  ) : (
                    <>
                      <div className="drive-drop-overlay-icon forbidden">
                        <Lock size={28} />
                      </div>
                      <h3>当前目录禁止写入</h3>
                      <p>{hoveredDropTarget.reason}</p>
                    </>
                  )}
                </div>
              </div>
            )}

            {backendError ? (
              <div className="drive-canvas-inner">
                <div className="drive-error-stage" role="alert">
                  <div className="fatal-error-icon">
                    <AlertTriangle size={24} />
                  </div>
                  <h2>暂时无法连接到文件空间服务</h2>
                  <p className="muted-text">
                    请确认后端 API 服务与数据库已启动，随后点击下方按钮重试。
                  </p>
                  <code className="backend-error-code">{backendError}</code>
                  <button type="button" className="btn btn-primary" onClick={onRetryConnection}>
                    <RefreshCw size={14} /> 重新连接
                  </button>
                </div>
              </div>
            ) : (
              <>
                {/* 1. Unified Compact Space Header (Breadcrumb Eyebrow + Title + Primary Action Cluster) */}
                <header className="drive-space-header">
                  <div className="drive-space-header-inner">
                    {/* Interactive Breadcrumb Eyebrow with Sibling Quick-Jump Chevrons */}
                    <nav
                      ref={crumbBarRef}
                      className="drive-breadcrumbs"
                      aria-label="当前目录路径"
                    >
                      <button
                        type="button"
                        className={`drive-crumb-btn ${scope === 'active' && selectedOrg === 'all' && filterTab !== 'starred' ? 'current' : ''}`}
                        onClick={() => {
                          onChangeScope('active');
                          onChangeFilterTab('all');
                          onSelectOrg('all');
                        }}
                      >
                        <HardDrive size={12} />
                        <span>全部空间</span>
                      </button>

                      {scope === 'active' && rootFolders.length > 0 && (
                        <span className="drive-crumb-chevron-wrap">
                          <button
                            type="button"
                            className="drive-crumb-chevron-btn"
                            aria-label="快速切换顶级部门"
                            aria-expanded={openCrumbMenu?.key === 'root'}
                            onClick={() =>
                              openCrumbDropdown(
                                'root',
                                rootFolders,
                                selectedOrg === 'unassigned'
                                  ? 'unassigned'
                                  : (breadcrumbs[0]?.id ?? null),
                                true,
                              )
                            }
                          >
                            <ChevronRight size={13} />
                          </button>
                          {renderCrumbDropdown('root')}
                        </span>
                      )}

                      {scope === 'trash' ? (
                        <span className="drive-crumb-current">回收站</span>
                      ) : selectedOrg === 'unassigned' ? (
                        <span
                          className="drive-crumb-current"
                          data-drop-state={
                            hoveredDropTarget?.key === 'crumb:unassigned'
                              ? hoveredDropTarget.state
                              : undefined
                          }
                          onDragEnter={(e) =>
                            handleTargetDragEnter(e, 'breadcrumb', 'crumb:unassigned', null)
                          }
                          onDragOver={(e) =>
                            handleTargetDragOver(e, 'breadcrumb', 'crumb:unassigned', null)
                          }
                          onDragLeave={(e) => handleTargetDragLeave(e, 'crumb:unassigned')}
                          onDrop={(e) => handleTargetDrop(e, 'crumb:unassigned', null, '未归类文件')}
                        >
                          未归类文件
                        </span>
                      ) : filterTab === 'starred' && selectedOrg === 'all' ? (
                        <span className="drive-crumb-current">星标收藏</span>
                      ) : (
                        <>
                          {foldedBreadcrumbs.head.map((crumb, idx) => {
                            const isLast =
                              foldedBreadcrumbs.middle.length === 0 &&
                              foldedBreadcrumbs.tail.length === 0 &&
                              idx === foldedBreadcrumbs.head.length - 1;
                            const nextNode =
                              foldedBreadcrumbs.head[idx + 1] ??
                              foldedBreadcrumbs.middle[0] ??
                              foldedBreadcrumbs.tail[0];
                            const childList = childrenByParent.get(crumb.id) ?? [];
                            const dropKey = `crumb:${crumb.id}`;
                            const menuKey = `crumb-menu:${crumb.id}`;
                            return (
                              <span key={crumb.id} className="drive-crumb-segment">
                                {isLast ? (
                                  <span
                                    className="drive-crumb-current"
                                    data-drop-state={
                                      hoveredDropTarget?.key === dropKey
                                        ? hoveredDropTarget.state
                                        : undefined
                                    }
                                    data-drop-rejected={
                                      rejectedDropKey === dropKey ? 'true' : undefined
                                    }
                                    onDragEnter={(e) =>
                                      handleTargetDragEnter(e, 'breadcrumb', dropKey, crumb.id)
                                    }
                                    onDragOver={(e) =>
                                      handleTargetDragOver(e, 'breadcrumb', dropKey, crumb.id)
                                    }
                                    onDragLeave={(e) => handleTargetDragLeave(e, dropKey)}
                                    onDrop={(e) =>
                                      handleTargetDrop(e, dropKey, crumb.id, crumb.name)
                                    }
                                  >
                                    {crumb.name}
                                  </span>
                                ) : (
                                  <button
                                    type="button"
                                    className="drive-crumb-btn"
                                    data-drop-state={
                                      hoveredDropTarget?.key === dropKey
                                        ? hoveredDropTarget.state
                                        : undefined
                                    }
                                    data-drop-rejected={
                                      rejectedDropKey === dropKey ? 'true' : undefined
                                    }
                                    onClick={() => onSelectOrg(crumb.id)}
                                    onDragEnter={(e) =>
                                      handleTargetDragEnter(e, 'breadcrumb', dropKey, crumb.id)
                                    }
                                    onDragOver={(e) =>
                                      handleTargetDragOver(e, 'breadcrumb', dropKey, crumb.id)
                                    }
                                    onDragLeave={(e) => handleTargetDragLeave(e, dropKey)}
                                    onDrop={(e) =>
                                      handleTargetDrop(e, dropKey, crumb.id, crumb.name)
                                    }
                                  >
                                    {crumb.name}
                                  </button>
                                )}
                                {(!isLast || activeChildren.length > 0) && childList.length > 0 && (
                                  <span className="drive-crumb-chevron-wrap">
                                    <button
                                      type="button"
                                      className="drive-crumb-chevron-btn"
                                      aria-label={`展开「${crumb.name}」下级目录`}
                                      aria-expanded={openCrumbMenu?.key === menuKey}
                                      onClick={() =>
                                        openCrumbDropdown(menuKey, childList, nextNode?.id ?? null)
                                      }
                                    >
                                      <ChevronRight size={13} />
                                    </button>
                                    {renderCrumbDropdown(menuKey)}
                                  </span>
                                )}
                              </span>
                            );
                          })}

                          {foldedBreadcrumbs.middle.length > 0 && (
                            <span className="drive-crumb-segment">
                              <span className="drive-crumb-chevron-wrap">
                                <button
                                  type="button"
                                  className="drive-crumb-btn drive-crumb-ellipsis"
                                  title="展开折叠的上级目录"
                                  aria-expanded={openCrumbMenu?.key === 'crumb-middle'}
                                  onClick={() =>
                                    openCrumbDropdown('crumb-middle', foldedBreadcrumbs.middle, null)
                                  }
                                >
                                  ···
                                </button>
                                {renderCrumbDropdown('crumb-middle')}
                              </span>
                              <ChevronRight size={12} className="drive-crumb-sep" />
                            </span>
                          )}

                          {foldedBreadcrumbs.tail.map((crumb, idx) => {
                            const isLast = idx === foldedBreadcrumbs.tail.length - 1;
                            const nextNode = foldedBreadcrumbs.tail[idx + 1];
                            const childList = childrenByParent.get(crumb.id) ?? [];
                            const dropKey = `crumb:${crumb.id}`;
                            const menuKey = `crumb-menu:${crumb.id}`;
                            return (
                              <span key={crumb.id} className="drive-crumb-segment">
                                {isLast ? (
                                  <span
                                    className="drive-crumb-current"
                                    data-drop-state={
                                      hoveredDropTarget?.key === dropKey
                                        ? hoveredDropTarget.state
                                        : undefined
                                    }
                                    data-drop-rejected={
                                      rejectedDropKey === dropKey ? 'true' : undefined
                                    }
                                    onDragEnter={(e) =>
                                      handleTargetDragEnter(e, 'breadcrumb', dropKey, crumb.id)
                                    }
                                    onDragOver={(e) =>
                                      handleTargetDragOver(e, 'breadcrumb', dropKey, crumb.id)
                                    }
                                    onDragLeave={(e) => handleTargetDragLeave(e, dropKey)}
                                    onDrop={(e) =>
                                      handleTargetDrop(e, dropKey, crumb.id, crumb.name)
                                    }
                                  >
                                    {crumb.name}
                                  </span>
                                ) : (
                                  <button
                                    type="button"
                                    className="drive-crumb-btn"
                                    data-drop-state={
                                      hoveredDropTarget?.key === dropKey
                                        ? hoveredDropTarget.state
                                        : undefined
                                    }
                                    onClick={() => onSelectOrg(crumb.id)}
                                    onDragEnter={(e) =>
                                      handleTargetDragEnter(e, 'breadcrumb', dropKey, crumb.id)
                                    }
                                    onDragOver={(e) =>
                                      handleTargetDragOver(e, 'breadcrumb', dropKey, crumb.id)
                                    }
                                    onDragLeave={(e) => handleTargetDragLeave(e, dropKey)}
                                    onDrop={(e) =>
                                      handleTargetDrop(e, dropKey, crumb.id, crumb.name)
                                    }
                                  >
                                    {crumb.name}
                                  </button>
                                )}
                                {(!isLast || activeChildren.length > 0) && childList.length > 0 && (
                                  <span className="drive-crumb-chevron-wrap">
                                    <button
                                      type="button"
                                      className="drive-crumb-chevron-btn"
                                      aria-label={`展开「${crumb.name}」下级目录`}
                                      aria-expanded={openCrumbMenu?.key === menuKey}
                                      onClick={() =>
                                        openCrumbDropdown(menuKey, childList, nextNode?.id ?? null)
                                      }
                                    >
                                      <ChevronRight size={13} />
                                    </button>
                                    {renderCrumbDropdown(menuKey)}
                                  </span>
                                )}
                              </span>
                            );
                          })}
                        </>
                      )}
                    </nav>

                    {/* Title Row + Unified Primary Actions */}
                    <div className="drive-space-header-main">
                      <div className="drive-space-title-cluster">
                        <h1>{headerDescriptor.title}</h1>
                        {headerDescriptor.roleText && (
                          <span
                            className={`drive-header-role-pill ${headerDescriptor.readonlyHint ? 'is-readonly' : ''}`}
                          >
                            <span
                              className="drive-role-dot"
                              data-role={headerDescriptor.roleDot ?? 'viewer'}
                            />
                            <span>{headerDescriptor.roleText}</span>
                          </span>
                        )}
                        <span className="drive-space-meta-count">{headerDescriptor.meta}</span>
                      </div>

                      <div className="drive-space-actions">
                        {scope === 'active' && currentTargetStatus.canWrite && (
                          <>
                            <div className="drive-new-wrap" ref={newDocMenuRef}>
                              <button
                                type="button"
                                className="btn btn-primary btn-sm drive-primary-new-btn"
                                onClick={() => setNewDocMenuOpen((v) => !v)}
                              >
                                <Plus size={14} /> 新建 <ChevronDown size={12} />
                              </button>
                              {newDocMenuOpen && (
                                <div className="drive-new-popover" role="menu">
                                  <button
                                    type="button"
                                    role="menuitem"
                                    onClick={() => {
                                      setNewDocMenuOpen(false);
                                      onCreateDoc('doc', currentTargetStatus.targetFolderId);
                                    }}
                                  >
                                    <FileText size={14} className="icon-doc" /> 新建 Word 文档
                                  </button>
                                  <button
                                    type="button"
                                    role="menuitem"
                                    onClick={() => {
                                      setNewDocMenuOpen(false);
                                      onCreateDoc('sheet', currentTargetStatus.targetFolderId);
                                    }}
                                  >
                                    <FileSpreadsheet size={14} className="icon-sheet" /> 新建 Excel 表格
                                  </button>
                                  <button
                                    type="button"
                                    role="menuitem"
                                    onClick={() => {
                                      setNewDocMenuOpen(false);
                                      onCreateDoc('slide', currentTargetStatus.targetFolderId);
                                    }}
                                  >
                                    <Presentation size={14} className="icon-slide" /> 新建 PPT 演示
                                  </button>
                                  <button
                                    type="button"
                                    role="menuitem"
                                    onClick={() => {
                                      setNewDocMenuOpen(false);
                                      onCreateDoc('pdf', currentTargetStatus.targetFolderId);
                                    }}
                                  >
                                    <FileType2 size={14} className="icon-pdf" /> 新建 PDF 文档
                                  </button>
                                  <div className="drive-new-popover-divider" />
                                  <button
                                    type="button"
                                    role="menuitem"
                                    onClick={() => {
                                      setNewDocMenuOpen(false);
                                      onOpenExcelTemplates(currentTargetStatus.targetFolderId);
                                    }}
                                  >
                                    <LayoutTemplate size={14} style={{ color: '#059669' }} /> 10 套开源 Excel 模板
                                  </button>
                                </div>
                              )}
                            </div>

                            <button
                              type="button"
                              className="btn btn-sm drive-upload-btn"
                              onClick={() => {
                                pendingUploadTargetRef.current = {
                                  folderId: currentTargetStatus.targetFolderId,
                                  folderName: currentTargetStatus.targetName,
                                };
                                uploadInputRef.current?.click();
                              }}
                              title={`上传本地文件至「${currentTargetStatus.targetName}」`}
                            >
                              <UploadCloud size={14} /> 上传
                            </button>
                          </>
                        )}

                        {scope === 'active' && currentTargetStatus.canCreateSubfolder && (
                          <button
                            type="button"
                            className="btn btn-ghost btn-sm"
                            onClick={() => onCreateOrgNode(activeFolder)}
                            title={activeFolder ? `在「${activeFolder.name}」下新建子目录` : '新建顶级组织部门'}
                          >
                            <FolderPlus size={14} /> {activeFolder ? '新建目录' : '新建部门'}
                          </button>
                        )}

                        {scope === 'active' && activeFolder && !activeFolder.isTraverseOnly && (
                          <button
                            type="button"
                            className="btn btn-ghost btn-sm"
                            onClick={() => onManageFolderAcl(activeFolder)}
                            title={activeFolder.canManage ? '管理当前目录权限' : '查看当前目录权限'}
                          >
                            <Shield size={14} /> 权限
                          </button>
                        )}

                        <button
                          type="button"
                          className={`drive-header-icon-btn ${inspectorOpen ? 'active' : ''}`}
                          onClick={() => setInspectorOpen((v) => !v)}
                          title="展开 / 收起右侧详情预览抽屉（I）"
                          aria-label="详情预览抽屉"
                          aria-pressed={inspectorOpen}
                        >
                          <Info size={15} />
                        </button>

                        <button
                          type="button"
                          className="drive-header-icon-btn"
                          onClick={() => void onRefreshAll()}
                          title="刷新目录与文档"
                          aria-label="刷新目录与文档"
                        >
                          <RefreshCw size={14} className={loading ? 'spin-icon' : ''} />
                        </button>
                      </div>
                    </div>
                  </div>
                </header>

                {/* 2. Flush Full-Bleed Sticky Filter Bar (No Rounded Corner Bleed!) */}
                <div
                  className="drive-filter-bar"
                  data-scrolled={canvasScrolled ? 'true' : undefined}
                >
                  <div className="drive-filter-bar-inner">
                    <div className="drive-filter-left">
                      <div className={`drive-search-box ${searchFocused ? 'is-focused' : ''}`}>
                        <Search size={13} />
                        <input
                          ref={searchInputRef}
                          type="text"
                          placeholder={
                            scope === 'trash' ? '搜索回收站文件...' : '筛选当前目录...'
                          }
                          value={searchQuery}
                          onFocus={() => setSearchFocused(true)}
                          onBlur={() => setSearchFocused(false)}
                          onChange={(e) => onChangeSearchQuery(e.target.value)}
                        />
                        {searchQuery ? (
                          <button
                            type="button"
                            className="drive-search-clear"
                            onClick={() => onChangeSearchQuery('')}
                            aria-label="清空搜索"
                          >
                            <X size={12} />
                          </button>
                        ) : (
                          !searchFocused && <kbd className="drive-search-kbd">/</kbd>
                        )}
                      </div>

                      {scope === 'active' && activeFolder && (
                        <div
                          className="drive-segment-control"
                          data-active-index={includeSubtree ? '1' : '0'}
                          role="group"
                          aria-label="目录深度筛选"
                        >
                          <button
                            type="button"
                            className={!includeSubtree ? 'active' : ''}
                            onClick={() => onChangeIncludeSubtree(false)}
                            title="仅显示当前目录直属文件"
                          >
                            仅本级
                          </button>
                          <button
                            type="button"
                            className={includeSubtree ? 'active' : ''}
                            onClick={() => onChangeIncludeSubtree(true)}
                            title="包含所有可见下级子目录的文件"
                          >
                            含子级
                          </button>
                        </div>
                      )}

                      {scope === 'active' && (
                        <div className="drive-type-pills" role="group" aria-label="文档类型筛选">
                          {(
                            [
                              ['all', '全部'],
                              ['doc', 'Word'],
                              ['sheet', 'Excel'],
                              ['slide', 'PPT'],
                              ['pdf', 'PDF'],
                            ] as Array<[DriveFilterTab, string]>
                          ).map(([tabKey, label]) => (
                            <button
                              key={tabKey}
                              type="button"
                              className={`drive-pill ${filterTab === tabKey ? 'active' : ''}`}
                              onClick={() => onChangeFilterTab(tabKey)}
                            >
                              {label}
                            </button>
                          ))}
                        </div>
                      )}

                      {activeFilterCount > 0 && (
                        <button
                          type="button"
                          className="drive-clear-filters-chip"
                          onClick={handleClearAllFilters}
                          title="重置搜索与全部筛选条件"
                        >
                          <span>清除筛选 ({activeFilterCount})</span>
                          <X size={11} />
                        </button>
                      )}
                    </div>

                    <div className="drive-filter-right">
                      <div className="drive-sort-wrap">
                        <ArrowUpDown size={13} />
                        <select
                          aria-label="排序方式"
                          value={sortBy}
                          onChange={(e) => setSortBy(e.target.value as DriveSortKey)}
                        >
                          <option value="updated">最近更新</option>
                          <option value="title">按名称排序</option>
                          <option value="created">按创建时间</option>
                          <option value="type">按文档类型</option>
                        </select>
                      </div>

                      <div
                        className="drive-segment-control drive-layout-switch"
                        data-active-index={layoutMode === 'list' ? '1' : '0'}
                        role="group"
                        aria-label="切换视图模式"
                      >
                        <button
                          type="button"
                          className={layoutMode === 'grid' ? 'active' : ''}
                          onClick={() => setLayoutMode('grid')}
                          title="网格卡片视图"
                          aria-label="网格视图"
                        >
                          <LayoutGrid size={14} />
                        </button>
                        <button
                          type="button"
                          className={layoutMode === 'list' ? 'active' : ''}
                          onClick={() => setLayoutMode('list')}
                          title="详情列表视图"
                          aria-label="列表视图"
                        >
                          <List size={14} />
                        </button>
                      </div>
                    </div>
                  </div>
                </div>

                {/* 3. Main Content Stream */}
                <div className="drive-canvas-inner">
                  {/* Batch Multi-Select Action Bar */}
                  {scope === 'active' && checkedDocIds.size > 0 && (
                    <div className="drive-batch-bar">
                      <div className="drive-batch-left">
                        <button
                          type="button"
                          className="btn btn-ghost btn-sm"
                          onClick={handleToggleSelectAllEditable}
                        >
                          {allEditableChecked ? <CheckSquare size={14} /> : <Square size={14} />}
                          已选 {checkedDocIds.size} 份
                        </button>
                        <button
                          type="button"
                          className="btn btn-ghost btn-sm"
                          onClick={() => setCheckedDocIds(new Set())}
                        >
                          取消选择
                        </button>
                      </div>
                      <div className="drive-batch-right">
                        <button
                          type="button"
                          className="btn btn-primary btn-sm"
                          onClick={() => onRequestMoveDocs(selectedDocsList)}
                        >
                          <FolderInput size={14} /> 批量移动到目录
                        </button>
                        <button
                          type="button"
                          className="btn btn-ghost btn-sm danger-text-btn"
                          onClick={async () => {
                            const list = [...selectedDocsList];
                            setCheckedDocIds(new Set());
                            await onBatchDeleteDocs(list);
                          }}
                        >
                          <Trash2 size={14} /> 移入回收站
                        </button>
                      </div>
                    </div>
                  )}

                  {/* Quick-Access Recent Strip at Drive Root */}
                  {showRecentStrip && quickAccessItems.items.length > 0 && (
                    <section className="drive-section drive-recent-section">
                      <div className="drive-section-header">
                        <button
                          type="button"
                          className="drive-section-toggle"
                          onClick={() => setRecentCollapsed((v) => !v)}
                        >
                          {recentCollapsed ? <ChevronRight size={14} /> : <ChevronDown size={14} />}
                          <Clock size={13} />
                          <h2>
                            {quickAccessItems.fromHistory ? '最近访问' : '最近更新 · 快速续编'}
                          </h2>
                        </button>
                        <span className="drive-section-hint">一键继续协同编辑</span>
                      </div>

                      {!recentCollapsed && (
                        <div className="drive-recent-strip">
                          {quickAccessItems.items.map(({ doc, label }) => {
                            const isLive = activeEditorDocId === doc.id;
                            const canEditDoc = doc.role === 'owner' || doc.role === 'editor';
                            return (
                              <div
                                key={doc.id}
                                role="button"
                                tabIndex={0}
                                className={`drive-recent-card ${isLive ? 'is-live' : ''}`}
                                onClick={() => onOpenDoc(doc.id)}
                                onKeyDown={(e) => {
                                  if (e.key === 'Enter') onOpenDoc(doc.id);
                                }}
                                onContextMenu={(e) => openDocContextMenu(e, doc)}
                              >
                                <div className="drive-recent-icon" data-doc-type={doc.docType}>
                                  {renderDocIcon(doc.docType, 16)}
                                </div>
                                <div className="drive-recent-info">
                                  <div className="drive-recent-title-row">
                                    <span className="drive-recent-title" title={doc.title}>
                                      {doc.title}
                                    </span>
                                    {isLive && (
                                      <span className="drive-live-badge">
                                        <span className="drive-live-dot" />
                                        编辑中
                                      </span>
                                    )}
                                  </div>
                                  <div className="drive-recent-sub">
                                    <span>{label}</span>
                                    {doc.orgPath.length > 0 && (
                                      <>
                                        <span>·</span>
                                        <span className="drive-recent-org">
                                          {doc.orgPath[doc.orgPath.length - 1]}
                                        </span>
                                      </>
                                    )}
                                  </div>
                                </div>
                                {canEditDoc && (
                                  <button
                                    type="button"
                                    className={`drive-recent-star ${doc.isStarred ? 'starred' : ''}`}
                                    title={doc.isStarred ? '取消收藏' : '星标置顶'}
                                    onClick={(e) => {
                                      e.stopPropagation();
                                      void onToggleStarDoc(doc);
                                    }}
                                  >
                                    <Star
                                      size={13}
                                      fill={doc.isStarred ? '#F59E0B' : 'none'}
                                      color={doc.isStarred ? '#F59E0B' : 'currentColor'}
                                    />
                                  </button>
                                )}
                              </div>
                            );
                          })}
                        </div>
                      )}
                    </section>
                  )}

                  {/* Organization Architecture Folders Section */}
                  {visibleFolders.length > 0 && (
                    <section className="drive-section">
                      <div className="drive-section-header">
                        <h2>
                          {activeFolder ? '下级小组与子目录' : '组织架构部门'}
                          <span className="drive-section-count">{visibleFolders.length}</span>
                        </h2>
                        <span className="drive-section-hint">
                          {isDraggingInternalDoc
                            ? '拖放到高亮目录即可移入归档'
                            : '点击进入 · 支持直接拖拽本地文件上传'}
                        </span>
                      </div>

                      <div ref={foldersGridRef} className="drive-folders-grid">
                        {visibleFolders.map((folder) => {
                          const writable = folder.canWrite !== false && !folder.isTraverseOnly;
                          const dropKey = `folder:${folder.id}`;
                          const dropState =
                            hoveredDropTarget?.key === dropKey ? hoveredDropTarget.state : null;
                          const subFolderCount = (childrenByParent.get(folder.id) ?? []).length;

                          return (
                            <DriveFolderCard
                              key={folder.id}
                              folder={folder}
                              subFolderCount={subFolderCount}
                              isRenaming={renamingFolderId === folder.id}
                              renameDraft={folderRenameDraft}
                              onChangeRenameDraft={setFolderRenameDraft}
                              onCommitRename={() => void commitFolderRename(folder)}
                              onCancelRename={() => setRenamingFolderId(null)}
                              isKbdFocused={
                                focusedItem?.kind === 'folder' && focusedItem.id === folder.id
                              }
                              isInspected={
                                inspectorOpen &&
                                resolvedInspectorTarget?.kind === 'folder' &&
                                resolvedInspectorTarget.folder.id === folder.id
                              }
                              dropState={dropState}
                              isDropRejected={rejectedDropKey === dropKey}
                              isDragDimmed={isDraggingInternalDoc && !writable}
                              isDragReady={isDraggingInternalDoc && writable && !dropState}
                              onOpen={() => {
                                onChangeScope('active');
                                onSelectOrg(folder.id);
                              }}
                              onInspect={() => handleInspectFolder(folder)}
                              onManageAcl={() => onManageFolderAcl(folder)}
                              onStartRename={() => {
                                setRenamingFolderId(folder.id);
                                setFolderRenameDraft(folder.name);
                              }}
                              onCreateChild={() => onCreateOrgNode(folder)}
                              onContextMenu={(e) => openFolderContextMenu(e, folder)}
                              onDragEnter={(e) =>
                                handleTargetDragEnter(e, 'folder-card', dropKey, folder.id)
                              }
                              onDragOver={(e) =>
                                handleTargetDragOver(e, 'folder-card', dropKey, folder.id)
                              }
                              onDragLeave={(e) => handleTargetDragLeave(e, dropKey)}
                              onDrop={(e) => handleTargetDrop(e, dropKey, folder.id, folder.name)}
                            />
                          );
                        })}
                      </div>
                    </section>
                  )}

                  {/* Documents Section */}
                  <section className="drive-section">
                    <div className="drive-section-header">
                      <h2>
                        {scope === 'trash'
                          ? '已删除的文档'
                          : activeFolder && !includeSubtree
                            ? '当前目录直属文件'
                            : '文件列表'}
                        <span className="drive-section-count">{sortedDocs.length}</span>
                      </h2>
                      {scope === 'active' && sortedDocs.length > 0 && (
                        <span className="drive-section-hint">
                          点击打开协同 · 拖拽可跨目录移动 · 按 I 查看详情
                        </span>
                      )}
                    </div>

                    {loading && sortedDocs.length === 0 ? (
                      <div className="drive-loading-grid">
                        {Array.from({ length: 8 }).map((_, idx) => (
                          <div key={idx} className="drive-skeleton-card">
                            <div className="drive-skeleton-thumb" />
                            <div className="drive-skeleton-meta">
                              <div className="skeleton-line w-70" />
                              <div className="skeleton-line w-45" />
                            </div>
                          </div>
                        ))}
                      </div>
                    ) : sortedDocs.length === 0 ? (
                      <DriveEmptyState
                        variant={emptyVariant}
                        folderName={headerDescriptor.title}
                        canUpload={currentTargetStatus.canWrite}
                        activeFilterCount={activeFilterCount}
                        onTriggerUpload={() => {
                          pendingUploadTargetRef.current = {
                            folderId: currentTargetStatus.targetFolderId,
                            folderName: currentTargetStatus.targetName,
                          };
                          uploadInputRef.current?.click();
                        }}
                        onCreateDoc={(docType) =>
                          onCreateDoc(docType, currentTargetStatus.targetFolderId)
                        }
                        onOpenExcelTemplates={() =>
                          onOpenExcelTemplates(currentTargetStatus.targetFolderId)
                        }
                        onCreateFolder={
                          currentTargetStatus.canCreateSubfolder
                            ? () => onCreateOrgNode(activeFolder)
                            : undefined
                        }
                        onClearFilters={handleClearAllFilters}
                      />
                    ) : (
                      <div key={layoutMode} className="drive-files-view-swap">
                        {layoutMode === 'grid' ? (
                          <div ref={filesGridRef} className="drive-files-grid">
                            {sortedDocs.map((doc, idx) => (
                              <DriveFileCard
                                key={doc.id}
                                doc={doc}
                                scope={scope}
                                checked={checkedDocIds.has(doc.id)}
                                batchSelectionActive={checkedDocIds.size > 0}
                                isActiveEditorDoc={activeEditorDocId === doc.id}
                                isKbdFocused={
                                  focusedItem?.kind === 'doc' && focusedItem.id === doc.id
                                }
                                isInspected={
                                  inspectorOpen &&
                                  resolvedInspectorTarget?.kind === 'doc' &&
                                  resolvedInspectorTarget.doc.id === doc.id
                                }
                                isRenaming={renamingDocId === doc.id}
                                renameDraft={docRenameDraft}
                                onChangeRenameDraft={setDocRenameDraft}
                                onCommitRename={() => void commitDocRename(doc)}
                                onCancelRename={() => setRenamingDocId(null)}
                                onCardClick={(e) => handleDocClick(e, doc, idx)}
                                onToggleCheck={() => {
                                  lastAnchorDocIndexRef.current = idx;
                                  toggleDocChecked(doc.id);
                                }}
                                onOpen={() => onOpenDoc(doc.id)}
                                onInspect={() => handleInspectDoc(doc)}
                                onToggleStar={() => void onToggleStarDoc(doc)}
                                onManageAcl={() => onManageDocAcl(doc)}
                                onRequestMove={() => onRequestMoveDocs([doc])}
                                onStartRename={() => {
                                  setRenamingDocId(doc.id);
                                  setDocRenameDraft(doc.title);
                                }}
                                onDelete={() => onDeleteDoc(doc)}
                                onRecover={() => void onRecoverDoc(doc)}
                                onPermanentDelete={() => onPermanentDeleteDoc(doc)}
                                onContextMenu={(e) => openDocContextMenu(e, doc)}
                                onDragStart={(e) => handleDocDragStart(e, doc)}
                                onDragEnd={handleDocDragEnd}
                              />
                            ))}
                          </div>
                        ) : (
                          <DriveFileTable
                            docs={sortedDocs}
                            scope={scope}
                            showPathColumn={
                              selectedOrg === 'all' || (Boolean(activeFolder) && includeSubtree)
                            }
                            checkedDocIds={checkedDocIds}
                            allEditableChecked={allEditableChecked}
                            hasEditableDocs={editableDocs.length > 0}
                            activeEditorDocId={activeEditorDocId}
                            focusedDocId={focusedItem?.kind === 'doc' ? focusedItem.id : null}
                            inspectedDocId={
                              inspectorOpen && resolvedInspectorTarget?.kind === 'doc'
                                ? resolvedInspectorTarget.doc.id
                                : null
                            }
                            renamingDocId={renamingDocId}
                            renameDraft={docRenameDraft}
                            onChangeRenameDraft={setDocRenameDraft}
                            onCommitRename={(doc) => void commitDocRename(doc)}
                            onCancelRename={() => setRenamingDocId(null)}
                            onToggleSelectAll={handleToggleSelectAllEditable}
                            onRowClick={(e, doc, idx) => handleDocClick(e, doc, idx)}
                            onToggleCheck={(docId) => toggleDocChecked(docId)}
                            onOpen={(docId) => onOpenDoc(docId)}
                            onInspect={(doc) => handleInspectDoc(doc)}
                            onToggleStar={(doc) => void onToggleStarDoc(doc)}
                            onManageAcl={(doc) => onManageDocAcl(doc)}
                            onRequestMove={(doc) => onRequestMoveDocs([doc])}
                            onStartRename={(doc) => {
                              setRenamingDocId(doc.id);
                              setDocRenameDraft(doc.title);
                            }}
                            onDelete={(doc) => onDeleteDoc(doc)}
                            onRecover={(doc) => void onRecoverDoc(doc)}
                            onPermanentDelete={(doc) => onPermanentDeleteDoc(doc)}
                            onContextMenu={(e, doc) => openDocContextMenu(e, doc)}
                            onDragStart={(e, doc) => handleDocDragStart(e, doc)}
                            onDragEnd={handleDocDragEnd}
                          />
                        )}
                      </div>
                    )}
                  </section>
                </div>
              </>
            )}
          </main>

          {/* Right-Side Contextual Quick Inspector Drawer */}
          <DriveInspectorDrawer
            open={inspectorOpen}
            target={resolvedInspectorTarget}
            currentUserId={currentUserId}
            onClose={() => setInspectorOpen(false)}
            onOpenDoc={onOpenDoc}
            onOpenFolder={(folderId) => {
              onChangeScope('active');
              onSelectOrg(folderId);
            }}
            onManageDocAcl={onManageDocAcl}
            onManageFolderAcl={onManageFolderAcl}
            onCopyShareLink={onCopyShareLink}
            onRequestMoveDocs={onRequestMoveDocs}
            onToggleStarDoc={(doc) => void onToggleStarDoc(doc)}
          />
        </div>

        {/* Floating Cursor-Clear Frosted Glass Drag Pill (zero re-render transform via rAF) */}
        {showCursorPill && hoveredDropTarget && (
          <div
            ref={cursorPillRef}
            className={`drive-drag-cursor-pill ${hoveredDropTarget.state}`}
            aria-hidden="true"
          >
            {hoveredDropTarget.state === 'allowed' ? (
              hoveredDropTarget.payloadKind === 'external-files' ? (
                <>
                  <UploadCloud size={13} />
                  <span>松开上传至「{hoveredDropTarget.targetName}」</span>
                </>
              ) : (
                <>
                  {hoveredDropTarget.itemCount > 1 ? (
                    <Layers size={13} />
                  ) : (
                    <FolderInput size={13} />
                  )}
                  <span>
                    {hoveredDropTarget.itemCount > 1
                      ? `松开移动 ${hoveredDropTarget.itemCount} 份文档至「${hoveredDropTarget.targetName}」`
                      : `松开移入「${hoveredDropTarget.targetName}」`}
                  </span>
                </>
              )
            ) : hoveredDropTarget.state === 'same-folder' ? (
              <>
                <CheckCircle2 size={13} />
                <span>已在「{hoveredDropTarget.targetName}」中</span>
              </>
            ) : (
              <>
                <Lock size={13} className="drive-lock-shake" />
                <span>仅查看权限 · 不可写入</span>
              </>
            )}
          </div>
        )}

        {/* Sleek Floating Frosted-Glass Upload Queue Tray */}
        {uploadTasks.length > 0 && (
          <aside
            className={`drive-upload-tray ${uploadTrayCollapsed ? 'collapsed' : ''}`}
            aria-label="文件上传队列"
          >
            <div
              className="drive-upload-tray-header"
              role="button"
              tabIndex={0}
              onClick={() => setUploadTrayCollapsed((v) => !v)}
              onKeyDown={(e) => {
                if (e.key === 'Enter' || e.key === ' ') {
                  e.preventDefault();
                  setUploadTrayCollapsed((v) => !v);
                }
              }}
            >
              <div className="drive-upload-tray-title">
                {uploadStats.active > 0 ? (
                  <Loader2 size={14} className="spin-icon" style={{ color: '#2563eb' }} />
                ) : uploadStats.error > 0 ? (
                  <AlertCircle size={14} style={{ color: '#dc2626' }} />
                ) : (
                  <CheckCircle2 size={14} style={{ color: '#059669' }} />
                )}
                <div className="drive-upload-tray-headline">
                  <strong>
                    {uploadStats.active > 0
                      ? `正在导入 (${uploadStats.finished}/${uploadStats.total})`
                      : uploadStats.error > 0
                        ? `导入完成 · ${uploadStats.error} 项异常`
                        : `已全部导入 ${uploadStats.success} 份文档`}
                  </strong>
                  <span className="drive-upload-tray-sub">
                    {uploadStats.active > 0
                      ? `${uploadStats.uploading} 进行中 · ${uploadStats.queued} 排队`
                      : `${uploadStats.success} 成功${uploadStats.error > 0 ? ` · ${uploadStats.error} 失败` : ''}`}
                  </span>
                </div>
              </div>

              <div
                className="drive-upload-tray-controls"
                onClick={(e) => e.stopPropagation()}
              >
                {uploadStats.retryableErrors > 1 && (
                  <button
                    type="button"
                    className="drive-tray-mini-link"
                    onClick={handleRetryAllFailed}
                  >
                    全部重试
                  </button>
                )}
                {uploadStats.success > 0 && uploadStats.active > 0 && (
                  <button
                    type="button"
                    className="drive-tray-mini-link"
                    onClick={handleClearCompletedUploads}
                  >
                    清已完成
                  </button>
                )}
                <button
                  type="button"
                  className="drive-card-mini-btn"
                  title={uploadTrayCollapsed ? '展开队列' : '折叠队列'}
                  onClick={() => setUploadTrayCollapsed((v) => !v)}
                >
                  {uploadTrayCollapsed ? <ChevronUp size={14} /> : <ChevronDown size={14} />}
                </button>
                <button
                  type="button"
                  className="drive-card-mini-btn"
                  title="清空并关闭队列"
                  disabled={uploadStats.active > 0}
                  onClick={() => setUploadTasks([])}
                >
                  <X size={14} />
                </button>
              </div>
            </div>

            <div className="drive-upload-progress-track">
              <div
                className={`drive-upload-progress-fill ${uploadStats.active > 0 ? 'is-active' : ''} ${uploadStats.active === 0 && uploadStats.error === 0 ? 'is-done' : ''}`}
                style={{ width: `${uploadStats.pct}%` }}
              />
            </div>

            <div className="drive-upload-tray-body">
              <div className="drive-upload-tray-list">
                {uploadTasks.map((task) => (
                  <div
                    key={task.id}
                    className={`drive-upload-row status-${task.status} ${task.status === 'success' && task.createdDocId ? 'is-clickable' : ''}`}
                    onClick={() => {
                      if (task.status === 'success' && task.createdDocId) {
                        onOpenDoc(task.createdDocId);
                      }
                    }}
                  >
                    <div className="drive-upload-row-main">
                      <span className="drive-upload-row-name" title={task.fileName}>
                        {task.fileName}
                      </span>
                      <span className="drive-upload-row-meta">
                        {formatFileSize(task.fileSize)} · {task.targetFolderName}
                        {task.message ? ` · ${task.message}` : ''}
                      </span>
                    </div>
                    <div
                      className="drive-upload-row-right"
                      onClick={(e) => e.stopPropagation()}
                    >
                      {task.status === 'queued' && (
                        <span className="drive-upload-pill queued">排队</span>
                      )}
                      {task.status === 'uploading' && (
                        <span className="drive-upload-pill uploading">
                          <Loader2 size={11} className="spin-icon" />{' '}
                          {typeof task.progressPct === 'number' ? `${task.progressPct}%` : '导入中'}
                        </span>
                      )}
                      {task.status === 'success' && task.createdDocId && (
                        <>
                          {task.warnings && task.warnings.length > 0 && (
                            <span
                              className="drive-upload-pill"
                              style={{
                                background: 'rgba(245, 158, 11, 0.14)',
                                color: '#b45309',
                              }}
                              title={task.warnings.map((w) => w.message).join('；')}
                            >
                              <AlertTriangle size={11} /> {task.warnings.length} 条提示
                            </span>
                          )}
                          <button
                            type="button"
                            className="drive-upload-open-pill"
                            onClick={() => onOpenDoc(task.createdDocId!)}
                          >
                            <ExternalLink size={11} /> 立即打开
                          </button>
                        </>
                      )}
                      {task.status === 'error' && (
                        <>
                          {task.docType && task.file ? (
                            <button
                              type="button"
                              className="drive-upload-retry-pill"
                              onClick={() => handleRetryUploadTask(task.id)}
                            >
                              <RotateCw size={11} /> 重试
                            </button>
                          ) : (
                            <button
                              type="button"
                              className="drive-card-mini-btn"
                              title="移除该记录"
                              onClick={() => handleDismissUploadTask(task.id)}
                            >
                              <X size={12} />
                            </button>
                          )}
                        </>
                      )}
                    </div>
                  </div>
                ))}
              </div>
            </div>
          </aside>
        )}

        {/* Right-Click Context Menu */}
        {contextMenu && (
          <ContextMenu
            x={contextMenu.x}
            y={contextMenu.y}
            items={contextMenu.items}
            onClose={() => setContextMenu(null)}
          />
        )}
      </div>
    );
  },
);
