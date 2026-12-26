import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type { DocType, OrgNodeDto } from '@online-office/shared-schema';
import {
  ArrowUpDown,
  Building2,
  CheckCircle2,
  CheckSquare,
  ChevronDown,
  ChevronRight,
  ChevronUp,
  Command,
  Copy,
  Edit3,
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
  LayoutGrid,
  LayoutTemplate,
  Link2,
  List,
  Loader2,
  Lock,
  Moon,
  PanelLeftClose,
  PanelLeftOpen,
  Pencil,
  Plus,
  Presentation,
  RefreshCw,
  RotateCcw,
  RotateCw,
  Search,
  Shield,
  ShieldCheck,
  Square,
  Star,
  Sun,
  Trash2,
  UploadCloud,
  Users,
  X,
  AlertCircle,
  AlertTriangle,
} from 'lucide-react';
import { IS_DEMO_MODE } from '../demo/localDemoBackend';
import { type DocListItem, type WorkspaceUser, api } from '../api';
import {
  ALL_SUPPORTED_ACCEPT,
  MAX_UPLOAD_BYTES,
  detectClientFileType,
  fileToBase64,
  formatFileSize,
  stripExtension,
} from '../fileUploadUtils';
import { DOC_TYPE_SHORT_LABELS, ROLE_LABELS, formatRelativeTime } from '../i18n';
import { ContextMenu, type ContextMenuItem } from './ContextMenu';
import {
  ORG_NODE_TYPE_LABELS,
  type OrgSelection,
  getOrgNodeAncestors,
} from './OrgTreePanel';
import type { ToastTone } from './ToastStack';

type DriveLayoutMode = 'grid' | 'list';
type DriveSortKey = 'updated' | 'title' | 'created' | 'type';
type DriveFilterTab = 'all' | 'starred' | DocType;

interface DriveUploadTask {
  id: string;
  file: File;
  fileName: string;
  fileSize: number;
  docType: DocType | null;
  targetFolderId: string | null;
  targetFolderName: string;
  status: 'queued' | 'uploading' | 'success' | 'error';
  message?: string;
  createdDocId?: string;
  createdTitle?: string;
}

export interface FileDrivePageProps {
  users: WorkspaceUser[];
  currentUserId: string;
  onSwitchUser: (userId: string) => void;
  theme: 'light' | 'dark';
  onToggleTheme: () => void;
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
  loading?: boolean;
  backendError?: string | null;
  hasActiveEditorSession: boolean;
  onSwitchToWorkspace: () => void;
  onOpenDoc: (docId: string) => void;
  onOpenCommandPalette: () => void;
  onCreateDoc: (docType: DocType, targetFolderId?: string | null) => void;
  onOpenExcelTemplates: (targetFolderId?: string | null) => void;
  onCreateOrgNode: (parent: OrgNodeDto | null) => void;
  onRenameOrgNode: (node: OrgNodeDto, nextName: string) => Promise<void>;
  onDeleteOrgNode: (node: OrgNodeDto) => void;
  onManageFolderAcl: (node: OrgNodeDto) => void;
  onManageDocAcl: (doc: DocListItem) => void;
  onDropDocToOrg: (docId: string, targetNodeId: string | null) => Promise<void>;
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
  onResetDemo?: () => Promise<void>;
  onNotify: (msg: string, tone?: ToastTone) => void;
}

const UPLOAD_CONCURRENCY = 3;

export function FileDrivePage({
  users,
  currentUserId,
  onSwitchUser,
  theme,
  onToggleTheme,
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
  loading = false,
  backendError = null,
  hasActiveEditorSession,
  onSwitchToWorkspace,
  onOpenDoc,
  onOpenCommandPalette,
  onCreateDoc,
  onOpenExcelTemplates,
  onCreateOrgNode,
  onRenameOrgNode,
  onDeleteOrgNode,
  onManageFolderAcl,
  onManageDocAcl,
  onDropDocToOrg,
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
  onResetDemo,
  onNotify,
}: FileDrivePageProps) {
  const [railCollapsed, setRailCollapsed] = useState<boolean>(
    () => localStorage.getItem('office_drive_rail_collapsed') === '1',
  );
  const [layoutMode, setLayoutMode] = useState<DriveLayoutMode>(() =>
    localStorage.getItem('office_drive_layout') === 'list' ? 'list' : 'grid',
  );
  const [sortBy, setSortBy] = useState<DriveSortKey>('updated');
  const [expandedIds, setExpandedIds] = useState<Set<string>>(
    () =>
      new Set([
        'a0000000-0000-4000-8000-000000000100',
        'a0000000-0000-4000-8000-000000000101',
        'a0000000-0000-4000-8000-000000000200',
        'a0000000-0000-4000-8000-000000000300',
      ]),
  );
  const [checkedDocIds, setCheckedDocIds] = useState<Set<string>>(() => new Set());
  const [newDocMenuOpen, setNewDocMenuOpen] = useState(false);
  const [renamingFolderId, setRenamingFolderId] = useState<string | null>(null);
  const [folderRenameDraft, setFolderRenameDraft] = useState('');
  const [renamingDocId, setRenamingDocId] = useState<string | null>(null);
  const [docRenameDraft, setDocRenameDraft] = useState('');
  const [contextMenu, setContextMenu] = useState<{
    x: number;
    y: number;
    items: ContextMenuItem[];
  } | null>(null);

  // Dual-Mode Drag-and-Drop Engine state
  const draggingDocRef = useRef<DocListItem | null>(null);
  const [isDraggingInternalDoc, setIsDraggingInternalDoc] = useState(false);
  const canvasDragDepthRef = useRef(0);
  const [canvasDropOverlay, setCanvasDropOverlay] = useState<{
    mode: 'allowed' | 'forbidden';
    targetName: string;
    reason?: string;
  } | null>(null);
  const [activeDropTarget, setActiveDropTarget] = useState<{
    key: string;
    state: 'allowed' | 'forbidden';
  } | null>(null);

  // Non-Blocking Bottom-Right Upload Queue Tray state
  const [uploadTasks, setUploadTasks] = useState<DriveUploadTask[]>([]);
  const [uploadTrayCollapsed, setUploadTrayCollapsed] = useState(false);
  const activeUploadWorkersRef = useRef(0);
  const inFlightTaskIdsRef = useRef<Set<string>>(new Set());
  const uploadTasksRef = useRef<DriveUploadTask[]>([]);
  uploadTasksRef.current = uploadTasks;
  const uploadInputRef = useRef<HTMLInputElement | null>(null);
  const newDocMenuRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    localStorage.setItem('office_drive_rail_collapsed', railCollapsed ? '1' : '0');
  }, [railCollapsed]);

  useEffect(() => {
    localStorage.setItem('office_drive_layout', layoutMode);
  }, [layoutMode]);

  useEffect(() => {
    setCheckedDocIds(new Set());
  }, [selectedOrg, scope, filterTab, currentUserId]);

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

  // Auto-expand ancestor path in org rail when navigating into deep folder
  useEffect(() => {
    if (breadcrumbs.length <= 1) return;
    setExpandedIds((prev) => {
      let changed = false;
      const next = new Set(prev);
      for (let i = 0; i < breadcrumbs.length - 1; i++) {
        if (!next.has(breadcrumbs[i].id)) {
          next.add(breadcrumbs[i].id);
          changed = true;
        }
      }
      return changed ? next : prev;
    });
  }, [breadcrumbs]);

  // Visible child folders in main canvas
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

  // Sorted files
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
        reason: `「${node.name}」为只读权限，禁止上传文件`,
      };
    },
    [scope, canUploadUnassigned, orgById],
  );

  // ============================================================================
  // Non-Blocking 3-Way Concurrent Upload Queue Scheduler
  // ============================================================================
  const refreshTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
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
    };
  }, []);

  const currentUserIdRef = useRef(currentUserId);
  currentUserIdRef.current = currentUserId;

  const pumpUploadQueue = useCallback(() => {
    while (activeUploadWorkersRef.current < UPLOAD_CONCURRENCY) {
      const nextTask = uploadTasksRef.current.find(
        (t) => t.status === 'queued' && !inFlightTaskIdsRef.current.has(t.id),
      );
      if (!nextTask) break;

      inFlightTaskIdsRef.current.add(nextTask.id);
      activeUploadWorkersRef.current += 1;

      setUploadTasks((prev) =>
        prev.map((t) =>
          t.id === nextTask.id ? { ...t, status: 'uploading', message: '正在解析导入...' } : t,
        ),
      );

      void (async () => {
        try {
          const base64 = await fileToBase64(nextTask.file);
          const res = await api.importFile(currentUserIdRef.current, {
            fileName: nextTask.fileName,
            fileBase64: base64,
            title: stripExtension(nextTask.fileName),
            docType: nextTask.docType ?? undefined,
            parentFolderId: nextTask.targetFolderId,
          });
          setUploadTasks((prev) =>
            prev.map((t) =>
              t.id === nextTask.id
                ? {
                    ...t,
                    status: 'success',
                    message: res.importSummary || '导入成功',
                    createdDocId: res.id,
                    createdTitle: res.title,
                  }
                : t,
            ),
          );
          scheduleRefreshAfterUpload();
        } catch (err) {
          setUploadTasks((prev) =>
            prev.map((t) =>
              t.id === nextTask.id
                ? { ...t, status: 'error', message: (err as Error).message || '导入失败' }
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
  }, [scheduleRefreshAfterUpload]);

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
        if (file.size > MAX_UPLOAD_BYTES) {
          return {
            id,
            file,
            fileName: file.name,
            fileSize: file.size,
            docType: null,
            targetFolderId,
            targetFolderName,
            status: 'error',
            message: `超出单文件上限（最大 ${formatFileSize(MAX_UPLOAD_BYTES)}）`,
          };
        }
        const detected = detectClientFileType(file.name);
        if (!detected.ok) {
          return {
            id,
            file,
            fileName: file.name,
            fileSize: file.size,
            docType: null,
            targetFolderId,
            targetFolderName,
            status: 'error',
            message: detected.error,
          };
        }
        return {
          id,
          file,
          fileName: file.name,
          fileSize: file.size,
          docType: detected.docType,
          targetFolderId,
          targetFolderName,
          status: 'queued',
          message: '等待上传...',
        };
      });

      setUploadTrayCollapsed(false);
      setUploadTasks((prev) => {
        const merged = [...newTasks, ...prev].slice(0, 40);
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
        t.id === taskId && t.docType
          ? { ...t, status: 'queued' as const, message: '重新排队导入...' }
          : t,
      );
      uploadTasksRef.current = next;
      return next;
    });
    queueMicrotask(() => pumpUploadQueue());
  };

  // ============================================================================
  // Dual-Mode Drag-and-Drop Handlers
  // ============================================================================
  const isExternalFileDrag = (e: React.DragEvent): boolean => {
    if (draggingDocRef.current) return false;
    const types = Array.from(e.dataTransfer.types);
    return types.includes('Files') && !types.includes('application/x-office-doc-id');
  };

  const isInternalDocDrag = (e: React.DragEvent): boolean => {
    if (draggingDocRef.current) return true;
    return Array.from(e.dataTransfer.types).includes('application/x-office-doc-id');
  };

  const handleCanvasDragEnter = (e: React.DragEvent) => {
    if (!isExternalFileDrag(e)) return;
    e.preventDefault();
    canvasDragDepthRef.current += 1;
    setCanvasDropOverlay({
      mode: currentTargetStatus.canWrite ? 'allowed' : 'forbidden',
      targetName: currentTargetStatus.targetName,
      reason: currentTargetStatus.reason,
    });
  };

  const handleCanvasDragOver = (e: React.DragEvent) => {
    if (!isExternalFileDrag(e)) return;
    e.preventDefault();
    e.dataTransfer.dropEffect = currentTargetStatus.canWrite ? 'copy' : 'none';
    if (!canvasDropOverlay) {
      setCanvasDropOverlay({
        mode: currentTargetStatus.canWrite ? 'allowed' : 'forbidden',
        targetName: currentTargetStatus.targetName,
        reason: currentTargetStatus.reason,
      });
    }
  };

  const handleCanvasDragLeave = (e: React.DragEvent) => {
    if (!isExternalFileDrag(e)) return;
    canvasDragDepthRef.current = Math.max(0, canvasDragDepthRef.current - 1);
    if (canvasDragDepthRef.current === 0) {
      setCanvasDropOverlay(null);
    }
  };

  const handleCanvasDrop = (e: React.DragEvent) => {
    canvasDragDepthRef.current = 0;
    setCanvasDropOverlay(null);
    setActiveDropTarget(null);
    if (!isExternalFileDrag(e)) return;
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

  const handleTargetDragOver = (
    e: React.DragEvent,
    targetKey: string,
    targetNodeId: string | null,
  ) => {
    const ext = isExternalFileDrag(e);
    const internal = isInternalDocDrag(e);
    if (!ext && !internal) return;

    e.preventDefault();
    e.stopPropagation();

    const check = evaluateDropTarget(targetNodeId);
    e.dataTransfer.dropEffect = check.allowed ? (ext ? 'copy' : 'move') : 'none';
    const nextState: 'allowed' | 'forbidden' = check.allowed ? 'allowed' : 'forbidden';
    if (activeDropTarget?.key !== targetKey || activeDropTarget.state !== nextState) {
      setActiveDropTarget({ key: targetKey, state: nextState });
    }
    if (ext) {
      setCanvasDropOverlay(null);
    }
  };

  const handleTargetDragLeave = (targetKey: string) => {
    if (activeDropTarget?.key === targetKey) {
      setActiveDropTarget(null);
    }
  };

  const handleTargetDrop = (
    e: React.DragEvent,
    targetNodeId: string | null,
    targetName: string,
  ) => {
    e.preventDefault();
    e.stopPropagation();
    canvasDragDepthRef.current = 0;
    setCanvasDropOverlay(null);
    setActiveDropTarget(null);

    const check = evaluateDropTarget(targetNodeId);
    const docId =
      draggingDocRef.current?.id || e.dataTransfer.getData('application/x-office-doc-id');

    if (docId) {
      draggingDocRef.current = null;
      setIsDraggingInternalDoc(false);
      if (!check.allowed) {
        onNotify(`「${targetName}」为只读权限，无法将文档移入该目录`, 'warning');
        return;
      }
      void onDropDocToOrg(docId, targetNodeId);
      return;
    }

    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
      if (!check.allowed) {
        onNotify(check.reason, 'warning');
        return;
      }
      enqueueFilesForUpload(e.dataTransfer.files, targetNodeId, targetName);
    }
  };

  // ============================================================================
  // Inline Rename & Selection Helpers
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

  const toggleExpand = (id: string) => {
    setExpandedIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const toggleDocChecked = (docId: string) => {
    setCheckedDocIds((prev) => {
      const next = new Set(prev);
      if (next.has(docId)) next.delete(docId);
      else next.add(docId);
      return next;
    });
  };

  const editableDocs = useMemo(
    () => sortedDocs.filter((d) => d.role === 'owner' || d.role === 'editor'),
    [sortedDocs],
  );

  const selectedDocsList = useMemo(
    () => sortedDocs.filter((d) => checkedDocIds.has(d.id)),
    [sortedDocs, checkedDocIds],
  );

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
              onClick: () => {
                setExpandedIds((prev) => new Set(prev).add(folder.id));
                onCreateOrgNode(folder);
              },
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
        id: 'doc-link',
        label: '复制协作链接',
        icon: <Link2 size={14} />,
        onClick: () => onCopyShareLink(doc.id, doc.title),
      },
      {
        id: 'doc-acl',
        label: doc.role === 'owner' ? '协作成员权限管理' : '查看文档成员权限',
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
              label: '重命名文档',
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
  // Render Helpers
  // ============================================================================
  const renderDocIcon = (type: DocType, size = 18) => {
    if (type === 'doc') return <FileText size={size} className="drive-icon-doc" />;
    if (type === 'sheet') return <FileSpreadsheet size={size} className="drive-icon-sheet" />;
    if (type === 'slide') return <Presentation size={size} className="drive-icon-slide" />;
    return <FileType2 size={size} className="drive-icon-pdf" />;
  };

  const renderOrgIcon = (type: OrgNodeDto['nodeType'], size = 15) => {
    if (type === 'department') return <Building2 size={size} className="drive-org-icon dept" />;
    if (type === 'team') return <Users size={size} className="drive-org-icon team" />;
    return <Folder size={size} className="drive-org-icon folder" />;
  };

  const renderEffectiveRolePill = (folder: OrgNodeDto) => {
    if (folder.isTraverseOnly) {
      return (
        <span className="drive-role-pill role-readonly">
          <Lock size={12} /> 仅路径可见
        </span>
      );
    }
    if (folder.myRole === 'owner') {
      return (
        <span className="drive-role-pill role-owner">
          <ShieldCheck size={12} /> 可管理 / 上传
        </span>
      );
    }
    if (folder.myRole === 'editor') {
      return (
        <span className="drive-role-pill role-editor">
          <Edit3 size={12} /> 可编辑 / 上传
        </span>
      );
    }
    if (folder.myRole === 'commenter') {
      return (
        <span className="drive-role-pill role-commenter">
          <Lock size={12} /> 仅评论（只读）
        </span>
      );
    }
    return (
      <span className="drive-role-pill role-readonly">
        <Lock size={12} /> 仅查看（只读）
      </span>
    );
  };

  const renderRailOrgTree = (parentId: string | null, depth: number) => {
    const list = childrenByParent.get(parentId) ?? [];
    if (list.length === 0) return null;

    return list.map((node) => {
      const children = childrenByParent.get(node.id) ?? [];
      const hasChildren = children.length > 0;
      const isExpanded = expandedIds.has(node.id);
      const isSelected = scope === 'active' && selectedOrg === node.id;
      const isReadOnly = node.canWrite === false || node.isTraverseOnly === true;
      const canWrite = node.canWrite !== false && !node.isTraverseOnly;
      const canManage = node.canManage === true && !node.isTraverseOnly;
      const dropKey = `rail:${node.id}`;
      const dropState = activeDropTarget?.key === dropKey ? activeDropTarget.state : undefined;

      return (
        <div key={node.id} className="drive-rail-branch">
          <div
            className={`drive-rail-row ${isSelected ? 'active' : ''} ${isReadOnly ? 'readonly' : ''}`}
            data-drop-state={dropState}
            data-drag-dimmed={isDraggingInternalDoc && !canWrite ? 'true' : undefined}
            data-drag-ready={isDraggingInternalDoc && canWrite ? 'true' : undefined}
            style={{ paddingLeft: 10 + depth * 14 }}
            onClick={() => {
              onChangeScope('active');
              if (filterTab === 'starred') onChangeFilterTab('all');
              onSelectOrg(node.id);
              if (hasChildren && !isExpanded) toggleExpand(node.id);
            }}
            onContextMenu={(e) => openFolderContextMenu(e, node)}
            onDragOver={(e) => handleTargetDragOver(e, dropKey, node.id)}
            onDragLeave={() => handleTargetDragLeave(dropKey)}
            onDrop={(e) => handleTargetDrop(e, node.id, node.name)}
            title={
              isReadOnly
                ? `${ORG_NODE_TYPE_LABELS[node.nodeType]}：${node.name}（只读权限）`
                : `${ORG_NODE_TYPE_LABELS[node.nodeType]}：${node.name}（支持拖入本地文件或归档文档）`
            }
          >
            <button
              type="button"
              className={`drive-rail-chevron ${hasChildren ? '' : 'empty'}`}
              tabIndex={-1}
              onClick={(e) => {
                e.stopPropagation();
                if (hasChildren) toggleExpand(node.id);
              }}
            >
              {hasChildren ? (
                isExpanded ? <ChevronDown size={12} /> : <ChevronRight size={12} />
              ) : (
                <span className="drive-rail-dot" />
              )}
            </button>

            {renderOrgIcon(node.nodeType, 14)}

            {renamingFolderId === node.id ? (
              <input
                className="drive-inline-input"
                autoFocus
                value={folderRenameDraft}
                onClick={(e) => e.stopPropagation()}
                onChange={(e) => setFolderRenameDraft(e.target.value)}
                onBlur={() => void commitFolderRename(node)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') void commitFolderRename(node);
                  if (e.key === 'Escape') setRenamingFolderId(null);
                }}
              />
            ) : (
              <span className="drive-rail-name">{node.name}</span>
            )}

            {isReadOnly && (
              <span className="drive-rail-lock" title="只读目录">
                <Lock size={11} />
              </span>
            )}

            <span className="drive-rail-count">{node.totalDocCount}</span>

            <div className="drive-rail-actions" onClick={(e) => e.stopPropagation()}>
              {!node.isTraverseOnly && (
                <button
                  type="button"
                  className="drive-rail-mini-btn"
                  title={canManage ? '管理目录权限' : '查看目录权限'}
                  onClick={() => onManageFolderAcl(node)}
                >
                  <Shield size={11} />
                </button>
              )}
              {canWrite && (
                <button
                  type="button"
                  className="drive-rail-mini-btn"
                  title="新建子目录"
                  onClick={() => {
                    setExpandedIds((prev) => new Set(prev).add(node.id));
                    onCreateOrgNode(node);
                  }}
                >
                  <FolderPlus size={11} />
                </button>
              )}
              {canManage && (
                <button
                  type="button"
                  className="drive-rail-mini-btn"
                  title="重命名"
                  onClick={() => {
                    setRenamingFolderId(node.id);
                    setFolderRenameDraft(node.name);
                  }}
                >
                  <Pencil size={11} />
                </button>
              )}
              {canManage && (
                <button
                  type="button"
                  className="drive-rail-mini-btn danger"
                  title="删除目录"
                  onClick={() => onDeleteOrgNode(node)}
                >
                  <Trash2 size={11} />
                </button>
              )}
            </div>
          </div>
          {hasChildren && isExpanded && renderRailOrgTree(node.id, depth + 1)}
        </div>
      );
    });
  };

  // Upload tray statistics
  const uploadStats = useMemo(() => {
    let queued = 0;
    let uploading = 0;
    let success = 0;
    let error = 0;
    for (const t of uploadTasks) {
      if (t.status === 'queued') queued++;
      else if (t.status === 'uploading') uploading++;
      else if (t.status === 'success') success++;
      else error++;
    }
    const total = uploadTasks.length;
    const finished = success + error;
    const pct = total > 0 ? Math.round((finished / total) * 100) : 0;
    return { queued, uploading, success, error, total, finished, pct, active: queued + uploading > 0 };
  }, [uploadTasks]);

  const currentUser = users.find((u) => u.id === currentUserId);

  return (
    <div className="drive-shell">
      {/* 52px Topbar */}
      <header className="drive-topbar">
        <div className="drive-topbar-left">
          <button
            type="button"
            className="drive-icon-btn"
            onClick={() => setRailCollapsed((v) => !v)}
            title={railCollapsed ? '展开组织架构侧栏' : '收起组织架构侧栏'}
            aria-label={railCollapsed ? '展开组织架构侧栏' : '收起组织架构侧栏'}
          >
            {railCollapsed ? <PanelLeftOpen size={16} /> : <PanelLeftClose size={16} />}
          </button>

          <div className="drive-brand">
            <span className="drive-brand-badge">
              <ShieldCheck size={16} />
            </span>
            <span className="drive-brand-name">云协办公</span>
          </div>

          <div className="drive-mode-switch" role="tablist" aria-label="视图切换">
            <button
              type="button"
              role="tab"
              aria-selected="true"
              className="drive-mode-tab active"
            >
              <HardDrive size={13} />
              <span>文件空间</span>
            </button>
            <button
              type="button"
              role="tab"
              aria-selected="false"
              className="drive-mode-tab"
              onClick={onSwitchToWorkspace}
              title={hasActiveEditorSession ? '返回当前打开的文档编辑器' : '进入多文档协同编辑器视图'}
            >
              <FileText size={13} />
              <span>文档编辑器</span>
            </button>
          </div>
        </div>

        <div className="drive-topbar-right">
          <button
            type="button"
            className="drive-spotlight-btn"
            onClick={onOpenCommandPalette}
            title="全局极速搜索与命令指挥台（Ctrl+K）"
          >
            <Search size={13} />
            <span>搜索文档、组织或命令...</span>
            <kbd>
              <Command size={10} />K
            </kbd>
          </button>

          {IS_DEMO_MODE && onResetDemo && (
            <div className="drive-demo-pill">
              <span>🌐 演示模式</span>
              <button
                type="button"
                className="drive-demo-reset-btn"
                onClick={() => void onResetDemo()}
                title="重置演示目录、权限与预置示例文档"
              >
                重置数据
              </button>
            </div>
          )}

          <div className="drive-user-switcher" title="切换协作者身份以体验不同组织与目录权限">
            <span
              className="drive-user-dot"
              style={{ backgroundColor: currentUser?.avatar_color ?? '#2563EB' }}
            />
            <select
              aria-label="切换协作者身份"
              value={currentUserId}
              onChange={(e) => onSwitchUser(e.target.value)}
            >
              {users.length === 0 ? (
                <option value={currentUserId}>加载协作者…</option>
              ) : (
                users.map((u) => (
                  <option key={u.id} value={u.id}>
                    {u.name}
                  </option>
                ))
              )}
            </select>
          </div>

          <button
            type="button"
            className="drive-icon-btn"
            onClick={onToggleTheme}
            title={theme === 'dark' ? '切换浅色主题' : '切换护眼深色主题'}
            aria-label={theme === 'dark' ? '切换浅色主题' : '切换深色主题'}
          >
            {theme === 'dark' ? <Sun size={16} /> : <Moon size={16} />}
          </button>
        </div>
      </header>

      {/* Main Split: Collapsible Org Rail + Main Drive Canvas */}
      <div className="drive-body">
        {!railCollapsed && (
          <aside className="drive-org-rail" aria-label="组织架构导航">
            <div className="drive-rail-section">
              <button
                type="button"
                className={`drive-rail-virtual-item ${scope === 'active' && selectedOrg === 'all' && filterTab !== 'starred' ? 'active' : ''}`}
                onClick={() => {
                  onChangeScope('active');
                  onChangeFilterTab('all');
                  onSelectOrg('all');
                }}
              >
                <HardDrive size={15} className="drive-virtual-icon all" />
                <span className="drive-rail-name">全部空间</span>
                <span className="drive-rail-count">{allOrgDocCount}</span>
              </button>

              <button
                type="button"
                className={`drive-rail-virtual-item ${scope === 'active' && filterTab === 'starred' ? 'active' : ''}`}
                onClick={() => {
                  onChangeScope('active');
                  onSelectOrg('all');
                  onChangeFilterTab('starred');
                }}
              >
                <Star size={15} className="drive-virtual-icon star" />
                <span className="drive-rail-name">星标收藏</span>
              </button>

              <div
                role="button"
                tabIndex={0}
                className={`drive-rail-virtual-item ${scope === 'active' && selectedOrg === 'unassigned' ? 'active' : ''}`}
                data-drop-state={
                  activeDropTarget?.key === 'rail:unassigned'
                    ? activeDropTarget.state
                    : undefined
                }
                data-drag-dimmed={
                  isDraggingInternalDoc && !canUploadUnassigned ? 'true' : undefined
                }
                data-drag-ready={
                  isDraggingInternalDoc && canUploadUnassigned ? 'true' : undefined
                }
                onClick={() => {
                  onChangeScope('active');
                  if (filterTab === 'starred') onChangeFilterTab('all');
                  onSelectOrg('unassigned');
                }}
                onKeyDown={(e) => {
                  if (e.key === 'Enter' || e.key === ' ') {
                    e.preventDefault();
                    onChangeScope('active');
                    if (filterTab === 'starred') onChangeFilterTab('all');
                    onSelectOrg('unassigned');
                  }
                }}
                onDragOver={(e) => handleTargetDragOver(e, 'rail:unassigned', null)}
                onDragLeave={() => handleTargetDragLeave('rail:unassigned')}
                onDrop={(e) => handleTargetDrop(e, null, '未归类文件')}
              >
                <Inbox size={15} className="drive-virtual-icon inbox" />
                <span className="drive-rail-name">未归类文件</span>
                {!canUploadUnassigned && (
                  <span className="drive-rail-lock" title="只读权限">
                    <Lock size={11} />
                  </span>
                )}
                <span className="drive-rail-count">{unassignedDocCount}</span>
              </div>

              <button
                type="button"
                className={`drive-rail-virtual-item ${scope === 'trash' ? 'active' : ''}`}
                onClick={() => {
                  onChangeScope('trash');
                  setCheckedDocIds(new Set());
                }}
              >
                <Trash2 size={15} className="drive-virtual-icon trash" />
                <span className="drive-rail-name">回收站</span>
              </button>
            </div>

            <div className="drive-rail-divider" />

            <div className="drive-rail-org-header">
              <span>组织架构空间</span>
              {canCreateRootFolder && (
                <button
                  type="button"
                  className="drive-rail-add-btn"
                  onClick={() => onCreateOrgNode(null)}
                  title="新建一级组织部门"
                >
                  <Plus size={12} /> 部门
                </button>
              )}
            </div>

            <div className="drive-rail-tree-scroll">
              {renderRailOrgTree(null, 0)}
              {orgNodes.length === 0 && (
                <div className="drive-rail-empty">
                  {canCreateRootFolder
                    ? '点击右上角「+ 部门」搭建企业组织目录'
                    : '当前身份暂无可见组织目录'}
                </div>
              )}
            </div>
          </aside>
        )}

        {/* Main Drive Canvas (Full-Canvas OS File Drop Zone) */}
        <main
          className="drive-canvas"
          onDragEnter={handleCanvasDragEnter}
          onDragOver={handleCanvasDragOver}
          onDragLeave={handleCanvasDragLeave}
          onDrop={handleCanvasDrop}
        >
          {backendError ? (
            <div className="drive-empty-state" role="alert">
              <div className="drive-empty-icon danger">
                <AlertTriangle size={28} />
              </div>
              <h2>暂时无法连接到协同后端服务</h2>
              <p>请确认数据库（PostgreSQL）与 API 服务已启动，然后重试连接。</p>
              <code className="backend-error-code">{backendError}</code>
              <button type="button" className="btn btn-primary" onClick={onRetryConnection}>
                <RefreshCw size={14} /> 重新连接服务
              </button>
            </div>
          ) : (
            <div className="drive-canvas-inner">
              {/* Interactive Breadcrumb Trail */}
              <nav className="drive-breadcrumbs" aria-label="目录面包屑导航">
                <button
                  type="button"
                  className={`drive-crumb-btn ${scope === 'active' && selectedOrg === 'all' && filterTab !== 'starred' ? 'current' : ''}`}
                  onClick={() => {
                    onChangeScope('active');
                    onChangeFilterTab('all');
                    onSelectOrg('all');
                  }}
                >
                  <HardDrive size={13} />
                  <span>全部空间</span>
                </button>

                {scope === 'trash' ? (
                  <>
                    <ChevronRight size={13} className="drive-crumb-sep" />
                    <span className="drive-crumb-current">回收站</span>
                  </>
                ) : filterTab === 'starred' && selectedOrg === 'all' ? (
                  <>
                    <ChevronRight size={13} className="drive-crumb-sep" />
                    <span className="drive-crumb-current">星标收藏</span>
                  </>
                ) : selectedOrg === 'unassigned' ? (
                  <>
                    <ChevronRight size={13} className="drive-crumb-sep" />
                    <span
                      className="drive-crumb-current"
                      data-drop-state={
                        activeDropTarget?.key === 'crumb:unassigned'
                          ? activeDropTarget.state
                          : undefined
                      }
                      onDragOver={(e) => handleTargetDragOver(e, 'crumb:unassigned', null)}
                      onDragLeave={() => handleTargetDragLeave('crumb:unassigned')}
                      onDrop={(e) => handleTargetDrop(e, null, '未归类文件')}
                    >
                      未归类文件
                    </span>
                  </>
                ) : (
                  breadcrumbs.map((crumb, idx) => {
                    const isLast = idx === breadcrumbs.length - 1;
                    const dropKey = `crumb:${crumb.id}`;
                    const dropState =
                      activeDropTarget?.key === dropKey ? activeDropTarget.state : undefined;
                    return (
                      <span key={crumb.id} className="drive-crumb-segment">
                        <ChevronRight size={13} className="drive-crumb-sep" />
                        <button
                          type="button"
                          className={`drive-crumb-btn ${isLast ? 'current' : ''}`}
                          data-drop-state={dropState}
                          onClick={() => onSelectOrg(crumb.id)}
                          onDragOver={(e) => handleTargetDragOver(e, dropKey, crumb.id)}
                          onDragLeave={() => handleTargetDragLeave(dropKey)}
                          onDrop={(e) => handleTargetDrop(e, crumb.id, crumb.name)}
                          title={`进入「${crumb.name}」（支持拖拽文件归档至此）`}
                        >
                          {renderOrgIcon(crumb.nodeType, 13)}
                          <span>{crumb.name}</span>
                        </button>
                      </span>
                    );
                  })
                )}
              </nav>

              {/* Folder Permission & Stats Hero Strip */}
              <section className="drive-hero-strip">
                <div className="drive-hero-left">
                  <div
                    className={`drive-hero-icon ${
                      scope === 'trash'
                        ? 'trash'
                        : activeFolder
                          ? activeFolder.nodeType
                          : filterTab === 'starred'
                            ? 'star'
                            : 'root'
                    }`}
                  >
                    {scope === 'trash' ? (
                      <Trash2 size={20} />
                    ) : activeFolder ? (
                      renderOrgIcon(activeFolder.nodeType, 20)
                    ) : filterTab === 'starred' ? (
                      <Star size={20} />
                    ) : selectedOrg === 'unassigned' ? (
                      <Inbox size={20} />
                    ) : (
                      <HardDrive size={20} />
                    )}
                  </div>

                  <div className="drive-hero-meta">
                    <div className="drive-hero-title-row">
                      <h1>
                        {scope === 'trash'
                          ? '回收站'
                          : activeFolder
                            ? activeFolder.name
                            : filterTab === 'starred'
                              ? '星标收藏'
                              : selectedOrg === 'unassigned'
                                ? '未归类文件'
                                : '全部企业文件空间'}
                      </h1>
                      {activeFolder && (
                        <span className={`drive-level-badge type-${activeFolder.nodeType}`}>
                          {ORG_NODE_TYPE_LABELS[activeFolder.nodeType]}
                        </span>
                      )}
                      {scope === 'active' && activeFolder && renderEffectiveRolePill(activeFolder)}
                      {scope === 'active' &&
                        activeFolder &&
                        activeFolder.roleInherited &&
                        activeFolder.inheritedFromName && (
                          <span className="drive-inherit-tag">
                            继承自「{activeFolder.inheritedFromName}」
                          </span>
                        )}
                      {scope === 'active' && !activeFolder && (
                        <span
                          className={`drive-role-pill ${canUploadUnassigned ? 'role-editor' : 'role-readonly'}`}
                        >
                          {canUploadUnassigned ? (
                            <>
                              <UploadCloud size={12} /> 支持上传与整理
                            </>
                          ) : (
                            <>
                              <Lock size={12} /> 根目录只读（请进入有权限目录）
                            </>
                          )}
                        </span>
                      )}
                    </div>

                    <div className="drive-hero-sub">
                      {scope === 'trash' ? (
                        <span>共 {sortedDocs.length} 份已删除文档，支持一键恢复或彻底清理</span>
                      ) : (
                        <>
                          {visibleFolders.length > 0 && (
                            <span>{visibleFolders.length} 个子目录 · </span>
                          )}
                          <span>
                            当前视图 {sortedDocs.length} 份文件
                            {activeFolder
                              ? includeSubtree
                                ? '（含下级子目录）'
                                : '（仅当前目录）'
                              : ''}
                          </span>
                          {currentTargetStatus.canWrite && (
                            <span className="drive-hero-drag-hint">
                              · 支持直接拖入本地 Word / Excel / PPT / PDF 文件自动导入
                            </span>
                          )}
                        </>
                      )}
                    </div>
                  </div>
                </div>

                <div className="drive-hero-right">
                  {scope === 'active' && activeFolder && !activeFolder.isTraverseOnly && (
                    <button
                      type="button"
                      className="btn btn-ghost btn-sm drive-perm-btn"
                      onClick={() => onManageFolderAcl(activeFolder)}
                    >
                      <Shield size={14} />
                      <span>{activeFolder.canManage ? '文件夹权限' : '查看权限'}</span>
                    </button>
                  )}
                  <button
                    type="button"
                    className="drive-icon-btn"
                    onClick={() => void onRefreshAll()}
                    title="刷新目录与文件列表"
                    aria-label="刷新目录与文件列表"
                  >
                    <RefreshCw size={15} className={loading ? 'spin-icon' : ''} />
                  </button>
                </div>
              </section>

              {/* Sticky Toolbar */}
              <div className="drive-toolbar">
                <div className="drive-toolbar-left">
                  <div className="drive-search-box">
                    <Search size={14} />
                    <input
                      type="text"
                      placeholder={
                        scope === 'trash' ? '搜索回收站文件...' : '筛选当前目录文件夹与文档...'
                      }
                      value={searchQuery}
                      onChange={(e) => onChangeSearchQuery(e.target.value)}
                    />
                    {searchQuery && (
                      <button
                        type="button"
                        className="drive-search-clear"
                        onClick={() => onChangeSearchQuery('')}
                        aria-label="清空搜索"
                      >
                        <X size={13} />
                      </button>
                    )}
                  </div>

                  {scope === 'active' && activeFolder && (
                    <div className="drive-segment-control" role="group" aria-label="目录深度筛选">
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
                </div>

                <div className="drive-toolbar-right">
                  <div className="drive-sort-wrap">
                    <ArrowUpDown size={13} />
                    <select
                      aria-label="排序方式"
                      value={sortBy}
                      onChange={(e) => setSortBy(e.target.value as DriveSortKey)}
                    >
                      <option value="updated">最近更新</option>
                      <option value="title">按名称</option>
                      <option value="created">创建时间</option>
                      <option value="type">按类型</option>
                    </select>
                  </div>

                  <div className="drive-segment-control" role="group" aria-label="视图布局">
                    <button
                      type="button"
                      className={layoutMode === 'grid' ? 'active' : ''}
                      onClick={() => setLayoutMode('grid')}
                      title="网格卡片视图"
                      aria-label="网格卡片视图"
                    >
                      <LayoutGrid size={14} />
                    </button>
                    <button
                      type="button"
                      className={layoutMode === 'list' ? 'active' : ''}
                      onClick={() => setLayoutMode('list')}
                      title="详细列表视图"
                      aria-label="详细列表视图"
                    >
                      <List size={14} />
                    </button>
                  </div>

                  {scope === 'active' && (
                    <>
                      <div className="drive-new-menu-wrap" ref={newDocMenuRef}>
                        <button
                          type="button"
                          className="btn btn-primary btn-sm"
                          disabled={!currentTargetStatus.canWrite}
                          title={
                            currentTargetStatus.canWrite
                              ? `在「${currentTargetStatus.targetName}」新建文档`
                              : currentTargetStatus.reason
                          }
                          onClick={() => setNewDocMenuOpen((v) => !v)}
                        >
                          <Plus size={14} />
                          <span>新建文档</span>
                          <ChevronDown size={12} />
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
                              <FileText size={15} className="drive-icon-doc" />
                              <div>
                                <strong>Word 协同文档</strong>
                                <span>A4 排版 · 大纲 · .docx 导入导出</span>
                              </div>
                            </button>
                            <button
                              type="button"
                              role="menuitem"
                              onClick={() => {
                                setNewDocMenuOpen(false);
                                onCreateDoc('sheet', currentTargetStatus.targetFolderId);
                              }}
                            >
                              <FileSpreadsheet size={15} className="drive-icon-sheet" />
                              <div>
                                <strong>Excel 电子表格</strong>
                                <span>独立公式引擎 · .xlsx 双向兼容</span>
                              </div>
                            </button>
                            <button
                              type="button"
                              role="menuitem"
                              onClick={() => {
                                setNewDocMenuOpen(false);
                                onCreateDoc('slide', currentTargetStatus.targetFolderId);
                              }}
                            >
                              <Presentation size={15} className="drive-icon-slide" />
                              <div>
                                <strong>PPT 演示文稿</strong>
                                <span>矢量画布 · 磁吸对齐 · 全屏放映</span>
                              </div>
                            </button>
                            <button
                              type="button"
                              role="menuitem"
                              onClick={() => {
                                setNewDocMenuOpen(false);
                                onCreateDoc('pdf', currentTargetStatus.targetFolderId);
                              }}
                            >
                              <FileType2 size={15} className="drive-icon-pdf" />
                              <div>
                                <strong>PDF 阅读批注</strong>
                                <span>划词高亮 · 手绘墨迹 · 双模式导出</span>
                              </div>
                            </button>
                            <div className="drive-popover-divider" />
                            <button
                              type="button"
                              role="menuitem"
                              onClick={() => {
                                setNewDocMenuOpen(false);
                                onOpenExcelTemplates(currentTargetStatus.targetFolderId);
                              }}
                            >
                              <LayoutTemplate size={15} style={{ color: '#059669' }} />
                              <div>
                                <strong>10 套开源 Excel 企业模板</strong>
                                <span>预算看板 · 甘特图 · OKR · OEE</span>
                              </div>
                            </button>
                          </div>
                        )}
                      </div>

                      <button
                        type="button"
                        className="btn btn-ghost btn-sm"
                        disabled={!currentTargetStatus.canCreateSubfolder}
                        title={
                          currentTargetStatus.canCreateSubfolder
                            ? activeFolder
                              ? `在「${activeFolder.name}」下新建子文件夹`
                              : '新建一级组织部门'
                            : activeFolder
                              ? currentTargetStatus.reason
                              : '当前身份无法新建顶层部门'
                        }
                        onClick={() => onCreateOrgNode(activeFolder)}
                      >
                        <FolderPlus size={14} />
                        <span>新建文件夹</span>
                      </button>

                      <button
                        type="button"
                        className="btn btn-ghost btn-sm drive-upload-btn"
                        disabled={!currentTargetStatus.canWrite}
                        title={
                          currentTargetStatus.canWrite
                            ? `上传并自动解析本地文件至「${currentTargetStatus.targetName}」`
                            : currentTargetStatus.reason
                        }
                        onClick={() => uploadInputRef.current?.click()}
                      >
                        <UploadCloud size={14} />
                        <span>上传导入</span>
                      </button>

                      <input
                        ref={uploadInputRef}
                        type="file"
                        multiple
                        accept={ALL_SUPPORTED_ACCEPT}
                        style={{ display: 'none' }}
                        onChange={(e) => {
                          if (e.target.files && e.target.files.length > 0) {
                            enqueueFilesForUpload(
                              e.target.files,
                              currentTargetStatus.targetFolderId,
                              currentTargetStatus.targetName,
                            );
                          }
                          e.target.value = '';
                        }}
                      />
                    </>
                  )}
                </div>
              </div>

              {/* Batch Action Bar */}
              {scope === 'active' && checkedDocIds.size > 0 && (
                <div className="drive-batch-bar">
                  <div className="drive-batch-left">
                    <CheckSquare size={15} />
                    <span>
                      已勾选 <strong>{checkedDocIds.size}</strong> 份文档
                    </span>
                    <button
                      type="button"
                      className="drive-batch-link"
                      onClick={() => {
                        if (checkedDocIds.size === editableDocs.length && editableDocs.length > 0) {
                          setCheckedDocIds(new Set());
                        } else {
                          setCheckedDocIds(new Set(editableDocs.map((d) => d.id)));
                        }
                      }}
                    >
                      {checkedDocIds.size === editableDocs.length ? '取消全选' : `全选可操作 (${editableDocs.length})`}
                    </button>
                    <button
                      type="button"
                      className="drive-batch-link"
                      onClick={() => setCheckedDocIds(new Set())}
                    >
                      清除选择
                    </button>
                  </div>
                  <div className="drive-batch-right">
                    <button
                      type="button"
                      className="btn btn-primary btn-sm"
                      onClick={() => {
                        onRequestMoveDocs(selectedDocsList);
                        setCheckedDocIds(new Set());
                      }}
                    >
                      <FolderInput size={13} /> 批量移动
                    </button>
                    <button
                      type="button"
                      className="btn btn-ghost btn-sm"
                      style={{ color: 'var(--danger)' }}
                      onClick={() => {
                        const targets = selectedDocsList;
                        setCheckedDocIds(new Set());
                        void onBatchDeleteDocs(targets);
                      }}
                    >
                      <Trash2 size={13} /> 批量移入回收站
                    </button>
                  </div>
                </div>
              )}

              {/* Folder Cards Grid */}
              {visibleFolders.length > 0 && (
                <section className="drive-section">
                  <div className="drive-section-header">
                    <span>
                      {selectedOrg === 'all' ? '组织部门与空间' : '下级子目录'}（{visibleFolders.length}）
                    </span>
                    {isDraggingInternalDoc && (
                      <span className="drive-drag-guide-pill">
                        松开鼠标至高亮目录即可归档，灰色锁图标目录为只读不可移入
                      </span>
                    )}
                  </div>

                  <div className="drive-folders-grid">
                    {visibleFolders.map((folder) => {
                      const canWrite = folder.canWrite !== false && !folder.isTraverseOnly;
                      const canManage = folder.canManage === true && !folder.isTraverseOnly;
                      const isReadOnly = !canWrite;
                      const dropKey = `card:${folder.id}`;
                      const dropState =
                        activeDropTarget?.key === dropKey ? activeDropTarget.state : undefined;

                      return (
                        <div
                          key={folder.id}
                          className={`drive-folder-card ${isReadOnly ? 'readonly' : ''}`}
                          data-drop-state={dropState}
                          data-drag-dimmed={
                            isDraggingInternalDoc && !canWrite ? 'true' : undefined
                          }
                          data-drag-ready={
                            isDraggingInternalDoc && canWrite ? 'true' : undefined
                          }
                          onClick={() => {
                            if (renamingFolderId === folder.id) return;
                            onSelectOrg(folder.id);
                          }}
                          onContextMenu={(e) => openFolderContextMenu(e, folder)}
                          onDragOver={(e) => handleTargetDragOver(e, dropKey, folder.id)}
                          onDragLeave={() => handleTargetDragLeave(dropKey)}
                          onDrop={(e) => handleTargetDrop(e, folder.id, folder.name)}
                        >
                          {dropState && (
                            <div className={`drive-folder-drop-badge ${dropState}`}>
                              {dropState === 'allowed' ? (
                                <>
                                  <UploadCloud size={12} /> 松开归档 / 上传至此
                                </>
                              ) : (
                                <>
                                  <Lock size={12} /> 只读目录禁止写入
                                </>
                              )}
                            </div>
                          )}

                          <div className="drive-folder-card-top">
                            <div className={`drive-folder-icon-box type-${folder.nodeType}`}>
                              {renderOrgIcon(folder.nodeType, 20)}
                            </div>
                            <div className="drive-folder-card-badges">
                              <span className={`drive-level-badge type-${folder.nodeType}`}>
                                {ORG_NODE_TYPE_LABELS[folder.nodeType]}
                              </span>
                              {isReadOnly ? (
                                <span className="drive-mini-perm readonly" title="只读权限">
                                  <Lock size={10} /> 只读
                                </span>
                              ) : folder.canManage ? (
                                <span className="drive-mini-perm owner" title="目录所有者">
                                  可管理
                                </span>
                              ) : (
                                <span className="drive-mini-perm writable" title="可上传与编辑">
                                  可写入
                                </span>
                              )}
                            </div>
                          </div>

                          <div className="drive-folder-card-title">
                            {renamingFolderId === folder.id ? (
                              <input
                                className="drive-inline-input"
                                autoFocus
                                value={folderRenameDraft}
                                onClick={(e) => e.stopPropagation()}
                                onChange={(e) => setFolderRenameDraft(e.target.value)}
                                onBlur={() => void commitFolderRename(folder)}
                                onKeyDown={(e) => {
                                  if (e.key === 'Enter') void commitFolderRename(folder);
                                  if (e.key === 'Escape') setRenamingFolderId(null);
                                }}
                              />
                            ) : (
                              <span title={folder.name}>{folder.name}</span>
                            )}
                          </div>

                          <div className="drive-folder-card-foot">
                            <span className="drive-folder-stats">
                              {(folder.childFolderCount ?? 0) > 0
                                ? `${folder.childFolderCount} 个子目录 · `
                                : ''}
                              {folder.totalDocCount} 份文档
                            </span>

                            <div
                              className="drive-card-hover-actions"
                              onClick={(e) => e.stopPropagation()}
                            >
                              {!folder.isTraverseOnly && (
                                <button
                                  type="button"
                                  className="drive-card-mini-btn"
                                  title={canManage ? '管理权限' : '查看权限'}
                                  onClick={() => onManageFolderAcl(folder)}
                                >
                                  <Shield size={12} />
                                </button>
                              )}
                              {canManage && (
                                <button
                                  type="button"
                                  className="drive-card-mini-btn"
                                  title="重命名目录"
                                  onClick={() => {
                                    setRenamingFolderId(folder.id);
                                    setFolderRenameDraft(folder.name);
                                  }}
                                >
                                  <Pencil size={12} />
                                </button>
                              )}
                              {canManage && (
                                <button
                                  type="button"
                                  className="drive-card-mini-btn danger"
                                  title="删除目录"
                                  onClick={() => onDeleteOrgNode(folder)}
                                >
                                  <Trash2 size={12} />
                                </button>
                              )}
                            </div>
                          </div>
                        </div>
                      );
                    })}
                  </div>
                </section>
              )}

              {/* Files Section (Grid Cards OR Detail List Table) */}
              <section className="drive-section">
                <div className="drive-section-header">
                  <span>
                    {scope === 'trash' ? '回收站文档' : '文档文件'}（{sortedDocs.length}）
                  </span>
                </div>

                {sortedDocs.length === 0 ? (
                  <div className="drive-empty-state">
                    <div className="drive-empty-icon">
                      {scope === 'trash' ? (
                        <Trash2 size={28} />
                      ) : currentTargetStatus.canWrite ? (
                        <UploadCloud size={28} />
                      ) : (
                        <Lock size={28} />
                      )}
                    </div>
                    <h3>
                      {scope === 'trash'
                        ? '回收站为空'
                        : searchQuery.trim()
                          ? `未找到匹配「${searchQuery.trim()}」的文档`
                          : currentTargetStatus.canWrite
                            ? '当前目录暂无文档'
                            : '当前目录暂无文档（只读权限）'}
                    </h3>
                    <p>
                      {scope === 'trash'
                        ? '被删除的文档会安全保留在此，随时可恢复。'
                        : searchQuery.trim()
                          ? '可尝试清除搜索关键字或切换「含子级」范围。'
                          : currentTargetStatus.canWrite
                            ? '点击下方按钮新建协同文档，或直接从电脑拖拽 .docx / .xlsx / .pptx / .pdf 文件到画布中自动导入。'
                            : '你当前在该目录下拥有只读权限，无法新建或上传新文档。'}
                    </p>
                    {scope === 'active' && !searchQuery.trim() && currentTargetStatus.canWrite && (
                      <div className="drive-empty-actions">
                        <button
                          type="button"
                          className="btn btn-primary btn-sm"
                          onClick={() => onCreateDoc('doc', currentTargetStatus.targetFolderId)}
                        >
                          <Plus size={14} /> 新建文档
                        </button>
                        <button
                          type="button"
                          className="btn btn-ghost btn-sm"
                          onClick={() => uploadInputRef.current?.click()}
                        >
                          <UploadCloud size={14} /> 上传本地文件
                        </button>
                      </div>
                    )}
                  </div>
                ) : layoutMode === 'grid' ? (
                  <div className="drive-files-grid">
                    {sortedDocs.map((doc) => {
                      const canEditDoc = doc.role === 'owner' || doc.role === 'editor';
                      const isChecked = checkedDocIds.has(doc.id);
                      return (
                        <article
                          key={doc.id}
                          className={`drive-file-card type-${doc.docType} ${isChecked ? 'checked' : ''}`}
                          draggable={scope === 'active' && canEditDoc}
                          onDragStart={(e) => {
                            draggingDocRef.current = doc;
                            setIsDraggingInternalDoc(true);
                            e.dataTransfer.setData('application/x-office-doc-id', doc.id);
                            e.dataTransfer.effectAllowed = 'move';
                          }}
                          onDragEnd={() => {
                            draggingDocRef.current = null;
                            setIsDraggingInternalDoc(false);
                            setActiveDropTarget(null);
                          }}
                          onClick={() => {
                            if (renamingDocId === doc.id) return;
                            if (scope === 'active') onOpenDoc(doc.id);
                          }}
                          onContextMenu={(e) => openDocContextMenu(e, doc)}
                        >
                          <div className={`drive-file-accent type-${doc.docType}`} />

                          <div className="drive-file-card-head">
                            <div className="drive-file-head-left">
                              {scope === 'active' && canEditDoc && (
                                <button
                                  type="button"
                                  className={`drive-check-btn ${isChecked ? 'checked' : ''}`}
                                  aria-label={isChecked ? '取消勾选' : '勾选文档'}
                                  onClick={(e) => {
                                    e.stopPropagation();
                                    toggleDocChecked(doc.id);
                                  }}
                                >
                                  {isChecked ? <CheckSquare size={15} /> : <Square size={15} />}
                                </button>
                              )}
                              <div className={`drive-file-icon-box type-${doc.docType}`}>
                                {renderDocIcon(doc.docType, 18)}
                              </div>
                            </div>

                            <div className="drive-file-head-right" onClick={(e) => e.stopPropagation()}>
                              <span className={`mini-type type-${doc.docType}`}>
                                {DOC_TYPE_SHORT_LABELS[doc.docType]}
                              </span>
                              {scope === 'active' && canEditDoc && (
                                <button
                                  type="button"
                                  className={`drive-star-btn ${doc.isStarred ? 'starred' : ''}`}
                                  title={doc.isStarred ? '取消星标' : '星标收藏'}
                                  onClick={() => void onToggleStarDoc(doc)}
                                >
                                  <Star size={14} fill={doc.isStarred ? '#F59E0B' : 'none'} />
                                </button>
                              )}
                            </div>
                          </div>

                          <div className="drive-file-card-title">
                            {renamingDocId === doc.id ? (
                              <input
                                className="drive-inline-input"
                                autoFocus
                                value={docRenameDraft}
                                onClick={(e) => e.stopPropagation()}
                                onChange={(e) => setDocRenameDraft(e.target.value)}
                                onBlur={() => void commitDocRename(doc)}
                                onKeyDown={(e) => {
                                  if (e.key === 'Enter') void commitDocRename(doc);
                                  if (e.key === 'Escape') setRenamingDocId(null);
                                }}
                              />
                            ) : (
                              <span title={doc.title}>{doc.title}</span>
                            )}
                          </div>

                          <div className="drive-file-path-row">
                            <Building2 size={11} />
                            <span title={doc.orgPath.length > 0 ? doc.orgPath.join(' / ') : '未归类文件'}>
                              {doc.orgPath.length > 0 ? doc.orgPath.join(' / ') : '未归类文件'}
                            </span>
                          </div>

                          <div className="drive-file-card-foot">
                            <div className="drive-file-foot-meta">
                              <span className={`mini-role role-${doc.role}`}>
                                {ROLE_LABELS[doc.role]}
                              </span>
                              <span className="drive-file-ver">
                                v{doc.latestVersionNo} · {formatRelativeTime(doc.updatedAt)}
                              </span>
                            </div>

                            <div
                              className="drive-card-hover-actions"
                              onClick={(e) => e.stopPropagation()}
                            >
                              {scope === 'active' ? (
                                <>
                                  <button
                                    type="button"
                                    className="drive-card-mini-btn"
                                    title="打开编辑"
                                    onClick={() => onOpenDoc(doc.id)}
                                  >
                                    <ExternalLink size={12} />
                                  </button>
                                  <button
                                    type="button"
                                    className="drive-card-mini-btn"
                                    title="文档权限"
                                    onClick={() => onManageDocAcl(doc)}
                                  >
                                    <Shield size={12} />
                                  </button>
                                  {canEditDoc && (
                                    <button
                                      type="button"
                                      className="drive-card-mini-btn"
                                      title="移动到目录"
                                      onClick={() => onRequestMoveDocs([doc])}
                                    >
                                      <FolderInput size={12} />
                                    </button>
                                  )}
                                  {canEditDoc && (
                                    <button
                                      type="button"
                                      className="drive-card-mini-btn"
                                      title="重命名"
                                      onClick={() => {
                                        setRenamingDocId(doc.id);
                                        setDocRenameDraft(doc.title);
                                      }}
                                    >
                                      <Pencil size={12} />
                                    </button>
                                  )}
                                  {canEditDoc && (
                                    <button
                                      type="button"
                                      className="drive-card-mini-btn danger"
                                      title="移入回收站"
                                      onClick={() => onDeleteDoc(doc)}
                                    >
                                      <Trash2 size={12} />
                                    </button>
                                  )}
                                </>
                              ) : (
                                <>
                                  {canEditDoc && (
                                    <button
                                      type="button"
                                      className="drive-card-mini-btn"
                                      title="恢复文档"
                                      onClick={() => void onRecoverDoc(doc)}
                                    >
                                      <RotateCcw size={12} />
                                    </button>
                                  )}
                                  {doc.role === 'owner' && (
                                    <button
                                      type="button"
                                      className="drive-card-mini-btn danger"
                                      title="彻底删除"
                                      onClick={() => onPermanentDeleteDoc(doc)}
                                    >
                                      <Trash2 size={12} />
                                    </button>
                                  )}
                                </>
                              )}
                            </div>
                          </div>
                        </article>
                      );
                    })}
                  </div>
                ) : (
                  <div className="drive-table-wrap">
                    <table className="drive-table">
                      <thead>
                        <tr>
                          <th style={{ width: 38 }}>
                            {scope === 'active' && editableDocs.length > 0 && (
                              <button
                                type="button"
                                className="drive-check-btn"
                                aria-label="全选"
                                onClick={() => {
                                  if (checkedDocIds.size === editableDocs.length) {
                                    setCheckedDocIds(new Set());
                                  } else {
                                    setCheckedDocIds(new Set(editableDocs.map((d) => d.id)));
                                  }
                                }}
                              >
                                {checkedDocIds.size === editableDocs.length &&
                                editableDocs.length > 0 ? (
                                  <CheckSquare size={14} />
                                ) : (
                                  <Square size={14} />
                                )}
                              </button>
                            )}
                          </th>
                          <th>文档名称</th>
                          <th style={{ width: 84 }}>类型</th>
                          <th style={{ width: 210 }}>所属组织路径</th>
                          <th style={{ width: 96 }}>我的权限</th>
                          <th style={{ width: 72 }}>版本</th>
                          <th style={{ width: 120 }}>更新时间</th>
                          <th style={{ width: 168, textAlign: 'right' }}>操作</th>
                        </tr>
                      </thead>
                      <tbody>
                        {sortedDocs.map((doc) => {
                          const canEditDoc = doc.role === 'owner' || doc.role === 'editor';
                          const isChecked = checkedDocIds.has(doc.id);
                          return (
                            <tr
                              key={doc.id}
                              className={isChecked ? 'checked' : ''}
                              draggable={scope === 'active' && canEditDoc}
                              onDragStart={(e) => {
                                draggingDocRef.current = doc;
                                setIsDraggingInternalDoc(true);
                                e.dataTransfer.setData('application/x-office-doc-id', doc.id);
                                e.dataTransfer.effectAllowed = 'move';
                              }}
                              onDragEnd={() => {
                                draggingDocRef.current = null;
                                setIsDraggingInternalDoc(false);
                                setActiveDropTarget(null);
                              }}
                              onClick={() => {
                                if (renamingDocId === doc.id) return;
                                if (scope === 'active') onOpenDoc(doc.id);
                              }}
                              onContextMenu={(e) => openDocContextMenu(e, doc)}
                            >
                              <td onClick={(e) => e.stopPropagation()}>
                                {scope === 'active' && canEditDoc && (
                                  <button
                                    type="button"
                                    className={`drive-check-btn ${isChecked ? 'checked' : ''}`}
                                    aria-label={isChecked ? '取消勾选' : '勾选文档'}
                                    onClick={() => toggleDocChecked(doc.id)}
                                  >
                                    {isChecked ? <CheckSquare size={14} /> : <Square size={14} />}
                                  </button>
                                )}
                              </td>
                              <td>
                                <div className="drive-table-title-cell">
                                  {renderDocIcon(doc.docType, 16)}
                                  {renamingDocId === doc.id ? (
                                    <input
                                      className="drive-inline-input"
                                      autoFocus
                                      value={docRenameDraft}
                                      onClick={(e) => e.stopPropagation()}
                                      onChange={(e) => setDocRenameDraft(e.target.value)}
                                      onBlur={() => void commitDocRename(doc)}
                                      onKeyDown={(e) => {
                                        if (e.key === 'Enter') void commitDocRename(doc);
                                        if (e.key === 'Escape') setRenamingDocId(null);
                                      }}
                                    />
                                  ) : (
                                    <span className="drive-table-doc-title" title={doc.title}>
                                      {doc.title}
                                    </span>
                                  )}
                                  {scope === 'active' && doc.isStarred && (
                                    <Star size={12} fill="#F59E0B" color="#F59E0B" />
                                  )}
                                </div>
                              </td>
                              <td>
                                <span className={`mini-type type-${doc.docType}`}>
                                  {DOC_TYPE_SHORT_LABELS[doc.docType]}
                                </span>
                              </td>
                              <td>
                                <span
                                  className="drive-table-path"
                                  title={
                                    doc.orgPath.length > 0 ? doc.orgPath.join(' / ') : '未归类文件'
                                  }
                                >
                                  {doc.orgPath.length > 0 ? doc.orgPath.join(' / ') : '未归类文件'}
                                </span>
                              </td>
                              <td>
                                <span className={`mini-role role-${doc.role}`}>
                                  {ROLE_LABELS[doc.role]}
                                </span>
                              </td>
                              <td className="drive-table-muted">v{doc.latestVersionNo}</td>
                              <td className="drive-table-muted">
                                {formatRelativeTime(doc.updatedAt)}
                              </td>
                              <td onClick={(e) => e.stopPropagation()}>
                                <div className="drive-table-actions">
                                  {scope === 'active' ? (
                                    <>
                                      <button
                                        type="button"
                                        className="drive-card-mini-btn"
                                        title="打开编辑"
                                        onClick={() => onOpenDoc(doc.id)}
                                      >
                                        <ExternalLink size={13} />
                                      </button>
                                      <button
                                        type="button"
                                        className="drive-card-mini-btn"
                                        title="文档权限"
                                        onClick={() => onManageDocAcl(doc)}
                                      >
                                        <Shield size={13} />
                                      </button>
                                      {canEditDoc && (
                                        <button
                                          type="button"
                                          className="drive-card-mini-btn"
                                          title="移动目录"
                                          onClick={() => onRequestMoveDocs([doc])}
                                        >
                                          <FolderInput size={13} />
                                        </button>
                                      )}
                                      {canEditDoc && (
                                        <button
                                          type="button"
                                          className="drive-card-mini-btn"
                                          title="重命名"
                                          onClick={() => {
                                            setRenamingDocId(doc.id);
                                            setDocRenameDraft(doc.title);
                                          }}
                                        >
                                          <Pencil size={13} />
                                        </button>
                                      )}
                                      {canEditDoc && (
                                        <button
                                          type="button"
                                          className="drive-card-mini-btn danger"
                                          title="移入回收站"
                                          onClick={() => onDeleteDoc(doc)}
                                        >
                                          <Trash2 size={13} />
                                        </button>
                                      )}
                                    </>
                                  ) : (
                                    <>
                                      {canEditDoc && (
                                        <button
                                          type="button"
                                          className="btn btn-ghost btn-sm"
                                          onClick={() => void onRecoverDoc(doc)}
                                        >
                                          <RotateCcw size={12} /> 恢复
                                        </button>
                                      )}
                                      {doc.role === 'owner' && (
                                        <button
                                          type="button"
                                          className="btn btn-ghost btn-sm"
                                          style={{ color: 'var(--danger)' }}
                                          onClick={() => onPermanentDeleteDoc(doc)}
                                        >
                                          <Trash2 size={12} /> 删除
                                        </button>
                                      )}
                                    </>
                                  )}
                                </div>
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                )}
              </section>
            </div>
          )}

          {/* Frosted Full-Canvas OS File Drop Overlay */}
          {canvasDropOverlay && (
            <div className={`drive-drop-overlay ${canvasDropOverlay.mode}`}>
              <div className="drive-drop-overlay-card">
                <div className="drive-drop-overlay-icon">
                  {canvasDropOverlay.mode === 'allowed' ? (
                    <UploadCloud size={36} />
                  ) : (
                    <Lock size={36} />
                  )}
                </div>
                {canvasDropOverlay.mode === 'allowed' ? (
                  <>
                    <h3>松开鼠标，立即上传导入至「{canvasDropOverlay.targetName}」</h3>
                    <p>自动识别文档类型并转换为多人实时协同文档，支持并发批量导入</p>
                    <div className="drive-drop-format-pills">
                      <span className="mini-type type-doc">.docx / .md / .txt / .html</span>
                      <span className="mini-type type-sheet">.xlsx / .csv / .tsv</span>
                      <span className="mini-type type-slide">.pptx</span>
                      <span className="mini-type type-pdf">.pdf</span>
                    </div>
                  </>
                ) : (
                  <>
                    <h3>「{canvasDropOverlay.targetName}」为只读权限，禁止上传文件</h3>
                    <p>
                      {canvasDropOverlay.reason ||
                        '请切换至具有「所有者」或「编辑者」权限的部门目录后再拖入文件。'}
                    </p>
                  </>
                )}
              </div>
            </div>
          )}
        </main>
      </div>

      {/* Non-Blocking Bottom-Right Upload Progress Tray */}
      {uploadTasks.length > 0 && (
        <aside className="drive-upload-tray" aria-label="文件上传导入队列">
          <div className="drive-upload-tray-header">
            <div className="drive-upload-tray-title">
              {uploadStats.active ? (
                <Loader2 size={15} className="spin-icon" />
              ) : uploadStats.error > 0 ? (
                <AlertCircle size={15} style={{ color: 'var(--danger)' }} />
              ) : (
                <CheckCircle2 size={15} style={{ color: 'var(--success)' }} />
              )}
              <span>
                {uploadStats.active
                  ? `正在导入 (${uploadStats.finished}/${uploadStats.total})`
                  : uploadStats.error > 0
                    ? `导入完成 · 成功 ${uploadStats.success}，失败 ${uploadStats.error}`
                    : `全部导入完成 (${uploadStats.success}/${uploadStats.total})`}
              </span>
            </div>
            <div className="drive-upload-tray-controls">
              <button
                type="button"
                className="drive-card-mini-btn"
                title={uploadTrayCollapsed ? '展开上传列表' : '折叠上传列表'}
                onClick={() => setUploadTrayCollapsed((v) => !v)}
              >
                {uploadTrayCollapsed ? <ChevronUp size={14} /> : <ChevronDown size={14} />}
              </button>
              {!uploadStats.active && (
                <button
                  type="button"
                  className="drive-card-mini-btn"
                  title="清空并关闭队列"
                  onClick={() => setUploadTasks([])}
                >
                  <X size={14} />
                </button>
              )}
            </div>
          </div>

          <div className="drive-upload-progress-track">
            <div
              className={`drive-upload-progress-fill ${uploadStats.error > 0 && !uploadStats.active ? 'has-error' : ''}`}
              style={{ width: `${uploadStats.pct}%` }}
            />
          </div>

          {!uploadTrayCollapsed && (
            <div className="drive-upload-tray-list">
              {uploadTasks.map((task) => (
                <div key={task.id} className={`drive-upload-row status-${task.status}`}>
                  <div className="drive-upload-row-icon">
                    {task.docType ? (
                      renderDocIcon(task.docType, 16)
                    ) : (
                      <AlertCircle size={16} style={{ color: 'var(--danger)' }} />
                    )}
                  </div>
                  <div className="drive-upload-row-info">
                    <div className="drive-upload-row-name" title={task.fileName}>
                      {task.fileName}
                    </div>
                    <div className="drive-upload-row-sub">
                      <span>{task.targetFolderName}</span>
                      <span>· {formatFileSize(task.fileSize)}</span>
                      {task.message && (
                        <span className={`drive-upload-msg ${task.status}`}>· {task.message}</span>
                      )}
                    </div>
                  </div>
                  <div className="drive-upload-row-action">
                    {task.status === 'queued' && (
                      <span className="drive-upload-pill queued">排队</span>
                    )}
                    {task.status === 'uploading' && (
                      <span className="drive-upload-pill uploading">
                        <Loader2 size={11} className="spin-icon" /> 导入中
                      </span>
                    )}
                    {task.status === 'success' && task.createdDocId && (
                      <button
                        type="button"
                        className="btn btn-ghost btn-sm drive-upload-open-btn"
                        onClick={() => onOpenDoc(task.createdDocId!)}
                      >
                        打开
                      </button>
                    )}
                    {task.status === 'error' && (
                      <>
                        {task.docType ? (
                          <button
                            type="button"
                            className="btn btn-ghost btn-sm drive-upload-retry-btn"
                            onClick={() => handleRetryUploadTask(task.id)}
                          >
                            <RotateCw size={11} /> 重试
                          </button>
                        ) : (
                          <span className="drive-upload-pill error">失败</span>
                        )}
                      </>
                    )}
                  </div>
                </div>
              ))}
            </div>
          )}
        </aside>
      )}

      {/* Right-click Context Menu */}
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
}
