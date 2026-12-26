import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import type { DocType, OrgNodeDto, OrgNodeType } from '@online-office/shared-schema';
import {
  ArrowRight,
  ArrowUpDown,
  Building2,
  ChevronDown,
  ChevronRight,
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
  LayoutTemplate,
  Link2,
  Lock,
  Pencil,
  Plus,
  Presentation,
  RefreshCw,
  RotateCcw,
  Search,
  Shield,
  Star,
  Trash2,
  UploadCloud,
  Users,
  X,
} from 'lucide-react';
import type { DocListItem } from '../api';
import { ROLE_LABELS, formatRelativeTime } from '../i18n';
import { ContextMenu, type ContextMenuItem } from './ContextMenu';
import { ORG_NODE_TYPE_LABELS, type OrgSelection } from './OrgTreePanel';
import type { ToastTone } from './ToastStack';
import type { ActiveEditorSummary } from './UnifiedTopbar';

export interface UnifiedSidebarProps {
  viewMode: 'drive' | 'workspace';
  width: number;
  collapsed: boolean;
  isDraggingInternalDoc: boolean;
  draggingDocIds?: string[];
  orgNodes: OrgNodeDto[];
  expandedIds: Set<string>;
  onToggleExpand: (nodeId: string) => void;
  onAutoExpandNode: (nodeId: string) => void;
  allOrgDocCount: number;
  unassignedDocCount: number;
  canCreateRootFolder: boolean;
  canUploadUnassigned: boolean;
  selectedOrg: OrgSelection;
  onSelectOrg: (sel: OrgSelection) => void;
  scope: 'active' | 'trash';
  onChangeScope: (scope: 'active' | 'trash') => void;
  filterTab: 'all' | 'starred' | DocType;
  onChangeFilterTab: (tab: 'all' | 'starred' | DocType) => void;
  searchQuery: string;
  onChangeSearchQuery: (q: string) => void;
  searchInputRef?: React.RefObject<HTMLInputElement | null>;
  docs: DocListItem[];
  sortBy: 'updated' | 'title' | 'created';
  onCycleSort: () => void;
  selectedDocId: string | null;
  activeEditorDoc: ActiveEditorSummary | null;
  onResumeEditor: () => void;
  onOpenDoc: (docId: string) => void;
  onCreateDoc: (docType: DocType, targetFolderId?: string | null) => void;
  onOpenExcelTemplates: (targetFolderId?: string | null) => void;
  onOpenUpload: (targetFolderId?: string | null) => void;
  onCreateOrgNode: (parent: OrgNodeDto | null) => void;
  onRenameOrgNode: (node: OrgNodeDto, nextName: string) => Promise<void>;
  onDeleteOrgNode: (node: OrgNodeDto) => void;
  onManageFolderAcl: (node: OrgNodeDto) => void;
  onManageDocAcl: (doc: DocListItem) => void;
  onDropDocsToOrg: (docIds: string[], targetNodeId: string | null) => Promise<void>;
  onUploadFilesToFolder: (
    files: FileList | File[],
    targetNodeId: string | null,
    targetName: string,
  ) => void;
  onRequestMoveDocs: (docs: DocListItem[]) => void;
  onRenameDoc: (docId: string, nextTitle: string) => Promise<void>;
  onToggleStarDoc: (doc: DocListItem) => Promise<void>;
  onDuplicateDoc: (doc: DocListItem) => Promise<void>;
  onDeleteDoc: (doc: DocListItem) => void;
  onRecoverDoc: (doc: DocListItem) => Promise<void>;
  onPermanentDeleteDoc: (doc: DocListItem) => void;
  onCopyShareLink: (docId: string, title: string) => void;
  onRefreshAll: () => Promise<void>;
  onNotify: (msg: string, tone?: ToastTone) => void;
  onDraggingDocsChange?: (docIds: string[] | null) => void;
}

interface ActiveDropState {
  key: string;
  state: 'allowed' | 'forbidden';
  kind: 'move' | 'upload';
}

const SPRING_EXPAND_DELAY_MS = 550;
const REJECT_SHAKE_MS = 460;

const QUICK_FILTER_CHIPS: Array<{
  key: 'all' | 'starred' | DocType;
  label: string;
  title: string;
}> = [
  { key: 'all', label: '全部', title: '显示全部文档' },
  { key: 'starred', label: '收藏', title: '只看星标收藏文档' },
  { key: 'doc', label: 'W', title: '只看 Word 协同文档' },
  { key: 'sheet', label: 'E', title: '只看 Excel 协同表格' },
  { key: 'slide', label: 'P', title: '只看 PPT 演示文稿' },
  { key: 'pdf', label: 'PDF', title: '只看 PDF 批注文档' },
];

function renderDocTypeIcon(type: DocType, size = 14) {
  if (type === 'doc') return <FileText size={size} className="shell-doc-icon doc" />;
  if (type === 'sheet') return <FileSpreadsheet size={size} className="shell-doc-icon sheet" />;
  if (type === 'slide') return <Presentation size={size} className="shell-doc-icon slide" />;
  return <FileType2 size={size} className="shell-doc-icon pdf" />;
}

function renderOrgNodeIcon(type: OrgNodeType, size = 14) {
  if (type === 'department') return <Building2 size={size} className="shell-org-icon dept" />;
  if (type === 'team') return <Users size={size} className="shell-org-icon team" />;
  return <Folder size={size} className="shell-org-icon folder" />;
}

export function UnifiedSidebar({
  viewMode,
  width,
  collapsed,
  isDraggingInternalDoc,
  draggingDocIds,
  orgNodes,
  expandedIds,
  onToggleExpand,
  onAutoExpandNode,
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
  searchQuery,
  onChangeSearchQuery,
  searchInputRef,
  docs,
  sortBy,
  onCycleSort,
  selectedDocId,
  activeEditorDoc,
  onResumeEditor,
  onOpenDoc,
  onCreateDoc,
  onOpenExcelTemplates,
  onOpenUpload,
  onCreateOrgNode,
  onRenameOrgNode,
  onDeleteOrgNode,
  onManageFolderAcl,
  onManageDocAcl,
  onDropDocsToOrg,
  onUploadFilesToFolder,
  onRequestMoveDocs,
  onRenameDoc,
  onToggleStarDoc,
  onDuplicateDoc,
  onDeleteDoc,
  onRecoverDoc,
  onPermanentDeleteDoc,
  onCopyShareLink,
  onRefreshAll,
  onNotify,
  onDraggingDocsChange,
}: UnifiedSidebarProps) {
  const asideNodeRef = useRef<HTMLElement | null>(null);
  const newMenuRef = useRef<HTMLDivElement | null>(null);
  const newPopoverRef = useRef<HTMLDivElement | null>(null);

  const [newMenuOpen, setNewMenuOpen] = useState(false);
  const [newPopoverPos, setNewPopoverPos] = useState<{ top: number; left: number }>({
    top: 96,
    left: 10,
  });
  const [orgSectionCollapsed, setOrgSectionCollapsed] = useState(false);
  const [refreshing, setRefreshing] = useState(false);

  // IME-safe inline rename states (Org & Doc)
  const [renamingOrgId, setRenamingOrgId] = useState<string | null>(null);
  const [orgRenameDraft, setOrgRenameDraft] = useState('');
  const orgComposingRef = useRef(false);
  const orgRenameSettledRef = useRef(false);

  const [renamingDocId, setRenamingDocId] = useState<string | null>(null);
  const [docRenameDraft, setDocRenameDraft] = useState('');
  const docComposingRef = useRef(false);
  const docRenameSettledRef = useRef(false);

  // Context menu state
  const [contextMenu, setContextMenu] = useState<{
    x: number;
    y: number;
    items: ContextMenuItem[];
  } | null>(null);

  // Dual-mode D&D state
  const localDraggingDocIdsRef = useRef<string[] | null>(null);
  const [localDraggingActive, setLocalDraggingActive] = useState(false);
  const [dropTarget, setDropTarget] = useState<ActiveDropState | null>(null);
  const [rejectedKey, setRejectedKey] = useState<string | null>(null);
  const springExpandRef = useRef<{ key: string; timer: ReturnType<typeof setTimeout> } | null>(
    null,
  );
  const rejectTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);

  // Sync `inert` attribute via ref callback + effect so keyboard focus never enters collapsed sidebar
  const setAsideRef = useCallback(
    (el: HTMLElement | null) => {
      asideNodeRef.current = el;
      if (el) {
        (el as HTMLElement & { inert: boolean }).inert = collapsed;
      }
    },
    [collapsed],
  );

  useEffect(() => {
    const el = asideNodeRef.current;
    if (el) {
      (el as HTMLElement & { inert: boolean }).inert = collapsed;
    }
    if (collapsed) {
      setNewMenuOpen(false);
      setContextMenu(null);
    }
  }, [collapsed]);

  // Position & close "+ 新建" portaled popover cleanly without sidebar overflow clipping
  useLayoutEffect(() => {
    if (!newMenuOpen) return;
    const updatePosition = () => {
      const trigger = newMenuRef.current;
      if (!trigger) return;
      const rect = trigger.getBoundingClientRect();
      const popWidth = 252;
      const clampedLeft = Math.max(8, Math.min(rect.left, window.innerWidth - popWidth - 8));
      const clampedTop = Math.min(rect.bottom + 6, Math.max(8, window.innerHeight - 280));
      setNewPopoverPos({ top: clampedTop, left: clampedLeft });
    };
    updatePosition();
    window.addEventListener('resize', updatePosition);
    return () => window.removeEventListener('resize', updatePosition);
  }, [newMenuOpen]);

  useEffect(() => {
    if (!newMenuOpen) return;
    const onDown = (e: MouseEvent) => {
      const target = e.target as Node;
      if (
        newMenuRef.current?.contains(target) ||
        newPopoverRef.current?.contains(target)
      ) {
        return;
      }
      setNewMenuOpen(false);
    };
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setNewMenuOpen(false);
    };
    window.addEventListener('mousedown', onDown);
    window.addEventListener('keydown', onKey);
    return () => {
      window.removeEventListener('mousedown', onDown);
      window.removeEventListener('keydown', onKey);
    };
  }, [newMenuOpen]);

  const cancelSpringExpand = useCallback((onlyKey?: string) => {
    const cur = springExpandRef.current;
    if (!cur) return;
    if (onlyKey && cur.key !== onlyKey) return;
    clearTimeout(cur.timer);
    springExpandRef.current = null;
  }, []);

  const clearDragUi = useCallback(() => {
    cancelSpringExpand();
    setDropTarget(null);
    if (localDraggingDocIdsRef.current) {
      localDraggingDocIdsRef.current = null;
      setLocalDraggingActive(false);
      onDraggingDocsChange?.(null);
    }
  }, [cancelSpringExpand, onDraggingDocsChange]);

  // Global dragend/drop cleanup & timer unmount cleanup
  useEffect(() => {
    window.addEventListener('dragend', clearDragUi);
    window.addEventListener('drop', clearDragUi);
    return () => {
      window.removeEventListener('dragend', clearDragUi);
      window.removeEventListener('drop', clearDragUi);
      cancelSpringExpand();
      if (rejectTimerRef.current) clearTimeout(rejectTimerRef.current);
    };
  }, [clearDragUi, cancelSpringExpand]);

  const triggerRejectedShake = useCallback((key: string) => {
    if (rejectTimerRef.current) clearTimeout(rejectTimerRef.current);
    setRejectedKey(null);
    window.requestAnimationFrame(() => {
      setRejectedKey(key);
      rejectTimerRef.current = setTimeout(() => {
        setRejectedKey((prev) => (prev === key ? null : prev));
        rejectTimerRef.current = null;
      }, REJECT_SHAKE_MS);
    });
  }, []);

  // Hierarchy lookup maps
  const orgById = useMemo(() => new Map(orgNodes.map((n) => [n.id, n])), [orgNodes]);

  const childrenByParent = useMemo(() => {
    const map = new Map<string | null, OrgNodeDto[]>();
    for (const node of orgNodes) {
      const parentKey = node.parentId ?? null;
      const list = map.get(parentKey) ?? [];
      list.push(node);
      map.set(parentKey, list);
    }
    return map;
  }, [orgNodes]);

  const activeFolderId =
    scope === 'active' && selectedOrg !== 'all' && selectedOrg !== 'unassigned'
      ? selectedOrg
      : null;

  const activeFolder = activeFolderId ? (orgById.get(activeFolderId) ?? null) : null;

  const activeFolderWritable = Boolean(
    activeFolder && activeFolder.canWrite !== false && !activeFolder.isTraverseOnly,
  );

  const writableActiveFolderId = activeFolderWritable ? activeFolderId : null;
  const canCreateFolderAction = activeFolder ? activeFolderWritable : canCreateRootFolder;

  const effectiveDraggingInternal = isDraggingInternalDoc || localDraggingActive;
  const effectiveDragCount =
    localDraggingDocIdsRef.current?.length ?? draggingDocIds?.length ?? 1;

  // Dual-mode D&D payload helpers
  const hasInternalDocPayload = (e: React.DragEvent): boolean => {
    if (effectiveDraggingInternal) return true;
    const types = Array.from(e.dataTransfer.types);
    return (
      types.includes('application/x-office-doc-ids') ||
      types.includes('application/x-office-doc-id')
    );
  };

  const hasExternalFilesPayload = (e: React.DragEvent): boolean => {
    if (hasInternalDocPayload(e)) return false;
    return Array.from(e.dataTransfer.types).includes('Files');
  };

  const extractDroppedDocIds = (e: React.DragEvent): string[] => {
    const rawMulti = e.dataTransfer.getData('application/x-office-doc-ids');
    if (rawMulti) {
      try {
        const parsed: unknown = JSON.parse(rawMulti);
        if (Array.isArray(parsed)) {
          const ids = parsed.filter((id): id is string => typeof id === 'string' && id.length > 0);
          if (ids.length > 0) return ids;
        }
      } catch {
        // Fallback to single ID
      }
    }
    const singleId = e.dataTransfer.getData('application/x-office-doc-id');
    if (singleId) return [singleId];
    if (localDraggingDocIdsRef.current && localDraggingDocIdsRef.current.length > 0) {
      return [...localDraggingDocIdsRef.current];
    }
    if (draggingDocIds && draggingDocIds.length > 0) {
      return [...draggingDocIds];
    }
    return [];
  };

  const handleTargetDragOver = (
    e: React.DragEvent,
    targetKey: string,
    writable: boolean,
    springExpandNodeId?: string | null,
  ) => {
    const isInternal = hasInternalDocPayload(e);
    const isExternal = !isInternal && hasExternalFilesPayload(e);
    if (!isInternal && !isExternal) return;

    e.preventDefault();
    e.stopPropagation();

    const kind: 'move' | 'upload' = isExternal ? 'upload' : 'move';
    e.dataTransfer.dropEffect = writable ? (isExternal ? 'copy' : 'move') : 'none';
    const nextState: 'allowed' | 'forbidden' = writable ? 'allowed' : 'forbidden';

    setDropTarget((prev) =>
      prev && prev.key === targetKey && prev.state === nextState && prev.kind === kind
        ? prev
        : { key: targetKey, state: nextState, kind },
    );

    if (springExpandNodeId) {
      if (!springExpandRef.current || springExpandRef.current.key !== targetKey) {
        cancelSpringExpand();
        const timer = setTimeout(() => {
          springExpandRef.current = null;
          onAutoExpandNode(springExpandNodeId);
        }, SPRING_EXPAND_DELAY_MS);
        springExpandRef.current = { key: targetKey, timer };
      }
    }
  };

  const handleTargetDragLeave = (e: React.DragEvent, targetKey: string) => {
    if (e.currentTarget.contains(e.relatedTarget as Node | null)) return;
    cancelSpringExpand(targetKey);
    setDropTarget((prev) => (prev?.key === targetKey ? null : prev));
  };

  const handleTargetDrop = (
    e: React.DragEvent,
    targetKey: string,
    targetNodeId: string | null,
    writable: boolean,
    targetName: string,
  ) => {
    e.preventDefault();
    e.stopPropagation();
    cancelSpringExpand();
    setDropTarget(null);

    const droppedDocIds = extractDroppedDocIds(e);
    if (droppedDocIds.length > 0) {
      localDraggingDocIdsRef.current = null;
      setLocalDraggingActive(false);
      onDraggingDocsChange?.(null);

      if (!writable) {
        triggerRejectedShake(targetKey);
        onNotify(`「${targetName}」为只读权限，无法将文档移入该目录`, 'warning');
        return;
      }
      void onDropDocsToOrg(droppedDocIds, targetNodeId);
      return;
    }

    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
      if (!writable) {
        triggerRejectedShake(targetKey);
        onNotify(`「${targetName}」为只读权限，禁止上传文件到此目录`, 'warning');
        return;
      }
      onUploadFilesToFolder(e.dataTransfer.files, targetNodeId, targetName);
    }
  };

  // IME-safe inline rename handlers (Org)
  const startOrgRename = (node: OrgNodeDto) => {
    orgRenameSettledRef.current = false;
    orgComposingRef.current = false;
    setRenamingOrgId(node.id);
    setOrgRenameDraft(node.name);
  };

  const commitOrgRename = async (node: OrgNodeDto) => {
    if (orgRenameSettledRef.current) return;
    orgRenameSettledRef.current = true;
    const trimmed = orgRenameDraft.trim();
    setRenamingOrgId(null);
    if (!trimmed || trimmed === node.name) return;
    await onRenameOrgNode(node, trimmed);
  };

  // IME-safe inline rename handlers (Doc)
  const startDocRename = (doc: DocListItem) => {
    docRenameSettledRef.current = false;
    docComposingRef.current = false;
    setRenamingDocId(doc.id);
    setDocRenameDraft(doc.title);
  };

  const commitDocRename = async (doc: DocListItem) => {
    if (docRenameSettledRef.current) return;
    docRenameSettledRef.current = true;
    const trimmed = docRenameDraft.trim();
    setRenamingDocId(null);
    if (!trimmed || trimmed === doc.title) return;
    await onRenameDoc(doc.id, trimmed);
  };

  // Context Menu builders
  const openOrgContextMenu = (e: React.MouseEvent, node: OrgNodeDto) => {
    e.preventDefault();
    e.stopPropagation();
    const canWrite = node.canWrite !== false && !node.isTraverseOnly;
    const canManage = node.canManage === true && !node.isTraverseOnly;
    const items: ContextMenuItem[] = [
      {
        id: 'org-enter',
        label: `进入「${node.name}」`,
        icon: <FolderOpen size={14} />,
        onClick: () => {
          onChangeScope('active');
          if (filterTab === 'starred') onChangeFilterTab('all');
          onSelectOrg(node.id);
        },
      },
      ...(!node.isTraverseOnly
        ? [
            {
              id: 'org-acl',
              label: canManage ? '管理目录权限...' : '查看目录权限',
              icon: <Shield size={14} />,
              onClick: () => onManageFolderAcl(node),
            },
          ]
        : []),
      ...(canWrite
        ? [
            {
              id: 'org-new-doc',
              label: '在此新建文档',
              icon: <Plus size={14} />,
              dividerBefore: true,
              onClick: () => onCreateDoc('doc', node.id),
            },
            {
              id: 'org-new-sub',
              label: '新建下级小组 / 目录',
              icon: <FolderPlus size={14} />,
              onClick: () => {
                onAutoExpandNode(node.id);
                onCreateOrgNode(node);
              },
            },
          ]
        : []),
      ...(canManage
        ? [
            {
              id: 'org-rename',
              label: '重命名目录',
              icon: <Pencil size={14} />,
              dividerBefore: true,
              onClick: () => startOrgRename(node),
            },
            {
              id: 'org-delete',
              label: '删除目录（文档自动保留）',
              icon: <Trash2 size={14} />,
              danger: true,
              onClick: () => onDeleteOrgNode(node),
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
        label: doc.role === 'owner' ? '协作成员权限管理' : '查看文档权限',
        icon: <Shield size={14} />,
        onClick: () => onManageDocAcl(doc),
      },
      ...(canEditDoc
        ? [
            {
              id: 'doc-move',
              label: '移动到组织部门...',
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
              onClick: () => startDocRename(doc),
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

  const renderDropBadge = (targetKey: string) => {
    if (!dropTarget || dropTarget.key !== targetKey) return null;
    if (dropTarget.state === 'forbidden') {
      return <span className="shell-drop-badge forbidden">只读</span>;
    }
    if (dropTarget.kind === 'upload') {
      return <span className="shell-drop-badge allowed">松开上传</span>;
    }
    return (
      <span className="shell-drop-badge allowed">
        {effectiveDragCount > 1 ? `移入 ${effectiveDragCount} 份` : '松开移入'}
      </span>
    );
  };

  const renderOrgTree = (parentId: string | null, depth: number) => {
    const list = childrenByParent.get(parentId) ?? [];
    if (list.length === 0) return null;

    return list.map((node) => {
      const children = childrenByParent.get(node.id) ?? [];
      const hasChildren = children.length > 0;
      const isExpanded = expandedIds.has(node.id);
      const isSelected = scope === 'active' && selectedOrg === node.id && filterTab !== 'starred';
      const canWrite = node.canWrite !== false && !node.isTraverseOnly;
      const canManage = node.canManage === true && !node.isTraverseOnly;
      const isReadOnly = !canWrite;
      const rowKey = `org:${node.id}`;
      const rowDropState = dropTarget?.key === rowKey ? dropTarget.state : undefined;
      const isRenaming = renamingOrgId === node.id;

      return (
        <div key={node.id} className="shell-org-branch">
          <div
            role="treeitem"
            aria-expanded={hasChildren ? isExpanded : undefined}
            aria-selected={isSelected}
            tabIndex={0}
            className={`shell-org-row ${isSelected ? 'active' : ''} ${isReadOnly ? 'readonly' : ''} ${isRenaming ? 'renaming' : ''}`}
            style={{ '--depth': depth } as React.CSSProperties}
            data-drop-state={rowDropState}
            data-drop-rejected={rejectedKey === rowKey ? 'true' : undefined}
            data-drag-dimmed={effectiveDraggingInternal && isReadOnly ? 'true' : undefined}
            data-drag-ready={effectiveDraggingInternal && canWrite ? 'true' : undefined}
            onClick={() => {
              if (isRenaming) return;
              onChangeScope('active');
              if (filterTab === 'starred') onChangeFilterTab('all');
              onSelectOrg(node.id);
              if (hasChildren && !isExpanded) onToggleExpand(node.id);
            }}
            onKeyDown={(e) => {
              if (isRenaming || e.target !== e.currentTarget) return;
              if (e.key === 'Enter' || e.key === ' ') {
                e.preventDefault();
                onChangeScope('active');
                if (filterTab === 'starred') onChangeFilterTab('all');
                onSelectOrg(node.id);
              } else if (e.key === 'ArrowRight' && hasChildren && !isExpanded) {
                e.preventDefault();
                onToggleExpand(node.id);
              } else if (e.key === 'ArrowLeft' && hasChildren && isExpanded) {
                e.preventDefault();
                onToggleExpand(node.id);
              } else if (e.key === 'F2' && canManage) {
                e.preventDefault();
                startOrgRename(node);
              }
            }}
            onContextMenu={(e) => openOrgContextMenu(e, node)}
            onDragOver={(e) =>
              handleTargetDragOver(
                e,
                rowKey,
                canWrite,
                hasChildren && !isExpanded ? node.id : null,
              )
            }
            onDragLeave={(e) => handleTargetDragLeave(e, rowKey)}
            onDrop={(e) => handleTargetDrop(e, rowKey, node.id, canWrite, node.name)}
            title={
              isReadOnly
                ? `${ORG_NODE_TYPE_LABELS[node.nodeType]}：${node.name}（只读权限 · 共 ${node.totalDocCount} 份文档）`
                : `${ORG_NODE_TYPE_LABELS[node.nodeType]}：${node.name}（共 ${node.totalDocCount} 份文档 · 支持拖入文档或本地文件）`
            }
          >
            <button
              type="button"
              className={`shell-org-chevron ${hasChildren ? '' : 'empty'}`}
              tabIndex={-1}
              aria-label={hasChildren ? (isExpanded ? '收起子目录' : '展开子目录') : undefined}
              onClick={(e) => {
                e.stopPropagation();
                if (hasChildren) onToggleExpand(node.id);
              }}
            >
              {hasChildren ? (
                isExpanded ? (
                  <ChevronDown size={12} />
                ) : (
                  <ChevronRight size={12} />
                )
              ) : (
                <span className="shell-org-leaf-dot" />
              )}
            </button>

            {renderOrgNodeIcon(node.nodeType, 14)}

            {isRenaming ? (
              <input
                className="shell-inline-input"
                autoFocus
                value={orgRenameDraft}
                onClick={(e) => e.stopPropagation()}
                onFocus={(e) => e.currentTarget.select()}
                onChange={(e) => setOrgRenameDraft(e.target.value)}
                onCompositionStart={() => {
                  orgComposingRef.current = true;
                }}
                onCompositionEnd={() => {
                  orgComposingRef.current = false;
                }}
                onBlur={() => void commitOrgRename(node)}
                onKeyDown={(e) => {
                  if (e.nativeEvent.isComposing || orgComposingRef.current || e.keyCode === 229) {
                    return;
                  }
                  if (e.key === 'Enter') {
                    e.preventDefault();
                    e.stopPropagation();
                    void commitOrgRename(node);
                  } else if (e.key === 'Escape') {
                    e.preventDefault();
                    e.stopPropagation();
                    orgRenameSettledRef.current = true;
                    setRenamingOrgId(null);
                  }
                }}
              />
            ) : (
              <span className="shell-org-name">{node.name}</span>
            )}

            {isReadOnly && !isRenaming && (
              <span className="shell-lock-glyph" title="只读目录">
                <Lock size={11} />
              </span>
            )}

            {renderDropBadge(rowKey) ?? (
              !isRenaming && <span className="shell-count-badge">{node.totalDocCount}</span>
            )}

            {!isRenaming && !dropTarget && (
              <div
                className="shell-org-hover-actions"
                onClick={(e) => e.stopPropagation()}
              >
                {!node.isTraverseOnly && (
                  <button
                    type="button"
                    className="shell-row-mini-btn"
                    title={canManage ? `管理「${node.name}」权限` : `查看「${node.name}」权限`}
                    aria-label={`管理${node.name}权限`}
                    onClick={() => onManageFolderAcl(node)}
                  >
                    <Shield size={12} />
                  </button>
                )}
                {canWrite && (
                  <button
                    type="button"
                    className="shell-row-mini-btn"
                    title={`在「${node.name}」下新建子级`}
                    aria-label={`在${node.name}下新建子级`}
                    onClick={() => {
                      onAutoExpandNode(node.id);
                      onCreateOrgNode(node);
                    }}
                  >
                    <FolderPlus size={12} />
                  </button>
                )}
                {canManage && (
                  <button
                    type="button"
                    className="shell-row-mini-btn"
                    title="重命名"
                    aria-label={`重命名${node.name}`}
                    onClick={() => startOrgRename(node)}
                  >
                    <Pencil size={12} />
                  </button>
                )}
              </div>
            )}
          </div>

          {hasChildren && isExpanded && (
            <div
              className="shell-org-children"
              role="group"
              style={{ '--depth': depth } as React.CSSProperties}
            >
              {renderOrgTree(node.id, depth + 1)}
            </div>
          )}
        </div>
      );
    });
  };

  const handleRefreshClick = async () => {
    if (refreshing) return;
    setRefreshing(true);
    try {
      await onRefreshAll();
    } finally {
      setRefreshing(false);
    }
  };

  const unassignedKey = 'virtual:unassigned';
  const unassignedDropState =
    dropTarget?.key === unassignedKey ? dropTarget.state : undefined;

  const isOrgExpandedVisible = viewMode === 'drive' || !orgSectionCollapsed;

  return (
    <aside
      ref={setAsideRef}
      className={`shell-sidebar ${collapsed ? 'is-collapsed' : ''}`}
      style={{ width: collapsed ? 0 : width }}
      aria-hidden={collapsed || undefined}
      aria-label="空间与文档导航"
    >
      <div className="shell-sidebar-inner">
        {/* Top Action Row */}
        <div className="shell-sidebar-actions">
          <div className="shell-new-wrap" ref={newMenuRef}>
            <div className="shell-split-new-group">
              <button
                type="button"
                className="shell-btn-new-main"
                onClick={() => setNewMenuOpen((v) => !v)}
                aria-haspopup="menu"
                aria-expanded={newMenuOpen}
                title={
                  writableActiveFolderId && activeFolder
                    ? `在「${activeFolder.name}」中新建文档或目录`
                    : '新建办公全家桶文档或目录'
                }
              >
                <Plus size={14} />
                <span>新建</span>
              </button>
              <button
                type="button"
                className="shell-btn-new-caret"
                onClick={() => setNewMenuOpen((v) => !v)}
                aria-label="展开新建菜单"
                aria-haspopup="menu"
                aria-expanded={newMenuOpen}
              >
                <ChevronDown size={13} />
              </button>
            </div>

            {newMenuOpen &&
              typeof document !== 'undefined' &&
              createPortal(
                <div
                  ref={newPopoverRef}
                  className="shell-new-popover"
                  style={{ top: newPopoverPos.top, left: newPopoverPos.left }}
                  role="menu"
                >
                  <button
                    type="button"
                    role="menuitem"
                    onClick={() => {
                      setNewMenuOpen(false);
                      onCreateDoc('doc', writableActiveFolderId);
                    }}
                  >
                    <FileText size={15} className="shell-doc-icon doc" />
                    <div>
                      <strong>Word 协同文档</strong>
                      <span>A4 排版 · 实时大纲 · .docx 导出</span>
                    </div>
                  </button>
                  <button
                    type="button"
                    role="menuitem"
                    onClick={() => {
                      setNewMenuOpen(false);
                      onCreateDoc('sheet', writableActiveFolderId);
                    }}
                  >
                    <FileSpreadsheet size={15} className="shell-doc-icon sheet" />
                    <div>
                      <strong>Excel 协同表格</strong>
                      <span>公式引擎 · 图表 · .xlsx 导出</span>
                    </div>
                  </button>
                  <button
                    type="button"
                    role="menuitem"
                    onClick={() => {
                      setNewMenuOpen(false);
                      onCreateDoc('slide', writableActiveFolderId);
                    }}
                  >
                    <Presentation size={15} className="shell-doc-icon slide" />
                    <div>
                      <strong>PPT 演示文稿</strong>
                      <span>元素协同 · 磁吸对齐 · F5 放映</span>
                    </div>
                  </button>
                  <button
                    type="button"
                    role="menuitem"
                    onClick={() => {
                      setNewMenuOpen(false);
                      onCreateDoc('pdf', writableActiveFolderId);
                    }}
                  >
                    <FileType2 size={15} className="shell-doc-icon pdf" />
                    <div>
                      <strong>PDF 批注文档</strong>
                      <span>连续阅读 · 划词批注 · 双模式导出</span>
                    </div>
                  </button>

                  <div className="shell-popover-divider" />

                  <button
                    type="button"
                    role="menuitem"
                    onClick={() => {
                      setNewMenuOpen(false);
                      onOpenExcelTemplates(writableActiveFolderId);
                    }}
                  >
                    <LayoutTemplate size={15} className="shell-doc-icon sheet" />
                    <div>
                      <strong>10 套 Excel 企业模板</strong>
                      <span>预算看板 · 甘特图 · OKR · CRM</span>
                    </div>
                  </button>

                  {canCreateFolderAction && (
                    <>
                      <div className="shell-popover-divider" />
                      <button
                        type="button"
                        role="menuitem"
                        onClick={() => {
                          setNewMenuOpen(false);
                          onCreateOrgNode(activeFolderWritable ? activeFolder : null);
                        }}
                      >
                        <FolderPlus size={15} className="shell-org-icon dept" />
                        <div>
                          <strong>{activeFolderWritable ? '新建下级子目录' : '新建部门目录'}</strong>
                          <span>
                            {activeFolderWritable && activeFolder
                              ? `创建在「${activeFolder.name}」下`
                              : '创建企业一级组织部门'}
                          </span>
                        </div>
                      </button>
                    </>
                  )}
                </div>,
                document.body,
              )}
          </div>

          <button
            type="button"
            className="shell-btn-upload"
            onClick={() => onOpenUpload(writableActiveFolderId)}
            title={
              writableActiveFolderId && activeFolder
                ? `上传本地文件到「${activeFolder.name}」（Ctrl+Alt+U）`
                : '批量上传本地 Word / Excel / PPT / PDF 文件（Ctrl+Alt+U）'
            }
          >
            <UploadCloud size={14} />
            <span>上传</span>
          </button>
        </div>

        {/* Virtual Space Navigation */}
        <nav className="shell-nav-group" aria-label="快捷空间视图">
          <button
            type="button"
            className={`shell-nav-item ${scope === 'active' && selectedOrg === 'all' && filterTab !== 'starred' ? 'active' : ''}`}
            onClick={() => {
              onChangeScope('active');
              if (filterTab === 'starred') onChangeFilterTab('all');
              onSelectOrg('all');
            }}
          >
            <HardDrive size={15} className="shell-nav-icon all" />
            <span className="shell-nav-label">全部空间</span>
            <span className="shell-count-badge">{allOrgDocCount}</span>
          </button>

          <button
            type="button"
            className={`shell-nav-item ${scope === 'active' && filterTab === 'starred' ? 'active' : ''}`}
            onClick={() => {
              onChangeScope('active');
              onSelectOrg('all');
              onChangeFilterTab('starred');
            }}
          >
            <Star size={15} className="shell-nav-icon star" />
            <span className="shell-nav-label">星标收藏</span>
          </button>

          <div
            role="button"
            tabIndex={0}
            className={`shell-nav-item ${scope === 'active' && selectedOrg === 'unassigned' && filterTab !== 'starred' ? 'active' : ''} ${!canUploadUnassigned ? 'readonly' : ''}`}
            data-drop-state={unassignedDropState}
            data-drop-rejected={rejectedKey === unassignedKey ? 'true' : undefined}
            data-drag-dimmed={effectiveDraggingInternal && !canUploadUnassigned ? 'true' : undefined}
            data-drag-ready={effectiveDraggingInternal && canUploadUnassigned ? 'true' : undefined}
            title={
              canUploadUnassigned
                ? '未归类文件（支持拖入文档移出组织或直接上传本地文件）'
                : '未归类文件（当前身份为只读权限）'
            }
            onClick={() => {
              onChangeScope('active');
              if (filterTab === 'starred') onChangeFilterTab('all');
              onSelectOrg('unassigned');
            }}
            onKeyDown={(e) => {
              if (e.target !== e.currentTarget) return;
              if (e.key === 'Enter' || e.key === ' ') {
                e.preventDefault();
                onChangeScope('active');
                if (filterTab === 'starred') onChangeFilterTab('all');
                onSelectOrg('unassigned');
              }
            }}
            onDragOver={(e) =>
              handleTargetDragOver(e, unassignedKey, canUploadUnassigned, null)
            }
            onDragLeave={(e) => handleTargetDragLeave(e, unassignedKey)}
            onDrop={(e) =>
              handleTargetDrop(e, unassignedKey, null, canUploadUnassigned, '未归类文件')
            }
          >
            <Inbox size={15} className="shell-nav-icon inbox" />
            <span className="shell-nav-label">未归类文件</span>
            {!canUploadUnassigned && (
              <span className="shell-lock-glyph" title="只读权限">
                <Lock size={11} />
              </span>
            )}
            {renderDropBadge(unassignedKey) ?? (
              <span className="shell-count-badge">{unassignedDocCount}</span>
            )}
          </div>

          <button
            type="button"
            className={`shell-nav-item ${scope === 'trash' ? 'active' : ''}`}
            onClick={() => onChangeScope('trash')}
          >
            <Trash2 size={15} className="shell-nav-icon trash" />
            <span className="shell-nav-label">回收站</span>
          </button>
        </nav>

        <div className="shell-divider" />

        {/* Unified Org Architecture Tree */}
        <section
          className={`shell-org-section ${viewMode === 'workspace' ? 'is-compact' : 'is-expanded'}`}
          aria-label="组织架构"
        >
          <div className="shell-org-header">
            {viewMode === 'workspace' ? (
              <button
                type="button"
                className="shell-org-toggle-btn"
                onClick={() => setOrgSectionCollapsed((v) => !v)}
                aria-expanded={!orgSectionCollapsed}
              >
                {orgSectionCollapsed ? <ChevronRight size={13} /> : <ChevronDown size={13} />}
                <span>组织架构</span>
              </button>
            ) : (
              <span className="shell-org-heading">组织架构</span>
            )}

            {canCreateRootFolder && (
              <button
                type="button"
                className="shell-org-add-btn"
                title="新建一级部门"
                onClick={() => {
                  setOrgSectionCollapsed(false);
                  onCreateOrgNode(null);
                }}
              >
                <Plus size={12} />
                <span>部门</span>
              </button>
            )}
          </div>

          {isOrgExpandedVisible && (
            <div className="shell-sidebar-scroll shell-org-tree" role="tree" aria-label="组织目录树">
              {renderOrgTree(null, 0)}
              {orgNodes.length === 0 && (
                <div className="shell-empty-hint">
                  {canCreateRootFolder ? '点击「+ 部门」搭建组织目录' : '暂无可见组织目录'}
                </div>
              )}
            </div>
          )}
        </section>

        {/* Mode-Adaptive Bottom: Drive Resume Card OR Workspace Quick Docs */}
        {viewMode === 'drive' && activeEditorDoc && (
          <button
            type="button"
            className="shell-resume-doc-card"
            onClick={onResumeEditor}
            title={`继续编辑「${activeEditorDoc.title}」（Alt+2）`}
          >
            <span className={`shell-resume-icon-wrap type-${activeEditorDoc.docType}`}>
              {renderDocTypeIcon(activeEditorDoc.docType, 15)}
            </span>
            <span className="shell-resume-body">
              <span className="shell-resume-label">
                <span className="shell-resume-dot" aria-hidden="true" />
                正在编辑
              </span>
              <span className="shell-resume-title">{activeEditorDoc.title}</span>
            </span>
            <ArrowRight size={14} className="shell-resume-arrow" />
          </button>
        )}

        {viewMode === 'workspace' && (
          <>
            <div className="shell-divider" />

            <section className="shell-quick-docs" aria-label="当前目录文档列表">
              <div className="shell-quick-search">
                <Search size={13} className="shell-quick-search-icon" />
                <input
                  ref={searchInputRef}
                  type="text"
                  value={searchQuery}
                  onChange={(e) => onChangeSearchQuery(e.target.value)}
                  placeholder="筛选当前目录文档..."
                  aria-label="筛选文档"
                />
                {searchQuery && (
                  <button
                    type="button"
                    className="shell-search-clear-btn"
                    onClick={() => onChangeSearchQuery('')}
                    aria-label="清空搜索"
                  >
                    <X size={12} />
                  </button>
                )}
              </div>

              {scope === 'active' && (
                <div className="shell-filter-chips" role="group" aria-label="按文档类型筛选">
                  {QUICK_FILTER_CHIPS.map((chip) => (
                    <button
                      key={chip.key}
                      type="button"
                      className={filterTab === chip.key ? 'active' : ''}
                      title={chip.title}
                      onClick={() => onChangeFilterTab(chip.key)}
                    >
                      {chip.label}
                    </button>
                  ))}
                </div>
              )}

              <div className="shell-quick-header">
                <span className="shell-quick-title">
                  {scope === 'trash' ? `回收站 (${docs.length})` : `文档列表 (${docs.length})`}
                </span>
                <div className="shell-quick-header-actions">
                  {scope === 'active' && docs.length > 1 && (
                    <button
                      type="button"
                      className="shell-quick-sort-btn"
                      onClick={onCycleSort}
                      title="切换排序方式（最近更新 / 名称 / 创建时间）"
                    >
                      <ArrowUpDown size={11} />
                      <span>
                        {sortBy === 'updated' ? '最新' : sortBy === 'title' ? '名称' : '创建'}
                      </span>
                    </button>
                  )}
                  <button
                    type="button"
                    className="shell-row-mini-btn"
                    onClick={() => void handleRefreshClick()}
                    title="刷新组织与文档列表"
                    aria-label="刷新列表"
                  >
                    <RefreshCw size={12} className={refreshing ? 'spin-icon' : undefined} />
                  </button>
                </div>
              </div>

              <div className="shell-doc-list">
                {docs.map((doc) => {
                  const canManageDoc = doc.role === 'owner' || doc.role === 'editor';
                  const isSelected = scope === 'active' && selectedDocId === doc.id;
                  const isRenaming = renamingDocId === doc.id;

                  return (
                    <div
                      key={doc.id}
                      role="button"
                      tabIndex={0}
                      draggable={scope === 'active' && canManageDoc && !isRenaming}
                      className={`shell-doc-row ${isSelected ? 'selected' : ''} ${isRenaming ? 'renaming' : ''}`}
                      onDragStart={(e) => {
                        if (scope !== 'active' || !canManageDoc) {
                          e.preventDefault();
                          return;
                        }
                        e.dataTransfer.setData('application/x-office-doc-id', doc.id);
                        e.dataTransfer.setData(
                          'application/x-office-doc-ids',
                          JSON.stringify([doc.id]),
                        );
                        e.dataTransfer.effectAllowed = 'move';
                        localDraggingDocIdsRef.current = [doc.id];
                        setLocalDraggingActive(true);
                        onDraggingDocsChange?.([doc.id]);
                      }}
                      onDragEnd={() => {
                        localDraggingDocIdsRef.current = null;
                        setLocalDraggingActive(false);
                        onDraggingDocsChange?.(null);
                      }}
                      onClick={() => {
                        if (scope === 'active' && !isRenaming) {
                          onOpenDoc(doc.id);
                        }
                      }}
                      onKeyDown={(e) => {
                        if (isRenaming || e.target !== e.currentTarget) return;
                        if (e.key === 'Enter' && scope === 'active') {
                          e.preventDefault();
                          onOpenDoc(doc.id);
                        } else if (e.key === 'F2' && scope === 'active' && canManageDoc) {
                          e.preventDefault();
                          startDocRename(doc);
                        }
                      }}
                      onContextMenu={(e) => openDocContextMenu(e, doc)}
                    >
                      <div className="shell-doc-row-top">
                        {renderDocTypeIcon(doc.docType, 14)}
                        {isRenaming ? (
                          <input
                            className="shell-inline-input"
                            autoFocus
                            value={docRenameDraft}
                            onClick={(e) => e.stopPropagation()}
                            onFocus={(e) => e.currentTarget.select()}
                            onChange={(e) => setDocRenameDraft(e.target.value)}
                            onCompositionStart={() => {
                              docComposingRef.current = true;
                            }}
                            onCompositionEnd={() => {
                              docComposingRef.current = false;
                            }}
                            onBlur={() => void commitDocRename(doc)}
                            onKeyDown={(e) => {
                              if (
                                e.nativeEvent.isComposing ||
                                docComposingRef.current ||
                                e.keyCode === 229
                              ) {
                                return;
                              }
                              if (e.key === 'Enter') {
                                e.preventDefault();
                                e.stopPropagation();
                                void commitDocRename(doc);
                              } else if (e.key === 'Escape') {
                                e.preventDefault();
                                e.stopPropagation();
                                docRenameSettledRef.current = true;
                                setRenamingDocId(null);
                              }
                            }}
                          />
                        ) : (
                          <span className="shell-doc-title" title={doc.title}>
                            {doc.title}
                          </span>
                        )}
                        {!isRenaming && scope === 'active' && doc.isStarred && (
                          <Star
                            size={11}
                            className="shell-doc-star"
                            fill="#F59E0B"
                            color="#F59E0B"
                          />
                        )}
                      </div>

                      <div className="shell-doc-row-meta">
                        <span className={`shell-doc-role role-${doc.role}`}>
                          {ROLE_LABELS[doc.role]}
                        </span>
                        {scope === 'active' && doc.orgPath && doc.orgPath.length > 0 && (
                          <span
                            className="shell-doc-org-leaf"
                            title={doc.orgPath.join(' / ')}
                          >
                            {doc.orgPath[doc.orgPath.length - 1]}
                          </span>
                        )}
                        <span
                          className="shell-doc-time"
                          title={`更新于 ${new Date(doc.updatedAt).toLocaleString('zh-CN')} · 第 ${doc.latestVersionNo} 版`}
                        >
                          {formatRelativeTime(doc.updatedAt)} · v{doc.latestVersionNo}
                        </span>
                      </div>

                      {!isRenaming && (
                        <div
                          className="shell-doc-hover-actions"
                          onClick={(e) => e.stopPropagation()}
                        >
                          {scope === 'active' ? (
                            <>
                              {canManageDoc && (
                                <button
                                  type="button"
                                  className="shell-row-mini-btn"
                                  title="移动到组织部门"
                                  onClick={() => onRequestMoveDocs([doc])}
                                >
                                  <FolderInput size={12} />
                                </button>
                              )}
                              {canManageDoc && (
                                <button
                                  type="button"
                                  className={`shell-row-mini-btn ${doc.isStarred ? 'starred' : ''}`}
                                  title={doc.isStarred ? '取消星标' : '星标收藏'}
                                  onClick={() => void onToggleStarDoc(doc)}
                                >
                                  <Star size={12} fill={doc.isStarred ? '#F59E0B' : 'none'} />
                                </button>
                              )}
                              {canManageDoc && (
                                <button
                                  type="button"
                                  className="shell-row-mini-btn"
                                  title="重命名"
                                  onClick={() => startDocRename(doc)}
                                >
                                  <Pencil size={12} />
                                </button>
                              )}
                              <button
                                type="button"
                                className="shell-row-mini-btn"
                                title="复制副本"
                                onClick={() => void onDuplicateDoc(doc)}
                              >
                                <Copy size={12} />
                              </button>
                              {canManageDoc && (
                                <button
                                  type="button"
                                  className="shell-row-mini-btn danger"
                                  title="移入回收站"
                                  onClick={() => onDeleteDoc(doc)}
                                >
                                  <Trash2 size={12} />
                                </button>
                              )}
                            </>
                          ) : (
                            <>
                              {canManageDoc && (
                                <button
                                  type="button"
                                  className="shell-row-mini-btn recover"
                                  title="恢复文档"
                                  onClick={() => void onRecoverDoc(doc)}
                                >
                                  <RotateCcw size={12} />
                                </button>
                              )}
                              {doc.role === 'owner' && (
                                <button
                                  type="button"
                                  className="shell-row-mini-btn danger"
                                  title="彻底删除"
                                  onClick={() => onPermanentDeleteDoc(doc)}
                                >
                                  <Trash2 size={12} />
                                </button>
                              )}
                            </>
                          )}
                        </div>
                      )}
                    </div>
                  );
                })}

                {docs.length === 0 && (
                  <div className="shell-empty-hint">
                    {scope === 'trash'
                      ? '回收站为空'
                      : searchQuery
                        ? `未找到包含「${searchQuery}」的文档`
                        : '当前目录暂无文档，可点击上方新建或拖入归档'}
                  </div>
                )}
              </div>
            </section>
          </>
        )}
      </div>

      {contextMenu && (
        <ContextMenu
          x={contextMenu.x}
          y={contextMenu.y}
          items={contextMenu.items}
          onClose={() => setContextMenu(null)}
        />
      )}
    </aside>
  );
}
