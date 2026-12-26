import { memo, useEffect, useMemo, useRef, useState } from 'react';
import type { OrgNodeDto, OrgNodeType } from '@online-office/shared-schema';
import {
  Building2,
  ChevronDown,
  ChevronRight,
  Folder,
  FolderPlus,
  Inbox,
  Layers,
  Lock,
  Pencil,
  Plus,
  Shield,
  Trash2,
  Users,
} from 'lucide-react';

export type OrgSelection = 'all' | 'unassigned' | string;

export interface OrgPathOption {
  id: string;
  label: string;
  depth: number;
  nodeType: OrgNodeType;
  segments: string[];
}

export const ORG_NODE_TYPE_LABELS: Record<OrgNodeType, string> = {
  department: '部门',
  team: '小组',
  folder: '目录',
};

/**
 * Flattens org nodes in DFS tree order with breadcrumb path strings (e.g. "信息部 / 软件组").
 */
export function buildOrgPathOptions(nodes: OrgNodeDto[]): OrgPathOption[] {
  const byParent = new Map<string | null, OrgNodeDto[]>();
  for (const n of nodes) {
    const key = n.parentId ?? null;
    const list = byParent.get(key) ?? [];
    list.push(n);
    byParent.set(key, list);
  }
  const result: OrgPathOption[] = [];
  const walk = (parentId: string | null, prefix: string[], depth: number, guard = new Set<string>()) => {
    const children = byParent.get(parentId) ?? [];
    for (const child of children) {
      if (guard.has(child.id)) continue;
      guard.add(child.id);
      const segments = [...prefix, child.name];
      result.push({
        id: child.id,
        label: segments.join(' / '),
        depth,
        nodeType: child.nodeType,
        segments,
      });
      walk(child.id, segments, depth + 1, guard);
    }
  };
  walk(null, [], 0);
  return result;
}

export function getOrgNodeAncestors(nodes: OrgNodeDto[], nodeId: string): OrgNodeDto[] {
  const byId = new Map(nodes.map((n) => [n.id, n]));
  const chain: OrgNodeDto[] = [];
  const seen = new Set<string>();
  let curr = byId.get(nodeId);
  while (curr && !seen.has(curr.id)) {
    seen.add(curr.id);
    chain.unshift(curr);
    curr = curr.parentId ? byId.get(curr.parentId) : undefined;
  }
  return chain;
}

interface OrgTreePanelProps {
  nodes: OrgNodeDto[];
  allDocCount: number;
  unassignedDocCount: number;
  selectedOrg: OrgSelection;
  canCreateRootFolder?: boolean;
  canUploadUnassigned?: boolean;
  onSelectOrg: (sel: OrgSelection) => void;
  onCreateNode: (parent: OrgNodeDto | null) => void;
  onRenameNode: (node: OrgNodeDto, nextName: string) => Promise<void>;
  onDeleteNode: (node: OrgNodeDto) => void;
  onManageNodeAcl?: (node: OrgNodeDto) => void;
  onDropDocToOrg: (docId: string, targetOrgNodeId: string | null) => Promise<void>;
  onForbiddenDrop?: (targetName: string) => void;
  onContextMenuNode?: (e: React.MouseEvent, node: OrgNodeDto) => void;
  renameRequest?: { nodeId: string; seq: number } | null;
}

function OrgTreePanelImpl({
  nodes,
  allDocCount,
  unassignedDocCount,
  selectedOrg,
  canCreateRootFolder = true,
  canUploadUnassigned = true,
  onSelectOrg,
  onCreateNode,
  onRenameNode,
  onDeleteNode,
  onManageNodeAcl,
  onDropDocToOrg,
  onForbiddenDrop,
  onContextMenuNode,
  renameRequest,
}: OrgTreePanelProps) {
  const [collapsedPanel, setCollapsedPanel] = useState(false);
  const [expandedIds, setExpandedIds] = useState<Set<string>>(
    () => new Set(['a0000000-0000-4000-8000-000000000100', 'a0000000-0000-4000-8000-000000000101']),
  );
  const [renamingId, setRenamingId] = useState<string | null>(null);
  const [renameDraft, setRenameDraft] = useState('');
  const [dragOverState, setDragOverState] = useState<{
    key: string;
    state: 'allowed' | 'forbidden';
  } | null>(null);
  const lastHandledRenameSeqRef = useRef<number>(0);

  useEffect(() => {
    if (!renameRequest || renameRequest.seq === lastHandledRenameSeqRef.current) return;
    const target = nodes.find((n) => n.id === renameRequest.nodeId);
    if (!target) return;
    lastHandledRenameSeqRef.current = renameRequest.seq;
    setCollapsedPanel(false);
    setRenamingId(target.id);
    setRenameDraft(target.name);
  }, [renameRequest, nodes]);

  const childrenByParent = useMemo(() => {
    const map = new Map<string | null, OrgNodeDto[]>();
    for (const n of nodes) {
      const key = n.parentId ?? null;
      const arr = map.get(key) ?? [];
      arr.push(n);
      map.set(key, arr);
    }
    return map;
  }, [nodes]);

  const toggleExpand = (id: string) => {
    setExpandedIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const commitRename = async (node: OrgNodeDto) => {
    const trimmed = renameDraft.trim();
    setRenamingId(null);
    if (!trimmed || trimmed === node.name) return;
    await onRenameNode(node, trimmed);
  };

  const renderNodeIcon = (type: OrgNodeType) => {
    if (type === 'department') return <Building2 size={13} className="org-icon dept" />;
    if (type === 'team') return <Users size={13} className="org-icon team" />;
    return <Folder size={13} className="org-icon folder" />;
  };

  const handleDragOver = (e: React.DragEvent, targetKey: string, canWriteTarget: boolean) => {
    if (!e.dataTransfer.types.includes('application/x-office-doc-id')) return;
    e.preventDefault();
    e.dataTransfer.dropEffect = canWriteTarget ? 'move' : 'none';
    const nextState: 'allowed' | 'forbidden' = canWriteTarget ? 'allowed' : 'forbidden';
    if (dragOverState?.key !== targetKey || dragOverState.state !== nextState) {
      setDragOverState({ key: targetKey, state: nextState });
    }
  };

  const handleDrop = (
    e: React.DragEvent,
    targetNodeId: string | null,
    canWriteTarget: boolean,
    targetLabel: string,
  ) => {
    e.preventDefault();
    setDragOverState(null);
    const docId = e.dataTransfer.getData('application/x-office-doc-id');
    if (!docId) return;
    if (!canWriteTarget) {
      onForbiddenDrop?.(targetLabel);
      return;
    }
    void onDropDocToOrg(docId, targetNodeId);
  };

  const renderTreeNodes = (parentId: string | null, depth: number) => {
    const list = childrenByParent.get(parentId) ?? [];
    if (list.length === 0) return null;

    return list.map((node) => {
      const children = childrenByParent.get(node.id) ?? [];
      const hasChildren = children.length > 0;
      const isExpanded = expandedIds.has(node.id);
      const isSelected = selectedOrg === node.id;
      const canWriteNode = node.canWrite !== false && !node.isTraverseOnly;
      const canManageNode = node.canManage !== false && !node.isTraverseOnly;
      const isReadOnlyNode = node.canWrite === false || node.isTraverseOnly === true;
      const dropState = dragOverState?.key === node.id ? dragOverState.state : null;

      return (
        <div key={node.id} className="org-tree-branch">
          <div
            className={`org-tree-row ${isSelected ? 'active' : ''} ${dropState === 'allowed' ? 'drag-over' : ''} ${dropState === 'forbidden' ? 'drag-forbidden' : ''}`}
            style={{ paddingLeft: 8 + depth * 14 }}
            onClick={() => {
              onSelectOrg(node.id);
              if (hasChildren && !isExpanded) {
                toggleExpand(node.id);
              }
            }}
            onContextMenu={(e) => {
              if (!onContextMenuNode) return;
              e.preventDefault();
              e.stopPropagation();
              onContextMenuNode(e, node);
            }}
            onDragOver={(e) => handleDragOver(e, node.id, canWriteNode)}
            onDragLeave={() => {
              if (dragOverState?.key === node.id) setDragOverState(null);
            }}
            onDrop={(e) => handleDrop(e, node.id, canWriteNode, node.name)}
            title={
              isReadOnlyNode
                ? `${ORG_NODE_TYPE_LABELS[node.nodeType]}：${node.name}（只读权限 · 共 ${node.totalDocCount} 份可见文档）`
                : `${ORG_NODE_TYPE_LABELS[node.nodeType]}：${node.name}（共 ${node.totalDocCount} 份文档，支持拖拽文件到此归档）`
            }
          >
            <button
              type="button"
              className={`org-chevron-btn ${hasChildren ? '' : 'empty'}`}
              onClick={(e) => {
                e.stopPropagation();
                if (hasChildren) toggleExpand(node.id);
              }}
              tabIndex={-1}
            >
              {hasChildren ? (
                isExpanded ? <ChevronDown size={12} /> : <ChevronRight size={12} />
              ) : (
                <span className="org-dot" />
              )}
            </button>

            {renderNodeIcon(node.nodeType)}

            {renamingId === node.id ? (
              <input
                className="org-inline-rename"
                autoFocus
                value={renameDraft}
                onClick={(e) => e.stopPropagation()}
                onChange={(e) => setRenameDraft(e.target.value)}
                onBlur={() => void commitRename(node)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') void commitRename(node);
                  if (e.key === 'Escape') setRenamingId(null);
                }}
              />
            ) : (
              <span className="org-node-name">{node.name}</span>
            )}

            {isReadOnlyNode && (
              <span className="org-readonly-lock" title="只读权限">
                <Lock size={10} />
              </span>
            )}

            <span className="org-node-count">{node.totalDocCount}</span>

            <div className="org-node-actions" onClick={(e) => e.stopPropagation()}>
              {onManageNodeAcl && !node.isTraverseOnly && (
                <button
                  type="button"
                  className="org-mini-btn"
                  title={canManageNode ? `管理「${node.name}」权限` : `查看「${node.name}」权限`}
                  onClick={() => onManageNodeAcl(node)}
                >
                  <Shield size={11} />
                </button>
              )}
              {canWriteNode && (
                <button
                  type="button"
                  className="org-mini-btn"
                  title={`在「${node.name}」下新建子组织/目录`}
                  onClick={() => {
                    setExpandedIds((prev) => new Set(prev).add(node.id));
                    onCreateNode(node);
                  }}
                >
                  <FolderPlus size={11} />
                </button>
              )}
              {canManageNode && (
                <button
                  type="button"
                  className="org-mini-btn"
                  title="重命名"
                  onClick={() => {
                    setRenamingId(node.id);
                    setRenameDraft(node.name);
                  }}
                >
                  <Pencil size={11} />
                </button>
              )}
              {canManageNode && (
                <button
                  type="button"
                  className="org-mini-btn danger"
                  title="删除此节点（文档将自动保留）"
                  onClick={() => onDeleteNode(node)}
                >
                  <Trash2 size={11} />
                </button>
              )}
            </div>
          </div>

          {hasChildren && isExpanded && renderTreeNodes(node.id, depth + 1)}
        </div>
      );
    });
  };

  return (
    <div className="org-tree-section">
      <div className="org-tree-header">
        <button
          type="button"
          className="org-tree-title-btn"
          onClick={() => setCollapsedPanel((v) => !v)}
        >
          {collapsedPanel ? <ChevronRight size={13} /> : <ChevronDown size={13} />}
          <span>组织架构</span>
        </button>
        {canCreateRootFolder && (
          <button
            type="button"
            className="org-add-root-btn"
            title="新建一级部门"
            onClick={() => {
              setCollapsedPanel(false);
              onCreateNode(null);
            }}
          >
            <Plus size={12} /> 部门
          </button>
        )}
      </div>

      {!collapsedPanel && (
        <div className="org-tree-body">
          <div
            className={`org-tree-row root-shortcut ${selectedOrg === 'all' ? 'active' : ''}`}
            onClick={() => onSelectOrg('all')}
          >
            <Layers size={13} className="org-icon all" />
            <span className="org-node-name">全部组织文档</span>
            <span className="org-node-count">{allDocCount}</span>
          </div>

          <div
            className={`org-tree-row root-shortcut ${selectedOrg === 'unassigned' ? 'active' : ''} ${dragOverState?.key === 'unassigned' && dragOverState.state === 'allowed' ? 'drag-over' : ''} ${dragOverState?.key === 'unassigned' && dragOverState.state === 'forbidden' ? 'drag-forbidden' : ''}`}
            onClick={() => onSelectOrg('unassigned')}
            onDragOver={(e) => handleDragOver(e, 'unassigned', canUploadUnassigned)}
            onDragLeave={() => {
              if (dragOverState?.key === 'unassigned') setDragOverState(null);
            }}
            onDrop={(e) => handleDrop(e, null, canUploadUnassigned, '未归类文档')}
            title={
              canUploadUnassigned
                ? '尚未分配到具体部门或小组的文档（拖拽文件至此可移出组织）'
                : '尚未分配到具体部门或小组的文档（当前身份为只读）'
            }
          >
            <Inbox size={13} className="org-icon unassigned" />
            <span className="org-node-name">未归类文档</span>
            {!canUploadUnassigned && (
              <span className="org-readonly-lock" title="只读权限">
                <Lock size={10} />
              </span>
            )}
            <span className="org-node-count">{unassignedDocCount}</span>
          </div>

          <div className="org-tree-divider" />

          {renderTreeNodes(null, 0)}

          {nodes.length === 0 && (
            <div className="org-empty-hint">
              {canCreateRootFolder ? '点击右上角「+ 部门」搭建组织架构' : '暂无可见组织架构'}
            </div>
          )}
        </div>
      )}
    </div>
  );
}

export const OrgTreePanel = memo(OrgTreePanelImpl);
