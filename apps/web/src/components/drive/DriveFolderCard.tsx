import { useEffect, useRef } from 'react';
import type { OrgNodeDto } from '@online-office/shared-schema';
import {
  Building2,
  Folder,
  FolderPlus,
  Info,
  Lock,
  Pencil,
  Shield,
  UploadCloud,
  Users,
} from 'lucide-react';
import { ORG_NODE_TYPE_LABELS } from '../OrgTreePanel';

export interface DriveFolderCardProps {
  folder: OrgNodeDto;
  subFolderCount: number;
  isRenaming: boolean;
  renameDraft: string;
  onChangeRenameDraft: (val: string) => void;
  onCommitRename: () => void;
  onCancelRename: () => void;
  isKbdFocused: boolean;
  isInspected: boolean;
  dropState?: 'allowed' | 'forbidden' | 'same-folder' | null;
  isDropRejected?: boolean;
  isDragDimmed?: boolean;
  isDragReady?: boolean;
  onOpen: () => void;
  onInspect: () => void;
  onManageAcl: () => void;
  onStartRename: () => void;
  onCreateChild: () => void;
  onContextMenu: (e: React.MouseEvent) => void;
  onDragEnter: (e: React.DragEvent) => void;
  onDragOver: (e: React.DragEvent) => void;
  onDragLeave: (e: React.DragEvent) => void;
  onDrop: (e: React.DragEvent) => void;
}

export function DriveFolderCard({
  folder,
  subFolderCount,
  isRenaming,
  renameDraft,
  onChangeRenameDraft,
  onCommitRename,
  onCancelRename,
  isKbdFocused,
  isInspected,
  dropState = null,
  isDropRejected = false,
  isDragDimmed = false,
  isDragReady = false,
  onOpen,
  onInspect,
  onManageAcl,
  onStartRename,
  onCreateChild,
  onContextMenu,
  onDragEnter,
  onDragOver,
  onDragLeave,
  onDrop,
}: DriveFolderCardProps) {
  const renameSettledRef = useRef(false);

  useEffect(() => {
    if (isRenaming) {
      renameSettledRef.current = false;
    }
  }, [isRenaming]);

  const canWrite = folder.canWrite !== false && !folder.isTraverseOnly;
  const canManage = folder.canManage === true && !folder.isTraverseOnly;
  const isReadOnly = !canWrite;
  const resolvedSubCount = Number.isFinite(subFolderCount)
    ? subFolderCount
    : (folder.childFolderCount ?? 0);

  const renderNodeEmblem = () => {
    if (folder.nodeType === 'department') return <Building2 size={18} />;
    if (folder.nodeType === 'team') return <Users size={18} />;
    return <Folder size={18} />;
  };

  const subtitleText =
    resolvedSubCount > 0
      ? `${ORG_NODE_TYPE_LABELS[folder.nodeType]} · ${resolvedSubCount} 子目录 · ${folder.totalDocCount} 文档`
      : `${ORG_NODE_TYPE_LABELS[folder.nodeType]} · ${folder.totalDocCount} 文档`;

  return (
    <div
      role="button"
      tabIndex={-1}
      className={`drive-folder-card${isInspected ? ' is-inspected' : ''}${isReadOnly ? ' is-readonly' : ''}`}
      data-node-type={folder.nodeType}
      data-kbd-focused={isKbdFocused ? 'true' : undefined}
      data-drop-state={dropState ?? undefined}
      data-drop-rejected={isDropRejected ? 'true' : undefined}
      data-drag-dimmed={isDragDimmed ? 'true' : undefined}
      data-drag-ready={isDragReady ? 'true' : undefined}
      aria-label={`${ORG_NODE_TYPE_LABELS[folder.nodeType]} ${folder.name}`}
      onClick={() => {
        if (isRenaming) return;
        onOpen();
      }}
      onContextMenu={onContextMenu}
      onDragEnter={onDragEnter}
      onDragOver={onDragOver}
      onDragLeave={onDragLeave}
      onDrop={onDrop}
    >
      <span className="drive-folder-tab" aria-hidden="true" />

      {dropState === 'allowed' && (
        <div className="drive-folder-drop-hint is-allowed">
          <UploadCloud size={11} />
          <span>松开放入</span>
        </div>
      )}

      {dropState === 'forbidden' && (
        <div className="drive-folder-drop-hint is-forbidden">
          <Lock size={11} />
          <span>只读不可写入</span>
        </div>
      )}

      <div
        className="drive-folder-hover-actions"
        onClick={(e) => e.stopPropagation()}
        onMouseDown={(e) => e.stopPropagation()}
      >
        <button
          type="button"
          className={`drive-folder-micro-btn${isInspected ? ' is-active' : ''}`}
          title="查看详情"
          aria-label={`查看「${folder.name}」详情`}
          onClick={onInspect}
        >
          <Info size={13} />
        </button>
        {!folder.isTraverseOnly && (
          <button
            type="button"
            className="drive-folder-micro-btn"
            title={canManage ? '管理目录权限' : '查看目录权限'}
            aria-label={canManage ? `管理「${folder.name}」目录权限` : `查看「${folder.name}」目录权限`}
            onClick={onManageAcl}
          >
            <Shield size={13} />
          </button>
        )}
        {canWrite && (
          <button
            type="button"
            className="drive-folder-micro-btn"
            title="新建子目录"
            aria-label={`在「${folder.name}」下新建子目录`}
            onClick={onCreateChild}
          >
            <FolderPlus size={13} />
          </button>
        )}
        {canManage && (
          <button
            type="button"
            className="drive-folder-micro-btn"
            title="重命名目录"
            aria-label={`重命名「${folder.name}」`}
            onClick={onStartRename}
          >
            <Pencil size={13} />
          </button>
        )}
      </div>

      <div className="drive-folder-card-body">
        <div className="drive-folder-emblem" data-node-type={folder.nodeType}>
          {renderNodeEmblem()}
        </div>

        <div className="drive-folder-meta">
          <div className="drive-folder-title-row">
            {isRenaming ? (
              <input
                type="text"
                className="drive-inline-rename-input"
                autoFocus
                aria-label="重命名目录"
                value={renameDraft}
                onFocus={(e) => {
                  renameSettledRef.current = false;
                  e.currentTarget.select();
                }}
                onClick={(e) => e.stopPropagation()}
                onDoubleClick={(e) => e.stopPropagation()}
                onChange={(e) => onChangeRenameDraft(e.target.value)}
                onKeyDown={(e) => {
                  e.stopPropagation();
                  if (e.nativeEvent.isComposing || e.keyCode === 229) return;
                  if (e.key === 'Enter') {
                    e.preventDefault();
                    if (renameSettledRef.current) return;
                    renameSettledRef.current = true;
                    onCommitRename();
                  } else if (e.key === 'Escape') {
                    e.preventDefault();
                    if (renameSettledRef.current) return;
                    renameSettledRef.current = true;
                    onCancelRename();
                  }
                }}
                onBlur={() => {
                  if (renameSettledRef.current) return;
                  renameSettledRef.current = true;
                  onCommitRename();
                }}
              />
            ) : (
              <span className="drive-folder-name" title={folder.name}>
                {folder.name}
              </span>
            )}

            {!isRenaming && isReadOnly && (
              <span
                className="drive-folder-perm-glyph is-readonly"
                title={folder.isTraverseOnly ? '仅路径可见' : '只读目录'}
                aria-label={folder.isTraverseOnly ? '仅路径可见' : '只读目录'}
              >
                <Lock size={11} />
              </span>
            )}
            {!isRenaming && !isReadOnly && canManage && (
              <span
                className="drive-folder-perm-glyph is-owner"
                title="可管理目录权限"
                aria-label="可管理目录权限"
              >
                <Shield size={11} />
              </span>
            )}
          </div>

          <div className="drive-folder-subtitle drive-tabular-nums" title={subtitleText}>
            {subtitleText}
          </div>
        </div>
      </div>
    </div>
  );
}
