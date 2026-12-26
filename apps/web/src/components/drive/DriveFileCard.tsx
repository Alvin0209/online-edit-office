import { useEffect, useRef } from 'react';
import {
  CheckSquare,
  FolderInput,
  Info,
  Pencil,
  RotateCcw,
  Shield,
  Square,
  Star,
  Trash2,
} from 'lucide-react';
import type { DocListItem } from '../../api';
import { DOC_TYPE_SHORT_LABELS, ROLE_LABELS, formatRelativeTime } from '../../i18n';
import { DriveDocThumbnail } from './DriveDocThumbnail';

export interface DriveFileCardProps {
  doc: DocListItem;
  scope: 'active' | 'trash';
  checked: boolean;
  batchSelectionActive: boolean;
  isActiveEditorDoc: boolean;
  isKbdFocused: boolean;
  isInspected: boolean;
  isRenaming: boolean;
  renameDraft: string;
  onChangeRenameDraft: (val: string) => void;
  onCommitRename: () => void;
  onCancelRename: () => void;
  onCardClick: (e: React.MouseEvent) => void;
  onToggleCheck: () => void;
  onOpen: () => void;
  onInspect: () => void;
  onToggleStar: () => void;
  onManageAcl: () => void;
  onRequestMove: () => void;
  onStartRename: () => void;
  onDelete: () => void;
  onRecover: () => void;
  onPermanentDelete: () => void;
  onContextMenu: (e: React.MouseEvent) => void;
  onDragStart: (e: React.DragEvent) => void;
  onDragEnd: () => void;
}

function formatFullTimestamp(iso?: string | null): string {
  if (!iso) return '';
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return '';
  return date.toLocaleString('zh-CN', { hour12: false });
}

export function DriveFileCard({
  doc,
  scope,
  checked,
  batchSelectionActive,
  isActiveEditorDoc,
  isKbdFocused,
  isInspected,
  isRenaming,
  renameDraft,
  onChangeRenameDraft,
  onCommitRename,
  onCancelRename,
  onCardClick,
  onToggleCheck,
  onOpen,
  onInspect,
  onToggleStar,
  onManageAcl,
  onRequestMove,
  onStartRename,
  onDelete,
  onRecover,
  onPermanentDelete,
  onContextMenu,
  onDragStart,
  onDragEnd,
}: DriveFileCardProps) {
  const renameSettledRef = useRef(false);

  useEffect(() => {
    if (isRenaming) {
      renameSettledRef.current = false;
    }
  }, [isRenaming]);

  const canEdit = doc.role === 'owner' || doc.role === 'editor';
  const orgPathText = doc.orgPath.length > 0 ? doc.orgPath.join(' / ') : '';

  return (
    <article
      className={`drive-file-card${checked ? ' checked' : ''}${isInspected ? ' is-inspected' : ''}${isActiveEditorDoc ? ' is-live-editing' : ''}${batchSelectionActive ? ' is-batch-mode' : ''}`}
      data-doc-type={doc.docType}
      data-kbd-focused={isKbdFocused ? 'true' : undefined}
      draggable={scope === 'active' && canEdit && !isRenaming}
      onDragStart={onDragStart}
      onDragEnd={onDragEnd}
      onClick={(e) => {
        if (isRenaming) return;
        onCardClick(e);
      }}
      onDoubleClick={(e) => {
        if (isRenaming || scope !== 'active' || batchSelectionActive) return;
        if (e.metaKey || e.ctrlKey || e.shiftKey) return;
        e.stopPropagation();
        onOpen();
      }}
      onContextMenu={onContextMenu}
    >
      <div className="drive-file-stage" data-doc-type={doc.docType}>
        <DriveDocThumbnail docType={doc.docType} size="card" />

        {scope === 'active' && canEdit && (
          <div className="drive-file-stage-tl" onClick={(e) => e.stopPropagation()}>
            <button
              type="button"
              className={`drive-card-check${checked ? ' is-checked' : ''}${batchSelectionActive ? ' is-visible' : ''}`}
              aria-label={checked ? `取消勾选 ${doc.title}` : `勾选 ${doc.title}`}
              aria-pressed={checked}
              onClick={onToggleCheck}
            >
              {checked ? <CheckSquare size={15} /> : <Square size={15} />}
            </button>
          </div>
        )}

        <div className="drive-file-stage-tr">
          {isActiveEditorDoc && (
            <span className="drive-live-pill" title="当前正在协作编辑器中打开">
              <span className="drive-live-dot" aria-hidden="true" />
              编辑中
            </span>
          )}
          {doc.isStarred && (
            <span className="drive-card-star-indicator" title="已星标收藏" aria-label="已星标">
              <Star size={11} fill="currentColor" />
            </span>
          )}
          <span className="drive-file-type-chip" data-doc-type={doc.docType}>
            {DOC_TYPE_SHORT_LABELS[doc.docType]}
          </span>
        </div>

        <div
          className="drive-file-glass-actions"
          onClick={(e) => e.stopPropagation()}
          onDoubleClick={(e) => e.stopPropagation()}
        >
          {scope === 'active' ? (
            <>
              <button
                type="button"
                className={`drive-glass-btn${isInspected ? ' is-active' : ''}`}
                title="查看详情"
                aria-label={`查看「${doc.title}」详情`}
                onClick={onInspect}
              >
                <Info size={13} />
              </button>
              {canEdit && (
                <button
                  type="button"
                  className={`drive-glass-btn${doc.isStarred ? ' is-starred' : ''}`}
                  title={doc.isStarred ? '取消星标' : '星标收藏'}
                  aria-label={doc.isStarred ? `取消星标「${doc.title}」` : `星标「${doc.title}」`}
                  onClick={onToggleStar}
                >
                  <Star size={13} fill={doc.isStarred ? 'currentColor' : 'none'} />
                </button>
              )}
              <button
                type="button"
                className="drive-glass-btn"
                title="文档权限"
                aria-label={`管理「${doc.title}」权限`}
                onClick={onManageAcl}
              >
                <Shield size={13} />
              </button>
              {canEdit && (
                <button
                  type="button"
                  className="drive-glass-btn"
                  title="移动到目录"
                  aria-label={`移动「${doc.title}」`}
                  onClick={onRequestMove}
                >
                  <FolderInput size={13} />
                </button>
              )}
              {canEdit && (
                <button
                  type="button"
                  className="drive-glass-btn"
                  title="重命名"
                  aria-label={`重命名「${doc.title}」`}
                  onClick={onStartRename}
                >
                  <Pencil size={13} />
                </button>
              )}
              {canEdit && (
                <button
                  type="button"
                  className="drive-glass-btn is-danger"
                  title="移入回收站"
                  aria-label={`删除「${doc.title}」`}
                  onClick={onDelete}
                >
                  <Trash2 size={13} />
                </button>
              )}
            </>
          ) : (
            <>
              {canEdit && (
                <button
                  type="button"
                  className="drive-glass-btn"
                  title="恢复文档"
                  aria-label={`恢复「${doc.title}」`}
                  onClick={onRecover}
                >
                  <RotateCcw size={13} />
                </button>
              )}
              {doc.role === 'owner' && (
                <button
                  type="button"
                  className="drive-glass-btn is-danger"
                  title="彻底删除"
                  aria-label={`彻底删除「${doc.title}」`}
                  onClick={onPermanentDelete}
                >
                  <Trash2 size={13} />
                </button>
              )}
            </>
          )}
        </div>
      </div>

      <div className="drive-file-body">
        <div className="drive-file-title">
          {isRenaming ? (
            <input
              type="text"
              className="drive-inline-rename-input"
              autoFocus
              aria-label="重命名文档"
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
            <span className="drive-file-title-text" title={doc.title}>
              {doc.title}
            </span>
          )}
        </div>

        {orgPathText && (
          <div className="drive-file-org-path" title={orgPathText}>
            {orgPathText}
          </div>
        )}

        <div className="drive-file-footer">
          <span className="drive-role-indicator" data-role={doc.role}>
            <span className="drive-role-dot" data-role={doc.role} aria-hidden="true" />
            <span>{ROLE_LABELS[doc.role]}</span>
          </span>
          <span
            className="drive-file-meta-time drive-tabular-nums"
            title={formatFullTimestamp(doc.updatedAt)}
          >
            v{doc.latestVersionNo} · {formatRelativeTime(doc.updatedAt)}
          </span>
        </div>
      </div>
    </article>
  );
}
