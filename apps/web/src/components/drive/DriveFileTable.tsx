import { useEffect, useRef } from 'react';
import type { DocType } from '@online-office/shared-schema';
import {
  CheckSquare,
  ExternalLink,
  FileSpreadsheet,
  FileText,
  FileType2,
  FolderInput,
  Info,
  Pencil,
  Presentation,
  RotateCcw,
  Shield,
  Square,
  Star,
  Trash2,
} from 'lucide-react';
import type { DocListItem } from '../../api';
import { DOC_TYPE_SHORT_LABELS, ROLE_LABELS, formatRelativeTime } from '../../i18n';

export interface DriveFileTableProps {
  docs: DocListItem[];
  scope: 'active' | 'trash';
  showPathColumn: boolean;
  checkedDocIds: Set<string>;
  allEditableChecked: boolean;
  hasEditableDocs: boolean;
  activeEditorDocId: string | null;
  focusedDocId: string | null;
  inspectedDocId: string | null;
  renamingDocId: string | null;
  renameDraft: string;
  onChangeRenameDraft: (val: string) => void;
  onCommitRename: (doc: DocListItem) => void;
  onCancelRename: () => void;
  onToggleSelectAll: () => void;
  onRowClick: (e: React.MouseEvent, doc: DocListItem, idx: number) => void;
  onToggleCheck: (docId: string) => void;
  onOpen: (docId: string) => void;
  onInspect: (doc: DocListItem) => void;
  onToggleStar: (doc: DocListItem) => void;
  onManageAcl: (doc: DocListItem) => void;
  onRequestMove: (doc: DocListItem) => void;
  onStartRename: (doc: DocListItem) => void;
  onDelete: (doc: DocListItem) => void;
  onRecover: (doc: DocListItem) => void;
  onPermanentDelete: (doc: DocListItem) => void;
  onContextMenu: (e: React.MouseEvent, doc: DocListItem) => void;
  onDragStart: (e: React.DragEvent, doc: DocListItem) => void;
  onDragEnd: () => void;
}

const AVATAR_PALETTE = [
  '#2563eb',
  '#059669',
  '#d97706',
  '#7c3aed',
  '#0891b2',
  '#db2777',
  '#4f46e5',
  '#0d9488',
];

function getDeterministicAvatarColor(name: string): string {
  let hash = 0;
  for (let i = 0; i < name.length; i++) {
    hash = (hash * 31 + name.charCodeAt(i)) >>> 0;
  }
  return AVATAR_PALETTE[hash % AVATAR_PALETTE.length];
}

function formatFullTimestamp(iso?: string | null): string {
  if (!iso) return '';
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return '';
  return date.toLocaleString('zh-CN', { hour12: false });
}

function renderDocIcon(docType: DocType) {
  if (docType === 'sheet') return <FileSpreadsheet size={15} />;
  if (docType === 'slide') return <Presentation size={15} />;
  if (docType === 'pdf') return <FileType2 size={15} />;
  return <FileText size={15} />;
}

interface InlineTableRenameInputProps {
  value: string;
  onChange: (val: string) => void;
  onCommit: () => void;
  onCancel: () => void;
}

function InlineTableRenameInput({
  value,
  onChange,
  onCommit,
  onCancel,
}: InlineTableRenameInputProps) {
  const settledRef = useRef(false);

  useEffect(() => {
    settledRef.current = false;
  }, []);

  return (
    <input
      type="text"
      className="drive-inline-rename-input"
      autoFocus
      aria-label="重命名文档"
      value={value}
      onFocus={(e) => {
        settledRef.current = false;
        e.currentTarget.select();
      }}
      onClick={(e) => e.stopPropagation()}
      onDoubleClick={(e) => e.stopPropagation()}
      onChange={(e) => onChange(e.target.value)}
      onKeyDown={(e) => {
        e.stopPropagation();
        if (e.nativeEvent.isComposing || e.keyCode === 229) return;
        if (e.key === 'Enter') {
          e.preventDefault();
          if (settledRef.current) return;
          settledRef.current = true;
          onCommit();
        } else if (e.key === 'Escape') {
          e.preventDefault();
          if (settledRef.current) return;
          settledRef.current = true;
          onCancel();
        }
      }}
      onBlur={() => {
        if (settledRef.current) return;
        settledRef.current = true;
        onCommit();
      }}
    />
  );
}

export function DriveFileTable({
  docs,
  scope,
  showPathColumn,
  checkedDocIds,
  allEditableChecked,
  hasEditableDocs,
  activeEditorDocId,
  focusedDocId,
  inspectedDocId,
  renamingDocId,
  renameDraft,
  onChangeRenameDraft,
  onCommitRename,
  onCancelRename,
  onToggleSelectAll,
  onRowClick,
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
}: DriveFileTableProps) {
  return (
    <div className="drive-table-wrap">
      <table className="drive-table">
        <thead>
          <tr>
            {scope === 'active' && (
              <th className="drive-col-check">
                {hasEditableDocs && (
                  <button
                    type="button"
                    className={`drive-table-check${allEditableChecked ? ' is-checked' : ''}`}
                    aria-label={allEditableChecked ? '取消全选' : '全选可编辑文档'}
                    aria-pressed={allEditableChecked}
                    onClick={onToggleSelectAll}
                  >
                    {allEditableChecked ? <CheckSquare size={14} /> : <Square size={14} />}
                  </button>
                )}
              </th>
            )}
            <th className="drive-col-name">名称</th>
            <th className="drive-col-type">类型</th>
            <th className="drive-col-author">最后修改人</th>
            <th className="drive-col-role">我的权限</th>
            <th className="drive-col-ver">版本</th>
            <th className="drive-col-time">更新时间</th>
            <th className="drive-col-actions">操作</th>
          </tr>
        </thead>
        <tbody>
          {docs.map((doc, idx) => {
            const canEdit = doc.role === 'owner' || doc.role === 'editor';
            const isChecked = checkedDocIds.has(doc.id);
            const isFocused = focusedDocId === doc.id;
            const isInspected = inspectedDocId === doc.id;
            const isRenaming = renamingDocId === doc.id;
            const isActiveEditor = activeEditorDocId === doc.id;
            const authorName = doc.updatedByName?.trim() || '协作者';
            const pathLabel = doc.orgPath.length > 0 ? doc.orgPath.join(' / ') : '未归类文件';

            return (
              <tr
                key={doc.id}
                className={`drive-table-row${isChecked ? ' checked' : ''}${isInspected ? ' is-inspected' : ''}${isActiveEditor ? ' is-live-editing' : ''}`}
                data-kbd-focused={isFocused ? 'true' : undefined}
                draggable={scope === 'active' && canEdit && !isRenaming}
                onDragStart={(e) => onDragStart(e, doc)}
                onDragEnd={onDragEnd}
                onClick={(e) => {
                  if (isRenaming) return;
                  onRowClick(e, doc, idx);
                }}
                onDoubleClick={(e) => {
                  if (isRenaming || scope !== 'active' || checkedDocIds.size > 0) return;
                  if (e.metaKey || e.ctrlKey || e.shiftKey) return;
                  onOpen(doc.id);
                }}
                onContextMenu={(e) => onContextMenu(e, doc)}
              >
                {scope === 'active' && (
                  <td className="drive-col-check" onClick={(e) => e.stopPropagation()}>
                    {canEdit && (
                      <button
                        type="button"
                        className={`drive-table-check${isChecked ? ' is-checked' : ''}`}
                        aria-label={isChecked ? `取消勾选 ${doc.title}` : `勾选 ${doc.title}`}
                        aria-pressed={isChecked}
                        onClick={() => onToggleCheck(doc.id)}
                      >
                        {isChecked ? <CheckSquare size={14} /> : <Square size={14} />}
                      </button>
                    )}
                  </td>
                )}

                <td className="drive-col-name">
                  <div className="drive-table-title-cell">
                    <span className="drive-table-doc-icon" data-doc-type={doc.docType}>
                      {renderDocIcon(doc.docType)}
                    </span>
                    <div className="drive-table-title-stack">
                      <div className="drive-table-title-line">
                        {isRenaming ? (
                          <InlineTableRenameInput
                            value={renameDraft}
                            onChange={onChangeRenameDraft}
                            onCommit={() => onCommitRename(doc)}
                            onCancel={onCancelRename}
                          />
                        ) : (
                          <span className="drive-table-doc-title" title={doc.title}>
                            {doc.title}
                          </span>
                        )}
                        {!isRenaming && doc.isStarred && (
                          <span className="drive-table-star-icon" title="已星标收藏" aria-label="已星标">
                            <Star size={12} fill="currentColor" />
                          </span>
                        )}
                        {!isRenaming && isActiveEditor && (
                          <span className="drive-live-pill is-compact" title="当前正在编辑器中打开">
                            <span className="drive-live-dot" aria-hidden="true" />
                            编辑中
                          </span>
                        )}
                      </div>
                      {showPathColumn && (
                        <span className="drive-table-path-sub" title={pathLabel}>
                          {pathLabel}
                        </span>
                      )}
                    </div>
                  </div>
                </td>

                <td className="drive-col-type">
                  <span className="drive-file-type-chip" data-doc-type={doc.docType}>
                    {DOC_TYPE_SHORT_LABELS[doc.docType]}
                  </span>
                </td>

                <td className="drive-col-author">
                  <span className="drive-table-author" title={authorName}>
                    <span
                      className="drive-micro-avatar"
                      style={{ backgroundColor: getDeterministicAvatarColor(authorName) }}
                      aria-hidden="true"
                    >
                      {authorName.slice(0, 1).toUpperCase()}
                    </span>
                    <span className="drive-table-author-name">{authorName}</span>
                  </span>
                </td>

                <td className="drive-col-role">
                  <span className="drive-role-indicator" data-role={doc.role}>
                    <span className="drive-role-dot" data-role={doc.role} aria-hidden="true" />
                    <span>{ROLE_LABELS[doc.role]}</span>
                  </span>
                </td>

                <td className="drive-col-ver">
                  <span className="drive-table-ver drive-tabular-nums">
                    v{doc.latestVersionNo}
                  </span>
                </td>

                <td className="drive-col-time">
                  <span
                    className="drive-table-time drive-tabular-nums"
                    title={formatFullTimestamp(doc.updatedAt)}
                  >
                    {formatRelativeTime(doc.updatedAt)}
                  </span>
                </td>

                <td
                  className="drive-col-actions"
                  onClick={(e) => e.stopPropagation()}
                  onDoubleClick={(e) => e.stopPropagation()}
                >
                  <div className="drive-table-row-actions">
                    {scope === 'active' ? (
                      <>
                        <button
                          type="button"
                          className="drive-row-action-btn"
                          title="打开协作编辑"
                          aria-label={`打开「${doc.title}」`}
                          onClick={() => onOpen(doc.id)}
                        >
                          <ExternalLink size={13} />
                        </button>
                        <button
                          type="button"
                          className={`drive-row-action-btn${isInspected ? ' is-active' : ''}`}
                          title="查看详情"
                          aria-label={`查看「${doc.title}」详情`}
                          onClick={() => onInspect(doc)}
                        >
                          <Info size={13} />
                        </button>
                        {canEdit && (
                          <button
                            type="button"
                            className={`drive-row-action-btn${doc.isStarred ? ' is-starred' : ''}`}
                            title={doc.isStarred ? '取消星标' : '星标收藏'}
                            aria-label={
                              doc.isStarred ? `取消星标「${doc.title}」` : `星标「${doc.title}」`
                            }
                            onClick={() => onToggleStar(doc)}
                          >
                            <Star size={13} fill={doc.isStarred ? 'currentColor' : 'none'} />
                          </button>
                        )}
                        <button
                          type="button"
                          className="drive-row-action-btn"
                          title="文档权限"
                          aria-label={`管理「${doc.title}」权限`}
                          onClick={() => onManageAcl(doc)}
                        >
                          <Shield size={13} />
                        </button>
                        {canEdit && (
                          <button
                            type="button"
                            className="drive-row-action-btn"
                            title="移动到目录"
                            aria-label={`移动「${doc.title}」`}
                            onClick={() => onRequestMove(doc)}
                          >
                            <FolderInput size={13} />
                          </button>
                        )}
                        {canEdit && (
                          <button
                            type="button"
                            className="drive-row-action-btn"
                            title="重命名"
                            aria-label={`重命名「${doc.title}」`}
                            onClick={() => onStartRename(doc)}
                          >
                            <Pencil size={13} />
                          </button>
                        )}
                        {canEdit && (
                          <button
                            type="button"
                            className="drive-row-action-btn is-danger"
                            title="移入回收站"
                            aria-label={`删除「${doc.title}」`}
                            onClick={() => onDelete(doc)}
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
                            className="drive-row-action-btn"
                            title="恢复文档"
                            aria-label={`恢复「${doc.title}」`}
                            onClick={() => onRecover(doc)}
                          >
                            <RotateCcw size={13} />
                          </button>
                        )}
                        {doc.role === 'owner' && (
                          <button
                            type="button"
                            className="drive-row-action-btn is-danger"
                            title="彻底删除"
                            aria-label={`彻底删除「${doc.title}」`}
                            onClick={() => onPermanentDelete(doc)}
                          >
                            <Trash2 size={13} />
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
  );
}
