import { useEffect, useState } from 'react';
import type { OrgNodeDto } from '@online-office/shared-schema';
import {
  Building2,
  ExternalLink,
  Folder,
  FolderInput,
  FolderOpen,
  GitBranch,
  Info,
  Link2,
  Lock,
  Shield,
  Star,
  Users,
  X,
} from 'lucide-react';
import {
  type AclEntry,
  type DocListItem,
  type OrgNodeAclResponse,
  api,
} from '../../api';
import { DOC_TYPE_LABELS, ROLE_LABELS, formatRelativeTime } from '../../i18n';
import { ORG_NODE_TYPE_LABELS } from '../OrgTreePanel';
import { DriveDocThumbnail } from './DriveDocThumbnail';

export type DriveInspectorTarget =
  | { kind: 'doc'; doc: DocListItem }
  | { kind: 'folder'; folder: OrgNodeDto; subFolderCount: number };

export interface DriveInspectorDrawerProps {
  open: boolean;
  target: DriveInspectorTarget | null;
  currentUserId: string;
  onClose: () => void;
  onOpenDoc: (docId: string) => void;
  onOpenFolder: (folderId: string) => void;
  onManageDocAcl: (doc: DocListItem) => void;
  onManageFolderAcl: (folder: OrgNodeDto) => void;
  onCopyShareLink: (docId: string, title: string) => void;
  onRequestMoveDocs: (docs: DocListItem[]) => void;
  onToggleStarDoc: (doc: DocListItem) => void;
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

export function DriveInspectorDrawer({
  open,
  target,
  currentUserId,
  onClose,
  onOpenDoc,
  onOpenFolder,
  onManageDocAcl,
  onManageFolderAcl,
  onCopyShareLink,
  onRequestMoveDocs,
  onToggleStarDoc,
}: DriveInspectorDrawerProps) {
  const [docAclEntries, setDocAclEntries] = useState<AclEntry[] | null>(null);
  const [docAclLoading, setDocAclLoading] = useState(false);
  const [docAclError, setDocAclError] = useState<string | null>(null);

  const [folderAclData, setFolderAclData] = useState<OrgNodeAclResponse | null>(null);
  const [folderAclLoading, setFolderAclLoading] = useState(false);
  const [folderAclError, setFolderAclError] = useState<string | null>(null);

  const targetKind = target?.kind ?? null;
  const targetDocId = target?.kind === 'doc' ? target.doc.id : null;
  const targetFolderId = target?.kind === 'folder' ? target.folder.id : null;
  const targetFolderTraverseOnly =
    target?.kind === 'folder' ? Boolean(target.folder.isTraverseOnly) : false;

  useEffect(() => {
    if (!open || targetKind !== 'doc' || !targetDocId) {
      setDocAclEntries(null);
      setDocAclLoading(false);
      setDocAclError(null);
      return;
    }

    let cancelled = false;
    setDocAclEntries(null);
    setDocAclLoading(true);
    setDocAclError(null);

    void api
      .listAcl(currentUserId, targetDocId)
      .then((res) => {
        if (cancelled) return;
        setDocAclEntries(res.entries);
      })
      .catch((err) => {
        if (cancelled) return;
        setDocAclError((err as Error).message || '加载协作成员失败');
      })
      .finally(() => {
        if (!cancelled) setDocAclLoading(false);
      });

    return () => {
      cancelled = true;
    };
  }, [open, targetKind, targetDocId, currentUserId]);

  useEffect(() => {
    if (!open || targetKind !== 'folder' || !targetFolderId || targetFolderTraverseOnly) {
      setFolderAclData(null);
      setFolderAclLoading(false);
      setFolderAclError(null);
      return;
    }

    let cancelled = false;
    setFolderAclData(null);
    setFolderAclLoading(true);
    setFolderAclError(null);

    void api
      .listOrgNodeAcl(currentUserId, targetFolderId)
      .then((res) => {
        if (cancelled) return;
        setFolderAclData(res);
      })
      .catch((err) => {
        if (cancelled) return;
        setFolderAclError((err as Error).message || '加载目录权限失败');
      })
      .finally(() => {
        if (!cancelled) setFolderAclLoading(false);
      });

    return () => {
      cancelled = true;
    };
  }, [open, targetKind, targetFolderId, targetFolderTraverseOnly, currentUserId]);

  const headerTitle =
    target?.kind === 'doc'
      ? '文档详情'
      : target?.kind === 'folder'
        ? '目录详情'
        : '详情预览';

  const renderFolderIcon = (folder: OrgNodeDto) => {
    if (folder.nodeType === 'department') return <Building2 size={28} />;
    if (folder.nodeType === 'team') return <Users size={28} />;
    return <Folder size={28} />;
  };

  return (
    <aside
      className={`drive-inspector${open ? ' is-open' : ''}`}
      aria-label="详情预览"
      aria-hidden={!open}
    >
      <div className="drive-inspector-header">
        <span className="drive-inspector-heading">{headerTitle}</span>
        <button
          type="button"
          className="drive-inspector-close-btn"
          title="关闭详情面板 (I)"
          aria-label="关闭详情面板"
          onClick={onClose}
        >
          <X size={15} />
        </button>
      </div>

      <div className="drive-inspector-scroll">
        {!target ? (
          <div className="drive-inspector-empty">
            <div className="drive-inspector-empty-icon">
              <Info size={20} />
            </div>
            <p>选中任意文件夹或文档查看详情、成员权限与快捷操作</p>
            <div className="drive-inspector-kbd-hint">
              快捷键 <kbd>I</kbd> 切换面板
            </div>
          </div>
        ) : target.kind === 'doc' ? (
          (() => {
            const { doc } = target;
            const canEdit = doc.role === 'owner' || doc.role === 'editor';
            const isTrash = Boolean(doc.deletedAt);
            const authorName = doc.updatedByName?.trim() || '协作者';
            const visibleMembers = docAclEntries ? docAclEntries.slice(0, 5) : [];
            const overflowCount = docAclEntries ? Math.max(0, docAclEntries.length - 5) : 0;

            return (
              <div className="drive-inspector-content">
                <div className="drive-inspector-preview" data-doc-type={doc.docType}>
                  <DriveDocThumbnail docType={doc.docType} size="inspector" />
                </div>

                <div className="drive-inspector-identity">
                  <div className="drive-inspector-title-row">
                    <h3 className="drive-inspector-title" title={doc.title}>
                      {doc.title}
                    </h3>
                    {canEdit && !isTrash && (
                      <button
                        type="button"
                        className={`drive-inspector-star-btn${doc.isStarred ? ' is-starred' : ''}`}
                        title={doc.isStarred ? '取消星标' : '星标收藏'}
                        aria-label={doc.isStarred ? '取消星标' : '星标收藏'}
                        onClick={() => onToggleStarDoc(doc)}
                      >
                        <Star size={15} fill={doc.isStarred ? 'currentColor' : 'none'} />
                      </button>
                    )}
                  </div>
                  <div className="drive-inspector-subtags">
                    <span className="drive-file-type-chip" data-doc-type={doc.docType}>
                      {DOC_TYPE_LABELS[doc.docType]}
                    </span>
                    {isTrash && <span className="drive-inspector-trash-tag">回收站</span>}
                  </div>
                </div>

                <div className="drive-inspector-actions">
                  {!isTrash && (
                    <button
                      type="button"
                      className="btn btn-primary btn-sm drive-inspector-primary-btn"
                      onClick={() => onOpenDoc(doc.id)}
                    >
                      <ExternalLink size={14} />
                      <span>打开协作编辑</span>
                    </button>
                  )}
                  <div className="drive-inspector-secondary-actions">
                    <button
                      type="button"
                      className="btn btn-ghost btn-sm drive-inspector-action-chip"
                      onClick={() => onCopyShareLink(doc.id, doc.title)}
                    >
                      <Link2 size={13} />
                      <span>复制链接</span>
                    </button>
                    {canEdit && !isTrash && (
                      <button
                        type="button"
                        className="btn btn-ghost btn-sm drive-inspector-action-chip"
                        onClick={() => onRequestMoveDocs([doc])}
                      >
                        <FolderInput size={13} />
                        <span>移动目录</span>
                      </button>
                    )}
                    <button
                      type="button"
                      className="btn btn-ghost btn-sm drive-inspector-action-chip"
                      onClick={() => onManageDocAcl(doc)}
                    >
                      <Shield size={13} />
                      <span>管理权限</span>
                    </button>
                  </div>
                </div>

                <div className="drive-inspector-section">
                  <div className="drive-inspector-section-title">文档属性</div>
                  <dl className="drive-inspector-dl">
                    <div className="drive-inspector-dl-row">
                      <dt>所属位置</dt>
                      <dd title={doc.orgPath.length > 0 ? doc.orgPath.join(' / ') : '未归类文件'}>
                        {doc.orgPath.length > 0 ? doc.orgPath.join(' / ') : '未归类文件'}
                      </dd>
                    </div>
                    <div className="drive-inspector-dl-row">
                      <dt>文档类型</dt>
                      <dd>{DOC_TYPE_LABELS[doc.docType]}</dd>
                    </div>
                    <div className="drive-inspector-dl-row">
                      <dt>我的角色</dt>
                      <dd>
                        <span className="drive-role-indicator" data-role={doc.role}>
                          <span className="drive-role-dot" data-role={doc.role} aria-hidden="true" />
                          <span>{ROLE_LABELS[doc.role]}</span>
                        </span>
                      </dd>
                    </div>
                    <div className="drive-inspector-dl-row">
                      <dt>当前版本</dt>
                      <dd className="drive-tabular-nums">
                        v{doc.latestVersionNo} · 第 {doc.docEpoch} 纪元
                      </dd>
                    </div>
                    <div className="drive-inspector-dl-row">
                      <dt>最近修改</dt>
                      <dd
                        className="drive-tabular-nums"
                        title={formatFullTimestamp(doc.updatedAt)}
                      >
                        {formatRelativeTime(doc.updatedAt)}
                      </dd>
                    </div>
                    <div className="drive-inspector-dl-row">
                      <dt>最后修改人</dt>
                      <dd>
                        <span className="drive-inspector-author">
                          <span
                            className="drive-micro-avatar"
                            style={{ backgroundColor: getDeterministicAvatarColor(authorName) }}
                            aria-hidden="true"
                          >
                            {authorName.slice(0, 1).toUpperCase()}
                          </span>
                          <span>{authorName}</span>
                        </span>
                      </dd>
                    </div>
                  </dl>
                </div>

                <div className="drive-inspector-section">
                  <div className="drive-inspector-section-head">
                    <span className="drive-inspector-section-title">协作成员</span>
                    {docAclEntries && (
                      <span className="drive-inspector-count-pill drive-tabular-nums">
                        {docAclEntries.length}
                      </span>
                    )}
                  </div>

                  {docAclLoading ? (
                    <div className="drive-inspector-acl-skeleton" aria-busy="true">
                      <span className="drive-skeleton-line" />
                      <span className="drive-skeleton-line" />
                      <span className="drive-skeleton-line is-short" />
                    </div>
                  ) : docAclError ? (
                    <div className="drive-inspector-acl-note">{docAclError}</div>
                  ) : visibleMembers.length === 0 ? (
                    <div className="drive-inspector-acl-note">暂无协作成员记录</div>
                  ) : (
                    <div className="drive-inspector-member-list">
                      {visibleMembers.map((entry) => (
                        <div key={entry.userId} className="drive-inspector-member-row">
                          <span className="drive-inspector-member-main">
                            <span
                              className="drive-micro-avatar"
                              style={{ backgroundColor: entry.avatarColor }}
                              aria-hidden="true"
                            >
                              {entry.name.slice(0, 1).toUpperCase()}
                            </span>
                            <span className="drive-inspector-member-name" title={entry.email}>
                              {entry.name}
                              {entry.userId === currentUserId && (
                                <span className="drive-inspector-self-mark">我</span>
                              )}
                            </span>
                          </span>
                          <span className="drive-role-indicator" data-role={entry.role}>
                            <span
                              className="drive-role-dot"
                              data-role={entry.role}
                              aria-hidden="true"
                            />
                            <span>{ROLE_LABELS[entry.role]}</span>
                          </span>
                        </div>
                      ))}
                      {overflowCount > 0 && (
                        <div className="drive-inspector-member-more drive-tabular-nums">
                          +{overflowCount} 位更多协作成员
                        </div>
                      )}
                    </div>
                  )}

                  <button
                    type="button"
                    className="drive-inspector-link-btn"
                    onClick={() => onManageDocAcl(doc)}
                  >
                    管理完整权限 →
                  </button>
                </div>
              </div>
            );
          })()
        ) : (
          (() => {
            const { folder, subFolderCount } = target;
            const canWrite = folder.canWrite !== false && !folder.isTraverseOnly;
            const canManage = folder.canManage === true && !folder.isTraverseOnly;
            const entries = folderAclData?.entries ?? [];
            const visibleMembers = entries.slice(0, 5);
            const overflowCount = Math.max(0, entries.length - 5);

            return (
              <div className="drive-inspector-content">
                <div className="drive-inspector-folder-stage" data-node-type={folder.nodeType}>
                  <div className="drive-inspector-folder-emblem" data-node-type={folder.nodeType}>
                    <span className="drive-inspector-folder-tab" aria-hidden="true" />
                    {renderFolderIcon(folder)}
                  </div>
                </div>

                <div className="drive-inspector-identity">
                  <div className="drive-inspector-title-row">
                    <h3 className="drive-inspector-title" title={folder.name}>
                      {folder.name}
                    </h3>
                  </div>
                  <div className="drive-inspector-subtags">
                    <span className="drive-inspector-node-chip" data-node-type={folder.nodeType}>
                      {ORG_NODE_TYPE_LABELS[folder.nodeType]}
                    </span>
                    {folder.isTraverseOnly ? (
                      <span className="drive-inspector-perm-note">
                        <Lock size={11} /> 仅路径可见
                      </span>
                    ) : !canWrite ? (
                      <span className="drive-inspector-perm-note">
                        <Lock size={11} /> 只读目录
                      </span>
                    ) : null}
                  </div>
                </div>

                <div className="drive-inspector-actions">
                  <button
                    type="button"
                    className="btn btn-primary btn-sm drive-inspector-primary-btn"
                    onClick={() => onOpenFolder(folder.id)}
                  >
                    <FolderOpen size={14} />
                    <span>进入目录</span>
                  </button>
                  {!folder.isTraverseOnly && (
                    <button
                      type="button"
                      className="btn btn-ghost btn-sm drive-inspector-action-chip is-full"
                      onClick={() => onManageFolderAcl(folder)}
                    >
                      <Shield size={13} />
                      <span>{canManage ? '管理目录权限' : '查看目录权限'}</span>
                    </button>
                  )}
                </div>

                <div className="drive-inspector-section">
                  <div className="drive-inspector-section-title">目录概览</div>
                  <dl className="drive-inspector-dl">
                    <div className="drive-inspector-dl-row">
                      <dt>节点层级</dt>
                      <dd>{ORG_NODE_TYPE_LABELS[folder.nodeType]}</dd>
                    </div>
                    <div className="drive-inspector-dl-row">
                      <dt>下级子目录</dt>
                      <dd className="drive-tabular-nums">{subFolderCount} 个</dd>
                    </div>
                    <div className="drive-inspector-dl-row">
                      <dt>含文档总数</dt>
                      <dd className="drive-tabular-nums">{folder.totalDocCount} 份</dd>
                    </div>
                    <div className="drive-inspector-dl-row">
                      <dt>我的权限</dt>
                      <dd>
                        {folder.isTraverseOnly ? (
                          <span className="drive-inspector-perm-note">
                            <Lock size={11} /> 仅路径可见
                          </span>
                        ) : folder.myRole ? (
                          <span className="drive-role-indicator" data-role={folder.myRole}>
                            <span
                              className="drive-role-dot"
                              data-role={folder.myRole}
                              aria-hidden="true"
                            />
                            <span>
                              {ROLE_LABELS[folder.myRole]}（{canWrite ? '可写入' : '只读'}）
                            </span>
                          </span>
                        ) : (
                          <span>{canWrite ? '可写入' : '只读'}</span>
                        )}
                      </dd>
                    </div>
                  </dl>
                </div>

                <div className="drive-inspector-section">
                  <div className="drive-inspector-section-head">
                    <span className="drive-inspector-section-title">目录权限</span>
                    {!folder.isTraverseOnly && folderAclData && (
                      <span className="drive-inspector-count-pill drive-tabular-nums">
                        {entries.length}
                      </span>
                    )}
                  </div>

                  {folder.isTraverseOnly ? (
                    <div className="drive-inspector-acl-note">
                      此节点仅用于展示组织路径层级，请进入下级有权限目录查看成员授权。
                    </div>
                  ) : folderAclLoading ? (
                    <div className="drive-inspector-acl-skeleton" aria-busy="true">
                      <span className="drive-skeleton-line" />
                      <span className="drive-skeleton-line" />
                      <span className="drive-skeleton-line is-short" />
                    </div>
                  ) : folderAclError ? (
                    <div className="drive-inspector-acl-note">{folderAclError}</div>
                  ) : (
                    <>
                      {folderAclData && (
                        <div
                          className="drive-inspector-inherit-pill"
                          data-inherited={folderAclData.inherited ? 'true' : 'false'}
                        >
                          <GitBranch size={11} />
                          <span>
                            {folderAclData.inherited && folderAclData.sourceNodeName
                              ? `继承自「${folderAclData.sourceNodeName}」`
                              : '本级独立权限'}
                          </span>
                        </div>
                      )}

                      {visibleMembers.length === 0 ? (
                        <div className="drive-inspector-acl-note">暂无可见目录成员</div>
                      ) : (
                        <div className="drive-inspector-member-list">
                          {visibleMembers.map((entry) => (
                            <div key={entry.userId} className="drive-inspector-member-row">
                              <span className="drive-inspector-member-main">
                                <span
                                  className="drive-micro-avatar"
                                  style={{ backgroundColor: entry.avatarColor }}
                                  aria-hidden="true"
                                >
                                  {entry.name.slice(0, 1).toUpperCase()}
                                </span>
                                <span className="drive-inspector-member-name" title={entry.email}>
                                  {entry.name}
                                  {entry.userId === currentUserId && (
                                    <span className="drive-inspector-self-mark">我</span>
                                  )}
                                </span>
                              </span>
                              <span className="drive-role-indicator" data-role={entry.role}>
                                <span
                                  className="drive-role-dot"
                                  data-role={entry.role}
                                  aria-hidden="true"
                                />
                                <span>{ROLE_LABELS[entry.role]}</span>
                              </span>
                            </div>
                          ))}
                          {overflowCount > 0 && (
                            <div className="drive-inspector-member-more drive-tabular-nums">
                              +{overflowCount} 位更多目录成员
                            </div>
                          )}
                        </div>
                      )}

                      <button
                        type="button"
                        className="drive-inspector-link-btn"
                        onClick={() => onManageFolderAcl(folder)}
                      >
                        {canManage ? '调整目录权限 →' : '查看完整目录权限 →'}
                      </button>
                    </>
                  )}
                </div>
              </div>
            );
          })()
        )}
      </div>
    </aside>
  );
}
