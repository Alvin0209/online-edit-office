import { useCallback, useEffect, useMemo, useState } from 'react';
import type { DocRole, OrgNodeDto } from '@online-office/shared-schema';
import {
  Building2,
  Folder,
  GitBranch,
  Lock,
  Shield,
  UserMinus,
  UserPlus,
  Users,
} from 'lucide-react';
import {
  type OrgNodeAclEntry,
  type OrgNodeAclResponse,
  type WorkspaceUser,
  api,
} from '../api';
import { ROLE_LABELS } from '../i18n';
import { ModalShell } from './ModalShell';
import { ORG_NODE_TYPE_LABELS } from './OrgTreePanel';

interface FolderAclModalProps {
  node: OrgNodeDto;
  currentUserId: string;
  workspaceUsers: WorkspaceUser[];
  onClose: () => void;
  onChanged?: () => void;
}

export function FolderAclModal({
  node,
  currentUserId,
  workspaceUsers,
  onClose,
  onChanged,
}: FolderAclModalProps) {
  const [aclData, setAclData] = useState<OrgNodeAclResponse | null>(null);
  const [loading, setLoading] = useState(true);
  const [loadError, setLoadError] = useState<string | null>(null);
  const [savingId, setSavingId] = useState<string | null>(null);
  const [applyToDocs, setApplyToDocs] = useState(false);
  const [addUserId, setAddUserId] = useState('');
  const [addRole, setAddRole] = useState<DocRole>('editor');
  const [tip, setTip] = useState<{ text: string; tone: 'info' | 'error' } | null>(null);

  const load = useCallback(async () => {
    setLoading(true);
    setLoadError(null);
    try {
      const res = await api.listOrgNodeAcl(currentUserId, node.id);
      setAclData(res);
    } catch (err) {
      setLoadError(`加载目录权限失败：${(err as Error).message}`);
    } finally {
      setLoading(false);
    }
  }, [currentUserId, node.id]);

  useEffect(() => {
    void load();
  }, [load]);

  const entries = aclData?.entries ?? [];
  const canManage = aclData ? aclData.canManage : node.canManage === true;

  const availableUsers = useMemo(() => {
    const existingIds = new Set(entries.map((e) => e.userId));
    return workspaceUsers.filter((u) => !existingIds.has(u.id));
  }, [workspaceUsers, entries]);

  useEffect(() => {
    if (availableUsers.length === 0) {
      setAddUserId('');
    } else if (!availableUsers.some((u) => u.id === addUserId)) {
      setAddUserId(availableUsers[0].id);
    }
  }, [availableUsers, addUserId]);

  const handleRoleChange = async (targetUserId: string, role: DocRole) => {
    setSavingId(targetUserId);
    setTip(null);
    try {
      const res = await api.updateOrgNodeAcl(currentUserId, node.id, targetUserId, role, {
        applyToDocs,
      });
      await load();
      onChanged?.();
      const docNote =
        applyToDocs && typeof res.updatedDocCount === 'number'
          ? `，并同步更新了 ${res.updatedDocCount} 份目录文档权限`
          : '';
      setTip({
        text: `已更新目录成员权限${docNote}。`,
        tone: 'info',
      });
    } catch (err) {
      setTip({ text: `更新权限失败：${(err as Error).message}`, tone: 'error' });
    } finally {
      setSavingId(null);
    }
  };

  const handleAddMember = async () => {
    if (!addUserId) return;
    setSavingId(addUserId);
    setTip(null);
    try {
      const targetUser = workspaceUsers.find((u) => u.id === addUserId);
      const res = await api.updateOrgNodeAcl(currentUserId, node.id, addUserId, addRole, {
        applyToDocs,
      });
      await load();
      onChanged?.();
      const docNote =
        applyToDocs && typeof res.updatedDocCount === 'number'
          ? `（同步应用至 ${res.updatedDocCount} 份文档）`
          : '';
      setTip({
        text: `已添加「${targetUser?.name ?? '成员'}」为${ROLE_LABELS[addRole]}${docNote}。`,
        tone: 'info',
      });
    } catch (err) {
      setTip({ text: `添加成员失败：${(err as Error).message}`, tone: 'error' });
    } finally {
      setSavingId(null);
    }
  };

  const handleRevoke = async (entry: OrgNodeAclEntry) => {
    setSavingId(entry.userId);
    setTip(null);
    try {
      await api.revokeOrgNodeAcl(currentUserId, node.id, entry.userId);
      await load();
      onChanged?.();
      setTip({
        text: `已移除「${entry.name}」对「${node.name}」的目录访问权限。`,
        tone: 'info',
      });
    } catch (err) {
      setTip({ text: `移除权限失败：${(err as Error).message}`, tone: 'error' });
    } finally {
      setSavingId(null);
    }
  };

  const renderNodeIcon = () => {
    if (node.nodeType === 'department') return <Building2 size={15} />;
    if (node.nodeType === 'team') return <Users size={15} />;
    return <Folder size={15} />;
  };

  return (
    <ModalShell
      title="文件夹与目录权限管理"
      subtitle={`${node.name} · 控制该组织节点及子目录的浏览、上传、归档与文档继承权限`}
      headerIcon={<Shield size={16} />}
      className="modal-md folder-acl-modal"
      busy={savingId !== null}
      onClose={onClose}
    >
      <div className="folder-acl-summary">
        <div className="folder-acl-summary-main">
          <span
            className={`folder-acl-node-badge type-${node.nodeType}`}
            data-node-type={node.nodeType}
          >
            {renderNodeIcon()}
            <span>{ORG_NODE_TYPE_LABELS[node.nodeType]}</span>
          </span>
          <strong className="folder-acl-node-name">{aclData?.nodeName ?? node.name}</strong>
          {aclData && (
            <span
              className={`folder-acl-inherit-pill ${aclData.inherited ? 'inherited' : 'direct'}`}
              data-inherited={aclData.inherited ? 'true' : 'false'}
            >
              <GitBranch size={11} />
              {aclData.inherited && aclData.sourceNodeName
                ? `继承自「${aclData.sourceNodeName}」`
                : '本级独立权限'}
            </span>
          )}
        </div>
        {(aclData?.myRole ?? node.myRole) && (
          <span
            className="folder-acl-role-pill"
            data-role={(aclData?.myRole ?? node.myRole)!}
          >
            <span
              className="drive-role-dot"
              data-role={(aclData?.myRole ?? node.myRole)!}
              aria-hidden="true"
            />
            <span>我的角色：{ROLE_LABELS[(aclData?.myRole ?? node.myRole)!]}</span>
          </span>
        )}
      </div>

      {tip && (
        <div
          className={tip.tone === 'error' ? 'error-banner' : 'info-banner'}
          style={{ marginBottom: 12 }}
          role="status"
        >
          {tip.text}
        </div>
      )}

      {loadError && (
        <div className="error-banner" style={{ marginBottom: 12 }} role="alert">
          <span>{loadError}</span>
          <button type="button" className="btn btn-ghost btn-sm" onClick={() => void load()}>
            重试
          </button>
        </div>
      )}

      {canManage && (
        <div className="folder-acl-controls-box">
          <label className="folder-acl-apply-checkbox">
            <input
              type="checkbox"
              checked={applyToDocs}
              disabled={savingId !== null}
              onChange={(e) => setApplyToDocs(e.target.checked)}
            />
            <span>
              <strong>同步应用到该目录现有文档</strong>
              <small>变更或新增成员权限时，同时更新本目录及子目录下已有文档的访问角色</small>
            </span>
          </label>

          {availableUsers.length > 0 && (
            <div className="acl-add-member-bar">
              <select
                className="acl-select acl-add-user-select"
                aria-label="选择要添加的工作区成员"
                disabled={savingId !== null}
                value={addUserId}
                onChange={(e) => setAddUserId(e.target.value)}
              >
                {availableUsers.map((u) => (
                  <option key={u.id} value={u.id}>
                    {u.name}（{u.email}）
                  </option>
                ))}
              </select>
              <select
                className="acl-select"
                aria-label="新成员目录角色"
                disabled={savingId !== null}
                value={addRole}
                onChange={(e) => setAddRole(e.target.value as DocRole)}
              >
                <option value="owner">{ROLE_LABELS.owner}</option>
                <option value="editor">{ROLE_LABELS.editor}</option>
                <option value="commenter">{ROLE_LABELS.commenter}</option>
                <option value="viewer">{ROLE_LABELS.viewer}</option>
              </select>
              <button
                type="button"
                className="btn btn-primary btn-sm"
                disabled={savingId !== null || !addUserId}
                onClick={() => void handleAddMember()}
              >
                <UserPlus size={13} /> 添加成员
              </button>
            </div>
          )}
        </div>
      )}

      <div className="folder-acl-member-count">
        <span>目录协作成员 ({entries.length})</span>
        {aclData && (
          <small className="folder-acl-member-count-sub">
            {aclData.inherited ? '包含上级继承授权' : '本级独立授权列表'}
          </small>
        )}
      </div>

      {loading && entries.length === 0 ? (
        <div className="muted-text folder-acl-empty-state">
          正在加载目录权限成员列表...
        </div>
      ) : entries.length === 0 ? (
        <div className="muted-text folder-acl-empty-state">
          当前目录暂无可见成员记录
        </div>
      ) : (
        <div className="acl-list">
          {entries.map((entry) => (
            <div key={entry.userId} className="acl-row">
              <div className="acl-user">
                <span className="peer-avatar" style={{ backgroundColor: entry.avatarColor }}>
                  {entry.name.slice(0, 1)}
                </span>
                <div>
                  <div className="acl-name">
                    {entry.name}
                    {entry.userId === currentUserId && (
                      <span className="acl-self-tag">当前账号</span>
                    )}
                  </div>
                  <div className="muted-text acl-source-meta">
                    {entry.source === 'inherited' && entry.inheritedFromName
                      ? `继承自「${entry.inheritedFromName}」`
                      : '本级直接授权'}
                    {' · '}
                    {entry.email}
                  </div>
                </div>
              </div>

              {canManage && entry.userId !== currentUserId ? (
                <div className="acl-row-controls">
                  <select
                    className="acl-select"
                    aria-label={`调整 ${entry.name} 的目录角色`}
                    disabled={savingId === entry.userId}
                    value={entry.role}
                    onChange={(e) => void handleRoleChange(entry.userId, e.target.value as DocRole)}
                  >
                    <option value="owner">{ROLE_LABELS.owner}</option>
                    <option value="editor">{ROLE_LABELS.editor}</option>
                    <option value="commenter">{ROLE_LABELS.commenter}</option>
                    <option value="viewer">{ROLE_LABELS.viewer}</option>
                  </select>
                  <button
                    type="button"
                    className="btn btn-ghost btn-sm folder-acl-revoke-btn"
                    style={{ color: 'var(--danger)' }}
                    disabled={savingId === entry.userId}
                    title={`移除 ${entry.name} 的目录权限`}
                    aria-label={`移除 ${entry.name} 的目录权限`}
                    onClick={() => void handleRevoke(entry)}
                  >
                    <UserMinus size={13} /> 移除
                  </button>
                </div>
              ) : (
                <span className="folder-acl-role-pill" data-role={entry.role}>
                  <span className="drive-role-dot" data-role={entry.role} aria-hidden="true" />
                  <span>{ROLE_LABELS[entry.role]}</span>
                </span>
              )}
            </div>
          ))}
        </div>
      )}

      {!canManage && (
        <div className="info-banner folder-acl-readonly-tip" style={{ marginTop: 14 }}>
          <Lock size={14} />
          <span>仅该目录「所有者」可以调整成员角色、添加成员或同步目录权限。</span>
        </div>
      )}
    </ModalShell>
  );
}
