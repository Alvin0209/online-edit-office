import { useCallback, useEffect, useMemo, useState } from 'react';
import type { DocRole } from '@online-office/shared-schema';
import { Shield, UserMinus, UserPlus } from 'lucide-react';
import { type AclEntry, type WorkspaceUser, api } from '../api';
import { ROLE_LABELS } from '../i18n';
import { ModalShell } from './ModalShell';

interface AclModalProps {
  docId: string;
  docTitle: string;
  currentUserId: string;
  isOwner: boolean;
  workspaceUsers?: WorkspaceUser[];
  onChanged?: () => void;
  onClose: () => void;
}

export function AclModal({
  docId,
  docTitle,
  currentUserId,
  isOwner,
  workspaceUsers = [],
  onChanged,
  onClose,
}: AclModalProps) {
  const [entries, setEntries] = useState<AclEntry[]>([]);
  const [loading, setLoading] = useState(true);
  const [loadError, setLoadError] = useState<string | null>(null);
  const [savingId, setSavingId] = useState<string | null>(null);
  const [addUserId, setAddUserId] = useState('');
  const [addRole, setAddRole] = useState<DocRole>('editor');
  const [tip, setTip] = useState<{ text: string; tone: 'info' | 'error' } | null>(null);

  const load = useCallback(async () => {
    setLoading(true);
    setLoadError(null);
    try {
      const res = await api.listAcl(currentUserId, docId);
      setEntries(res.entries);
    } catch (err) {
      setLoadError(`加载成员权限失败：${(err as Error).message}`);
    } finally {
      setLoading(false);
    }
  }, [currentUserId, docId]);

  useEffect(() => {
    void load();
  }, [load]);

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

  const handleRoleChange = async (userId: string, role: DocRole) => {
    setSavingId(userId);
    setTip(null);
    try {
      await api.updateAcl(currentUserId, docId, userId, role);
      await load();
      onChanged?.();
      setTip({
        text: '成员权限已更新，协同服务已实时断开其旧连接并重新校验。',
        tone: 'info',
      });
    } catch (err) {
      setTip({ text: `更新失败：${(err as Error).message}`, tone: 'error' });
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
      await api.updateAcl(currentUserId, docId, addUserId, addRole);
      await load();
      onChanged?.();
      setTip({
        text: `已添加「${targetUser?.name ?? '成员'}」为${ROLE_LABELS[addRole]}。`,
        tone: 'info',
      });
    } catch (err) {
      setTip({ text: `添加成员失败：${(err as Error).message}`, tone: 'error' });
    } finally {
      setSavingId(null);
    }
  };

  const handleRevoke = async (entry: AclEntry) => {
    setSavingId(entry.userId);
    setTip(null);
    try {
      await api.revokeAcl(currentUserId, docId, entry.userId);
      await load();
      onChanged?.();
      setTip({
        text: `已撤销「${entry.name}」的访问权限，其在线协同会话已被即时踢出。`,
        tone: 'info',
      });
    } catch (err) {
      setTip({ text: `撤销权限失败：${(err as Error).message}`, tone: 'error' });
    } finally {
      setSavingId(null);
    }
  };

  return (
    <ModalShell
      title="协作成员权限管理"
      subtitle={`${docTitle} · 修改或撤销权限后实时生效，越权连接将自动断开重校验`}
      headerIcon={<Shield size={16} />}
      className="modal-sm"
      busy={savingId !== null}
      onClose={onClose}
    >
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

      {isOwner && availableUsers.length > 0 && (
        <div className="acl-add-member-bar" style={{ marginBottom: 12 }}>
          <select
            className="acl-select acl-add-user-select"
            aria-label="选择要添加的协作成员"
            disabled={savingId !== null}
            value={addUserId}
            onChange={(e) => setAddUserId(e.target.value)}
          >
            {availableUsers.map((u) => (
              <option key={u.id} value={u.id}>
                {u.name}
              </option>
            ))}
          </select>
          <select
            className="acl-select"
            aria-label="选择新成员角色"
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
            <UserPlus size={13} /> 添加
          </button>
        </div>
      )}

      {loading && entries.length === 0 ? (
        <div className="muted-text" style={{ padding: '18px 4px', textAlign: 'center' }}>
          正在加载协作成员列表...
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
                  <div className="acl-name">{entry.name}</div>
                  <div className="muted-text">
                    {entry.userId === currentUserId ? '当前登录账号' : '工作区协作成员'}
                  </div>
                </div>
              </div>
              {isOwner && entry.userId !== currentUserId ? (
                <div className="acl-row-controls">
                  <select
                    className="acl-select"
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
                    className="btn btn-ghost btn-sm"
                    style={{ color: 'var(--danger)' }}
                    disabled={savingId === entry.userId}
                    title={`撤销 ${entry.name} 的文档访问权限`}
                    aria-label={`撤销 ${entry.name} 的文档访问权限`}
                    onClick={() => void handleRevoke(entry)}
                  >
                    <UserMinus size={13} /> 移除
                  </button>
                </div>
              ) : (
                <span className={`badge role-${entry.role}`}>{ROLE_LABELS[entry.role]}</span>
              )}
            </div>
          ))}
        </div>
      )}

      {!isOwner && (
        <div className="info-banner" style={{ marginTop: 14 }}>
          仅文档「所有者」可以调整或撤销其他成员的协作角色。
        </div>
      )}
    </ModalShell>
  );
}
