import { useEffect, useState } from 'react';
import type { DocRole } from '@online-office/shared-schema';
import { Shield, X } from 'lucide-react';
import { type AclEntry, api } from '../api';
import { ROLE_LABELS } from '../i18n';

interface AclModalProps {
  docId: string;
  docTitle: string;
  currentUserId: string;
  isOwner: boolean;
  onClose: () => void;
}

export function AclModal({
  docId,
  docTitle,
  currentUserId,
  isOwner,
  onClose,
}: AclModalProps) {
  const [entries, setEntries] = useState<AclEntry[]>([]);
  const [savingId, setSavingId] = useState<string | null>(null);
  const [tip, setTip] = useState<string | null>(null);

  const load = async () => {
    const res = await api.listAcl(currentUserId, docId);
    setEntries(res.entries);
  };

  useEffect(() => {
    void load();
  }, [docId, currentUserId]);

  const handleRoleChange = async (userId: string, role: DocRole) => {
    setSavingId(userId);
    setTip(null);
    try {
      await api.updateAcl(currentUserId, docId, userId, role);
      await load();
      setTip('成员权限已更新，协同服务已实时刷新其连接权限。');
    } catch (err) {
      setTip(`更新失败：${(err as Error).message}`);
    } finally {
      setSavingId(null);
    }
  };

  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div className="modal-panel modal-sm" onClick={(e) => e.stopPropagation()}>
        <div className="modal-header">
          <div>
            <h3>
              <Shield size={16} style={{ verticalAlign: 'middle', marginRight: 6 }} />
              协作成员权限管理
            </h3>
            <p className="muted-text">{docTitle} · 修改权限后实时生效，越权连接将自动断开重校验</p>
          </div>
          <button className="btn btn-ghost" title="关闭" onClick={onClose}>
            <X size={16} />
          </button>
        </div>

        <div className="modal-body">
          {tip && <div className="info-banner" style={{ marginBottom: 12 }}>{tip}</div>}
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
                ) : (
                  <span className={`badge role-${entry.role}`}>{ROLE_LABELS[entry.role]}</span>
                )}
              </div>
            ))}
          </div>
          {!isOwner && (
            <div className="info-banner" style={{ marginTop: 14 }}>
              仅文档「所有者」可以调整其他成员的协作角色。
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
