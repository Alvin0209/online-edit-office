import { useEffect, useMemo, useState } from 'react';
import type { OrgNodeDto, OrgNodeType } from '@online-office/shared-schema';
import { AlertTriangle, Building2, Check, Folder, FolderInput, Inbox, Users, X } from 'lucide-react';
import { ORG_NODE_TYPE_LABELS, buildOrgPathOptions } from './OrgTreePanel';

export interface MoveConflictState {
  message: string;
  attemptedTargetId: string | null;
  currentParentFolderId: string | null;
}

interface MoveDocModalProps {
  title: string;
  subtitle: string;
  nodes: OrgNodeDto[];
  initialNodeId: string | null;
  busy?: boolean;
  conflict?: MoveConflictState | null;
  onCancel: () => void;
  onConfirm: (targetNodeId: string | null, forceMove?: boolean) => Promise<void>;
  onAdoptLatest?: () => void;
}

export function MoveDocModal({
  title,
  subtitle,
  nodes,
  initialNodeId,
  busy = false,
  conflict = null,
  onCancel,
  onConfirm,
  onAdoptLatest,
}: MoveDocModalProps) {
  const [selectedId, setSelectedId] = useState<string | null>(
    conflict ? conflict.attemptedTargetId : initialNodeId,
  );

  useEffect(() => {
    if (conflict) {
      setSelectedId(conflict.attemptedTargetId);
    }
  }, [conflict]);
  const options = useMemo(() => buildOrgPathOptions(nodes), [nodes]);

  const renderIcon = (type: OrgNodeType) => {
    if (type === 'department') return <Building2 size={14} style={{ color: '#2563EB' }} />;
    if (type === 'team') return <Users size={14} style={{ color: '#059669' }} />;
    return <Folder size={14} style={{ color: '#D97706' }} />;
  };

  return (
    <div className="modal-backdrop" onClick={onCancel}>
      <div className="modal-card move-org-modal" onClick={(e) => e.stopPropagation()}>
        <div className="modal-header">
          <div>
            <h3 style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
              <FolderInput size={18} style={{ color: '#2563EB' }} />
              {title}
            </h3>
            <p className="modal-sub">{subtitle}</p>
          </div>
          <button className="icon-btn" onClick={onCancel} aria-label="关闭">
            <X size={16} />
          </button>
        </div>

        {conflict && (
          <div className="move-conflict-banner" role="alert">
            <AlertTriangle size={16} className="move-conflict-icon" />
            <div className="move-conflict-body">
              <strong>检测到并发迁移冲突</strong>
              <p>{conflict.message}</p>
              <span className="move-conflict-hint">
                你可以选择「保留他人调整」，或确认「仍移至我选的部门」覆盖当前归属。
              </span>
            </div>
          </div>
        )}

        <div className="move-org-list">
          <button
            type="button"
            className={`move-org-option ${selectedId === null ? 'selected' : ''}`}
            onClick={() => setSelectedId(null)}
          >
            <Inbox size={14} style={{ color: '#64748B' }} />
            <span className="move-org-label">未归类文档（根目录）</span>
            {selectedId === null && <Check size={15} className="move-org-check" />}
          </button>

          {options.map((opt) => (
            <button
              key={opt.id}
              type="button"
              className={`move-org-option ${selectedId === opt.id ? 'selected' : ''}`}
              style={{ paddingLeft: 14 + opt.depth * 20 }}
              onClick={() => setSelectedId(opt.id)}
            >
              {renderIcon(opt.nodeType)}
              <span className="move-org-label">{opt.segments[opt.segments.length - 1]}</span>
              <span className="move-org-type-pill">{ORG_NODE_TYPE_LABELS[opt.nodeType]}</span>
              {selectedId === opt.id && <Check size={15} className="move-org-check" />}
            </button>
          ))}
        </div>

        <div className="modal-footer">
          {conflict ? (
            <>
              <button
                type="button"
                className="btn btn-ghost"
                onClick={onAdoptLatest ?? onCancel}
                disabled={busy}
              >
                保留他人调整（同步最新）
              </button>
              <button
                type="button"
                className="btn btn-primary"
                disabled={busy}
                onClick={() => void onConfirm(selectedId, true)}
              >
                {busy ? '正在覆盖移动...' : '仍移至我选的部门（覆盖）'}
              </button>
            </>
          ) : (
            <>
              <button type="button" className="btn btn-ghost" onClick={onCancel} disabled={busy}>
                取消
              </button>
              <button
                type="button"
                className="btn btn-primary"
                disabled={busy}
                onClick={() => void onConfirm(selectedId, false)}
              >
                {busy ? '正在移动...' : '确认移动到此处'}
              </button>
            </>
          )}
        </div>
      </div>
    </div>
  );
}

interface OrgNodeCreateModalProps {
  parentNode: OrgNodeDto | null;
  parentPathLabel: string;
  busy?: boolean;
  onCancel: () => void;
  onConfirm: (payload: { name: string; nodeType: OrgNodeType }) => Promise<void>;
}

export function OrgNodeCreateModal({
  parentNode,
  parentPathLabel,
  busy = false,
  onCancel,
  onConfirm,
}: OrgNodeCreateModalProps) {
  const defaultType: OrgNodeType = !parentNode
    ? 'department'
    : parentNode.nodeType === 'department'
      ? 'team'
      : 'folder';

  const [name, setName] = useState('');
  const [nodeType, setNodeType] = useState<OrgNodeType>(defaultType);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    const trimmed = name.trim();
    if (!trimmed) return;
    await onConfirm({ name: trimmed, nodeType });
  };

  return (
    <div className="modal-backdrop" onClick={onCancel}>
      <div className="modal-card org-create-modal" onClick={(e) => e.stopPropagation()}>
        <div className="modal-header">
          <div>
            <h3>{parentNode ? `在「${parentNode.name}」下新建节点` : '新建一级组织部门'}</h3>
            <p className="modal-sub">
              {parentNode ? `上级路径：${parentPathLabel}` : '创建顶层部门，可在其下继续细分小组与项目目录'}
            </p>
          </div>
          <button className="icon-btn" onClick={onCancel} aria-label="关闭">
            <X size={16} />
          </button>
        </div>

        <form onSubmit={handleSubmit}>
          <div className="modal-body-stack">
            <label className="field-label">节点层级类型</label>
            <div className="org-type-radio-group">
              {(
                [
                  ['department', '部门（如：信息部）'],
                  ['team', '小组（如：软件组）'],
                  ['folder', '目录（如：需求文档）'],
                ] as Array<[OrgNodeType, string]>
              ).map(([t, label]) => (
                <button
                  key={t}
                  type="button"
                  className={`org-type-radio ${nodeType === t ? 'active' : ''}`}
                  onClick={() => setNodeType(t)}
                >
                  {label}
                </button>
              ))}
            </div>

            <label className="field-label" style={{ marginTop: 12 }}>
              名称
            </label>
            <input
              className="text-input"
              autoFocus
              required
              placeholder={
                nodeType === 'department'
                  ? '例如：信息部、制造中心、市场部'
                  : nodeType === 'team'
                    ? '例如：软件组、前端组、硬件组'
                    : '例如：2026 项目归档、周报汇总'
              }
              value={name}
              onChange={(e) => setName(e.target.value)}
            />
          </div>

          <div className="modal-footer">
            <button type="button" className="btn btn-ghost" onClick={onCancel} disabled={busy}>
              取消
            </button>
            <button type="submit" className="btn btn-primary" disabled={busy || !name.trim()}>
              {busy ? '创建中...' : '立即创建'}
            </button>
          </div>
        </form>
      </div>
    </div>
  );
}
