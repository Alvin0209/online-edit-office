import { AlertTriangle, X } from 'lucide-react';

interface ConfirmModalProps {
  title: string;
  description: string;
  confirmLabel: string;
  danger?: boolean;
  busy?: boolean;
  onCancel: () => void;
  onConfirm: () => void;
}

export function ConfirmModal({
  title,
  description,
  confirmLabel,
  danger = false,
  busy = false,
  onCancel,
  onConfirm,
}: ConfirmModalProps) {
  return (
    <div className="modal-backdrop" onClick={onCancel}>
      <div className="modal-panel modal-xs" onClick={(e) => e.stopPropagation()}>
        <div className="modal-header">
          <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
            {danger && <AlertTriangle size={18} color="#DC2626" />}
            <h3 style={{ margin: 0 }}>{title}</h3>
          </div>
          <button className="btn btn-ghost" title="关闭" onClick={onCancel}>
            <X size={16} />
          </button>
        </div>
        <div className="modal-body">
          <p style={{ margin: '0 0 18px', fontSize: 14, lineHeight: 1.6 }}>{description}</p>
          <div className="modal-footer">
            <button className="btn btn-ghost" disabled={busy} onClick={onCancel}>
              取消
            </button>
            <button
              className={`btn ${danger ? 'btn-danger' : 'btn-primary'}`}
              disabled={busy}
              onClick={onConfirm}
            >
              {busy ? '处理中...' : confirmLabel}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
