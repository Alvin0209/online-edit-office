import { AlertTriangle } from 'lucide-react';
import { ModalShell } from './ModalShell';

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
    <ModalShell
      title={title}
      headerIcon={danger ? <AlertTriangle size={18} color="#DC2626" /> : undefined}
      className="modal-xs"
      busy={busy}
      onClose={onCancel}
      footer={
        <>
          <button type="button" className="btn btn-ghost" disabled={busy} onClick={onCancel}>
            取消
          </button>
          <button
            type="button"
            className={`btn ${danger ? 'btn-danger' : 'btn-primary'}`}
            disabled={busy}
            onClick={onConfirm}
          >
            {busy ? '处理中...' : confirmLabel}
          </button>
        </>
      }
    >
      <p style={{ margin: '0 0 6px', fontSize: 14, lineHeight: 1.65 }}>{description}</p>
    </ModalShell>
  );
}
