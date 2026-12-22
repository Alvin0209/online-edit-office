import { useEffect, useRef, type ReactNode } from 'react';

interface ModalShellProps {
  title: string;
  subtitle?: string;
  onClose: () => void;
  /** Prevent accidental backdrop/Escape close while an async mutation is in flight */
  busy?: boolean;
  /** Optional width modifier class (e.g. 'modal-wide', 'modal-lg', 'modal-sm', 'modal-preview') */
  className?: string;
  headerIcon?: ReactNode;
  headerActions?: ReactNode;
  footer?: ReactNode;
  children: ReactNode;
}

const FOCUSABLE_SELECTOR =
  'button:not([disabled]), [href], input:not([disabled]), select:not([disabled]), textarea:not([disabled]), [tabindex]:not([tabindex="-1"])';

/**
 * Accessible, commercial-grade modal dialog shell:
 *  - `role="dialog" aria-modal="true"` with labelled heading
 *  - Capture-phase Escape dismissal (stops propagation so editors never handle Escape too)
 *  - Tab focus trapping & automatic focus restoration on close
 *  - Busy guard preventing mid-flight dismissal
 */
export function ModalShell({
  title,
  subtitle,
  onClose,
  busy = false,
  className = '',
  headerIcon,
  headerActions,
  footer,
  children,
}: ModalShellProps) {
  const cardRef = useRef<HTMLDivElement | null>(null);
  const busyRef = useRef(busy);
  const onCloseRef = useRef(onClose);
  busyRef.current = busy;
  onCloseRef.current = onClose;

  useEffect(() => {
    const prevActive = document.activeElement as HTMLElement | null;
    const card = cardRef.current;

    // Move initial focus inside dialog if nothing inside it has autofocus already
    if (card && !card.contains(document.activeElement)) {
      const first = card.querySelector<HTMLElement>(FOCUSABLE_SELECTOR);
      (first ?? card).focus({ preventScroll: true });
    }

    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        if (!busyRef.current) {
          onCloseRef.current();
        }
        return;
      }

      if (e.key === 'Tab' && card) {
        const focusables = Array.from(card.querySelectorAll<HTMLElement>(FOCUSABLE_SELECTOR)).filter(
          (el) => el.offsetParent !== null,
        );
        if (focusables.length === 0) return;
        const first = focusables[0];
        const last = focusables[focusables.length - 1];
        if (e.shiftKey) {
          if (document.activeElement === first || !card.contains(document.activeElement)) {
            e.preventDefault();
            last.focus();
          }
        } else if (document.activeElement === last || !card.contains(document.activeElement)) {
          e.preventDefault();
          first.focus();
        }
      }
    };

    window.addEventListener('keydown', onKeyDown, { capture: true });
    return () => {
      window.removeEventListener('keydown', onKeyDown, { capture: true });
      if (prevActive && typeof prevActive.focus === 'function' && document.contains(prevActive)) {
        prevActive.focus({ preventScroll: true });
      }
    };
  }, []);

  return (
    <div
      className="modal-backdrop"
      role="presentation"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget && !busy) {
          onClose();
        }
      }}
    >
      <div
        ref={cardRef}
        className={`modal-card ${className}`.trim()}
        role="dialog"
        aria-modal="true"
        aria-label={title}
        tabIndex={-1}
        onClick={(e) => e.stopPropagation()}
      >
        <div className="modal-header">
          <div className="modal-title-group">
            <h3>
              {headerIcon}
              <span>{title}</span>
            </h3>
            {subtitle && <p className="modal-subtitle">{subtitle}</p>}
          </div>
          <div className="modal-header-actions">
            {headerActions}
            <button
              type="button"
              className="icon-btn"
              disabled={busy}
              aria-label="关闭对话框"
              onClick={() => {
                if (!busy) onClose();
              }}
            >
              ✕
            </button>
          </div>
        </div>

        <div className="modal-body">{children}</div>

        {footer && <div className="modal-footer">{footer}</div>}
      </div>
    </div>
  );
}
