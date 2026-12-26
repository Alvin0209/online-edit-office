import type { DocType } from '@online-office/shared-schema';

export interface DriveDocThumbnailProps {
  docType: DocType;
  size?: 'card' | 'inspector' | 'mini';
}

export function DriveDocThumbnail({ docType, size = 'card' }: DriveDocThumbnailProps) {
  return (
    <div
      className={`drive-thumb-stage size-${size}`}
      data-doc-type={docType}
      aria-hidden="true"
    >
      {docType === 'doc' && (
        <div className="drive-mini-doc-page">
          <div className="drive-mini-doc-accent" />
          <div className="drive-mini-doc-content">
            <div className="drive-mini-doc-eyebrow" />
            <div className="drive-mini-doc-heading" />
            <div className="drive-mini-doc-callout">
              <span className="drive-mini-line w-85" />
              <span className="drive-mini-line w-62" />
            </div>
            <div className="drive-mini-doc-paragraphs">
              <span className="drive-mini-line w-full" />
              <span className="drive-mini-line w-92" />
              <span className="drive-mini-line w-78" />
              <span className="drive-mini-line w-55" />
            </div>
          </div>
        </div>
      )}

      {docType === 'sheet' && (
        <div className="drive-mini-sheet-page">
          <div className="drive-mini-sheet-head">
            <span className="drive-mini-sheet-corner" />
            <span className="drive-mini-sheet-col">A</span>
            <span className="drive-mini-sheet-col">B</span>
            <span className="drive-mini-sheet-col">C</span>
            <span className="drive-mini-sheet-col">D</span>
          </div>
          <div className="drive-mini-sheet-grid">
            <span className="drive-mini-sheet-row-num">1</span>
            <span className="drive-mini-sheet-cell is-header">
              <i className="drive-mini-cell-bar w-70" />
            </span>
            <span className="drive-mini-sheet-cell is-header">
              <i className="drive-mini-cell-bar w-55" />
            </span>
            <span className="drive-mini-sheet-cell is-header">
              <i className="drive-mini-cell-bar w-65" />
            </span>
            <span className="drive-mini-sheet-cell is-header">
              <i className="drive-mini-cell-bar w-50" />
            </span>

            <span className="drive-mini-sheet-row-num">2</span>
            <span className="drive-mini-sheet-cell">
              <i className="drive-mini-cell-bar w-78" />
            </span>
            <span className="drive-mini-sheet-cell is-active">
              <i className="drive-mini-cell-bar is-formula w-65" />
              <span className="drive-mini-sheet-handle" />
            </span>
            <span className="drive-mini-sheet-cell">
              <i className="drive-mini-cell-bar w-50" />
            </span>
            <span className="drive-mini-sheet-cell">
              <i className="drive-mini-cell-bar w-60" />
            </span>

            <span className="drive-mini-sheet-row-num">3</span>
            <span className="drive-mini-sheet-cell">
              <i className="drive-mini-cell-bar w-60" />
            </span>
            <span className="drive-mini-sheet-cell">
              <i className="drive-mini-cell-bar w-45" />
            </span>
            <span className="drive-mini-sheet-cell" />
            <span className="drive-mini-sheet-cell" />

            <span className="drive-mini-sheet-row-num">4</span>
            <span className="drive-mini-sheet-cell">
              <i className="drive-mini-cell-bar w-52" />
            </span>
            <span className="drive-mini-sheet-cell">
              <i className="drive-mini-cell-bar w-72" />
            </span>
            <span className="drive-mini-sheet-cell" />
            <span className="drive-mini-sheet-cell" />
          </div>

          <div className="drive-mini-sheet-chart">
            <svg
              className="drive-mini-sheet-chart-svg"
              viewBox="0 0 44 26"
              fill="none"
              xmlns="http://www.w3.org/2000/svg"
            >
              <line
                x1="2"
                y1="23"
                x2="42"
                y2="23"
                stroke="currentColor"
                strokeOpacity="0.22"
                strokeWidth="1"
              />
              <rect x="5" y="14" width="6.5" height="8.5" rx="1.5" fill="currentColor" fillOpacity="0.38" />
              <rect x="14.5" y="9" width="6.5" height="13.5" rx="1.5" fill="currentColor" fillOpacity="0.62" />
              <rect x="24" y="12" width="6.5" height="10.5" rx="1.5" fill="currentColor" fillOpacity="0.52" />
              <rect x="33.5" y="4" width="6.5" height="18.5" rx="1.5" fill="currentColor" fillOpacity="0.95" />
            </svg>
          </div>
        </div>
      )}

      {docType === 'slide' && (
        <div className="drive-mini-slide-page">
          <div className="drive-mini-slide-accent" />
          <div className="drive-mini-slide-inner">
            <div className="drive-mini-slide-header">
              <span className="drive-mini-slide-title" />
              <span className="drive-mini-slide-sub" />
            </div>
            <div className="drive-mini-slide-body">
              <div className="drive-mini-slide-kpi">
                <svg
                  className="drive-mini-slide-donut"
                  viewBox="0 0 36 36"
                  fill="none"
                  xmlns="http://www.w3.org/2000/svg"
                >
                  <circle
                    cx="18"
                    cy="18"
                    r="12.5"
                    stroke="currentColor"
                    strokeOpacity="0.16"
                    strokeWidth="4.2"
                  />
                  <circle
                    cx="18"
                    cy="18"
                    r="12.5"
                    stroke="currentColor"
                    strokeWidth="4.2"
                    strokeLinecap="round"
                    strokeDasharray="52 78.5"
                    transform="rotate(-90 18 18)"
                  />
                  <rect
                    x="13.5"
                    y="16.4"
                    width="9"
                    height="3.2"
                    rx="1.6"
                    fill="currentColor"
                    fillOpacity="0.72"
                  />
                </svg>
                <span className="drive-mini-slide-kpi-caption" />
              </div>
              <div className="drive-mini-slide-bullets">
                <div className="drive-mini-slide-bullet-card">
                  <span className="drive-mini-slide-dot" />
                  <div className="drive-mini-slide-bullet-lines">
                    <span className="drive-mini-line w-85" />
                    <span className="drive-mini-line w-55" />
                  </div>
                </div>
                <div className="drive-mini-slide-bullet-card">
                  <span className="drive-mini-slide-dot is-muted" />
                  <div className="drive-mini-slide-bullet-lines">
                    <span className="drive-mini-line w-78" />
                    <span className="drive-mini-line w-62" />
                  </div>
                </div>
              </div>
            </div>
          </div>
        </div>
      )}

      {docType === 'pdf' && (
        <div className="drive-mini-pdf-page">
          <div className="drive-mini-pdf-fold" />
          <div className="drive-mini-pdf-content">
            <div className="drive-mini-pdf-top">
              <span className="drive-mini-pdf-pill">PDF</span>
              <span className="drive-mini-pdf-meta-bar" />
            </div>
            <div className="drive-mini-pdf-lines">
              <span className="drive-mini-line w-78" />
              <span className="drive-mini-line w-full" />
              <div className="drive-mini-pdf-highlight">
                <span className="drive-mini-line w-92" />
              </div>
              <span className="drive-mini-line w-85" />
              <span className="drive-mini-line w-62" />
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
