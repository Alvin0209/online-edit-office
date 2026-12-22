import { useEffect, useMemo } from 'react';
import { EditorContent, useEditor } from '@tiptap/react';
import Collaboration from '@tiptap/extension-collaboration';
import * as Y from 'yjs';
import {
  PdfYjsModel,
  SlidesYjsModel,
  UniverYjsModel,
  YDOC_ROOTS,
} from '@online-office/shared-schema';
import { AlertTriangle, RotateCcw } from 'lucide-react';
import type { SnapshotPayloadResponse } from '../api';
import { DOC_TYPE_LABELS } from '../i18n';
import { ModalShell } from './ModalShell';
import { SlideSurface } from './SlideSurface';
import { createWordBaseExtensions } from './wordExtensions';

interface SnapshotPreviewModalProps {
  preview: SnapshotPayloadResponse;
  canRestore: boolean;
  restoring: boolean;
  onClose: () => void;
  onRestore: (snapshotId: string) => void;
}

const MAX_PREVIEW_ROWS = 200;
const MAX_PREVIEW_COLS = 40;

function base64ToUint8Array(b64: string): Uint8Array {
  const binary = atob(b64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

function colIndexToLetters(col: number): string {
  let n = col + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out || 'A';
}

function DocSandboxRenderer({ sandboxDoc }: { sandboxDoc: Y.Doc }) {
  const editor = useEditor(
    {
      editable: false,
      extensions: createWordBaseExtensions([
        Collaboration.configure({
          document: sandboxDoc,
          field: YDOC_ROOTS.PROSEMIRROR,
        }),
      ]),
    },
    [sandboxDoc],
  );
  return <EditorContent editor={editor} />;
}

/**
 * 独立只读沙箱预览弹窗，完整还原全家桶四类历史版本（Word 含图表样式 / Excel 行列标头与安全截断 / PPT 真矢量画布 / PDF 批注摘录）。
 */
export function SnapshotPreviewModal({
  preview,
  canRestore,
  restoring,
  onClose,
  onRestore,
}: SnapshotPreviewModalProps) {
  const { sandboxDoc, decodeError } = useMemo(() => {
    const doc = new Y.Doc();
    try {
      const bytes = base64ToUint8Array(preview.yjsUpdateV2Base64);
      Y.applyUpdateV2(doc, bytes);
      return { sandboxDoc: doc, decodeError: null as string | null };
    } catch (err) {
      return {
        sandboxDoc: doc,
        decodeError: `快照数据解码失败：${(err as Error).message || '无效的 Yjs V2 快照载荷'}`,
      };
    }
  }, [preview.yjsUpdateV2Base64]);

  useEffect(() => {
    return () => {
      sandboxDoc.destroy();
    };
  }, [sandboxDoc]);

  const docType = preview.snapshot.docType;

  const sheetPreview = useMemo(() => {
    if (decodeError || docType !== 'sheet') return null;
    try {
      return new UniverYjsModel(sandboxDoc).toWorkbookSnapshot();
    } catch {
      return null;
    }
  }, [sandboxDoc, docType, decodeError]);

  const slidePreview = useMemo(() => {
    if (decodeError || docType !== 'slide') return null;
    try {
      return new SlidesYjsModel(sandboxDoc).listSlides();
    } catch {
      return null;
    }
  }, [sandboxDoc, docType, decodeError]);

  const pdfPreview = useMemo(() => {
    if (decodeError || docType !== 'pdf') return null;
    try {
      return new PdfYjsModel(sandboxDoc).listAnnotations();
    } catch {
      return null;
    }
  }, [sandboxDoc, docType, decodeError]);

  return (
    <ModalShell
      title={`只读沙箱预览（${DOC_TYPE_LABELS[docType]}）· 第 ${preview.snapshot.versionNo} 版${preview.snapshot.label ? `（${preview.snapshot.label}）` : ''}`}
      subtitle={`第 ${preview.snapshot.docEpoch} 纪元 · ${new Date(preview.snapshot.createdAt).toLocaleString('zh-CN')} · 独立只读沙箱渲染，不影响当前在线协作者`}
      className="modal-wide modal-preview"
      busy={restoring}
      onClose={onClose}
      headerActions={
        canRestore ? (
          <button
            type="button"
            className="btn btn-primary btn-sm"
            disabled={restoring || Boolean(decodeError)}
            onClick={() => onRestore(preview.snapshot.id)}
          >
            <RotateCcw size={14} />
            {restoring ? '正在安全回滚...' : '回滚到此版本'}
          </button>
        ) : undefined
      }
    >
      <div className="preview-editor-surface">
        {decodeError && (
          <div className="error-banner" role="alert">
            <AlertTriangle size={16} />
            <span>{decodeError}</span>
          </div>
        )}

        {!decodeError && docType === 'doc' && <DocSandboxRenderer sandboxDoc={sandboxDoc} />}

        {!decodeError && docType === 'sheet' && sheetPreview && (
          <div className="sheet-sandbox-preview">
            {sheetPreview.sheetOrder.map((sid) => {
              const s = sheetPreview.sheets[sid];
              if (!s) return null;
              const allRows = Object.keys(s.cellData).map(Number).filter(Number.isFinite).sort((a, b) => a - b);
              const cappedRows = allRows.slice(0, MAX_PREVIEW_ROWS);
              let maxCol = 3;
              for (const r of cappedRows) {
                for (const cKey of Object.keys(s.cellData[r] ?? {})) {
                  const cNum = Number(cKey);
                  if (Number.isFinite(cNum) && cNum > maxCol) maxCol = cNum;
                }
              }
              const cappedMaxCol = Math.min(maxCol, MAX_PREVIEW_COLS - 1);
              return (
                <div key={sid} style={{ marginBottom: 18 }}>
                  <h4>
                    工作表：{s.name}
                    {allRows.length > MAX_PREVIEW_ROWS && (
                      <span className="muted-text" style={{ marginLeft: 8, fontWeight: 400 }}>
                        （共 {allRows.length} 行，沙箱预览前 {MAX_PREVIEW_ROWS} 行）
                      </span>
                    )}
                  </h4>
                  <div className="preview-table-scroll">
                    <table className="preview-table">
                      <thead>
                        <tr>
                          <th className="preview-row-hdr">#</th>
                          {Array.from({ length: cappedMaxCol + 1 }, (_, c) => (
                            <th key={c}>{colIndexToLetters(c)}</th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {cappedRows.map((r) => (
                          <tr key={r}>
                            <td className="preview-row-hdr">{r + 1}</td>
                            {Array.from({ length: cappedMaxCol + 1 }, (_, c) => {
                              const cell = s.cellData[r]?.[c];
                              const display =
                                cell?.f !== undefined
                                  ? cell.v !== undefined && cell.v !== null
                                    ? `${cell.v} (${cell.f})`
                                    : cell.f
                                  : cell?.v !== undefined && cell?.v !== null
                                    ? String(cell.v)
                                    : '';
                              return <td key={c}>{display}</td>;
                            })}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              );
            })}
          </div>
        )}

        {!decodeError && docType === 'slide' && slidePreview && (
          <div className="slide-sandbox-grid">
            {slidePreview.map((page, idx) => {
              const sw = page.slideWidth ?? 960;
              const previewScale = 360 / sw;
              return (
                <div key={page.id} className="slide-sandbox-card-v2">
                  <div className="slide-sandbox-index">
                    第 {idx + 1} 页 · {page.title || '未命名幻灯片'}
                  </div>
                  <div className="slide-sandbox-surface-wrap">
                    <SlideSurface page={page} scale={previewScale} interactive={false} />
                  </div>
                </div>
              );
            })}
          </div>
        )}

        {!decodeError && docType === 'pdf' && pdfPreview && (
          <div className="pdf-sandbox-list">
            <p className="muted-text">此历史快照共包含 {pdfPreview.length} 条协同批注记录：</p>
            {pdfPreview.length === 0 && <div className="empty-hint">该版本暂无批注</div>}
            {pdfPreview.map((ann) => (
              <div key={ann.id} className="snapshot-card">
                <div>
                  <strong>第 {ann.pageNumber} 页</strong> ·{' '}
                  {ann.type === 'highlight'
                    ? '框选高亮'
                    : ann.type === 'ink'
                      ? '手绘墨迹'
                      : '便利贴批注'}
                </div>
                {ann.textQuote?.exact && (
                  <blockquote className="pdf-sandbox-quote">“{ann.textQuote.exact}”</blockquote>
                )}
                {ann.content && <div>{ann.content}</div>}
              </div>
            ))}
          </div>
        )}
      </div>
    </ModalShell>
  );
}
