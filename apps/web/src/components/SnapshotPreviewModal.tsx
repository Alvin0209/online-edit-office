import { useEffect, useMemo } from 'react';
import { EditorContent, useEditor } from '@tiptap/react';
import Collaboration from '@tiptap/extension-collaboration';
import StarterKit from '@tiptap/starter-kit';
import Table from '@tiptap/extension-table';
import TableCell from '@tiptap/extension-table-cell';
import TableHeader from '@tiptap/extension-table-header';
import TableRow from '@tiptap/extension-table-row';
import TaskItem from '@tiptap/extension-task-item';
import TaskList from '@tiptap/extension-task-list';
import * as Y from 'yjs';
import {
  PdfYjsModel,
  SlidesYjsModel,
  UniverYjsModel,
  YDOC_ROOTS,
} from '@online-office/shared-schema';
import { RotateCcw, X } from 'lucide-react';
import type { SnapshotPayloadResponse } from '../api';
import { DOC_TYPE_LABELS } from '../i18n';

interface SnapshotPreviewModalProps {
  preview: SnapshotPayloadResponse;
  canRestore: boolean;
  restoring: boolean;
  onClose: () => void;
  onRestore: (snapshotId: string) => void;
}

function base64ToUint8Array(b64: string): Uint8Array {
  const binary = atob(b64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

function DocSandboxRenderer({ sandboxDoc }: { sandboxDoc: Y.Doc }) {
  const editor = useEditor(
    {
      editable: false,
      extensions: [
        StarterKit.configure({ history: false }),
        Table.configure({ resizable: false }),
        TableRow,
        TableHeader,
        TableCell,
        TaskList,
        TaskItem.configure({ nested: true }),
        Collaboration.configure({
          document: sandboxDoc,
          field: YDOC_ROOTS.PROSEMIRROR,
        }),
      ],
    },
    [sandboxDoc],
  );
  return <EditorContent editor={editor} />;
}

/**
 * 独立只读沙箱预览弹窗，支持全家桶四类文件（文档/表格/演示文稿/版式文档）。
 */
export function SnapshotPreviewModal({
  preview,
  canRestore,
  restoring,
  onClose,
  onRestore,
}: SnapshotPreviewModalProps) {
  const sandboxDoc = useMemo(() => {
    const doc = new Y.Doc();
    const bytes = base64ToUint8Array(preview.yjsUpdateV2Base64);
    Y.applyUpdateV2(doc, bytes);
    return doc;
  }, [preview.yjsUpdateV2Base64]);

  useEffect(() => {
    return () => {
      sandboxDoc.destroy();
    };
  }, [sandboxDoc]);

  const docType = preview.snapshot.docType;

  const sheetPreview = useMemo(() => {
    if (docType !== 'sheet') return null;
    return new UniverYjsModel(sandboxDoc).toWorkbookSnapshot();
  }, [sandboxDoc, docType]);

  const slidePreview = useMemo(() => {
    if (docType !== 'slide') return null;
    return new SlidesYjsModel(sandboxDoc).listSlides();
  }, [sandboxDoc, docType]);

  const pdfPreview = useMemo(() => {
    if (docType !== 'pdf') return null;
    return new PdfYjsModel(sandboxDoc).listAnnotations();
  }, [sandboxDoc, docType]);

  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div className="modal-panel" onClick={(e) => e.stopPropagation()}>
        <div className="modal-header">
          <div>
            <h3>
              只读沙箱预览（{DOC_TYPE_LABELS[docType]}）· 第 {preview.snapshot.versionNo} 版
              {preview.snapshot.label ? `（${preview.snapshot.label}）` : ''}
            </h3>
            <p className="muted-text">
              第 {preview.snapshot.docEpoch} 纪元 ·{' '}
              {new Date(preview.snapshot.createdAt).toLocaleString('zh-CN')} ·
              独立只读沙箱渲染，不影响当前在线协作者
            </p>
          </div>
          <div className="modal-actions">
            {canRestore && (
              <button
                className="btn btn-primary"
                disabled={restoring}
                onClick={() => onRestore(preview.snapshot.id)}
              >
                <RotateCcw size={15} />
                {restoring ? '正在安全回滚...' : '回滚到此版本'}
              </button>
            )}
            <button className="btn btn-ghost" title="关闭预览" onClick={onClose}>
              <X size={16} />
            </button>
          </div>
        </div>

        <div className="modal-body preview-editor-surface">
          {docType === 'doc' && <DocSandboxRenderer sandboxDoc={sandboxDoc} />}

          {docType === 'sheet' && sheetPreview && (
            <div className="sheet-sandbox-preview">
              {sheetPreview.sheetOrder.map((sid) => {
                const s = sheetPreview.sheets[sid];
                if (!s) return null;
                const rows = Object.keys(s.cellData).map(Number).sort((a, b) => a - b);
                const maxCol = Math.max(
                  3,
                  ...rows.flatMap((r) => Object.keys(s.cellData[r]).map(Number)),
                );
                return (
                  <div key={sid}>
                    <h4>工作表：{s.name}</h4>
                    <table className="preview-table">
                      <tbody>
                        {rows.map((r) => (
                          <tr key={r}>
                            {Array.from({ length: maxCol + 1 }, (_, c) => {
                              const cell = s.cellData[r]?.[c];
                              return <td key={c}>{cell?.f ?? cell?.v ?? ''}</td>;
                            })}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                );
              })}
            </div>
          )}

          {docType === 'slide' && slidePreview && (
            <div className="slide-sandbox-grid">
              {slidePreview.map((page, idx) => (
                <div
                  key={page.id}
                  className="slide-sandbox-card"
                  style={{
                    backgroundColor: page.background,
                    color: page.background === '#0F172A' ? '#F8FAFC' : '#0F172A',
                  }}
                >
                  <div className="slide-sandbox-index">第 {idx + 1} 页</div>
                  <h4>{page.title}</h4>
                  {page.elements.map((el) => (
                    <p key={el.id} className="slide-sandbox-text">
                      {el.content}
                    </p>
                  ))}
                </div>
              ))}
            </div>
          )}

          {docType === 'pdf' && pdfPreview && (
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
                  {ann.content && <div>{ann.content}</div>}
                </div>
              ))}
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
