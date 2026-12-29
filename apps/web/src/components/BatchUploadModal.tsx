import { useMemo, useRef, useState } from 'react';
import type { DocType, ImportWarning, OrgNodeDto } from '@online-office/shared-schema';
import {
  AlertCircle,
  AlertTriangle,
  Building2,
  CheckCircle2,
  ExternalLink,
  FileSpreadsheet,
  FileText,
  FileType2,
  Loader2,
  Presentation,
  RotateCw,
  Trash2,
  UploadCloud,
} from 'lucide-react';
import { api } from '../api';
import { ModalShell } from './ModalShell';
import { buildOrgPathOptions } from './OrgTreePanel';
import {
  ALL_SUPPORTED_ACCEPT,
  formatFileSize,
  stripExtension,
  validateUploadFile,
} from '../fileUploadUtils';
import { DOC_TYPE_SHORT_LABELS } from '../i18n';

export interface BatchCreatedDoc {
  id: string;
  docType: DocType;
  title: string;
  importSummary?: string;
}

interface QueueItem {
  key: string;
  file: File;
  title: string;
  docType: DocType | null;
  status: 'pending' | 'invalid' | 'uploading' | 'success' | 'error';
  progressPct?: number;
  message?: string;
  warnings?: ImportWarning[];
  created?: BatchCreatedDoc;
}

interface BatchUploadModalProps {
  userId: string;
  orgNodes: OrgNodeDto[];
  defaultOrgNodeId: string | null;
  onClose: () => void;
  onBatchComplete: (createdDocs: BatchCreatedDoc[]) => Promise<void>;
  onOpenDoc: (docId: string) => void;
}

const CONCURRENCY = 3;

export function BatchUploadModal({
  userId,
  orgNodes,
  defaultOrgNodeId,
  onClose,
  onBatchComplete,
  onOpenDoc,
}: BatchUploadModalProps) {
  const [items, setItems] = useState<QueueItem[]>([]);
  const [targetOrgNodeId, setTargetOrgNodeId] = useState<string>(defaultOrgNodeId ?? '');
  const [dragActive, setDragActive] = useState(false);
  const [running, setRunning] = useState(false);
  const inputRef = useRef<HTMLInputElement | null>(null);
  const orgOptions = useMemo(() => buildOrgPathOptions(orgNodes), [orgNodes]);

  const appendFiles = (fileList: FileList | File[]) => {
    const incoming = Array.from(fileList);
    if (incoming.length === 0) return;

    setItems((prev) => {
      const existingKeys = new Set(prev.map((p) => p.key));
      const next = [...prev];
      for (const file of incoming) {
        const key = `${file.name}_${file.size}_${file.lastModified}`;
        if (existingKeys.has(key)) continue;
        existingKeys.add(key);

        const checked = validateUploadFile(file);
        if (!checked.ok) {
          next.push({
            key,
            file,
            title: stripExtension(file.name),
            docType: null,
            status: 'invalid',
            message: checked.error,
          });
          continue;
        }

        next.push({
          key,
          file,
          title: stripExtension(file.name),
          docType: checked.docType,
          status: 'pending',
        });
      }
      return next;
    });
  };

  const stats = useMemo(() => {
    let pending = 0;
    let uploading = 0;
    let success = 0;
    let error = 0;
    let invalid = 0;
    for (const item of items) {
      if (item.status === 'pending') pending++;
      else if (item.status === 'uploading') uploading++;
      else if (item.status === 'success') success++;
      else if (item.status === 'error') error++;
      else invalid++;
    }
    const validTotal = pending + uploading + success + error;
    const finished = success + error;
    return { pending, uploading, success, error, invalid, validTotal, finished };
  }, [items]);

  const createdDocs = useMemo(
    () => items.filter((i) => i.status === 'success' && i.created).map((i) => i.created!),
    [items],
  );

  const runImportForTargets = async (targetKeys: string[]) => {
    if (targetKeys.length === 0 || running) return;
    setRunning(true);

    // Snapshot latest item metadata for the run
    const snapshotMap = new Map(items.map((it) => [it.key, it]));
    const newlyCreated: BatchCreatedDoc[] = [];
    let cursor = 0;

    const worker = async () => {
      while (cursor < targetKeys.length) {
        const key = targetKeys[cursor++];
        const item = snapshotMap.get(key);
        if (!item || !item.docType) continue;

        setItems((prev) =>
          prev.map((p) =>
            p.key === key ? { ...p, status: 'uploading', progressPct: 2, message: '正在上传...' } : p,
          ),
        );

        try {
          const res = await api.importDocumentFile(
            userId,
            item.file,
            {
              title: item.title.trim() || stripExtension(item.file.name),
              docType: item.docType,
              parentFolderId: targetOrgNodeId || null,
            },
            (pct, phase) => {
              setItems((prev) =>
                prev.map((p) =>
                  p.key === key && p.status === 'uploading'
                    ? {
                        ...p,
                        progressPct: pct,
                        message: phase === 'uploading' ? `上传中 ${pct}%...` : '服务端高保真解析中...',
                      }
                    : p,
                ),
              );
            },
          );
          const created: BatchCreatedDoc = {
            id: res.id,
            docType: res.docType,
            title: res.title,
            importSummary: res.importSummary,
          };
          newlyCreated.push(created);
          setItems((prev) =>
            prev.map((p) =>
              p.key === key
                ? {
                    ...p,
                    status: 'success',
                    progressPct: 100,
                    message: res.importSummary || '导入成功',
                    warnings: res.importWarnings,
                    created,
                  }
                : p,
            ),
          );
        } catch (err) {
          setItems((prev) =>
            prev.map((p) =>
              p.key === key
                ? { ...p, status: 'error', progressPct: undefined, message: (err as Error).message }
                : p,
            ),
          );
        }
      }
    };

    const workers = Array.from({ length: Math.min(CONCURRENCY, targetKeys.length) }, () => worker());
    await Promise.all(workers);

    setRunning(false);
    if (newlyCreated.length > 0) {
      await onBatchComplete(newlyCreated);
    }
  };

  const handleStartUpload = () => {
    const targets = items.filter((i) => i.status === 'pending').map((i) => i.key);
    void runImportForTargets(targets);
  };

  const handleRetryFailed = () => {
    const targets = items.filter((i) => i.status === 'error').map((i) => i.key);
    void runImportForTargets(targets);
  };

  const renderTypeIcon = (type: DocType | null) => {
    if (type === 'doc') return <FileText size={15} className="icon-doc" />;
    if (type === 'sheet') return <FileSpreadsheet size={15} className="icon-sheet" />;
    if (type === 'slide') return <Presentation size={15} className="icon-slide" />;
    if (type === 'pdf') return <FileType2 size={15} className="icon-pdf" />;
    return <AlertCircle size={15} style={{ color: '#dc2626' }} />;
  };

  const progressPct =
    stats.validTotal > 0 ? Math.round((stats.finished / stats.validTotal) * 100) : 0;

  return (
    <ModalShell
      title="批量上传办公全家桶文件"
      subtitle="一次选择或拖拽多个 Word / Excel / PPT / PDF 文件，自动识别类型并转换为多人协同文档"
      className="modal-wide batch-upload-modal"
      busy={running}
      onClose={onClose}
    >
        <div className="batch-modal-body">
          <div className="batch-org-target-row">
            <label style={{ display: 'inline-flex', alignItems: 'center', gap: 6, fontWeight: 600, fontSize: 13 }}>
              <Building2 size={14} color="#2563EB" /> 导入归属组织 / 目录：
            </label>
            <select
              className="org-select-input"
              disabled={running}
              value={targetOrgNodeId}
              onChange={(e) => setTargetOrgNodeId(e.target.value)}
            >
              <option value="">未归类文档（根目录）</option>
              {orgOptions.map((opt) => (
                <option key={opt.id} value={opt.id}>
                  {opt.label}
                </option>
              ))}
            </select>
          </div>

          <input
            ref={inputRef}
            type="file"
            multiple
            accept={ALL_SUPPORTED_ACCEPT}
            style={{ display: 'none' }}
            onChange={(e) => {
              if (e.target.files) appendFiles(e.target.files);
              e.target.value = '';
            }}
          />

          <div
            className={`batch-dropzone ${dragActive ? 'drag-active' : ''}`}
            onClick={() => !running && inputRef.current?.click()}
            onDragOver={(e) => {
              e.preventDefault();
              if (!running) setDragActive(true);
            }}
            onDragLeave={() => setDragActive(false)}
            onDrop={(e) => {
              e.preventDefault();
              setDragActive(false);
              if (!running && e.dataTransfer.files) {
                appendFiles(e.dataTransfer.files);
              }
            }}
          >
            <UploadCloud size={34} className="batch-drop-icon" />
            <div className="batch-drop-title">点击选择多个本地文件，或将文件直接拖拽到此处</div>
            <div className="batch-format-pills">
              <span className="mini-type type-doc">Word: .docx / .md / .txt / .html</span>
              <span className="mini-type type-sheet">Excel: .xlsx / .csv / .tsv</span>
              <span className="mini-type type-slide">PPT: .pptx</span>
              <span className="mini-type type-pdf">PDF: .pdf</span>
            </div>
            <span className="muted-text">单文件最大支持 35 MB，支持混合类型并发极速导入</span>
          </div>

          {items.length > 0 && (
            <>
              <div className="batch-summary-bar">
                <div className="batch-summary-text">
                  已选 <strong>{items.length}</strong> 个文件
                  {stats.validTotal > 0 && (
                    <>
                      {' '}
                      · 进度 <strong>{stats.finished}/{stats.validTotal}</strong>
                    </>
                  )}
                  {stats.success > 0 && (
                    <span className="batch-count-ok">（成功 {stats.success}）</span>
                  )}
                  {stats.error > 0 && (
                    <span className="batch-count-err">（失败 {stats.error}）</span>
                  )}
                  {stats.invalid > 0 && (
                    <span className="batch-count-err">（格式不符 {stats.invalid}）</span>
                  )}
                </div>
                {!running && (
                  <button
                    type="button"
                    className="btn-link danger"
                    onClick={() => setItems([])}
                  >
                    清空列表
                  </button>
                )}
              </div>

              {(running || stats.finished > 0) && stats.validTotal > 0 && (
                <div className="batch-progress-track">
                  <div
                    className="batch-progress-fill"
                    style={{ width: `${progressPct}%` }}
                  />
                </div>
              )}

              <div className="batch-queue-list">
                {items.map((item) => (
                  <div key={item.key} className={`batch-queue-item status-${item.status}`}>
                    <div className="batch-item-main">
                      <div className="batch-item-leading">
                        {renderTypeIcon(item.docType)}
                        {item.docType ? (
                          <span className={`mini-type type-${item.docType}`}>
                            {DOC_TYPE_SHORT_LABELS[item.docType]}
                          </span>
                        ) : (
                          <span className="mini-type batch-badge-invalid">不支持</span>
                        )}
                      </div>

                      <div className="batch-item-info">
                        {item.status === 'pending' ? (
                          <input
                            type="text"
                            className="batch-title-input"
                            value={item.title}
                            disabled={running}
                            onChange={(e) => {
                              const nextTitle = e.target.value;
                              setItems((prev) =>
                                prev.map((p) => (p.key === item.key ? { ...p, title: nextTitle } : p)),
                              );
                            }}
                            title="可自定义导入后的文档标题"
                          />
                        ) : (
                          <div className="batch-title-static">{item.title}</div>
                        )}
                        <div className="batch-item-sub">
                          <span className="truncate-title">{item.file.name}</span>
                          <span>· {formatFileSize(item.file.size)}</span>
                          {item.message && (
                            <span
                              className={
                                item.status === 'error' || item.status === 'invalid'
                                  ? 'batch-msg-err'
                                  : item.status === 'success'
                                    ? 'batch-msg-ok'
                                    : ''
                              }
                            >
                              · {item.message}
                            </span>
                          )}
                        </div>
                      </div>
                    </div>

                    <div className="batch-item-right">
                      {item.status === 'pending' && (
                        <span className="batch-state-pill state-pending">等待上传</span>
                      )}
                      {item.status === 'uploading' && (
                        <span className="batch-state-pill state-uploading">
                          <Loader2 size={12} className="spin-icon" />{' '}
                          {typeof item.progressPct === 'number' ? `${item.progressPct}%` : '导入中'}
                        </span>
                      )}
                      {item.status === 'success' && item.created && (
                        <>
                          {item.warnings && item.warnings.length > 0 && (
                            <span
                              className="batch-state-pill state-warning"
                              title={item.warnings.map((w) => w.message).join('；')}
                            >
                              <AlertTriangle size={12} /> {item.warnings.length} 条兼容提示
                            </span>
                          )}
                          <span className="batch-state-pill state-success">
                            <CheckCircle2 size={12} /> 已完成
                          </span>
                          <button
                            type="button"
                            className="btn btn-ghost btn-sm"
                            onClick={() => {
                              onOpenDoc(item.created!.id);
                              onClose();
                            }}
                          >
                            <ExternalLink size={12} /> 打开
                          </button>
                        </>
                      )}
                      {(item.status === 'error' || item.status === 'invalid') && (
                        <span className="batch-state-pill state-error">
                          <AlertCircle size={12} /> {item.status === 'invalid' ? '不可导入' : '失败'}
                        </span>
                      )}
                      {!running && item.status !== 'uploading' && (
                        <button
                          type="button"
                          className="mini-clear-btn"
                          title="从队列移除"
                          onClick={() => setItems((prev) => prev.filter((p) => p.key !== item.key))}
                        >
                          <Trash2 size={14} />
                        </button>
                      )}
                    </div>
                  </div>
                ))}
              </div>
            </>
          )}

          <div className="modal-footer">
            <button type="button" className="btn btn-ghost" disabled={running} onClick={onClose}>
              {createdDocs.length > 0 && stats.pending === 0 ? '关闭' : '取消'}
            </button>
            {stats.error > 0 && !running && (
              <button type="button" className="btn btn-warning" onClick={handleRetryFailed}>
                <RotateCw size={14} /> 重试失败项（{stats.error}）
              </button>
            )}
            {stats.pending > 0 ? (
              <button
                type="button"
                className="btn btn-primary"
                disabled={running}
                onClick={handleStartUpload}
              >
                {running ? (
                  <>
                    <Loader2 size={14} className="spin-icon" /> 正在批量导入...
                  </>
                ) : (
                  <>
                    <UploadCloud size={15} /> 开始批量导入（{stats.pending} 份）
                  </>
                )}
              </button>
            ) : createdDocs.length > 0 ? (
              <button
                type="button"
                className="btn btn-primary"
                onClick={() => {
                  onOpenDoc(createdDocs[0].id);
                  onClose();
                }}
              >
                完成并打开首个文档
              </button>
            ) : (
              <button
                type="button"
                className="btn btn-primary"
                onClick={() => inputRef.current?.click()}
              >
                <UploadCloud size={15} /> 选择本地文件
              </button>
            )}
          </div>
        </div>
    </ModalShell>
  );
}
