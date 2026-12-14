import { useMemo, useRef, useState } from 'react';
import { type DocType, EXCEL_TEMPLATES, type OrgNodeDto } from '@online-office/shared-schema';
import {
  Building2,
  FileSpreadsheet,
  FileText,
  FileType2,
  LayoutTemplate,
  Paperclip,
  Presentation,
  Sparkles,
  Upload,
  X,
} from 'lucide-react';
import { buildOrgPathOptions } from './OrgTreePanel';
import {
  MAX_UPLOAD_BYTES,
  UPLOAD_CONFIG_BY_TYPE,
  detectClientFileType,
  fileToBase64,
  formatFileSize,
  stripExtension,
} from '../fileUploadUtils';
import { DOC_TYPE_DESCRIPTIONS, DOC_TYPE_LABELS } from '../i18n';

interface CreateDocModalProps {
  initialType?: DocType;
  creating: boolean;
  orgNodes: OrgNodeDto[];
  defaultOrgNodeId: string | null;
  onClose: () => void;
  onOpenExcelTemplates?: () => void;
  onCreate: (payload: {
    title: string;
    docType: DocType;
    fileName?: string;
    fileBase64?: string;
    templateId?: string;
    parentFolderId?: string | null;
  }) => Promise<void>;
}

const SUITE_ITEMS: Array<{
  type: DocType;
  accent: string;
  tag: string;
}> = [
  { type: 'doc', accent: '#2563EB', tag: 'Word' },
  { type: 'sheet', accent: '#059669', tag: 'Excel' },
  { type: 'slide', accent: '#EA580C', tag: 'PPT' },
  { type: 'pdf', accent: '#DC2626', tag: 'PDF' },
];

export function CreateDocModal({
  initialType = 'doc',
  creating,
  orgNodes,
  defaultOrgNodeId,
  onClose,
  onOpenExcelTemplates,
  onCreate,
}: CreateDocModalProps) {
  const [selectedType, setSelectedType] = useState<DocType>(initialType);
  const [title, setTitle] = useState('');
  const [targetOrgNodeId, setTargetOrgNodeId] = useState<string>(defaultOrgNodeId ?? '');
  const [selectedTemplateId, setSelectedTemplateId] = useState<string>('');
  const [selectedFile, setSelectedFile] = useState<File | null>(null);
  const [fileError, setFileError] = useState<string | null>(null);
  const [dragActive, setDragActive] = useState(false);
  const [readingFile, setReadingFile] = useState(false);
  const fileRef = useRef<HTMLInputElement | null>(null);
  const orgOptions = useMemo(() => buildOrgPathOptions(orgNodes), [orgNodes]);

  const uploadCfg = UPLOAD_CONFIG_BY_TYPE[selectedType];

  const handlePickFile = (file: File) => {
    setFileError(null);
    if (file.size > MAX_UPLOAD_BYTES) {
      setFileError(`文件超过大小上限（最大 ${formatFileSize(MAX_UPLOAD_BYTES)}）`);
      return;
    }
    const detected = detectClientFileType(file.name);
    if (!detected.ok) {
      setFileError(detected.error);
      return;
    }
    // Auto-switch the suite card if the dropped/selected file belongs to another Office type
    if (detected.docType !== selectedType) {
      setSelectedType(detected.docType);
    }
    setSelectedFile(file);
    if (!title.trim()) {
      setTitle(stripExtension(file.name));
    }
  };

  const handleSelectType = (nextType: DocType) => {
    setSelectedType(nextType);
    setFileError(null);
    if (nextType !== 'sheet') setSelectedTemplateId('');
    if (selectedFile) {
      const detected = detectClientFileType(selectedFile.name);
      if (!detected.ok || detected.docType !== nextType) {
        setSelectedFile(null);
      }
    }
  };

  const clearSelectedFile = () => {
    setSelectedFile(null);
    setFileError(null);
    if (fileRef.current) fileRef.current.value = '';
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setFileError(null);
    const chosenTpl =
      selectedType === 'sheet' && !selectedFile && selectedTemplateId
        ? EXCEL_TEMPLATES.find((t) => t.id === selectedTemplateId)
        : undefined;
    const fallbackTitle = selectedFile
      ? stripExtension(selectedFile.name)
      : chosenTpl
        ? chosenTpl.name
        : `新建${DOC_TYPE_LABELS[selectedType]}`;

    let fileBase64: string | undefined;
    let fileName: string | undefined;
    if (selectedFile) {
      setReadingFile(true);
      try {
        fileBase64 = await fileToBase64(selectedFile);
        fileName = selectedFile.name;
      } catch (err) {
        setFileError((err as Error).message);
        setReadingFile(false);
        return;
      }
      setReadingFile(false);
    }

    await onCreate({
      title: title.trim() || fallbackTitle,
      docType: selectedType,
      fileName,
      fileBase64,
      templateId: chosenTpl?.id,
      parentFolderId: targetOrgNodeId || null,
    });
  };

  const busy = creating || readingFile;

  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div className="modal-panel modal-md" onClick={(e) => e.stopPropagation()}>
        <div className="modal-header">
          <div>
            <h3>新建办公全家桶文档</h3>
            <p className="muted-text">
              支持新建空白协同文件或直接上传本地 Word / Excel / PPT / PDF 文件导入
            </p>
          </div>
          <button className="btn btn-ghost" title="关闭" onClick={onClose}>
            <X size={16} />
          </button>
        </div>

        <form className="modal-body create-modal-body" onSubmit={handleSubmit}>
          <div className="suite-grid">
            {SUITE_ITEMS.map((item) => {
              const active = selectedType === item.type;
              return (
                <button
                  type="button"
                  key={item.type}
                  className={`suite-card ${active ? 'selected' : ''}`}
                  style={active ? { borderColor: item.accent } : undefined}
                  onClick={() => handleSelectType(item.type)}
                >
                  <div
                    className="suite-card-icon"
                    style={{ backgroundColor: `${item.accent}18`, color: item.accent }}
                  >
                    {item.type === 'doc' && <FileText size={22} />}
                    {item.type === 'sheet' && <FileSpreadsheet size={22} />}
                    {item.type === 'slide' && <Presentation size={22} />}
                    {item.type === 'pdf' && <FileType2 size={22} />}
                  </div>
                  <div className="suite-card-content">
                    <div className="suite-card-title">
                      <strong>{DOC_TYPE_LABELS[item.type]}</strong>
                      <span
                        className="suite-tag"
                        style={{ color: item.accent, backgroundColor: `${item.accent}15` }}
                      >
                        {item.tag}
                      </span>
                    </div>
                    <p>{DOC_TYPE_DESCRIPTIONS[item.type]}</p>
                  </div>
                </button>
              );
            })}
          </div>

          <div className="form-field">
            <label>文件标题</label>
            <input
              type="text"
              autoFocus
              placeholder={`例如：2026 年度${DOC_TYPE_LABELS[selectedType]}`}
              value={title}
              onChange={(e) => setTitle(e.target.value)}
            />
          </div>

          <div className="form-field">
            <label style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}>
              <Building2 size={13} color="#2563EB" /> 归属组织 / 目录
            </label>
            <select
              className="org-select-input"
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

          {selectedType === 'sheet' && !selectedFile && (
            <div className="form-field">
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                <label style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}>
                  <Sparkles size={13} color="#059669" /> 从开源模板库快速创建（可选，内置动态公式）
                </label>
                {onOpenExcelTemplates && (
                  <button
                    type="button"
                    className="btn-link"
                    onClick={() => {
                      onClose();
                      onOpenExcelTemplates();
                    }}
                  >
                    <LayoutTemplate size={12} /> 浏览全部 {EXCEL_TEMPLATES.length} 套模板
                  </button>
                )}
              </div>
              <div className="create-tpl-pills">
                <button
                  type="button"
                  className={`create-tpl-chip ${!selectedTemplateId ? 'active' : ''}`}
                  onClick={() => setSelectedTemplateId('')}
                >
                  空白表格
                </button>
                {EXCEL_TEMPLATES.slice(0, 6).map((tpl) => (
                  <button
                    type="button"
                    key={tpl.id}
                    className={`create-tpl-chip ${selectedTemplateId === tpl.id ? 'active' : ''}`}
                    onClick={() => {
                      setSelectedTemplateId(tpl.id);
                      if (!title.trim()) setTitle(tpl.name);
                    }}
                    title={tpl.description}
                  >
                    {tpl.category} · {tpl.name.slice(0, 8)}
                  </button>
                ))}
              </div>
            </div>
          )}

          <div className="form-field">
            <label>{uploadCfg.label}</label>
            <input
              ref={fileRef}
              type="file"
              accept={uploadCfg.accept}
              style={{ display: 'none' }}
              onChange={(e) => {
                const f = e.target.files?.[0];
                if (f) handlePickFile(f);
              }}
            />
            <div
              className={`single-upload-zone ${dragActive ? 'drag-active' : ''} ${selectedFile ? 'has-file' : ''}`}
              onDragOver={(e) => {
                e.preventDefault();
                setDragActive(true);
              }}
              onDragLeave={() => setDragActive(false)}
              onDrop={(e) => {
                e.preventDefault();
                setDragActive(false);
                const f = e.dataTransfer.files?.[0];
                if (f) handlePickFile(f);
              }}
            >
              <button
                type="button"
                className="btn btn-ghost btn-sm"
                onClick={() => fileRef.current?.click()}
              >
                <Upload size={14} /> {uploadCfg.buttonText}
              </button>
              {selectedFile ? (
                <div className="selected-file-chip">
                  <Paperclip size={13} />
                  <span className="selected-file-name" title={selectedFile.name}>
                    {selectedFile.name}
                  </span>
                  <span className="muted-text">({formatFileSize(selectedFile.size)})</span>
                  <button
                    type="button"
                    className="mini-clear-btn"
                    title="清除已选文件"
                    onClick={clearSelectedFile}
                  >
                    <X size={13} />
                  </button>
                </div>
              ) : (
                <span className="muted-text">{uploadCfg.emptyHint}</span>
              )}
            </div>
            {fileError && <div className="form-error-hint">{fileError}</div>}
          </div>

          <div className="modal-footer">
            <button type="button" className="btn btn-ghost" onClick={onClose}>
              取消
            </button>
            <button type="submit" className="btn btn-primary" disabled={busy}>
              {busy
                ? selectedFile
                  ? '正在解析并导入...'
                  : '正在创建...'
                : selectedFile
                  ? `导入并创建${DOC_TYPE_LABELS[selectedType]}`
                  : `立即创建${DOC_TYPE_LABELS[selectedType]}`}
            </button>
          </div>
        </form>
      </div>
    </div>
  );
}
