import type { DocType } from '@online-office/shared-schema';
import {
  FileSpreadsheet,
  FileText,
  FileType2,
  FolderPlus,
  LayoutTemplate,
  Lock,
  Presentation,
  Search,
  Trash2,
  UploadCloud,
  X,
} from 'lucide-react';

export interface DriveEmptyStateProps {
  variant: 'writable' | 'readonly' | 'filtered' | 'trash';
  folderName: string;
  canUpload: boolean;
  activeFilterCount: number;
  onTriggerUpload: () => void;
  onCreateDoc: (docType: DocType) => void;
  onOpenExcelTemplates: () => void;
  onCreateFolder?: () => void;
  onClearFilters: () => void;
}

interface QuickStartItem {
  docType: DocType;
  title: string;
  subtitle: string;
}

const QUICK_START_SUITE: QuickStartItem[] = [
  {
    docType: 'doc',
    title: 'Word 文档',
    subtitle: 'A4 排版 · 多人实时协同与 .docx 导出',
  },
  {
    docType: 'sheet',
    title: 'Excel 表格',
    subtitle: '公式实时计算 · .xlsx 双向无损兼容',
  },
  {
    docType: 'slide',
    title: 'PPT 演示',
    subtitle: '矢量幻灯片排版 · 全屏演示与导出',
  },
  {
    docType: 'pdf',
    title: 'PDF 批注',
    subtitle: '高清分页预览 · 高亮墨迹实时批注',
  },
];

function renderSuiteIcon(docType: DocType) {
  if (docType === 'sheet') return <FileSpreadsheet size={18} />;
  if (docType === 'slide') return <Presentation size={18} />;
  if (docType === 'pdf') return <FileType2 size={18} />;
  return <FileText size={18} />;
}

export function DriveEmptyState({
  variant,
  folderName,
  canUpload,
  activeFilterCount,
  onTriggerUpload,
  onCreateDoc,
  onOpenExcelTemplates,
  onCreateFolder,
  onClearFilters,
}: DriveEmptyStateProps) {
  if (variant === 'readonly') {
    return (
      <div className="drive-empty-state is-readonly">
        <div className="drive-empty-emblem is-readonly">
          <Lock size={22} />
        </div>
        <h3>「{folderName}」暂无可查阅文件</h3>
        <p>您当前在该目录为只读视图，暂无可见文档，无法新建或上传内容。</p>
      </div>
    );
  }

  if (variant === 'filtered') {
    return (
      <div className="drive-empty-state is-filtered">
        <div className="drive-empty-emblem is-filtered">
          <Search size={22} />
        </div>
        <h3>未找到匹配的文件夹或文档</h3>
        <p>
          {activeFilterCount > 0 ? (
            <>
              当前有 <span className="drive-tabular-nums">{activeFilterCount}</span>{' '}
              项筛选条件生效中，可调整关键字或清除筛选以查看全部内容。
            </>
          ) : (
            '当前筛选条件下暂无结果，可尝试更换关键字或切换目录范围。'
          )}
        </p>
        <div className="drive-empty-actions">
          <button type="button" className="btn btn-primary btn-sm" onClick={onClearFilters}>
            <X size={13} />
            <span>清除全部筛选条件</span>
          </button>
        </div>
      </div>
    );
  }

  if (variant === 'trash') {
    return (
      <div className="drive-empty-state is-trash">
        <div className="drive-empty-emblem is-trash">
          <Trash2 size={22} />
        </div>
        <h3>回收站很干净</h3>
        <p>被移入回收站的文档会暂存于此，随时可一键恢复。</p>
      </div>
    );
  }

  return (
    <div className="drive-empty-state is-writable">
      <div className="drive-empty-dropzone">
        <div className="drive-empty-emblem is-writable">
          <UploadCloud size={22} />
        </div>
        <div className="drive-empty-dropzone-copy">
          <h3>「{folderName}」暂无文档</h3>
          <p>
            拖入本地 .docx / .xlsx / .pptx / .pdf 文件自动解析入库，或从下方快速新建协同文档。
          </p>
        </div>
        {canUpload && (
          <button
            type="button"
            className="btn btn-primary btn-sm drive-empty-upload-btn"
            onClick={onTriggerUpload}
          >
            <UploadCloud size={14} />
            <span>上传本地文档</span>
          </button>
        )}
      </div>

      <div className="drive-quickstart-grid" role="group" aria-label="快速新建办公文档">
        {QUICK_START_SUITE.map((item) => (
          <button
            key={item.docType}
            type="button"
            className="drive-quickstart-tile"
            data-doc-type={item.docType}
            onClick={() => onCreateDoc(item.docType)}
          >
            <span className="drive-quickstart-icon" data-doc-type={item.docType}>
              {renderSuiteIcon(item.docType)}
            </span>
            <span className="drive-quickstart-copy">
              <strong>{item.title}</strong>
              <span>{item.subtitle}</span>
            </span>
          </button>
        ))}
      </div>

      <div className="drive-empty-links">
        <button
          type="button"
          className="drive-empty-link-btn"
          onClick={onOpenExcelTemplates}
        >
          <LayoutTemplate size={13} />
          <span>浏览 10 套 Excel 模板</span>
        </button>
        {onCreateFolder && (
          <button
            type="button"
            className="drive-empty-link-btn"
            onClick={onCreateFolder}
          >
            <FolderPlus size={13} />
            <span>新建子目录</span>
          </button>
        )}
      </div>
    </div>
  );
}
