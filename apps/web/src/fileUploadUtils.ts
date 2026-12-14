import type { DocType } from '@online-office/shared-schema';

export const MAX_UPLOAD_BYTES = 35 * 1024 * 1024;

export const UPLOAD_CONFIG_BY_TYPE: Record<
  DocType,
  {
    accept: string;
    exts: string[];
    label: string;
    buttonText: string;
    emptyHint: string;
  }
> = {
  doc: {
    accept: '.docx,.md,.markdown,.txt,.html,.htm',
    exts: ['.docx', '.md', '.markdown', '.txt', '.html', '.htm'],
    label: '上传本地 Word 文档（可选，支持 .docx / .md / .txt / .html）',
    buttonText: '选择本地 Word 文件',
    emptyHint: '未选择文件（将创建默认协同 Word 文档，也可直接拖拽文件到此）',
  },
  sheet: {
    accept: '.xlsx,.csv,.tsv',
    exts: ['.xlsx', '.csv', '.tsv'],
    label: '上传本地 Excel 表格（可选，支持 .xlsx / .csv / .tsv）',
    buttonText: '选择本地 Excel 文件',
    emptyHint: '未选择文件（将创建含示例公式的 Excel 表格，也可直接拖拽文件到此）',
  },
  slide: {
    accept: '.pptx',
    exts: ['.pptx'],
    label: '上传本地 PPT 演示（可选，支持 .pptx）',
    buttonText: '选择本地 PPT 文件',
    emptyHint: '未选择文件（将创建双页协同示例 PPT，也可直接拖拽文件到此）',
  },
  pdf: {
    accept: '.pdf,application/pdf',
    exts: ['.pdf'],
    label: '上传本地 PDF 文件（可选，支持 .pdf）',
    buttonText: '选择本地 PDF 文件',
    emptyHint: '未选择文件（将自动生成双页协同示例 PDF，也可直接拖拽文件到此）',
  },
};

export const ALL_SUPPORTED_ACCEPT =
  '.docx,.md,.markdown,.txt,.html,.htm,.xlsx,.csv,.tsv,.pptx,.pdf,application/pdf';

const LEGACY_HINTS: Record<string, string> = {
  '.doc': '.docx',
  '.xls': '.xlsx',
  '.ppt': '.pptx',
};

const EXT_TO_TYPE: Record<string, DocType> = {
  '.docx': 'doc',
  '.md': 'doc',
  '.markdown': 'doc',
  '.txt': 'doc',
  '.html': 'doc',
  '.htm': 'doc',
  '.xlsx': 'sheet',
  '.csv': 'sheet',
  '.tsv': 'sheet',
  '.pptx': 'slide',
  '.pdf': 'pdf',
};

export function getExtension(fileName: string): string {
  const idx = fileName.lastIndexOf('.');
  return idx >= 0 ? fileName.slice(idx).toLowerCase() : '';
}

export function stripExtension(fileName: string): string {
  const idx = fileName.lastIndexOf('.');
  return idx > 0 ? fileName.slice(0, idx) : fileName;
}

export function detectClientFileType(
  fileName: string,
): { ok: true; docType: DocType } | { ok: false; error: string } {
  const ext = getExtension(fileName);
  if (LEGACY_HINTS[ext]) {
    return {
      ok: false,
      error: `暂不支持旧版 ${ext} 格式，请先另存为 ${LEGACY_HINTS[ext]} 后上传`,
    };
  }
  const docType = EXT_TO_TYPE[ext];
  if (!docType) {
    return {
      ok: false,
      error: `不支持的格式（${ext || '无后缀'}），仅支持 Word/Excel/PPT/PDF`,
    };
  }
  return { ok: true, docType };
}

export function formatFileSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

/**
 * Fast native File -> base64 string without main-thread string concatenation bottlenecks.
 */
export function fileToBase64(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      const result = typeof reader.result === 'string' ? reader.result : '';
      const comma = result.indexOf(',');
      resolve(comma >= 0 ? result.slice(comma + 1) : result);
    };
    reader.onerror = () => reject(new Error(`读取文件「${file.name}」失败`));
    reader.readAsDataURL(file);
  });
}
