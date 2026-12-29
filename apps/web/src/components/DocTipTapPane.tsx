import { memo, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type { HocuspocusProvider } from '@hocuspocus/provider';
import { EditorContent, useEditor, useEditorState, type Editor } from '@tiptap/react';
import Collaboration from '@tiptap/extension-collaboration';
import CollaborationCursor from '@tiptap/extension-collaboration-cursor';
import Placeholder from '@tiptap/extension-placeholder';
import { type DocPageSetup, type DocRole, YDOC_ROOTS } from '@online-office/shared-schema';
import type * as Y from 'yjs';
import { yUndoPluginKey } from 'y-prosemirror';
import {
  AlignCenter,
  AlignJustify,
  AlignLeft,
  AlignRight,
  Bold,
  CheckSquare,
  ChevronDown,
  ChevronUp,
  Code,
  Download,
  Eraser,
  FileCode2,
  Heading1,
  Heading2,
  Heading3,
  Highlighter,
  ImagePlus,
  IndentDecrease,
  IndentIncrease,
  Info,
  Italic,
  Link2,
  List,
  ListOrdered,
  ListTree,
  Maximize2,
  MessageSquarePlus,
  Minus,
  Palette,
  Pilcrow,
  Printer,
  Quote,
  Redo2,
  Replace,
  Ruler,
  Search,
  SeparatorHorizontal,
  Sparkles,
  Strikethrough,
  Subscript,
  Superscript,
  Table as TableIcon,
  Trash2,
  Underline as UnderlineIcon,
  Undo2,
  Upload,
  X,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import { api } from '../api';
import { captureWordSelection, type WordSelectionTarget } from '../aiSelection';
import { exportTipTapJsonToDocxBlob } from '../exporters/docxExporter';
import { UPLOAD_CONFIG_BY_TYPE, fileToBase64, stripExtension, validateUploadFile } from '../fileUploadUtils';
import type { PrintDocumentSource } from '../print/printEngine';
import {
  type CalloutTone,
  type DocSearchMatch,
  createWordBaseExtensions,
  findCrossMarkMatches,
  setDocSearchMeta,
} from './wordExtensions';

interface OutlineHeading {
  pos: number;
  level: number;
  text: string;
}

interface DocStats {
  cjkChars: number;
  latinWords: number;
  totalChars: number;
  selectedChars: number;
  estimatedPages: number;
  readingMinutes: number;
}

interface DocTipTapPaneProps {
  ydoc: Y.Doc;
  provider: HocuspocusProvider;
  docId: string;
  docTitle: string;
  role: DocRole;
  canEdit: boolean;
  userId: string;
  userName: string;
  userColor: string;
  onDocReplaced?: (msg: string) => void;
  onRegisterPrintProvider?: (fn: (() => PrintDocumentSource | null) | null) => void;
  onOpenPrintPreview?: (source: PrintDocumentSource) => void;
  onNotify?: (msg: string, tone?: 'info' | 'success' | 'warning' | 'error') => void;
  onOpenAiSelection?: (text: string, target?: WordSelectionTarget) => void;
  isActiveView?: boolean;
}

const TEXT_COLORS = ['#0F172A', '#DC2626', '#EA580C', '#D97706', '#059669', '#2563EB', '#7C3AED', '#64748B'];
const HIGHLIGHT_COLORS = ['transparent', '#FEF08A', '#BBF7D0', '#BFDBFE', '#FECACA', '#E9D5FF'];
const CELL_BG_COLORS = ['transparent', '#F1F5F9', '#EFF6FF', '#ECFDF5', '#FFFBEB', '#FEF2F2'];
const FONT_SIZES = [
  { value: '12px', label: '12px (小五)' },
  { value: '14px', label: '14px (五号)' },
  { value: '15px', label: '15px (默认)' },
  { value: '16px', label: '16px (小四)' },
  { value: '18px', label: '18px (四号)' },
  { value: '20px', label: '20px (小三)' },
  { value: '24px', label: '24px (小二)' },
  { value: '28px', label: '28px (二号)' },
  { value: '32px', label: '32px (一号)' },
];
const FONT_FAMILIES = [
  { value: '', label: '默认字体' },
  { value: '"Microsoft YaHei", "PingFang SC", sans-serif', label: '微软雅黑' },
  { value: 'SimSun, "Songti SC", serif', label: '宋体' },
  { value: 'SimHei, "Heiti SC", sans-serif', label: '黑体' },
  { value: 'KaiTi, "Kaiti SC", serif', label: '楷体' },
  { value: 'Arial, Helvetica, sans-serif', label: 'Arial' },
  { value: '"Times New Roman", Georgia, serif', label: 'Times New Roman' },
  { value: '"JetBrains Mono", Consolas, monospace', label: '等宽代码' },
];
const LINE_HEIGHTS = [
  { value: null, label: '默认 (1.72)' },
  { value: '1.15', label: '紧凑 (1.15)' },
  { value: '1.5', label: '舒适 (1.5)' },
  { value: '1.75', label: '宽松 (1.75)' },
  { value: '2', label: '双倍 (2.0)' },
];
const MARGIN_PRESETS = [
  { id: 'normal', label: '常规 (2.54cm)', top: 72, right: 76, bottom: 72, left: 76 },
  { id: 'narrow', label: '窄边距 (1.27cm)', top: 44, right: 44, bottom: 44, left: 44 },
  { id: 'wide', label: '宽边距 (3.18cm)', top: 84, right: 108, bottom: 84, left: 108 },
] as const;

interface SlashCmdDef {
  id: string;
  label: string;
  desc: string;
  keywords: string;
  run: (editor: Editor, triggerImgUpload: () => void) => void;
}

const SLASH_COMMANDS: SlashCmdDef[] = [
  {
    id: 'h1',
    label: '一级标题 (H1)',
    desc: '章节主标题，自动纳入左侧文档大纲',
    keywords: 'h1 标题 一级 title',
    run: (ed) => ed.chain().focus().setHeading({ level: 1 }).run(),
  },
  {
    id: 'h2',
    label: '二级标题 (H2)',
    desc: '二级子章节标题',
    keywords: 'h2 标题 二级',
    run: (ed) => ed.chain().focus().setHeading({ level: 2 }).run(),
  },
  {
    id: 'h3',
    label: '三级标题 (H3)',
    desc: '小节标题',
    keywords: 'h3 标题 三级',
    run: (ed) => ed.chain().focus().setHeading({ level: 3 }).run(),
  },
  {
    id: 'callout',
    label: '高亮提示块 (Callout)',
    desc: '蓝/黄/绿/红醒目说明卡片，支持导出 Word',
    keywords: 'callout tip info 提示 卡片 强调',
    run: (ed) => ed.chain().focus().insertCallout('info').run(),
  },
  {
    id: 'bullet',
    label: '无序列表',
    desc: '项目要点清单',
    keywords: 'list ul 列表 无序',
    run: (ed) => ed.chain().focus().toggleBulletList().run(),
  },
  {
    id: 'ordered',
    label: '有序列表',
    desc: '自动编号步骤列表',
    keywords: 'ol 编号 有序 列表',
    run: (ed) => ed.chain().focus().toggleOrderedList().run(),
  },
  {
    id: 'task',
    label: '任务清单',
    desc: '带复选框的协同待办事项',
    keywords: 'todo task 任务 清单 待办',
    run: (ed) => ed.chain().focus().toggleTaskList().run(),
  },
  {
    id: 'table',
    label: '插入 3×3 表格',
    desc: '支持列宽拖拽、合并单元格与底纹配色',
    keywords: 'table 表格',
    run: (ed) => ed.chain().focus().insertTable({ rows: 3, cols: 3, withHeaderRow: true }).run(),
  },
  {
    id: 'image',
    label: '上传并插入图片',
    desc: '支持 PNG / JPG / WebP（也可直接 Ctrl+V 粘贴截图）',
    keywords: 'img image 图片 截图',
    run: (_ed, triggerImg) => triggerImg(),
  },
  {
    id: 'quote',
    label: '引用块',
    desc: '重点摘录或提示说明',
    keywords: 'quote 引用',
    run: (ed) => ed.chain().focus().toggleBlockquote().run(),
  },
  {
    id: 'code',
    label: '代码块',
    desc: '多行技术代码片段',
    keywords: 'code 代码',
    run: (ed) => ed.chain().focus().toggleCodeBlock().run(),
  },
  {
    id: 'hr',
    label: '水平分割线',
    desc: '轻量章节分隔线',
    keywords: 'hr divider 分割线 横线',
    run: (ed) => ed.chain().focus().setHorizontalRule().run(),
  },
  {
    id: 'pagebreak',
    label: '插入分页符',
    desc: '强制换页（导出 .docx 与打印生效）',
    keywords: 'page break 分页',
    run: (ed) => ed.chain().focus().insertContent({ type: 'pageBreak' }).run(),
  },
];

function escapeHtmlText(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function countDocTextZeroAlloc(text: string): { cjk: number; latinWords: number; nonWs: number } {
  let cjk = 0;
  let latinWords = 0;
  let nonWs = 0;
  let inLatinWord = false;
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i);
    if (code <= 32 || code === 160 || code === 12288) {
      inLatinWord = false;
      continue;
    }
    nonWs++;
    const isCjk =
      (code >= 0x4e00 && code <= 0x9fff) ||
      (code >= 0x3400 && code <= 0x4dbf) ||
      (code >= 0x3040 && code <= 0x30ff) ||
      (code >= 0xac00 && code <= 0xd7af);
    if (isCjk) {
      cjk++;
      inLatinWord = false;
    } else if (
      (code >= 48 && code <= 57) ||
      (code >= 65 && code <= 90) ||
      (code >= 97 && code <= 122)
    ) {
      if (!inLatinWord) {
        latinWords++;
        inLatinWord = true;
      }
    } else {
      inLatinWord = false;
    }
  }
  return { cjk, latinWords, nonWs };
}

function probeLocalImageDimensions(file: File): Promise<{ width: number; height: number } | null> {
  return new Promise((resolve) => {
    const url = URL.createObjectURL(file);
    const img = new Image();
    img.onload = () => {
      const w = img.naturalWidth;
      const h = img.naturalHeight;
      URL.revokeObjectURL(url);
      resolve(w > 0 && h > 0 ? { width: Math.min(640, w), height: Math.round(h * (Math.min(640, w) / w)) } : null);
    };
    img.onerror = () => {
      URL.revokeObjectURL(url);
      resolve(null);
    };
    img.src = url;
  });
}

function applyTextStyleAttr(editor: Editor, attrs: Record<string, string | null>) {
  const prev = editor.getAttributes('textStyle') || {};
  const merged: Record<string, string> = {};
  for (const [k, v] of Object.entries({ ...prev, ...attrs })) {
    if (v && v !== 'transparent') merged[k] = String(v);
  }
  if (Object.keys(merged).length === 0) {
    editor.chain().focus().unsetMark('textStyle').run();
  } else {
    editor.chain().focus().setMark('textStyle', merged).run();
  }
}

interface ToolbarEditorSnapshot {
  h1: boolean;
  h2: boolean;
  h3: boolean;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike: boolean;
  superscript: boolean;
  subscript: boolean;
  code: boolean;
  link: boolean;
  linkHref: string;
  bulletList: boolean;
  orderedList: boolean;
  taskList: boolean;
  blockquote: boolean;
  callout: boolean;
  textAlign: string;
  fontSize: string;
  fontFamily: string;
  lineHeight: string;
  firstLineIndent: boolean;
  canUndo: boolean;
  canRedo: boolean;
  inTable: boolean;
  isImageSelected: boolean;
  imageAlign: string;
  imageWidth: number | null;
}

function toolbarSnapshotsEqual(a: ToolbarEditorSnapshot | null, b: ToolbarEditorSnapshot | null): boolean {
  if (a === b) return true;
  if (!a || !b) return false;
  return (
    a.h1 === b.h1 &&
    a.h2 === b.h2 &&
    a.h3 === b.h3 &&
    a.bold === b.bold &&
    a.italic === b.italic &&
    a.underline === b.underline &&
    a.strike === b.strike &&
    a.superscript === b.superscript &&
    a.subscript === b.subscript &&
    a.code === b.code &&
    a.link === b.link &&
    a.linkHref === b.linkHref &&
    a.bulletList === b.bulletList &&
    a.orderedList === b.orderedList &&
    a.taskList === b.taskList &&
    a.blockquote === b.blockquote &&
    a.callout === b.callout &&
    a.textAlign === b.textAlign &&
    a.fontSize === b.fontSize &&
    a.fontFamily === b.fontFamily &&
    a.lineHeight === b.lineHeight &&
    a.firstLineIndent === b.firstLineIndent &&
    a.canUndo === b.canUndo &&
    a.canRedo === b.canRedo &&
    a.inTable === b.inTable &&
    a.isImageSelected === b.isImageSelected &&
    a.imageAlign === b.imageAlign &&
    a.imageWidth === b.imageWidth
  );
}

function selectToolbarState(editor: Editor): ToolbarEditorSnapshot {
  const ts = editor.getAttributes('textStyle') || {};
  const para = editor.isActive('heading')
    ? editor.getAttributes('heading')
    : editor.getAttributes('paragraph');
  const linkAttrs = editor.getAttributes('link') || {};
  const isImageSelected = editor.isActive('docImage');
  const imgAttrs = isImageSelected ? editor.getAttributes('docImage') : {};
  return {
    h1: editor.isActive('heading', { level: 1 }),
    h2: editor.isActive('heading', { level: 2 }),
    h3: editor.isActive('heading', { level: 3 }),
    bold: editor.isActive('bold'),
    italic: editor.isActive('italic'),
    underline: editor.isActive('underline'),
    strike: editor.isActive('strike'),
    superscript: editor.isActive('superscript'),
    subscript: editor.isActive('subscript'),
    code: editor.isActive('code'),
    link: editor.isActive('link'),
    linkHref: typeof linkAttrs.href === 'string' ? linkAttrs.href : '',
    bulletList: editor.isActive('bulletList'),
    orderedList: editor.isActive('orderedList'),
    taskList: editor.isActive('taskList'),
    blockquote: editor.isActive('blockquote'),
    callout: editor.isActive('callout'),
    textAlign: (isImageSelected ? imgAttrs.align : para?.textAlign) || 'left',
    fontSize: ts.fontSize || '15px',
    fontFamily: ts.fontFamily || '',
    lineHeight: para?.lineHeight ? String(para.lineHeight) : '',
    firstLineIndent: Number(para?.firstLineIndent) > 0,
    canUndo: editor.can().undo(),
    canRedo: editor.can().redo(),
    inTable: editor.isActive('table'),
    isImageSelected,
    imageAlign: imgAttrs.align || 'left',
    imageWidth: Number.isFinite(Number(imgAttrs.width)) ? Number(imgAttrs.width) : null,
  };
}

interface WordToolbarProps {
  editor: Editor;
  canEdit: boolean;
  role: DocRole;
  outlineOpen: boolean;
  onToggleOutline: () => void;
  findOpen: boolean;
  onToggleFind: () => void;
  pageMode: 'a4' | 'flow';
  onTogglePageMode: () => void;
  rulerOpen: boolean;
  onToggleRuler: () => void;
  zoom: number;
  onZoomChange: (next: number) => void;
  uploadingImg: boolean;
  importingDocx: boolean;
  exportingDocx: boolean;
  onTriggerImgUpload: () => void;
  onTriggerDocxUpload: () => void;
  onExportDocx: () => void;
  onExportHtml: () => void;
  onPrint: () => void;
  openPopover: 'text' | 'bg' | 'lineHeight' | 'link' | 'callout' | null;
  setOpenPopover: React.Dispatch<
    React.SetStateAction<'text' | 'bg' | 'lineHeight' | 'link' | 'callout' | null>
  >;
}

const WordToolbar = memo(function WordToolbar({
  editor,
  canEdit,
  role,
  outlineOpen,
  onToggleOutline,
  findOpen,
  onToggleFind,
  pageMode,
  onTogglePageMode,
  rulerOpen,
  onToggleRuler,
  zoom,
  onZoomChange,
  uploadingImg,
  importingDocx,
  exportingDocx,
  onTriggerImgUpload,
  onTriggerDocxUpload,
  onExportDocx,
  onExportHtml,
  onPrint,
  openPopover,
  setOpenPopover,
}: WordToolbarProps) {
  const [linkDraft, setLinkDraft] = useState('');
  const st = useEditorState({
    editor,
    selector: ({ editor: ed }) => selectToolbarState(ed),
    equalityFn: toolbarSnapshotsEqual,
  });

  const knownFontSize = FONT_SIZES.some((f) => f.value === st.fontSize);
  const knownFontFamily = FONT_FAMILIES.some((f) => f.value === st.fontFamily);

  return (
    <div className="editor-toolbar">
      <div className="toolbar-group">
        <button
          className={`tool-btn ${outlineOpen ? 'active' : ''}`}
          onClick={onToggleOutline}
          title="显示/隐藏文档大纲目录"
        >
          <ListTree size={16} />
        </button>
        <button
          className="tool-btn"
          disabled={!canEdit || !st.canUndo}
          onClick={() => editor.chain().focus().undo().run()}
          title="个人独立撤销（Ctrl+Z）"
        >
          <Undo2 size={16} />
        </button>
        <button
          className="tool-btn"
          disabled={!canEdit || !st.canRedo}
          onClick={() => editor.chain().focus().redo().run()}
          title="个人独立重做（Ctrl+Y）"
        >
          <Redo2 size={16} />
        </button>
      </div>
      <div className="toolbar-divider" />

      <div className="toolbar-group">
        <button
          className={`tool-btn ${st.h1 ? 'active' : ''}`}
          disabled={!canEdit}
          onClick={() => editor.chain().focus().toggleHeading({ level: 1 }).run()}
          title="一级标题（Ctrl+Alt+1）"
        >
          <Heading1 size={16} />
        </button>
        <button
          className={`tool-btn ${st.h2 ? 'active' : ''}`}
          disabled={!canEdit}
          onClick={() => editor.chain().focus().toggleHeading({ level: 2 }).run()}
          title="二级标题（Ctrl+Alt+2）"
        >
          <Heading2 size={16} />
        </button>
        <button
          className={`tool-btn ${st.h3 ? 'active' : ''}`}
          disabled={!canEdit}
          onClick={() => editor.chain().focus().toggleHeading({ level: 3 }).run()}
          title="三级标题（Ctrl+Alt+3）"
        >
          <Heading3 size={16} />
        </button>

        <select
          className="doc-fontfamily-select"
          disabled={!canEdit}
          value={st.fontFamily}
          title="选择字体"
          onChange={(e) => applyTextStyleAttr(editor, { fontFamily: e.target.value || null })}
        >
          {!knownFontFamily && st.fontFamily && (
            <option value={st.fontFamily}>{st.fontFamily.split(',')[0].replace(/['"]/g, '')}</option>
          )}
          {FONT_FAMILIES.map((ff) => (
            <option key={ff.label} value={ff.value}>
              {ff.label}
            </option>
          ))}
        </select>

        <select
          className="doc-fontsize-select"
          disabled={!canEdit}
          value={st.fontSize}
          title="选择字号"
          onChange={(e) => applyTextStyleAttr(editor, { fontSize: e.target.value === '15px' ? null : e.target.value })}
        >
          {!knownFontSize && <option value={st.fontSize}>{st.fontSize}</option>}
          {FONT_SIZES.map((sz) => (
            <option key={sz.value} value={sz.value}>
              {sz.label}
            </option>
          ))}
        </select>

        <button
          className={`tool-btn ${st.bold ? 'active' : ''}`}
          disabled={!canEdit}
          onClick={() => editor.chain().focus().toggleBold().run()}
          title="加粗（Ctrl+B）"
        >
          <Bold size={16} />
        </button>
        <button
          className={`tool-btn ${st.italic ? 'active' : ''}`}
          disabled={!canEdit}
          onClick={() => editor.chain().focus().toggleItalic().run()}
          title="斜体（Ctrl+I）"
        >
          <Italic size={16} />
        </button>
        <button
          className={`tool-btn ${st.underline ? 'active' : ''}`}
          disabled={!canEdit}
          onClick={() => editor.chain().focus().toggleMark('underline').run()}
          title="下划线（Ctrl+U）"
        >
          <UnderlineIcon size={16} />
        </button>
        <button
          className={`tool-btn ${st.strike ? 'active' : ''}`}
          disabled={!canEdit}
          onClick={() => editor.chain().focus().toggleStrike().run()}
          title="删除线（Ctrl+Shift+X）"
        >
          <Strikethrough size={16} />
        </button>
        <button
          className={`tool-btn ${st.superscript ? 'active' : ''}`}
          disabled={!canEdit}
          onClick={() => editor.chain().focus().toggleMark('superscript').run()}
          title="上标"
        >
          <Superscript size={15} />
        </button>
        <button
          className={`tool-btn ${st.subscript ? 'active' : ''}`}
          disabled={!canEdit}
          onClick={() => editor.chain().focus().toggleMark('subscript').run()}
          title="下标"
        >
          <Subscript size={15} />
        </button>

        <div className="color-popover-wrap" onClick={(e) => e.stopPropagation()}>
          <button
            className={`tool-btn ${openPopover === 'text' ? 'active' : ''}`}
            disabled={!canEdit}
            onClick={() => setOpenPopover((m) => (m === 'text' ? null : 'text'))}
            title="字体颜色"
          >
            <Palette size={15} />
          </button>
          {openPopover === 'text' && (
            <div className="color-swatch-popover">
              {TEXT_COLORS.map((c) => (
                <button
                  key={c}
                  className="swatch-chip"
                  style={{ backgroundColor: c }}
                  title={c}
                  onClick={() => {
                    applyTextStyleAttr(editor, { color: c });
                    setOpenPopover(null);
                  }}
                />
              ))}
            </div>
          )}
        </div>

        <div className="color-popover-wrap" onClick={(e) => e.stopPropagation()}>
          <button
            className={`tool-btn ${openPopover === 'bg' ? 'active' : ''}`}
            disabled={!canEdit}
            onClick={() => setOpenPopover((m) => (m === 'bg' ? null : 'bg'))}
            title="文字高亮底纹"
          >
            <Highlighter size={15} />
          </button>
          {openPopover === 'bg' && (
            <div className="color-swatch-popover">
              {HIGHLIGHT_COLORS.map((c) => (
                <button
                  key={c}
                  className="swatch-chip"
                  style={{
                    backgroundColor: c === 'transparent' ? '#fff' : c,
                    border: c === 'transparent' ? '1px dashed #94a3b8' : undefined,
                  }}
                  title={c === 'transparent' ? '清除底纹' : c}
                  onClick={() => {
                    applyTextStyleAttr(editor, { backgroundColor: c === 'transparent' ? null : c });
                    setOpenPopover(null);
                  }}
                />
              ))}
            </div>
          )}
        </div>

        <button
          className={`tool-btn ${st.code ? 'active' : ''}`}
          disabled={!canEdit}
          onClick={() => editor.chain().focus().toggleCode().run()}
          title="行内代码（Ctrl+E）"
        >
          <Code size={16} />
        </button>

        <div className="color-popover-wrap" onClick={(e) => e.stopPropagation()}>
          <button
            className={`tool-btn ${st.link || openPopover === 'link' ? 'active' : ''}`}
            disabled={!canEdit}
            onClick={() => {
              setLinkDraft(st.linkHref || 'https://');
              setOpenPopover((m) => (m === 'link' ? null : 'link'));
            }}
            title="插入/编辑超链接（Ctrl+K）"
          >
            <Link2 size={15} />
          </button>
          {openPopover === 'link' && (
            <div className="word-popover-panel word-link-popover">
              <input
                type="url"
                autoFocus
                placeholder="https://example.com"
                value={linkDraft}
                onChange={(e) => setLinkDraft(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') {
                    e.preventDefault();
                    const href = linkDraft.trim();
                    if (href && href !== 'https://') {
                      editor.chain().focus().setMark('link', { href }).run();
                    } else {
                      editor.chain().focus().unsetMark('link').run();
                    }
                    setOpenPopover(null);
                  } else if (e.key === 'Escape') {
                    setOpenPopover(null);
                  }
                }}
              />
              <div className="word-link-popover-actions">
                {st.link && (
                  <button
                    type="button"
                    className="btn btn-ghost btn-sm"
                    onClick={() => {
                      editor.chain().focus().unsetMark('link').run();
                      setOpenPopover(null);
                    }}
                  >
                    移除链接
                  </button>
                )}
                <button
                  type="button"
                  className="btn btn-primary btn-sm"
                  onClick={() => {
                    const href = linkDraft.trim();
                    if (href && href !== 'https://') {
                      editor.chain().focus().setMark('link', { href }).run();
                    }
                    setOpenPopover(null);
                  }}
                >
                  应用
                </button>
              </div>
            </div>
          )}
        </div>

        <button
          className="tool-btn"
          disabled={!canEdit}
          onClick={() => editor.chain().focus().unsetAllMarks().run()}
          title="清除行内格式"
        >
          <Eraser size={15} />
        </button>
      </div>
      <div className="toolbar-divider" />

      <div className="toolbar-group">
        <button
          className={`tool-btn ${st.textAlign === 'left' ? 'active' : ''}`}
          disabled={!canEdit}
          onClick={() => editor.chain().focus().setTextAlign('left').run()}
          title="左对齐"
        >
          <AlignLeft size={15} />
        </button>
        <button
          className={`tool-btn ${st.textAlign === 'center' ? 'active' : ''}`}
          disabled={!canEdit}
          onClick={() => editor.chain().focus().setTextAlign('center').run()}
          title="居中对齐"
        >
          <AlignCenter size={15} />
        </button>
        <button
          className={`tool-btn ${st.textAlign === 'right' ? 'active' : ''}`}
          disabled={!canEdit}
          onClick={() => editor.chain().focus().setTextAlign('right').run()}
          title="右对齐"
        >
          <AlignRight size={15} />
        </button>
        <button
          className={`tool-btn ${st.textAlign === 'justify' ? 'active' : ''}`}
          disabled={!canEdit}
          onClick={() => editor.chain().focus().setTextAlign('justify').run()}
          title="两端对齐"
        >
          <AlignJustify size={15} />
        </button>

        <div className="color-popover-wrap" onClick={(e) => e.stopPropagation()}>
          <button
            className={`tool-btn ${openPopover === 'lineHeight' || st.lineHeight ? 'active' : ''}`}
            disabled={!canEdit}
            onClick={() => setOpenPopover((m) => (m === 'lineHeight' ? null : 'lineHeight'))}
            title="行距设置"
          >
            <Pilcrow size={15} />
          </button>
          {openPopover === 'lineHeight' && (
            <div className="word-popover-panel">
              {LINE_HEIGHTS.map((lh) => (
                <button
                  key={lh.label}
                  type="button"
                  className={`word-popover-option ${st.lineHeight === (lh.value ?? '') ? 'active' : ''}`}
                  onClick={() => {
                    editor.chain().focus().setLineHeight(lh.value).run();
                    setOpenPopover(null);
                  }}
                >
                  <span>{lh.label}</span>
                </button>
              ))}
            </div>
          )}
        </div>

        <button
          className="tool-btn"
          disabled={!canEdit}
          onClick={() => editor.chain().focus().adjustIndent(-28).run()}
          title="减少缩进"
        >
          <IndentDecrease size={15} />
        </button>
        <button
          className="tool-btn"
          disabled={!canEdit}
          onClick={() => editor.chain().focus().adjustIndent(28).run()}
          title="增加缩进"
        >
          <IndentIncrease size={15} />
        </button>
        <button
          className={`tool-btn ${st.firstLineIndent ? 'active' : ''}`}
          disabled={!canEdit}
          onClick={() => editor.chain().focus().toggleFirstLineIndent().run()}
          title="切换中文首行缩进（2 字符）"
        >
          <span style={{ fontSize: '11px', fontWeight: 700, lineHeight: 1 }}>首</span>
        </button>
      </div>
      <div className="toolbar-divider" />

      <div className="toolbar-group">
        <button
          className={`tool-btn ${st.bulletList ? 'active' : ''}`}
          disabled={!canEdit}
          onClick={() => editor.chain().focus().toggleBulletList().run()}
          title="无序列表（Ctrl+Shift+8）"
        >
          <List size={16} />
        </button>
        <button
          className={`tool-btn ${st.orderedList ? 'active' : ''}`}
          disabled={!canEdit}
          onClick={() => editor.chain().focus().toggleOrderedList().run()}
          title="有序列表（Ctrl+Shift+7）"
        >
          <ListOrdered size={16} />
        </button>
        <button
          className={`tool-btn ${st.taskList ? 'active' : ''}`}
          disabled={!canEdit}
          onClick={() => editor.chain().focus().toggleTaskList().run()}
          title="任务清单（Ctrl+Shift+9）"
        >
          <CheckSquare size={16} />
        </button>
        <button
          className={`tool-btn ${st.blockquote ? 'active' : ''}`}
          disabled={!canEdit}
          onClick={() => editor.chain().focus().toggleBlockquote().run()}
          title="引用块（Ctrl+Shift+B）"
        >
          <Quote size={16} />
        </button>

        <div className="color-popover-wrap" onClick={(e) => e.stopPropagation()}>
          <button
            className={`tool-btn ${st.callout || openPopover === 'callout' ? 'active' : ''}`}
            disabled={!canEdit}
            onClick={() => setOpenPopover((m) => (m === 'callout' ? null : 'callout'))}
            title="插入高亮提示块 (Callout)"
          >
            <Info size={15} />
          </button>
          {openPopover === 'callout' && (
            <div className="word-popover-panel">
              {(
                [
                  ['info', '蓝色信息提示'],
                  ['warning', '黄色注意事项'],
                  ['success', '绿色建议/通过'],
                  ['danger', '红色重要警示'],
                ] as Array<[CalloutTone, string]>
              ).map(([tone, label]) => (
                <button
                  key={tone}
                  type="button"
                  className="word-popover-option"
                  onClick={() => {
                    if (st.callout) editor.chain().focus().setCalloutTone(tone).run();
                    else editor.chain().focus().insertCallout(tone).run();
                    setOpenPopover(null);
                  }}
                >
                  <span>{label}</span>
                </button>
              ))}
            </div>
          )}
        </div>

        <button
          className="tool-btn"
          disabled={!canEdit}
          onClick={() => editor.chain().focus().insertTable({ rows: 3, cols: 3, withHeaderRow: true }).run()}
          title="插入表格"
        >
          <TableIcon size={16} />
        </button>
        <button
          className="tool-btn"
          disabled={!canEdit || uploadingImg}
          onClick={onTriggerImgUpload}
          title="插入图片（也可直接 Ctrl+V 粘贴截图）"
        >
          <ImagePlus size={16} />
        </button>
        <button
          className="tool-btn"
          disabled={!canEdit}
          onClick={() => editor.chain().focus().setHorizontalRule().run()}
          title="插入水平分割线"
        >
          <Minus size={15} />
        </button>
        <button
          className="tool-btn"
          disabled={!canEdit}
          onClick={() => editor.chain().focus().insertContent({ type: 'pageBreak' }).run()}
          title="插入分页符（Ctrl+Enter）"
        >
          <SeparatorHorizontal size={15} />
        </button>
        <button className="tool-btn" onClick={onPrint} title="Office 打印预览 / 导出高清 PDF（Ctrl+P）">
          <Printer size={15} />
        </button>
        <button
          className={`tool-btn ${findOpen ? 'active' : ''}`}
          onClick={onToggleFind}
          title="文档内查找与替换（Ctrl+F / Ctrl+H）"
        >
          <Search size={16} />
        </button>
      </div>

      <div className="toolbar-divider" />
      <div className="toolbar-group">
        <button
          className={`slide-zoom-btn ${pageMode === 'a4' ? 'active' : ''}`}
          onClick={onTogglePageMode}
          title="切换 A4 纸张版式 / 宽屏流式视图"
        >
          <Maximize2 size={11} /> {pageMode === 'a4' ? 'A4 纸张' : '宽屏流式'}
        </button>
        {pageMode === 'a4' && (
          <button
            className={`tool-btn ${rulerOpen ? 'active' : ''}`}
            onClick={onToggleRuler}
            title="显示/隐藏 A4 标尺与页边距"
          >
            <Ruler size={14} />
          </button>
        )}
        <button
          className="tool-btn"
          onClick={() => onZoomChange(Math.max(0.6, Number((zoom - 0.1).toFixed(2))))}
          title="缩小纸张视图"
        >
          <ZoomOut size={14} />
        </button>
        <span className="slide-zoom-label">{Math.round(zoom * 100)}%</span>
        <button
          className="tool-btn"
          onClick={() => onZoomChange(Math.min(1.8, Number((zoom + 0.1).toFixed(2))))}
          title="放大纸张视图"
        >
          <ZoomIn size={14} />
        </button>
      </div>

      <div className="toolbar-right-group">
        {!canEdit && (
          <span className="readonly-chip">
            {role === 'commenter' ? '评论者模式：正文只读' : '只读预览模式'}
          </span>
        )}
        {canEdit && (
          <button
            className="btn btn-ghost btn-sm"
            disabled={importingDocx}
            title="上传本地 .docx 高保真重新导入替换"
            onClick={onTriggerDocxUpload}
          >
            <Upload size={14} /> {importingDocx ? '解析中...' : '重新导入'}
          </button>
        )}
        <button
          className="btn btn-primary btn-sm"
          disabled={exportingDocx}
          onClick={onExportDocx}
          title="导出标准 Word (.docx) 文件，本地 Word/WPS 无损打开"
        >
          <Download size={14} /> {exportingDocx ? '导出中...' : '导出 Word'}
        </button>
        <button className="btn btn-ghost btn-sm" onClick={onExportHtml} title="导出独立网页 HTML 文档">
          <FileCode2 size={14} /> HTML
        </button>
      </div>
    </div>
  );
});

const WordFloatingContextBars = memo(function WordFloatingContextBars({
  editor,
  canEdit,
}: {
  editor: Editor;
  canEdit: boolean;
}) {
  const ctx = useEditorState({
    editor,
    selector: ({ editor: ed }) => {
      const inTable = ed.isActive('table');
      const isImg = ed.isActive('docImage');
      const imgAttrs = isImg ? ed.getAttributes('docImage') : {};
      return {
        inTable,
        isImg,
        imgAlign: (imgAttrs.align as string) || 'left',
        imgWidth: Number(imgAttrs.width) || 0,
      };
    },
    equalityFn: (a, b) =>
      Boolean(b) &&
      a.inTable === b!.inTable &&
      a.isImg === b!.isImg &&
      a.imgAlign === b!.imgAlign &&
      a.imgWidth === b!.imgWidth,
  });

  if (!canEdit) return null;

  if (ctx.inTable) {
    return (
      <div className="word-context-floating-bar" onMouseDown={(e) => e.preventDefault()}>
        <span className="word-table-bar-label">表格</span>
        <button type="button" className="btn btn-ghost btn-sm" onClick={() => editor.chain().focus().addRowBefore().run()}>
          +上行
        </button>
        <button type="button" className="btn btn-ghost btn-sm" onClick={() => editor.chain().focus().addRowAfter().run()}>
          +下行
        </button>
        <button type="button" className="btn btn-ghost btn-sm" onClick={() => editor.chain().focus().addColumnBefore().run()}>
          +左列
        </button>
        <button type="button" className="btn btn-ghost btn-sm" onClick={() => editor.chain().focus().addColumnAfter().run()}>
          +右列
        </button>
        <span className="word-context-bar-sep" />
        <button type="button" className="btn btn-ghost btn-sm" onClick={() => editor.chain().focus().toggleHeaderRow().run()}>
          表头行
        </button>
        <button type="button" className="btn btn-ghost btn-sm" onClick={() => editor.chain().focus().mergeOrSplit().run()}>
          合并/拆分
        </button>
        <span className="word-context-bar-sep" />
        {CELL_BG_COLORS.map((c) => (
          <button
            key={c}
            type="button"
            className="word-cell-swatch"
            style={{
              backgroundColor: c === 'transparent' ? '#ffffff' : c,
              borderStyle: c === 'transparent' ? 'dashed' : 'solid',
            }}
            title={c === 'transparent' ? '清除单元格底纹' : `单元格底纹 ${c}`}
            onClick={() => editor.chain().focus().setCellBackgroundColor(c === 'transparent' ? null : c).run()}
          />
        ))}
        <span className="word-context-bar-sep" />
        <button type="button" className="btn btn-ghost btn-sm" onClick={() => editor.chain().focus().deleteRow().run()}>
          删行
        </button>
        <button type="button" className="btn btn-ghost btn-sm" onClick={() => editor.chain().focus().deleteColumn().run()}>
          删列
        </button>
        <button
          type="button"
          className="btn btn-ghost btn-sm danger-outline"
          onClick={() => editor.chain().focus().deleteTable().run()}
        >
          删表
        </button>
      </div>
    );
  }

  if (ctx.isImg) {
    const baseUsablePx = 640;
    return (
      <div className="word-context-floating-bar" onMouseDown={(e) => e.preventDefault()}>
        <span className="word-table-bar-label">图片</span>
        {(['left', 'center', 'right'] as const).map((al) => (
          <button
            key={al}
            type="button"
            className={`btn btn-ghost btn-sm ${ctx.imgAlign === al ? 'active' : ''}`}
            onClick={() => editor.chain().focus().updateAttributes('docImage', { align: al }).run()}
          >
            {al === 'left' ? '居左' : al === 'center' ? '居中' : '居右'}
          </button>
        ))}
        <span className="word-context-bar-sep" />
        {[25, 50, 75, 100].map((pct) => {
          const targetW = Math.round((baseUsablePx * pct) / 100);
          return (
            <button
              key={pct}
              type="button"
              className={`btn btn-ghost btn-sm ${Math.abs(ctx.imgWidth - targetW) <= 10 ? 'active' : ''}`}
              onClick={() => editor.chain().focus().updateAttributes('docImage', { width: targetW, height: null }).run()}
            >
              {pct}%
            </button>
          );
        })}
        <span className="word-context-bar-sep" />
        <button
          type="button"
          className="btn btn-ghost btn-sm danger-outline"
          onClick={() => editor.chain().focus().deleteSelection().run()}
        >
          <Trash2 size={12} /> 删除
        </button>
      </div>
    );
  }

  return null;
});

const WordBubbleMenu = memo(function WordBubbleMenu({
  editor,
  canEdit,
  bubbleState,
  onDismiss,
  onOpenAiSelection,
}: {
  editor: Editor;
  canEdit: boolean;
  bubbleState: { left: number; top: number; text: string };
  onDismiss: () => void;
  onOpenAiSelection?: () => void;
}) {
  const marks = useEditorState({
    editor,
    selector: ({ editor: ed }) => ({
      bold: ed.isActive('bold'),
      italic: ed.isActive('italic'),
      underline: ed.isActive('underline'),
      strike: ed.isActive('strike'),
      code: ed.isActive('code'),
    }),
    equalityFn: (a, b) =>
      Boolean(b) &&
      a.bold === b!.bold &&
      a.italic === b!.italic &&
      a.underline === b!.underline &&
      a.strike === b!.strike &&
      a.code === b!.code,
  });

  return (
    <div
      className="word-bubble-menu"
      style={{ left: `${bubbleState.left}px`, top: `${bubbleState.top}px` }}
      onMouseDown={(e) => e.preventDefault()}
    >
      {canEdit && (
        <>
          <button
            type="button"
            className={marks.bold ? 'active' : ''}
            title="加粗"
            onClick={() => editor.chain().focus().toggleBold().run()}
          >
            <Bold size={13} />
          </button>
          <button
            type="button"
            className={marks.italic ? 'active' : ''}
            title="斜体"
            onClick={() => editor.chain().focus().toggleItalic().run()}
          >
            <Italic size={13} />
          </button>
          <button
            type="button"
            className={marks.underline ? 'active' : ''}
            title="下划线"
            onClick={() => editor.chain().focus().toggleMark('underline').run()}
          >
            <UnderlineIcon size={13} />
          </button>
          <button
            type="button"
            className={marks.strike ? 'active' : ''}
            title="删除线"
            onClick={() => editor.chain().focus().toggleStrike().run()}
          >
            <Strikethrough size={13} />
          </button>
          <button
            type="button"
            className={marks.code ? 'active' : ''}
            title="行内代码"
            onClick={() => editor.chain().focus().toggleCode().run()}
          >
            <Code size={13} />
          </button>
          <span className="bubble-sep" />
          <button
            type="button"
            title="标红重点"
            onClick={() => applyTextStyleAttr(editor, { color: '#DC2626' })}
          >
            <span className="bubble-dot" style={{ background: '#EF4444' }} />
          </button>
          <button
            type="button"
            title="黄色荧光高亮"
            onClick={() => applyTextStyleAttr(editor, { backgroundColor: '#FEF08A' })}
          >
            <Highlighter size={13} style={{ color: '#FACC15' }} />
          </button>
          <span className="bubble-sep" />
        </>
      )}
      {canEdit && onOpenAiSelection && (
        <button
          type="button"
          className="bubble-comment-btn"
          title="让 AI 处理选中文字 (Ctrl+Alt+A)"
          aria-haspopup="dialog"
          aria-label="让 AI 处理选中文字"
          aria-keyshortcuts="Control+Alt+A Meta+Alt+A"
          onClick={onOpenAiSelection}
        >
          <Sparkles size={13} /> AI
        </button>
      )}
      <button
        type="button"
        className="bubble-comment-btn"
        title="针对选中文字发起锚点协同评论"
        onClick={() => {
          window.dispatchEvent(
            new CustomEvent('office:anchor-comment', {
              detail: { text: bubbleState.text },
            }),
          );
          onDismiss();
        }}
      >
        <MessageSquarePlus size={13} /> 评论
      </button>
    </div>
  );
});

const WordOutlineSidebar = memo(function WordOutlineSidebar({
  items,
  activePos,
  totalChars,
  onJump,
}: {
  items: OutlineHeading[];
  activePos: number | null;
  totalChars: number;
  onJump: (pos: number) => void;
}) {
  return (
    <aside className="doc-outline-sidebar">
      <div className="doc-outline-header">
        <span>文档大纲</span>
        <span className="muted-text">{totalChars.toLocaleString()} 字</span>
      </div>
      <div className="doc-outline-list">
        {items.length === 0 ? (
          <div className="doc-outline-empty">添加 H1 / H2 / H3 标题后自动生成章节大纲导航</div>
        ) : (
          items.map((h, i) => (
            <button
              key={`${h.pos}-${i}`}
              className={`doc-outline-item level-${Math.min(4, h.level)}${activePos === h.pos ? ' active' : ''}`}
              onClick={() => onJump(h.pos)}
              title={h.text}
            >
              {h.text}
            </button>
          ))
        )}
      </div>
    </aside>
  );
});

const WordA4Ruler = memo(function WordA4Ruler({
  paperWidthPx,
  marginLeftPx,
  marginRightPx,
  canEdit,
  onSelectMarginPreset,
}: {
  paperWidthPx: number;
  marginLeftPx: number;
  marginRightPx: number;
  canEdit: boolean;
  onSelectMarginPreset: (preset: (typeof MARGIN_PRESETS)[number]) => void;
}) {
  const cmCount = Math.floor(paperWidthPx / 37.8);
  const ticks: Array<{ px: number; label?: string; major: boolean }> = [];
  for (let half = 1; half < cmCount * 2; half++) {
    const px = Math.round((half * 37.795) / 2);
    const isMajor = half % 2 === 0;
    ticks.push({ px, major: isMajor, label: isMajor ? String(half / 2) : undefined });
  }

  return (
    <div className="word-ruler-wrap" style={{ width: `${paperWidthPx}px` }}>
      <div className="word-ruler-track">
        <div className="word-ruler-margin" style={{ left: 0, width: `${marginLeftPx}px` }} />
        <div className="word-ruler-margin" style={{ right: 0, width: `${marginRightPx}px` }} />
        {ticks.map((t) => (
          <div key={t.px} className={`word-ruler-tick ${t.major ? 'major' : 'minor'}`} style={{ left: `${t.px}px` }}>
            {t.label && <span className="word-ruler-tick-label">{t.label}</span>}
          </div>
        ))}
      </div>
      {canEdit && (
        <select
          className="word-status-select"
          title="切换 A4 页边距预设"
          value={
            MARGIN_PRESETS.find((p) => Math.abs(p.left - marginLeftPx) <= 6)?.id ?? 'custom'
          }
          onChange={(e) => {
            const preset = MARGIN_PRESETS.find((p) => p.id === e.target.value);
            if (preset) onSelectMarginPreset(preset);
          }}
          style={{ marginRight: '4px' }}
        >
          {MARGIN_PRESETS.map((p) => (
            <option key={p.id} value={p.id}>
              {p.label}
            </option>
          ))}
          <option value="custom" disabled>
            自定义边距
          </option>
        </select>
      )}
    </div>
  );
});

const WordStatusBar = memo(function WordStatusBar({
  stats,
  pageMode,
  zoom,
  onSetPageMode,
  onSetZoom,
}: {
  stats: DocStats;
  pageMode: 'a4' | 'flow';
  zoom: number;
  onSetPageMode: (mode: 'a4' | 'flow') => void;
  onSetZoom: (z: number) => void;
}) {
  return (
    <div className="word-status-bar">
      <div className="word-status-group">
        <span className="word-status-pill">约 {stats.estimatedPages} 页</span>
        <span className="word-status-pill">
          {stats.selectedChars > 0
            ? `已选 ${stats.selectedChars.toLocaleString()} / ${stats.totalChars.toLocaleString()} 字`
            : `${stats.totalChars.toLocaleString()} 字（中文 ${stats.cjkChars.toLocaleString()} · 英文词 ${stats.latinWords.toLocaleString()}）`}
        </span>
        <span className="word-status-pill">阅读约 {stats.readingMinutes} 分钟</span>
      </div>
      <div className="word-status-group">
        <button
          type="button"
          className="btn btn-ghost btn-sm"
          style={{ height: '22px', padding: '0 6px', fontSize: '11px' }}
          onClick={() => onSetPageMode(pageMode === 'a4' ? 'flow' : 'a4')}
        >
          {pageMode === 'a4' ? 'A4 纸张' : '宽屏流式'}
        </button>
        <select
          className="word-status-select"
          value={String(Math.round(zoom * 100))}
          onChange={(e) => onSetZoom(Number(e.target.value) / 100)}
          title="快捷缩放比例"
        >
          {[75, 90, 100, 110, 125, 150].map((pct) => (
            <option key={pct} value={String(pct)}>
              {pct}%
            </option>
          ))}
          {![75, 90, 100, 110, 125, 150].includes(Math.round(zoom * 100)) && (
            <option value={String(Math.round(zoom * 100))}>{Math.round(zoom * 100)}%</option>
          )}
        </select>
      </div>
    </div>
  );
});

function DocTipTapPaneImpl({
  ydoc,
  provider,
  docId,
  docTitle,
  role,
  canEdit,
  userId,
  userName,
  userColor,
  onDocReplaced,
  onRegisterPrintProvider,
  onOpenPrintPreview,
  onNotify,
  onOpenAiSelection,
  isActiveView = true,
}: DocTipTapPaneProps) {
  const [findOpen, setFindOpen] = useState(false);
  const [replaceOpen, setReplaceOpen] = useState(false);
  const [findQuery, setFindQuery] = useState('');
  const [replaceText, setReplaceText] = useState('');
  const [findCaseSensitive, setFindCaseSensitive] = useState(false);
  const [matchCursor, setMatchCursor] = useState({ current: 0, total: 0 });
  const [pageMode, setPageMode] = useState<'a4' | 'flow'>('a4');
  const [rulerOpen, setRulerOpen] = useState(true);
  const [zoom, setZoom] = useState(1);
  const [paperHeightPx, setPaperHeightPx] = useState(1123);
  const [outlineOpen, setOutlineOpen] = useState(true);
  const [outlineItems, setOutlineItems] = useState<OutlineHeading[]>([]);
  const [activeHeadingPos, setActiveHeadingPos] = useState<number | null>(null);
  const [docStats, setDocStats] = useState<DocStats>({
    cjkChars: 0,
    latinWords: 0,
    totalChars: 0,
    selectedChars: 0,
    estimatedPages: 1,
    readingMinutes: 1,
  });
  const [pageSetup, setPageSetup] = useState<DocPageSetup>(() => {
    const raw = ydoc.getMap(YDOC_ROOTS.META).get('docPageSetup') as DocPageSetup | undefined;
    return raw && typeof raw === 'object' ? { ...raw } : {};
  });
  const [openPopover, setOpenPopover] = useState<'text' | 'bg' | 'lineHeight' | 'link' | 'callout' | null>(null);
  const [exportingDocx, setExportingDocx] = useState(false);
  const [importingDocx, setImportingDocx] = useState(false);
  const [uploadingImg, setUploadingImg] = useState(false);
  const [bubbleState, setBubbleState] = useState<{
    left: number;
    top: number;
    text: string;
  } | null>(null);
  const [slashState, setSlashState] = useState<{
    left: number;
    top: number;
    from: number;
    to: number;
    query: string;
    activeIdx: number;
  } | null>(null);

  const findInputRef = useRef<HTMLInputElement | null>(null);
  const docxFileInputRef = useRef<HTMLInputElement | null>(null);
  const wordImgInputRef = useRef<HTMLInputElement | null>(null);
  const scrollCanvasRef = useRef<HTMLDivElement | null>(null);
  const paperRef = useRef<HTMLDivElement | null>(null);
  const matchesRef = useRef<DocSearchMatch[]>([]);
  const outlineItemsRef = useRef<OutlineHeading[]>([]);
  const lastOutlineSigRef = useRef('');
  const pointerDownRef = useRef(false);
  const overlayOpenRef = useRef(false);
  const docTitleRef = useRef(docTitle);
  docTitleRef.current = docTitle;
  overlayOpenRef.current = Boolean(bubbleState || slashState);

  // Sync docPageSetup reactively with YDOC_ROOTS.META
  useEffect(() => {
    const metaMap = ydoc.getMap(YDOC_ROOTS.META);
    const readSetup = () => {
      const raw = metaMap.get('docPageSetup') as DocPageSetup | undefined;
      setPageSetup(raw && typeof raw === 'object' ? { ...raw } : {});
    };
    readSetup();
    const onMeta = (ev: Y.YMapEvent<unknown>) => {
      if (ev.keysChanged.has('docPageSetup')) readSetup();
    };
    metaMap.observe(onMeta);
    return () => metaMap.unobserve(onMeta);
  }, [ydoc]);

  const updatePageSetup = useCallback(
    (patch: Partial<DocPageSetup>) => {
      if (!canEdit) return;
      ydoc.transact(() => {
        const metaMap = ydoc.getMap(YDOC_ROOTS.META);
        const prev = (metaMap.get('docPageSetup') as DocPageSetup | undefined) ?? {};
        metaMap.set('docPageSetup', { ...prev, ...patch });
      }, 'local-user');
    },
    [ydoc, canEdit],
  );

  // Zero-rerender useEditor configuration (deps narrowed to [ydoc, provider])
  const editor = useEditor(
    {
      shouldRerenderOnTransaction: false,
      editable: canEdit,
      extensions: createWordBaseExtensions([
        Placeholder.configure({
          placeholder: '输入内容或键入「/」快速插入标题、提示块、表格、图片、任务清单，支持 Ctrl+V 直接粘贴截图...',
        }),
        Collaboration.configure({
          document: ydoc,
          field: YDOC_ROOTS.PROSEMIRROR,
        }),
        CollaborationCursor.configure({
          provider,
          user: {
            name: userName,
            color: userColor,
          },
        }),
      ]),
    },
    [ydoc, provider],
  );

  // Sync editable state & cursor profile without destroying ProseMirror instance
  useEffect(() => {
    if (!editor || editor.isDestroyed) return;
    if (editor.isEditable !== canEdit) {
      editor.setEditable(canEdit, false);
    }
  }, [editor, canEdit]);

  useEffect(() => {
    if (!editor || editor.isDestroyed) return;
    try {
      editor.commands.updateUser({ name: userName, color: userColor });
    } catch {
      // CollaborationCursor may not be ready during initial unmount
    }
  }, [editor, userName, userColor]);

  // Track inner paper height for zero-reflow transform: scale() outer frame
  useEffect(() => {
    const el = paperRef.current;
    if (!el || typeof ResizeObserver === 'undefined') return;
    const ro = new ResizeObserver((entries) => {
      const h = entries[0]?.borderBoxSize?.[0]?.blockSize ?? el.offsetHeight;
      if (h > 0) setPaperHeightPx(Math.ceil(h));
    });
    ro.observe(el);
    return () => ro.disconnect();
  }, [pageMode]);

  const uploadAndInsertImage = useCallback(
    async (file: File) => {
      if (!editor || !canEdit) return;
      setUploadingImg(true);
      try {
        const [dataBase64, dims] = await Promise.all([
          fileToBase64(file),
          probeLocalImageDimensions(file),
        ]);
        const uploaded = await api.uploadImageAsset(userId, {
          fileName: file.name || 'pasted-screenshot.png',
          mimeType: file.type || 'image/png',
          dataBase64,
        });
        editor
          .chain()
          .focus()
          .insertContent({
            type: 'docImage',
            attrs: {
              src: uploaded.url,
              alt: file.name || '图片',
              align: 'center',
              ...(dims ? { width: dims.width, height: dims.height } : {}),
            },
          })
          .run();
      } catch (err) {
        onNotify?.(`插入图片失败：${(err as Error).message}`, 'error');
      } finally {
        setUploadingImg(false);
      }
    },
    [editor, canEdit, userId, onNotify],
  );

  // Coalesced single-rAF selection overlays (BubbleMenu + SlashMenu + selection char count + heading scrollspy)
  useEffect(() => {
    if (!editor) return;
    let rafId: number | null = null;

    const computeSelectionOverlays = () => {
      rafId = null;
      if (editor.isDestroyed) return;
      const { from, to, empty } = editor.state.selection;

      // Update active heading highlight via binary search over outline items
      const headings = outlineItemsRef.current;
      if (headings.length > 0) {
        let lo = 0;
        let hi = headings.length - 1;
        let best: number | null = null;
        while (lo <= hi) {
          const mid = (lo + hi) >> 1;
          if (headings[mid].pos <= from) {
            best = headings[mid].pos;
            lo = mid + 1;
          } else {
            hi = mid - 1;
          }
        }
        setActiveHeadingPos((prev) => (prev === best ? prev : best));
      }

      // Selected character counter
      const selLen = !empty && to > from ? editor.state.doc.textBetween(from, to, ' ').trim().length : 0;
      setDocStats((prev) => (prev.selectedChars === selLen ? prev : { ...prev, selectedChars: selLen }));

      // 1. Floating Bubble Menu (suppressed while actively dragging selection)
      if (!empty && to - from > 0 && !pointerDownRef.current) {
        const selectedText = editor.state.doc.textBetween(from, to, ' ').trim();
        if (selectedText.length > 0) {
          try {
            const startCoord = editor.view.coordsAtPos(from);
            const endCoord = editor.view.coordsAtPos(to);
            const midX = (startCoord.left + endCoord.right) / 2;
            const topY = Math.min(startCoord.top, endCoord.top) - 46;
            setBubbleState({
              left: Math.max(150, Math.min(window.innerWidth - 180, midX)),
              top: Math.max(58, topY),
              text: selectedText,
            });
          } catch {
            setBubbleState(null);
          }
          setSlashState(null);
          return;
        }
      }
      setBubbleState((prev) => (prev ? null : prev));

      // 2. Slash Command menu (`/` at line start or after space)
      if (canEdit && empty) {
        const $from = editor.state.selection.$from;
        if ($from.parent.isTextblock) {
          const textBefore = $from.parent.textBetween(0, $from.parentOffset, '\n', '\0');
          const match = textBefore.match(/(?:^|\s)\/([^\s/]{0,16})$/);
          if (match) {
            const slashLen = match[1].length + 1;
            const triggerFrom = from - slashLen;
            try {
              const coords = editor.view.coordsAtPos(from);
              setSlashState((prev) => ({
                left: Math.max(16, Math.min(window.innerWidth - 260, coords.left)),
                top: Math.min(window.innerHeight - 310, coords.bottom + 6),
                from: triggerFrom,
                to: from,
                query: match[1],
                activeIdx: prev?.query === match[1] ? prev.activeIdx : 0,
              }));
              return;
            } catch {
              // ignore unmounted coords
            }
          }
        }
      }
      setSlashState((prev) => (prev ? null : prev));
    };

    const scheduleOverlay = () => {
      if (rafId !== null) return;
      rafId = requestAnimationFrame(computeSelectionOverlays);
    };

    const onPointerDown = () => {
      pointerDownRef.current = true;
      if (overlayOpenRef.current) setBubbleState(null);
    };

    const onPointerUp = () => {
      if (!pointerDownRef.current) return;
      pointerDownRef.current = false;
      scheduleOverlay();
    };

    const onDomPaste = (e: ClipboardEvent) => {
      if (!canEdit) return;
      const items = e.clipboardData?.items;
      if (!items) return;
      for (const item of Array.from(items)) {
        if (item.type.startsWith('image/')) {
          const file = item.getAsFile();
          if (file) {
            e.preventDefault();
            void uploadAndInsertImage(file);
            return;
          }
        }
      }
    };

    const onDomDrop = (e: DragEvent) => {
      if (!canEdit) return;
      const files = e.dataTransfer?.files;
      if (!files || files.length === 0) return;
      const imgFile = Array.from(files).find((f) => f.type.startsWith('image/'));
      if (imgFile) {
        e.preventDefault();
        void uploadAndInsertImage(imgFile);
      }
    };

    const onDismiss = () => {
      if (!overlayOpenRef.current) return;
      setBubbleState(null);
      setSlashState(null);
    };

    const scrollEl = scrollCanvasRef.current;
    const dom = editor.view.dom;
    editor.on('selectionUpdate', scheduleOverlay);
    editor.on('blur', onDismiss);
    dom.addEventListener('pointerdown', onPointerDown);
    window.addEventListener('pointerup', onPointerUp);
    dom.addEventListener('paste', onDomPaste);
    dom.addEventListener('drop', onDomDrop);
    scrollEl?.addEventListener('scroll', onDismiss, { passive: true });

    return () => {
      if (rafId !== null) cancelAnimationFrame(rafId);
      editor.off('selectionUpdate', scheduleOverlay);
      editor.off('blur', onDismiss);
      dom.removeEventListener('pointerdown', onPointerDown);
      window.removeEventListener('pointerup', onPointerUp);
      dom.removeEventListener('paste', onDomPaste);
      dom.removeEventListener('drop', onDomDrop);
      scrollEl?.removeEventListener('scroll', onDismiss);
    };
  }, [editor, canEdit, uploadAndInsertImage]);

  const filteredSlashCommands = useMemo(() => {
    if (!slashState) return [];
    const q = slashState.query.trim().toLowerCase();
    if (!q) return SLASH_COMMANDS;
    return SLASH_COMMANDS.filter((cmd) => `${cmd.label} ${cmd.desc} ${cmd.keywords}`.toLowerCase().includes(q));
  }, [slashState]);

  const executeSlashCommand = useCallback(
    (cmd: SlashCmdDef) => {
      if (!editor || !slashState) return;
      editor.chain().focus().deleteRange({ from: slashState.from, to: slashState.to }).run();
      setSlashState(null);
      cmd.run(editor, () => wordImgInputRef.current?.click());
    },
    [editor, slashState],
  );

  useEffect(() => {
    if (!slashState || filteredSlashCommands.length === 0) return;
    const onSlashKey = (e: KeyboardEvent) => {
      if (e.key === 'ArrowDown') {
        e.preventDefault();
        setSlashState((prev) =>
          prev ? { ...prev, activeIdx: (prev.activeIdx + 1) % filteredSlashCommands.length } : null,
        );
      } else if (e.key === 'ArrowUp') {
        e.preventDefault();
        setSlashState((prev) =>
          prev
            ? {
                ...prev,
                activeIdx:
                  (prev.activeIdx - 1 + filteredSlashCommands.length) % filteredSlashCommands.length,
              }
            : null,
        );
      } else if (e.key === 'Enter') {
        e.preventDefault();
        const chosen = filteredSlashCommands[slashState.activeIdx] ?? filteredSlashCommands[0];
        if (chosen) executeSlashCommand(chosen);
      } else if (e.key === 'Escape') {
        e.preventDefault();
        setSlashState(null);
      }
    };
    window.addEventListener('keydown', onSlashKey, { capture: true });
    return () => window.removeEventListener('keydown', onSlashKey, { capture: true });
  }, [slashState, filteredSlashCommands, executeSlashCommand]);

  // Async idle outline + zero-allocation CJK/Latin word counter (guarded by transaction.docChanged)
  useEffect(() => {
    if (!editor) return;
    let timer: ReturnType<typeof setTimeout> | null = null;
    let idleId: number | null = null;

    const refreshMeta = () => {
      if (editor.isDestroyed) return;
      const headings: OutlineHeading[] = [];
      let cjkChars = 0;
      let latinWords = 0;
      let totalChars = 0;
      let pageBreaks = 0;
      editor.state.doc.descendants((node, pos) => {
        if (node.type.name === 'heading') {
          const text = node.textContent.trim();
          if (text) headings.push({ pos, level: Number(node.attrs.level ?? 1), text });
        } else if (node.type.name === 'pageBreak') {
          pageBreaks++;
        }
        if (node.isText && node.text) {
          const c = countDocTextZeroAlloc(node.text);
          cjkChars += c.cjk;
          latinWords += c.latinWords;
          totalChars += c.nonWs;
        }
      });

      const estimatedPages = Math.max(pageBreaks + 1, Math.ceil(Math.max(1, totalChars) / 720));
      const readingMinutes = Math.max(1, Math.ceil((cjkChars / 420) + (latinWords / 220)));

      setDocStats((prev) => ({
        ...prev,
        cjkChars,
        latinWords,
        totalChars,
        estimatedPages,
        readingMinutes,
      }));

      const sig = headings.map((h) => `${h.level}:${h.pos}:${h.text}`).join('|');
      if (sig !== lastOutlineSigRef.current) {
        lastOutlineSigRef.current = sig;
        outlineItemsRef.current = headings;
        setOutlineItems(headings);
      }
    };

    refreshMeta();

    const schedule = ({ transaction }: { transaction: { docChanged: boolean } }) => {
      if (!transaction.docChanged) return;
      if (timer) clearTimeout(timer);
      if (idleId !== null && typeof cancelIdleCallback === 'function') {
        cancelIdleCallback(idleId);
        idleId = null;
      }
      timer = setTimeout(() => {
        timer = null;
        if (typeof requestIdleCallback === 'function') {
          idleId = requestIdleCallback(() => {
            idleId = null;
            refreshMeta();
          }, { timeout: 600 });
        } else {
          refreshMeta();
        }
      }, 450);
    };

    editor.on('update', schedule);
    return () => {
      if (timer) clearTimeout(timer);
      if (idleId !== null && typeof cancelIdleCallback === 'function') cancelIdleCallback(idleId);
      editor.off('update', schedule);
    };
  }, [editor]);

  const scrollPosIntoView = useCallback(
    (pos: number) => {
      if (!editor) return;
      const safePos = Math.min(Math.max(1, pos), Math.max(1, editor.state.doc.content.size - 1));
      const scrollNow = () => {
        try {
          const domPos = editor.view.domAtPos(safePos);
          const targetEl =
            domPos.node instanceof HTMLElement ? domPos.node : domPos.node.parentElement;
          targetEl?.scrollIntoView({ behavior: 'auto', block: 'center' });
        } catch {
          editor.chain().scrollIntoView().run();
        }
      };
      scrollNow();
      requestAnimationFrame(scrollNow);
      window.setTimeout(scrollNow, 90);
    },
    [editor],
  );

  const jumpToPos = useCallback(
    (pos: number, to?: number) => {
      if (!editor) return;
      setActiveHeadingPos(pos);
      const safePos = Math.min(Math.max(1, pos + 1), Math.max(1, editor.state.doc.content.size - 1));
      editor.chain().setTextSelection(to ? { from: pos, to } : safePos).run();
      scrollPosIntoView(safePos);
    },
    [editor, scrollPosIntoView],
  );

  const syncSearchDecorations = useCallback(
    (query: string, activeIndex: number, caseSensitive: boolean) => {
      if (!editor || editor.isDestroyed) return;
      const tr = setDocSearchMeta(editor.state.tr, { query, activeIndex, caseSensitive });
      editor.view.dispatch(tr);
    },
    [editor],
  );

  const jumpToMatch = useCallback(
    (index: number, list = matchesRef.current, query = findQuery, caseSensitive = findCaseSensitive) => {
      if (!editor || list.length === 0) {
        setMatchCursor({ current: 0, total: 0 });
        syncSearchDecorations(query, 0, caseSensitive);
        return;
      }
      const wrapped = ((index % list.length) + list.length) % list.length;
      const hit = list[wrapped];
      syncSearchDecorations(query, wrapped, caseSensitive);
      editor.chain().setTextSelection(hit).run();
      scrollPosIntoView(hit.from);
      setMatchCursor({ current: wrapped + 1, total: list.length });
    },
    [editor, findQuery, findCaseSensitive, scrollPosIntoView, syncSearchDecorations],
  );

  useEffect(() => {
    if (!editor) return;
    if (!findOpen) {
      matchesRef.current = [];
      setMatchCursor({ current: 0, total: 0 });
      syncSearchDecorations('', 0, findCaseSensitive);
      return;
    }
    const timer = setTimeout(() => {
      const list = findCrossMarkMatches(editor.state.doc, findQuery, findCaseSensitive);
      matchesRef.current = list;
      if (list.length > 0) jumpToMatch(0, list, findQuery, findCaseSensitive);
      else {
        syncSearchDecorations(findQuery, 0, findCaseSensitive);
        setMatchCursor({ current: 0, total: 0 });
      }
    }, 150);
    return () => clearTimeout(timer);
  }, [editor, findQuery, findOpen, findCaseSensitive, jumpToMatch, syncSearchDecorations]);

  const handleReplaceCurrent = useCallback(() => {
    if (!editor || !canEdit || matchesRef.current.length === 0) return;
    const idx = Math.max(0, matchCursor.current - 1);
    const hit = matchesRef.current[idx];
    if (!hit) return;
    editor.chain().focus().insertContentAt({ from: hit.from, to: hit.to }, replaceText).run();
    const updated = findCrossMarkMatches(editor.state.doc, findQuery, findCaseSensitive);
    matchesRef.current = updated;
    if (updated.length > 0) jumpToMatch(idx, updated, findQuery, findCaseSensitive);
    else {
      setMatchCursor({ current: 0, total: 0 });
      syncSearchDecorations(findQuery, 0, findCaseSensitive);
    }
  }, [editor, canEdit, matchCursor.current, replaceText, findQuery, findCaseSensitive, jumpToMatch, syncSearchDecorations]);

  const handleReplaceAll = useCallback(() => {
    if (!editor || !canEdit || matchesRef.current.length === 0) return;
    const list = [...matchesRef.current];
    const tr = editor.state.tr;
    // Apply from end to start so earlier offsets remain exact
    for (let i = list.length - 1; i >= 0; i--) {
      const m = list[i];
      if (replaceText) tr.insertText(replaceText, m.from, m.to);
      else tr.delete(m.from, m.to);
    }
    editor.view.dispatch(tr);
    matchesRef.current = [];
    setMatchCursor({ current: 0, total: 0 });
    syncSearchDecorations('', 0, findCaseSensitive);
    onNotify?.(`已批量替换 ${list.length} 处匹配项`, 'success');
  }, [editor, canEdit, replaceText, findCaseSensitive, syncSearchDecorations, onNotify]);

  const openAiSelection = useCallback(() => {
    if (!editor || editor.isDestroyed || !canEdit || !onOpenAiSelection || editor.state.selection.empty) return;
    const { text, target } = captureWordSelection(editor, yUndoPluginKey.getState(editor.state)?.undoManager);
    onOpenAiSelection(text, target);
    setBubbleState(null);
  }, [editor, canEdit, onOpenAiSelection]);

  // Native Word keyboard shortcuts (Ctrl+F, Ctrl+H, Ctrl+K, headings, lists, Ctrl+Enter)
  useEffect(() => {
    if (!isActiveView) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (document.querySelector('.modal-backdrop')) return;
      const mod = e.ctrlKey || e.metaKey;
      if (!mod) {
        if (e.key === 'Escape') {
          setOpenPopover(null);
          setBubbleState(null);
          setSlashState(null);
          if (findOpen) {
            setFindOpen(false);
            editor?.commands.focus();
          }
        }
        return;
      }

      const key = e.key.toLowerCase();
      if (key === 'f' && !e.shiftKey && !e.altKey) {
        e.preventDefault();
        setFindOpen(true);
        requestAnimationFrame(() => {
          findInputRef.current?.focus();
          findInputRef.current?.select();
        });
        return;
      }
      if (key === 'h' && !e.shiftKey && !e.altKey && canEdit) {
        e.preventDefault();
        setFindOpen(true);
        setReplaceOpen(true);
        requestAnimationFrame(() => {
          findInputRef.current?.focus();
          findInputRef.current?.select();
        });
        return;
      }

      if (!editor || !canEdit || !editor.isFocused) return;

      if (
        onOpenAiSelection && !e.isComposing && !e.repeat && e.altKey && !e.shiftKey &&
        (key === 'a' || e.code === 'KeyA') && !editor.state.selection.empty
      ) {
        e.preventDefault();
        openAiSelection();
        return;
      }

      if (key === 'k' && !e.shiftKey && !e.altKey) {
        e.preventDefault();
        setOpenPopover('link');
        return;
      }

      if (e.altKey && !e.shiftKey) {
        if (e.key === '0') {
          e.preventDefault();
          editor.chain().focus().setParagraph().run();
        } else if (e.key === '1' || e.key === '2' || e.key === '3') {
          e.preventDefault();
          editor.chain().focus().toggleHeading({ level: Number(e.key) as 1 | 2 | 3 }).run();
        }
      } else if (e.shiftKey && !e.altKey) {
        if (e.key === '7' || e.code === 'Digit7') {
          e.preventDefault();
          editor.chain().focus().toggleOrderedList().run();
        } else if (e.key === '8' || e.code === 'Digit8') {
          e.preventDefault();
          editor.chain().focus().toggleBulletList().run();
        } else if (e.key === '9' || e.code === 'Digit9') {
          e.preventDefault();
          editor.chain().focus().toggleTaskList().run();
        } else if (key === 'b') {
          e.preventDefault();
          editor.chain().focus().toggleBlockquote().run();
        }
      } else if (!e.shiftKey && !e.altKey && e.key === 'Enter') {
        e.preventDefault();
        editor.chain().focus().insertContent({ type: 'pageBreak' }).run();
      }
    };

    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [editor, canEdit, findOpen, onOpenAiSelection, openAiSelection, isActiveView]);

  const handleExportDocx = useCallback(async () => {
    if (!editor) return;
    setExportingDocx(true);
    try {
      const blob = await exportTipTapJsonToDocxBlob(editor.getJSON(), { pageSetup });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${docTitleRef.current}.docx`;
      a.click();
      window.setTimeout(() => URL.revokeObjectURL(url), 10_000);
      onNotify?.(`已导出高保真 Word 文档「${docTitleRef.current}.docx」`, 'success');
    } catch (err) {
      onNotify?.(`导出 Word 失败：${(err as Error).message}`, 'error');
    } finally {
      setExportingDocx(false);
    }
  }, [editor, pageSetup, onNotify]);

  const collectWordPrintSource = useCallback((): PrintDocumentSource | null => {
    if (!editor) return null;
    return {
      docType: 'doc',
      docTitle: docTitleRef.current,
      editorHtml: editor.getHTML(),
      pageSetup,
    };
  }, [editor, pageSetup]);

  useEffect(() => {
    if (!onRegisterPrintProvider) return;
    onRegisterPrintProvider(collectWordPrintSource);
    return () => onRegisterPrintProvider(null);
  }, [onRegisterPrintProvider, collectWordPrintSource]);

  const handlePrintWord = useCallback(() => {
    const src = collectWordPrintSource();
    if (src && onOpenPrintPreview) {
      onOpenPrintPreview(src);
      return;
    }
    window.print();
  }, [collectWordPrintSource, onOpenPrintPreview]);

  const handleExportHtml = useCallback(() => {
    if (!editor) return;
    try {
      const safeTitle = escapeHtmlText(docTitleRef.current);
      const html = `<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><title>${safeTitle}</title><style>@page{size:A4;margin:18mm 20mm}body{font-family:"PingFang SC","Microsoft YaHei",-apple-system,sans-serif;max-width:794px;margin:40px auto;line-height:1.72;padding:0 28px;color:#0f172a}h1,h2,h3,h4{line-height:1.35;margin:1.1em 0 .45em}table{border-collapse:collapse;width:100%;margin:14px 0}th,td{border:1px solid #cbd5e1;padding:7px 10px}th{background:#f1f5f9}th p,td p{margin:0}blockquote{margin:12px 0;padding:8px 16px;border-left:3.5px solid #3b82f6;background:#f8fafc;color:#475569}pre{background:#f8fafc;border:1px solid #e2e8f0;border-radius:8px;padding:12px 16px;overflow:auto}code{font-family:Consolas,monospace;background:#f1f5f9;padding:2px 5px;border-radius:4px}pre code{background:transparent;padding:0}hr{border:none;border-top:1.5px solid #e2e8f0;margin:20px 0}.doc-callout{margin:12px 0;padding:12px 16px;border-radius:8px;border:1px solid #bfdbfe;border-left:4px solid #2563eb;background:#eff6ff}.doc-callout-warning{background:#fffbeb;border-color:#fde68a;border-left-color:#d97706}.doc-callout-success{background:#ecfdf5;border-color:#a7f3d0;border-left-color:#059669}.doc-callout-danger{background:#fef2f2;border-color:#fecaca;border-left-color:#dc2626}.doc-page-break{page-break-after:always;break-after:page}@media print{body{margin:0;padding:0;max-width:none}}</style></head><body>${editor.getHTML()}</body></html>`;
      const blob = new Blob([html], { type: 'text/html;charset=utf-8' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${docTitleRef.current}.html`;
      a.click();
      window.setTimeout(() => URL.revokeObjectURL(url), 10_000);
      onNotify?.(`已导出独立 HTML 文档「${docTitleRef.current}.html」`, 'success');
    } catch (err) {
      onNotify?.(`导出 HTML 失败：${(err as Error).message}`, 'error');
    }
  }, [editor, onNotify]);

  const handleReplaceDocxFile = useCallback(
    async (file: File) => {
      const check = validateUploadFile(file, 'doc');
      if (!check.ok) {
        onNotify?.(check.error || '文件校验未通过', 'warning');
        return;
      }
      setImportingDocx(true);
      try {
        const fileBase64 = await fileToBase64(file);
        const res = await api.replaceDocFile(userId, docId, {
          fileName: file.name,
          fileBase64,
          title: stripExtension(file.name),
        });
        const warnSuffix =
          res.importWarnings && res.importWarnings.length > 0
            ? `（含 ${res.importWarnings.length} 项格式兼容提示）`
            : '';
        onDocReplaced?.(
          `已高保真重新导入 Word 文档（${res.importSummary}）${warnSuffix}，已升级至第 ${res.versionNo} 版`,
        );
      } catch (err) {
        onNotify?.(`重新导入 Word 失败：${(err as Error).message}`, 'error');
      } finally {
        setImportingDocx(false);
      }
    },
    [userId, docId, onDocReplaced, onNotify],
  );

  const a4Width = pageSetup.pageWidthPx && pageSetup.pageWidthPx >= 500 ? pageSetup.pageWidthPx : 794;
  const padTop = pageSetup.marginTopPx ?? 72;
  const padRight = pageSetup.marginRightPx ?? 76;
  const padBottom = pageSetup.marginBottomPx ?? 72;
  const padLeft = pageSetup.marginLeftPx ?? 76;

  const basePaperW = pageMode === 'a4' ? a4Width : 960;
  const zoomFrameStyle = useMemo<React.CSSProperties | undefined>(() => {
    if (zoom === 1) return pageMode === 'a4' ? { width: `${a4Width}px` } : { width: '100%', maxWidth: '1020px' };
    return {
      width: `${Math.round(basePaperW * zoom)}px`,
      height: `${Math.round(paperHeightPx * zoom)}px`,
    };
  }, [zoom, pageMode, a4Width, basePaperW, paperHeightPx]);

  const paperStyle = useMemo<React.CSSProperties>(() => {
    const base: React.CSSProperties =
      pageMode === 'a4'
        ? {
            width: `${a4Width}px`,
            padding: `${padTop}px ${padRight}px ${padBottom}px ${padLeft}px`,
            ['--paper-pad-left' as string]: `${padLeft}px`,
            ['--paper-pad-right' as string]: `${padRight}px`,
          }
        : {};
    if (zoom !== 1) {
      return {
        ...base,
        ['--doc-zoom' as string]: String(zoom),
        transform: `scale(${zoom})`,
        transformOrigin: 'top left',
      };
    }
    return base;
  }, [pageMode, a4Width, padTop, padRight, padBottom, padLeft, zoom]);

  const handleToggleOutline = useCallback(() => setOutlineOpen((v) => !v), []);
  const handleToggleFind = useCallback(() => {
    setFindOpen((v) => {
      const next = !v;
      if (next) requestAnimationFrame(() => findInputRef.current?.focus());
      return next;
    });
  }, []);
  const handleTogglePageMode = useCallback(() => setPageMode((m) => (m === 'a4' ? 'flow' : 'a4')), []);
  const handleToggleRuler = useCallback(() => setRulerOpen((v) => !v), []);
  const handleTriggerImgUpload = useCallback(() => wordImgInputRef.current?.click(), []);
  const handleTriggerDocxUpload = useCallback(() => docxFileInputRef.current?.click(), []);
  const handleDismissBubble = useCallback(() => setBubbleState(null), []);
  const handleSelectMarginPreset = useCallback(
    (preset: (typeof MARGIN_PRESETS)[number]) => {
      updatePageSetup({
        marginTopPx: preset.top,
        marginRightPx: preset.right,
        marginBottomPx: preset.bottom,
        marginLeftPx: preset.left,
      });
    },
    [updatePageSetup],
  );

  return (
    <div className="engine-pane" onClick={() => setOpenPopover(null)}>
      <input
        ref={wordImgInputRef}
        type="file"
        accept="image/png,image/jpeg,image/webp,image/gif,image/svg+xml"
        style={{ display: 'none' }}
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f) void uploadAndInsertImage(f);
          e.target.value = '';
        }}
      />
      <input
        ref={docxFileInputRef}
        type="file"
        accept={UPLOAD_CONFIG_BY_TYPE.doc.accept}
        style={{ display: 'none' }}
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f) void handleReplaceDocxFile(f);
          e.target.value = '';
        }}
      />

      {editor && (
        <WordToolbar
          editor={editor}
          canEdit={canEdit}
          role={role}
          outlineOpen={outlineOpen}
          onToggleOutline={handleToggleOutline}
          findOpen={findOpen}
          onToggleFind={handleToggleFind}
          pageMode={pageMode}
          onTogglePageMode={handleTogglePageMode}
          rulerOpen={rulerOpen}
          onToggleRuler={handleToggleRuler}
          zoom={zoom}
          onZoomChange={setZoom}
          uploadingImg={uploadingImg}
          importingDocx={importingDocx}
          exportingDocx={exportingDocx}
          onTriggerImgUpload={handleTriggerImgUpload}
          onTriggerDocxUpload={handleTriggerDocxUpload}
          onExportDocx={handleExportDocx}
          onExportHtml={handleExportHtml}
          onPrint={handlePrintWord}
          openPopover={openPopover}
          setOpenPopover={setOpenPopover}
        />
      )}

      {findOpen && (
        <div className="in-doc-find-bar">
          <Search size={14} />
          <input
            ref={findInputRef}
            type="text"
            placeholder="输入关键词查找（支持跨格式匹配，回车跳转下一处）..."
            value={findQuery}
            onChange={(e) => setFindQuery(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                e.preventDefault();
                jumpToMatch(e.shiftKey ? matchCursor.current - 2 : matchCursor.current);
              }
            }}
          />
          <button
            type="button"
            className={`tool-btn ${findCaseSensitive ? 'active' : ''}`}
            onClick={() => setFindCaseSensitive((v) => !v)}
            title="区分大小写 (Aa)"
          >
            <span style={{ fontSize: '11px', fontWeight: 700 }}>Aa</span>
          </button>
          <span className="muted-text">
            {matchCursor.total > 0 ? `${matchCursor.current} / ${matchCursor.total}` : '无匹配'}
          </span>
          <button
            className="tool-btn"
            disabled={matchCursor.total === 0}
            onClick={() => jumpToMatch(matchCursor.current - 2)}
            title="上一处（Shift+Enter）"
          >
            <ChevronUp size={15} />
          </button>
          <button
            className="tool-btn"
            disabled={matchCursor.total === 0}
            onClick={() => jumpToMatch(matchCursor.current)}
            title="下一处（Enter）"
          >
            <ChevronDown size={15} />
          </button>
          {canEdit && (
            <button
              type="button"
              className={`tool-btn ${replaceOpen ? 'active' : ''}`}
              onClick={() => setReplaceOpen((v) => !v)}
              title="展开/收起替换（Ctrl+H）"
            >
              <Replace size={14} />
            </button>
          )}
          <button
            className="tool-btn"
            onClick={() => {
              setFindOpen(false);
              editor?.commands.focus();
            }}
            title="关闭查找（Esc）"
          >
            <X size={15} />
          </button>
          {canEdit && replaceOpen && (
            <div className="word-replace-row">
              <input
                type="text"
                placeholder="替换为..."
                value={replaceText}
                onChange={(e) => setReplaceText(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') {
                    e.preventDefault();
                    handleReplaceCurrent();
                  }
                }}
              />
              <button
                type="button"
                className="btn btn-ghost btn-sm"
                disabled={matchCursor.total === 0}
                onClick={handleReplaceCurrent}
              >
                替换
              </button>
              <button
                type="button"
                className="btn btn-ghost btn-sm"
                disabled={matchCursor.total === 0}
                onClick={handleReplaceAll}
              >
                全部替换
              </button>
            </div>
          )}
        </div>
      )}

      <div className="doc-workbench-body">
        {outlineOpen && (
          <WordOutlineSidebar
            items={outlineItems}
            activePos={activeHeadingPos}
            totalChars={docStats.totalChars}
            onJump={jumpToPos}
          />
        )}

        <div className="editor-scroll-canvas" ref={scrollCanvasRef}>
          {editor && <WordFloatingContextBars editor={editor} canEdit={canEdit} />}

          {pageMode === 'a4' && rulerOpen && (
            <WordA4Ruler
              paperWidthPx={Math.round(a4Width * zoom)}
              marginLeftPx={Math.round(padLeft * zoom)}
              marginRightPx={Math.round(padRight * zoom)}
              canEdit={canEdit}
              onSelectMarginPreset={handleSelectMarginPreset}
            />
          )}

          <div className="editor-paper-zoom-frame" style={zoomFrameStyle}>
            <div
              ref={paperRef}
              className={`editor-paper ${pageMode === 'a4' ? 'paper-a4' : 'paper-flow'}`}
              style={paperStyle}
            >
              {pageMode === 'a4' && (canEdit || pageSetup.headerText) && (
                <div className="editor-paper-header">
                  {canEdit ? (
                    <input
                      type="text"
                      className="editor-paper-hf-input"
                      placeholder="点击编辑页眉（导出 Word 时写入真实页眉）..."
                      value={pageSetup.headerText ?? ''}
                      onChange={(e) => updatePageSetup({ headerText: e.target.value })}
                    />
                  ) : (
                    <span>{pageSetup.headerText}</span>
                  )}
                </div>
              )}

              <EditorContent editor={editor} />

              {pageMode === 'a4' && (canEdit || pageSetup.footerText) && (
                <div className="editor-paper-footer">
                  {canEdit ? (
                    <input
                      type="text"
                      className="editor-paper-hf-input"
                      placeholder="点击编辑页脚..."
                      value={pageSetup.footerText ?? ''}
                      onChange={(e) => updatePageSetup({ footerText: e.target.value })}
                    />
                  ) : (
                    <span>{pageSetup.footerText}</span>
                  )}
                </div>
              )}
            </div>
          </div>
        </div>
      </div>

      <WordStatusBar
        stats={docStats}
        pageMode={pageMode}
        zoom={zoom}
        onSetPageMode={setPageMode}
        onSetZoom={setZoom}
      />

      {bubbleState && editor && (
        <WordBubbleMenu
          editor={editor}
          canEdit={canEdit}
          bubbleState={bubbleState}
          onDismiss={handleDismissBubble}
          onOpenAiSelection={onOpenAiSelection ? openAiSelection : undefined}
        />
      )}

      {slashState && filteredSlashCommands.length > 0 && (
        <div
          className="word-slash-menu"
          style={{ left: `${slashState.left}px`, top: `${slashState.top}px` }}
          onMouseDown={(e) => e.preventDefault()}
        >
          <div className="word-slash-header">插入内容块（↑↓选择 · Enter 确认）</div>
          {filteredSlashCommands.map((cmd, idx) => (
            <button
              key={cmd.id}
              type="button"
              className={`word-slash-item ${idx === slashState.activeIdx ? 'active' : ''}`}
              onMouseEnter={() =>
                setSlashState((prev) => (prev ? { ...prev, activeIdx: idx } : null))
              }
              onClick={() => executeSlashCommand(cmd)}
            >
              <strong>{cmd.label}</strong>
              <span>{cmd.desc}</span>
            </button>
          ))}
        </div>
      )}
    </div>
  );
}

export const DocTipTapPane = memo(DocTipTapPaneImpl);
