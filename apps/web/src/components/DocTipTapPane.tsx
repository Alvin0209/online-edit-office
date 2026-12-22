import { memo, useCallback, useEffect, useRef, useState } from 'react';
import type { HocuspocusProvider } from '@hocuspocus/provider';
import { Extension, Mark, Node, mergeAttributes } from '@tiptap/core';
import { EditorContent, useEditor } from '@tiptap/react';
import Collaboration from '@tiptap/extension-collaboration';
import CollaborationCursor from '@tiptap/extension-collaboration-cursor';
import Placeholder from '@tiptap/extension-placeholder';
import StarterKit from '@tiptap/starter-kit';
import Table from '@tiptap/extension-table';
import TableCell from '@tiptap/extension-table-cell';
import TableHeader from '@tiptap/extension-table-header';
import TableRow from '@tiptap/extension-table-row';
import TaskItem from '@tiptap/extension-task-item';
import TaskList from '@tiptap/extension-task-list';
import { type DocRole, YDOC_ROOTS } from '@online-office/shared-schema';
import type * as Y from 'yjs';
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
  FileCode2,
  Heading1,
  Heading2,
  Heading3,
  Highlighter,
  ImagePlus,
  Italic,
  List,
  ListOrdered,
  ListTree,
  Maximize2,
  MessageSquarePlus,
  Palette,
  Printer,
  Quote,
  Redo2,
  Search,
  SeparatorHorizontal,
  Strikethrough,
  Table as TableIcon,
  Underline as UnderlineIcon,
  Undo2,
  Upload,
  X,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import { api } from '../api';
import { fileToBase64, stripExtension } from '../fileUploadUtils';

// ============================================================================
// Pure-Permissive (MIT) Zero-Dependency TipTap Fidelity Extensions
// ============================================================================
const UnderlineMark = Mark.create({
  name: 'underline',
  parseHTML() {
    return [
      { tag: 'u' },
      {
        style: 'text-decoration',
        consuming: false,
        getAttrs: (v) => (String(v).includes('underline') ? {} : false),
      },
    ];
  },
  renderHTML({ HTMLAttributes }) {
    return ['u', mergeAttributes(HTMLAttributes), 0];
  },
  addKeyboardShortcuts() {
    return {
      'Mod-u': () => this.editor.commands.toggleMark(this.name),
    };
  },
});

const SuperscriptMark = Mark.create({
  name: 'superscript',
  parseHTML() {
    return [{ tag: 'sup' }];
  },
  renderHTML({ HTMLAttributes }) {
    return ['sup', mergeAttributes(HTMLAttributes), 0];
  },
});

const SubscriptMark = Mark.create({
  name: 'subscript',
  parseHTML() {
    return [{ tag: 'sub' }];
  },
  renderHTML({ HTMLAttributes }) {
    return ['sub', mergeAttributes(HTMLAttributes), 0];
  },
});

const LinkMark = Mark.create({
  name: 'link',
  inclusive: false,
  addAttributes() {
    return {
      href: { default: null },
    };
  },
  parseHTML() {
    return [{ tag: 'a[href]' }];
  },
  renderHTML({ HTMLAttributes }) {
    return [
      'a',
      mergeAttributes(
        {
          target: '_blank',
          rel: 'noopener noreferrer',
          class: 'doc-inline-link',
        },
        HTMLAttributes,
      ),
      0,
    ];
  },
});

const TextStyleMark = Mark.create({
  name: 'textStyle',
  addAttributes() {
    return {
      color: {
        default: null,
        parseHTML: (el) => (el as HTMLElement).style.color || null,
      },
      backgroundColor: {
        default: null,
        parseHTML: (el) => (el as HTMLElement).style.backgroundColor || null,
      },
      fontSize: {
        default: null,
        parseHTML: (el) => (el as HTMLElement).style.fontSize || null,
      },
      fontFamily: {
        default: null,
        parseHTML: (el) => (el as HTMLElement).style.fontFamily || null,
      },
    };
  },
  parseHTML() {
    return [
      {
        tag: 'span',
        getAttrs: (el) => {
          const st = (el as HTMLElement).style;
          if (!st.color && !st.backgroundColor && !st.fontSize && !st.fontFamily) return false;
          return {};
        },
      },
    ];
  },
  renderHTML({ HTMLAttributes }) {
    const styles: string[] = [];
    if (HTMLAttributes.color) styles.push(`color: ${HTMLAttributes.color}`);
    if (HTMLAttributes.backgroundColor) styles.push(`background-color: ${HTMLAttributes.backgroundColor}`);
    if (HTMLAttributes.fontSize) styles.push(`font-size: ${HTMLAttributes.fontSize}`);
    if (HTMLAttributes.fontFamily) styles.push(`font-family: ${HTMLAttributes.fontFamily}`);
    const attrs = styles.length > 0 ? { style: styles.join('; ') } : {};
    return ['span', attrs, 0];
  },
});

const ParagraphLayoutExt = Extension.create({
  name: 'paragraphLayout',
  addGlobalAttributes() {
    return [
      {
        types: ['paragraph', 'heading'],
        attributes: {
          textAlign: {
            default: null,
            parseHTML: (el) => (el as HTMLElement).style.textAlign || null,
            renderHTML: (attrs) => (attrs.textAlign ? { style: `text-align: ${attrs.textAlign}` } : {}),
          },
          indent: {
            default: null,
            renderHTML: (attrs) => (attrs.indent ? { style: `padding-left: ${attrs.indent}px` } : {}),
          },
          firstLineIndent: {
            default: null,
            renderHTML: (attrs) =>
              attrs.firstLineIndent ? { style: `text-indent: ${attrs.firstLineIndent}px` } : {},
          },
          lineHeight: {
            default: null,
            renderHTML: (attrs) => (attrs.lineHeight ? { style: `line-height: ${attrs.lineHeight}` } : {}),
          },
          marginTop: {
            default: null,
            renderHTML: (attrs) =>
              attrs.marginTop !== null && attrs.marginTop !== undefined
                ? { style: `margin-top: ${attrs.marginTop}px` }
                : {},
          },
          marginBottom: {
            default: null,
            renderHTML: (attrs) =>
              attrs.marginBottom !== null && attrs.marginBottom !== undefined
                ? { style: `margin-bottom: ${attrs.marginBottom}px` }
                : {},
          },
        },
      },
    ];
  },
});

const StyledTableCell = TableCell.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      backgroundColor: {
        default: null,
        parseHTML: (el) => (el as HTMLElement).style.backgroundColor || null,
        renderHTML: (attrs) =>
          attrs.backgroundColor ? { style: `background-color: ${attrs.backgroundColor}` } : {},
      },
    };
  },
});

const StyledTableHeader = TableHeader.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      backgroundColor: {
        default: null,
        parseHTML: (el) => (el as HTMLElement).style.backgroundColor || null,
        renderHTML: (attrs) =>
          attrs.backgroundColor ? { style: `background-color: ${attrs.backgroundColor}` } : {},
      },
    };
  },
});

const DocImageNode = Node.create({
  name: 'docImage',
  group: 'block',
  atom: true,
  draggable: true,
  addAttributes() {
    return {
      src: { default: null },
      alt: { default: '' },
      width: { default: null },
      height: { default: null },
      align: { default: 'left' },
    };
  },
  parseHTML() {
    return [{ tag: 'img[src]' }];
  },
  renderHTML({ HTMLAttributes }) {
    const align = HTMLAttributes.align || 'left';
    const justify = align === 'center' ? 'center' : align === 'right' ? 'flex-end' : 'flex-start';
    const w = Number(HTMLAttributes.width);
    const h = Number(HTMLAttributes.height);
    const imgStyle: string[] = ['max-width: 100%', 'height: auto', 'border-radius: 4px'];
    if (Number.isFinite(w) && w > 0) {
      imgStyle.push(`width: ${w}px`);
      if (Number.isFinite(h) && h > 0) {
        imgStyle.push(`aspect-ratio: ${w} / ${h}`);
      }
    } else if (Number.isFinite(h) && h > 0) {
      imgStyle.push(`max-height: ${h}px`);
    }
    return [
      'figure',
      { class: 'doc-image-figure', style: `display: flex; justify-content: ${justify}; margin: 10px 0;` },
      ['img', { src: HTMLAttributes.src, alt: HTMLAttributes.alt || '', style: imgStyle.join('; ') }],
    ];
  },
});

const PageBreakNode = Node.create({
  name: 'pageBreak',
  group: 'block',
  atom: true,
  parseHTML() {
    return [{ tag: 'div[data-page-break="true"]' }];
  },
  renderHTML() {
    return [
      'div',
      { 'data-page-break': 'true', class: 'doc-page-break', contenteditable: 'false' },
      ['span', {}, '分页符'],
    ];
  },
});

// ============================================================================
// Pure-MIT Standard .docx Exporter (uses already-installed jszip)
// ============================================================================
function xmlEscape(s: string): string {
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function cssColorToHex6(c: string | undefined): string | null {
  if (!c) return null;
  const trimmed = c.trim();
  if (/^#[0-9a-fA-F]{6}$/.test(trimmed)) return trimmed.slice(1).toUpperCase();
  const rgb = trimmed.match(/^rgb\((\d+),\s*(\d+),\s*(\d+)\)/);
  if (rgb) {
    return [rgb[1], rgb[2], rgb[3]]
      .map((n) => Math.max(0, Math.min(255, Number(n))).toString(16).padStart(2, '0').toUpperCase())
      .join('');
  }
  return null;
}

function tiptapJsonToWordXml(docJson: any): string {
  const renderRuns = (content: any[] | undefined): string => {
    if (!Array.isArray(content)) return '';
    return content
      .map((node) => {
        if (node.type === 'hardBreak') return '<w:r><w:br/></w:r>';
        if (node.type !== 'text' || !node.text) return '';
        const marks: any[] = node.marks || [];
        const rPrParts: string[] = [];
        for (const m of marks) {
          if (m.type === 'bold') rPrParts.push('<w:b/>');
          else if (m.type === 'italic') rPrParts.push('<w:i/>');
          else if (m.type === 'underline') rPrParts.push('<w:u w:val="single"/>');
          else if (m.type === 'strike') rPrParts.push('<w:strike/>');
          else if (m.type === 'superscript') rPrParts.push('<w:vertAlign w:val="superscript"/>');
          else if (m.type === 'subscript') rPrParts.push('<w:vertAlign w:val="subscript"/>');
          else if (m.type === 'textStyle' && m.attrs) {
            const hex = cssColorToHex6(m.attrs.color);
            if (hex) rPrParts.push(`<w:color w:val="${hex}"/>`);
            const bgHex = cssColorToHex6(m.attrs.backgroundColor);
            if (bgHex) rPrParts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${bgHex}"/>`);
            if (m.attrs.fontSize) {
              const px = parseFloat(String(m.attrs.fontSize));
              if (Number.isFinite(px) && px > 4) {
                const halfPts = Math.round((px * 72) / 96 * 2);
                rPrParts.push(`<w:sz w:val="${halfPts}"/><w:szCs w:val="${halfPts}"/>`);
              }
            }
          }
        }
        const rPr = rPrParts.length > 0 ? `<w:rPr>${rPrParts.join('')}</w:rPr>` : '';
        return `<w:r>${rPr}<w:t xml:space="preserve">${xmlEscape(node.text)}</w:t></w:r>`;
      })
      .join('');
  };

  const renderPara = (node: any, extraPPr = ''): string => {
    const pPrParts: string[] = [];
    if (extraPPr) pPrParts.push(extraPPr);
    const align = node.attrs?.textAlign;
    if (align === 'center' || align === 'right' || align === 'left') {
      pPrParts.push(`<w:jc w:val="${align}"/>`);
    } else if (align === 'justify') {
      pPrParts.push('<w:jc w:val="both"/>');
    }
    const pPr = pPrParts.length > 0 ? `<w:pPr>${pPrParts.join('')}</w:pPr>` : '';
    return `<w:p>${pPr}${renderRuns(node.content)}</w:p>`;
  };

  const renderBlock = (node: any): string => {
    if (!node) return '';
    if (node.type === 'paragraph') return renderPara(node);
    if (node.type === 'heading') {
      const lvl = Math.max(1, Math.min(6, Number(node.attrs?.level ?? 1)));
      const sz = lvl === 1 ? 40 : lvl === 2 ? 32 : lvl === 3 ? 26 : 22;
      return `<w:p><w:pPr><w:outlineLvl w:val="${lvl - 1}"/><w:spacing w:before="200" w:after="100"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/></w:rPr><w:t xml:space="preserve">${xmlEscape((node.content || []).map((c: any) => c.text || '').join(''))}</w:t></w:r></w:p>`;
    }
    if (node.type === 'pageBreak') {
      return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
    }
    if (node.type === 'bulletList' || node.type === 'orderedList' || node.type === 'taskList') {
      return (node.content || [])
        .map((li: any, idx: number) => {
          const prefix = node.type === 'orderedList' ? `${idx + 1}. ` : node.type === 'taskList' ? (li.attrs?.checked ? '☑ ' : '☐ ') : '• ';
          const txt = (li.content || [])
            .flatMap((p: any) => (p.content || []).map((c: any) => c.text || ''))
            .join('');
          return `<w:p><w:pPr><w:ind w:left="360"/></w:pPr><w:r><w:t xml:space="preserve">${xmlEscape(prefix + txt)}</w:t></w:r></w:p>`;
        })
        .join('');
    }
    if (node.type === 'blockquote') {
      return (node.content || [])
        .map((inner: any) => renderPara(inner, '<w:ind w:left="480"/><w:pBdr><w:left w:val="single" w:sz="18" w:space="8" w:color="CBD5E1"/></w:pBdr>'))
        .join('');
    }
    if (node.type === 'codeBlock') {
      const txt = (node.content || []).map((c: any) => c.text || '').join('');
      return `<w:p><w:pPr><w:shd w:val="clear" w:color="auto" w:fill="F1F5F9"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/><w:sz w:val="19"/></w:rPr><w:t xml:space="preserve">${xmlEscape(txt)}</w:t></w:r></w:p>`;
    }
    if (node.type === 'table') {
      const rowsXml = (node.content || [])
        .map((row: any) => {
          const cellsXml = (row.content || [])
            .map((cell: any) => {
              const bgHex = cssColorToHex6(cell.attrs?.backgroundColor) ?? (cell.type === 'tableHeader' ? 'F1F5F9' : null);
              const gridSpan = cell.attrs?.colspan && cell.attrs.colspan > 1 ? `<w:gridSpan w:val="${cell.attrs.colspan}"/>` : '';
              const shd = bgHex ? `<w:shd w:val="clear" w:color="auto" w:fill="${bgHex}"/>` : '';
              const tcPr = `<w:tcPr>${gridSpan}${shd}</w:tcPr>`;
              const innerXml = (cell.content || []).map((b: any) => renderBlock(b)).join('') || '<w:p/>';
              return `<w:tc>${tcPr}${innerXml}</w:tc>`;
            })
            .join('');
          return `<w:tr>${cellsXml}</w:tr>`;
        })
        .join('');
      return `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/><w:tblBorders><w:top w:val="single" w:sz="4" w:color="CBD5E1"/><w:left w:val="single" w:sz="4" w:color="CBD5E1"/><w:bottom w:val="single" w:sz="4" w:color="CBD5E1"/><w:right w:val="single" w:sz="4" w:color="CBD5E1"/><w:insideH w:val="single" w:sz="4" w:color="CBD5E1"/><w:insideV w:val="single" w:sz="4" w:color="CBD5E1"/></w:tblBorders></w:tblPr>${rowsXml}</w:tbl>`;
    }
    return '';
  };

  const bodyXml = (docJson?.content || []).map((n: any) => renderBlock(n)).join('');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    ${bodyXml || '<w:p/>'}
    <w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
  </w:body>
</w:document>`;
}

interface OutlineHeading {
  pos: number;
  level: number;
  text: string;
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
  onNotify?: (msg: string, tone?: 'info' | 'success' | 'warning' | 'error') => void;
}

const TEXT_COLORS = ['#0F172A', '#DC2626', '#EA580C', '#D97706', '#059669', '#2563EB', '#7C3AED', '#64748B'];
const HIGHLIGHT_COLORS = ['transparent', '#FEF08A', '#BBF7D0', '#BFDBFE', '#FECACA', '#E9D5FF'];
const FONT_SIZES = ['12px', '14px', '16px', '18px', '20px', '24px', '28px', '32px'];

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
  onNotify,
}: DocTipTapPaneProps) {
  const [findOpen, setFindOpen] = useState(false);
  const [findQuery, setFindQuery] = useState('');
  const [matchCursor, setMatchCursor] = useState({ current: 0, total: 0 });
  const [pageMode, setPageMode] = useState<'a4' | 'flow'>('a4');
  const [zoom, setZoom] = useState(1);
  const [outlineOpen, setOutlineOpen] = useState(true);
  const [outlineItems, setOutlineItems] = useState<OutlineHeading[]>([]);
  const [activeHeadingPos, setActiveHeadingPos] = useState<number | null>(null);
  const [wordCount, setWordCount] = useState(0);
  const [showColorMenu, setShowColorMenu] = useState<'text' | 'bg' | null>(null);
  const [exportingDocx, setExportingDocx] = useState(false);
  const [importingDocx, setImportingDocx] = useState(false);
  const [uploadingImg, setUploadingImg] = useState(false);
  const [inTable, setInTable] = useState(false);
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
  const matchesRef = useRef<Array<{ from: number; to: number }>>([]);
  const lastOutlineSigRef = useRef('');
  const docTitleRef = useRef(docTitle);
  docTitleRef.current = docTitle;

  const editor = useEditor(
    {
      editable: canEdit,
      extensions: [
        StarterKit.configure({ history: false }),
        UnderlineMark,
        SuperscriptMark,
        SubscriptMark,
        LinkMark,
        TextStyleMark,
        ParagraphLayoutExt,
        DocImageNode,
        PageBreakNode,
        Placeholder.configure({
          placeholder: '输入内容或键入「/」快速插入标题、表格、图片、任务清单，支持 Ctrl+V 直接粘贴截图...',
        }),
        Table.configure({ resizable: true }),
        TableRow,
        StyledTableHeader,
        StyledTableCell,
        TaskList,
        TaskItem.configure({ nested: true }),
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
      ],
    },
    [ydoc, provider, canEdit, userName, userColor],
  );

  const uploadAndInsertImage = useCallback(
    async (file: File) => {
      if (!editor || !canEdit) return;
      setUploadingImg(true);
      try {
        const dataBase64 = await fileToBase64(file);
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
            attrs: { src: uploaded.url, alt: file.name || '图片', align: 'center' },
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

  // Floating Bubble Menu + Slash Command detector + Table context + Ctrl+V screenshot paste
  useEffect(() => {
    if (!editor) return;

    const updateSelectionOverlays = () => {
      setInTable(editor.isActive('table'));
      const { from, to, empty } = editor.state.selection;

      // 1. Floating Bubble Menu on non-empty text selection
      if (!empty && to - from > 0) {
        const selectedText = editor.state.doc.textBetween(from, to, ' ').trim();
        if (selectedText.length > 0) {
          try {
            const startCoord = editor.view.coordsAtPos(from);
            const endCoord = editor.view.coordsAtPos(to);
            const midX = (startCoord.left + endCoord.right) / 2;
            const topY = Math.min(startCoord.top, endCoord.top) - 46;
            setBubbleState({
              left: Math.max(150, Math.min(window.innerWidth - 170, midX)),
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
      setBubbleState(null);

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
            } catch {}
          }
        }
      }
      setSlashState(null);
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

    const dom = editor.view.dom;
    editor.on('selectionUpdate', updateSelectionOverlays);
    editor.on('update', updateSelectionOverlays);
    dom.addEventListener('paste', onDomPaste);
    dom.addEventListener('drop', onDomDrop);

    return () => {
      editor.off('selectionUpdate', updateSelectionOverlays);
      editor.off('update', updateSelectionOverlays);
      dom.removeEventListener('paste', onDomPaste);
      dom.removeEventListener('drop', onDomDrop);
    };
  }, [editor, canEdit, uploadAndInsertImage]);

  const slashCommands = [
    {
      id: 'h1',
      label: '一级标题 (H1)',
      desc: '章节主标题，自动纳入左侧文档大纲',
      keywords: 'h1 标题 一级 title',
      run: () => editor?.chain().focus().setHeading({ level: 1 }).run(),
    },
    {
      id: 'h2',
      label: '二级标题 (H2)',
      desc: '二级子章节标题',
      keywords: 'h2 标题 二级',
      run: () => editor?.chain().focus().setHeading({ level: 2 }).run(),
    },
    {
      id: 'h3',
      label: '三级标题 (H3)',
      desc: '小节标题',
      keywords: 'h3 标题 三级',
      run: () => editor?.chain().focus().setHeading({ level: 3 }).run(),
    },
    {
      id: 'bullet',
      label: '无序列表',
      desc: '项目要点清单',
      keywords: 'list ul 列表 无序',
      run: () => editor?.chain().focus().toggleBulletList().run(),
    },
    {
      id: 'ordered',
      label: '有序列表',
      desc: '自动编号步骤列表',
      keywords: 'ol 编号 有序 列表',
      run: () => editor?.chain().focus().toggleOrderedList().run(),
    },
    {
      id: 'task',
      label: '任务清单',
      desc: '带复选框的协同待办事项',
      keywords: 'todo task 任务 清单 待办',
      run: () => editor?.chain().focus().toggleTaskList().run(),
    },
    {
      id: 'table',
      label: '插入 3×3 表格',
      desc: '支持合并单元格与底纹配色',
      keywords: 'table 表格',
      run: () =>
        editor?.chain().focus().insertTable({ rows: 3, cols: 3, withHeaderRow: true }).run(),
    },
    {
      id: 'image',
      label: '上传并插入图片',
      desc: '支持 PNG / JPG / WebP（也可直接 Ctrl+V 粘贴截图）',
      keywords: 'img image 图片 截图',
      run: () => wordImgInputRef.current?.click(),
    },
    {
      id: 'quote',
      label: '引用块',
      desc: '重点摘录或提示说明',
      keywords: 'quote 引用',
      run: () => editor?.chain().focus().toggleBlockquote().run(),
    },
    {
      id: 'code',
      label: '代码块',
      desc: '多行技术代码片段',
      keywords: 'code 代码',
      run: () => editor?.chain().focus().toggleCodeBlock().run(),
    },
    {
      id: 'pagebreak',
      label: '插入分页符',
      desc: '强制换页（导出 .docx 与打印生效）',
      keywords: 'page break 分页',
      run: () => editor?.chain().focus().insertContent({ type: 'pageBreak' }).run(),
    },
  ];

  const filteredSlashCommands = slashState
    ? slashCommands.filter((cmd) => {
        const q = slashState.query.trim().toLowerCase();
        if (!q) return true;
        return `${cmd.label} ${cmd.desc} ${cmd.keywords}`.toLowerCase().includes(q);
      })
    : [];

  const executeSlashCommand = useCallback(
    (cmd: (typeof slashCommands)[number]) => {
      if (!editor || !slashState) return;
      editor.chain().focus().deleteRange({ from: slashState.from, to: slashState.to }).run();
      setSlashState(null);
      cmd.run();
    },
    [editor, slashState],
  );

  // Keyboard navigation when Slash Command menu is open
  useEffect(() => {
    if (!slashState || filteredSlashCommands.length === 0) return;
    const onSlashKey = (e: KeyboardEvent) => {
      if (e.key === 'ArrowDown') {
        e.preventDefault();
        setSlashState((prev) =>
          prev
            ? { ...prev, activeIdx: (prev.activeIdx + 1) % filteredSlashCommands.length }
            : null,
        );
      } else if (e.key === 'ArrowUp') {
        e.preventDefault();
        setSlashState((prev) =>
          prev
            ? {
                ...prev,
                activeIdx:
                  (prev.activeIdx - 1 + filteredSlashCommands.length) %
                  filteredSlashCommands.length,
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

  // Debounced outline + word counter (450ms throttle + signature check => 0 typing overhead)
  useEffect(() => {
    if (!editor) return;
    let timer: ReturnType<typeof setTimeout> | null = null;

    const refreshMeta = () => {
      const headings: OutlineHeading[] = [];
      let chars = 0;
      editor.state.doc.descendants((node, pos) => {
        if (node.type.name === 'heading') {
          const text = node.textContent.trim();
          if (text) {
            headings.push({ pos, level: Number(node.attrs.level ?? 1), text });
          }
        } else if (node.isText && node.text) {
          chars += node.text.replace(/\s+/g, '').length;
        }
      });
      setWordCount(chars);
      const sig = headings.map((h) => `${h.level}:${h.pos}:${h.text}`).join('|');
      if (sig !== lastOutlineSigRef.current) {
        lastOutlineSigRef.current = sig;
        setOutlineItems(headings);
      }
    };

    refreshMeta();
    const schedule = () => {
      if (timer) return;
      timer = setTimeout(() => {
        timer = null;
        refreshMeta();
      }, 450);
    };
    editor.on('update', schedule);
    return () => {
      if (timer) clearTimeout(timer);
      editor.off('update', schedule);
    };
  }, [editor]);

  const computeMatches = useCallback(
    (query: string): Array<{ from: number; to: number }> => {
      if (!editor || !query.trim()) return [];
      const needle = query.toLowerCase();
      const found: Array<{ from: number; to: number }> = [];
      editor.state.doc.descendants((node, pos) => {
        if (!node.isText || !node.text) return;
        const lower = node.text.toLowerCase();
        let start = 0;
        while (start < lower.length) {
          const idx = lower.indexOf(needle, start);
          if (idx === -1) break;
          found.push({ from: pos + idx, to: pos + idx + needle.length });
          start = idx + needle.length;
        }
      });
      return found;
    },
    [editor],
  );

  const jumpToPos = useCallback(
    (pos: number, to?: number) => {
      if (!editor) return;
      setActiveHeadingPos(pos);
      const safePos = Math.min(Math.max(1, pos + 1), Math.max(1, editor.state.doc.content.size - 1));
      editor.chain().setTextSelection(to ? { from: pos, to } : safePos).run();
      const scrollNow = (behavior: ScrollBehavior) => {
        try {
          const domPos = editor.view.domAtPos(safePos);
          const targetEl =
            domPos.node instanceof HTMLElement ? domPos.node : domPos.node.parentElement;
          targetEl?.scrollIntoView({ behavior, block: 'center' });
        } catch {
          editor.chain().scrollIntoView().run();
        }
      };
      // Instant first jump forces Chromium content-visibility: auto to lay out the target region immediately
      scrollNow('auto');
      // Settle passes align the exact heading dead-center once surrounding blocks expand from intrinsic size
      requestAnimationFrame(() => scrollNow('auto'));
      window.setTimeout(() => scrollNow('auto'), 100);
    },
    [editor],
  );

  const jumpToMatch = useCallback(
    (index: number, list = matchesRef.current) => {
      if (!editor || list.length === 0) {
        setMatchCursor({ current: 0, total: 0 });
        return;
      }
      const wrapped = ((index % list.length) + list.length) % list.length;
      const hit = list[wrapped];
      editor.chain().setTextSelection(hit).run();
      try {
        const domPos = editor.view.domAtPos(hit.from);
        const targetEl =
          domPos.node instanceof HTMLElement ? domPos.node : domPos.node.parentElement;
        targetEl?.scrollIntoView({ behavior: 'instant', block: 'center' });
      } catch {
        editor.chain().scrollIntoView().run();
      }
      setMatchCursor({ current: wrapped + 1, total: list.length });
    },
    [editor],
  );

  useEffect(() => {
    if (!findOpen) return;
    const timer = setTimeout(() => {
      const list = computeMatches(findQuery);
      matchesRef.current = list;
      if (list.length > 0) jumpToMatch(0, list);
      else setMatchCursor({ current: 0, total: 0 });
    }, 180);
    return () => clearTimeout(timer);
  }, [findQuery, findOpen, computeMatches, jumpToMatch]);

  // Native Word keyboard shortcuts
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      const mod = e.ctrlKey || e.metaKey;
      if (!mod) {
        if (e.key === 'Escape') {
          setShowColorMenu(null);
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

      if (!editor || !canEdit) return;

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
        // Ctrl+Enter -> Word Page Break
        e.preventDefault();
        editor.chain().focus().insertContent({ type: 'pageBreak' }).run();
      }
    };

    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [editor, canEdit, findOpen]);

  const setParagraphAlign = (align: 'left' | 'center' | 'right' | 'justify') => {
    if (!editor || !canEdit) return;
    const type = editor.isActive('heading') ? 'heading' : 'paragraph';
    editor.chain().focus().updateAttributes(type, { textAlign: align }).run();
  };

  const applyTextStyleAttr = (attrs: Record<string, string | null>) => {
    if (!editor || !canEdit) return;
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
  };

  const handleExportDocx = async () => {
    if (!editor) return;
    setExportingDocx(true);
    try {
      const { default: JSZip } = await import('jszip');
      const zip = new JSZip();
      zip.file(
        '[Content_Types].xml',
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`,
      );
      zip.file(
        '_rels/.rels',
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`,
      );
      zip.file('word/document.xml', tiptapJsonToWordXml(editor.getJSON()));
      const blob = await zip.generateAsync({
        type: 'blob',
        mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${docTitleRef.current}.docx`;
      a.click();
      URL.revokeObjectURL(url);
    } finally {
      setExportingDocx(false);
    }
  };

  const handleExportHtml = () => {
    if (!editor) return;
    const html = `<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><title>${docTitleRef.current}</title><style>body{font-family:"Microsoft YaHei",sans-serif;max-width:794px;margin:40px auto;line-height:1.75;padding:0 24px}table{border-collapse:collapse;width:100%}th,td{border:1px solid #cbd5e1;padding:8px}</style></head><body>${editor.getHTML()}</body></html>`;
    const blob = new Blob([html], { type: 'text/html;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${docTitleRef.current}.html`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const handleReplaceDocxFile = async (file: File) => {
    setImportingDocx(true);
    try {
      const fileBase64 = await fileToBase64(file);
      const res = await api.replaceDocFile(userId, docId, {
        fileName: file.name,
        fileBase64,
        title: stripExtension(file.name),
      });
      onDocReplaced?.(`已高保真重新导入 Word 文档（${res.importSummary}），已升级至第 ${res.versionNo} 版`);
    } catch (err) {
      onDocReplaced?.(`重新导入 Word 失败：${(err as Error).message}`);
    } finally {
      setImportingDocx(false);
    }
  };

  const currentFontSize = editor?.getAttributes('textStyle')?.fontSize || '15px';

  return (
    <div className="engine-pane" onClick={() => setShowColorMenu(null)}>
      {editor && (
        <div className="editor-toolbar">
          <div className="toolbar-group">
            <button
              className={`tool-btn ${outlineOpen ? 'active' : ''}`}
              onClick={() => setOutlineOpen((v) => !v)}
              title="显示/隐藏文档大纲目录"
            >
              <ListTree size={16} />
            </button>
            <button
              className="tool-btn"
              disabled={!canEdit}
              onClick={() => editor.chain().focus().undo().run()}
              title="个人独立撤销（Ctrl+Z）"
            >
              <Undo2 size={16} />
            </button>
            <button
              className="tool-btn"
              disabled={!canEdit}
              onClick={() => editor.chain().focus().redo().run()}
              title="个人独立重做（Ctrl+Y）"
            >
              <Redo2 size={16} />
            </button>
          </div>
          <div className="toolbar-divider" />

          <div className="toolbar-group">
            <button
              className={`tool-btn ${editor.isActive('heading', { level: 1 }) ? 'active' : ''}`}
              disabled={!canEdit}
              onClick={() => editor.chain().focus().toggleHeading({ level: 1 }).run()}
              title="一级标题（Ctrl+Alt+1）"
            >
              <Heading1 size={16} />
            </button>
            <button
              className={`tool-btn ${editor.isActive('heading', { level: 2 }) ? 'active' : ''}`}
              disabled={!canEdit}
              onClick={() => editor.chain().focus().toggleHeading({ level: 2 }).run()}
              title="二级标题（Ctrl+Alt+2）"
            >
              <Heading2 size={16} />
            </button>
            <button
              className={`tool-btn ${editor.isActive('heading', { level: 3 }) ? 'active' : ''}`}
              disabled={!canEdit}
              onClick={() => editor.chain().focus().toggleHeading({ level: 3 }).run()}
              title="三级标题（Ctrl+Alt+3）"
            >
              <Heading3 size={16} />
            </button>
            <select
              className="doc-fontsize-select"
              disabled={!canEdit}
              value={FONT_SIZES.includes(currentFontSize) ? currentFontSize : '15px'}
              title="选择字号"
              onChange={(e) => applyTextStyleAttr({ fontSize: e.target.value })}
            >
              <option value="15px">默认字号</option>
              {FONT_SIZES.map((sz) => (
                <option key={sz} value={sz}>
                  {sz}
                </option>
              ))}
            </select>
            <button
              className={`tool-btn ${editor.isActive('bold') ? 'active' : ''}`}
              disabled={!canEdit}
              onClick={() => editor.chain().focus().toggleBold().run()}
              title="加粗（Ctrl+B）"
            >
              <Bold size={16} />
            </button>
            <button
              className={`tool-btn ${editor.isActive('italic') ? 'active' : ''}`}
              disabled={!canEdit}
              onClick={() => editor.chain().focus().toggleItalic().run()}
              title="斜体（Ctrl+I）"
            >
              <Italic size={16} />
            </button>
            <button
              className={`tool-btn ${editor.isActive('underline') ? 'active' : ''}`}
              disabled={!canEdit}
              onClick={() => editor.chain().focus().toggleMark('underline').run()}
              title="下划线（Ctrl+U）"
            >
              <UnderlineIcon size={16} />
            </button>
            <button
              className={`tool-btn ${editor.isActive('strike') ? 'active' : ''}`}
              disabled={!canEdit}
              onClick={() => editor.chain().focus().toggleStrike().run()}
              title="删除线（Ctrl+Shift+X）"
            >
              <Strikethrough size={16} />
            </button>

            <div className="color-popover-wrap" onClick={(e) => e.stopPropagation()}>
              <button
                className={`tool-btn ${showColorMenu === 'text' ? 'active' : ''}`}
                disabled={!canEdit}
                onClick={() => setShowColorMenu((m) => (m === 'text' ? null : 'text'))}
                title="字体颜色"
              >
                <Palette size={15} />
              </button>
              {showColorMenu === 'text' && (
                <div className="color-swatch-popover">
                  {TEXT_COLORS.map((c) => (
                    <button
                      key={c}
                      className="swatch-chip"
                      style={{ backgroundColor: c }}
                      title={c}
                      onClick={() => {
                        applyTextStyleAttr({ color: c });
                        setShowColorMenu(null);
                      }}
                    />
                  ))}
                </div>
              )}
            </div>

            <div className="color-popover-wrap" onClick={(e) => e.stopPropagation()}>
              <button
                className={`tool-btn ${showColorMenu === 'bg' ? 'active' : ''}`}
                disabled={!canEdit}
                onClick={() => setShowColorMenu((m) => (m === 'bg' ? null : 'bg'))}
                title="文字高亮底纹"
              >
                <Highlighter size={15} />
              </button>
              {showColorMenu === 'bg' && (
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
                        applyTextStyleAttr({ backgroundColor: c === 'transparent' ? null : c });
                        setShowColorMenu(null);
                      }}
                    />
                  ))}
                </div>
              )}
            </div>

            <button
              className={`tool-btn ${editor.isActive('code') ? 'active' : ''}`}
              disabled={!canEdit}
              onClick={() => editor.chain().focus().toggleCode().run()}
              title="行内代码（Ctrl+E）"
            >
              <Code size={16} />
            </button>
          </div>
          <div className="toolbar-divider" />

          <div className="toolbar-group">
            <button
              className="tool-btn"
              disabled={!canEdit}
              onClick={() => setParagraphAlign('left')}
              title="左对齐"
            >
              <AlignLeft size={15} />
            </button>
            <button
              className="tool-btn"
              disabled={!canEdit}
              onClick={() => setParagraphAlign('center')}
              title="居中对齐"
            >
              <AlignCenter size={15} />
            </button>
            <button
              className="tool-btn"
              disabled={!canEdit}
              onClick={() => setParagraphAlign('right')}
              title="右对齐"
            >
              <AlignRight size={15} />
            </button>
            <button
              className="tool-btn"
              disabled={!canEdit}
              onClick={() => setParagraphAlign('justify')}
              title="两端对齐"
            >
              <AlignJustify size={15} />
            </button>
          </div>
          <div className="toolbar-divider" />

          <div className="toolbar-group">
            <button
              className={`tool-btn ${editor.isActive('bulletList') ? 'active' : ''}`}
              disabled={!canEdit}
              onClick={() => editor.chain().focus().toggleBulletList().run()}
              title="无序列表（Ctrl+Shift+8）"
            >
              <List size={16} />
            </button>
            <button
              className={`tool-btn ${editor.isActive('orderedList') ? 'active' : ''}`}
              disabled={!canEdit}
              onClick={() => editor.chain().focus().toggleOrderedList().run()}
              title="有序列表（Ctrl+Shift+7）"
            >
              <ListOrdered size={16} />
            </button>
            <button
              className={`tool-btn ${editor.isActive('taskList') ? 'active' : ''}`}
              disabled={!canEdit}
              onClick={() => editor.chain().focus().toggleTaskList().run()}
              title="任务清单（Ctrl+Shift+9）"
            >
              <CheckSquare size={16} />
            </button>
            <button
              className={`tool-btn ${editor.isActive('blockquote') ? 'active' : ''}`}
              disabled={!canEdit}
              onClick={() => editor.chain().focus().toggleBlockquote().run()}
              title="引用块（Ctrl+Shift+B）"
            >
              <Quote size={16} />
            </button>
            <button
              className="tool-btn"
              disabled={!canEdit}
              onClick={() =>
                editor.chain().focus().insertTable({ rows: 3, cols: 3, withHeaderRow: true }).run()
              }
              title="插入表格"
            >
              <TableIcon size={16} />
            </button>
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
            <button
              className="tool-btn"
              disabled={!canEdit || uploadingImg}
              onClick={() => wordImgInputRef.current?.click()}
              title="插入图片（也可直接 Ctrl+V 粘贴截图）"
            >
              <ImagePlus size={16} />
            </button>
            <button
              className="tool-btn"
              disabled={!canEdit}
              onClick={() => editor.chain().focus().insertContent({ type: 'pageBreak' }).run()}
              title="插入分页符（Ctrl+Enter）"
            >
              <SeparatorHorizontal size={15} />
            </button>
            <button
              className="tool-btn"
              onClick={() => window.print()}
              title="A4 打印预览 / 另存为 PDF"
            >
              <Printer size={15} />
            </button>
            <button
              className={`tool-btn ${findOpen ? 'active' : ''}`}
              onClick={() => {
                setFindOpen((v) => !v);
                requestAnimationFrame(() => findInputRef.current?.focus());
              }}
              title="文档内查找（Ctrl+F）"
            >
              <Search size={16} />
            </button>
          </div>

          <div className="toolbar-divider" />
          <div className="toolbar-group">
            <button
              className={`slide-zoom-btn ${pageMode === 'a4' ? 'active' : ''}`}
              onClick={() => setPageMode((m) => (m === 'a4' ? 'flow' : 'a4'))}
              title="切换本地 A4 纸张版式 / 宽屏流式视图"
            >
              <Maximize2 size={11} /> {pageMode === 'a4' ? 'A4 纸张' : '宽屏流式'}
            </button>
            <button
              className="tool-btn"
              onClick={() => setZoom((z) => Math.max(0.75, Number((z - 0.1).toFixed(2))))}
              title="缩小纸张视图"
            >
              <ZoomOut size={14} />
            </button>
            <span className="slide-zoom-label">{Math.round(zoom * 100)}%</span>
            <button
              className="tool-btn"
              onClick={() => setZoom((z) => Math.min(1.5, Number((z + 0.1).toFixed(2))))}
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
            <input
              ref={docxFileInputRef}
              type="file"
              accept=".docx,.md,.txt,.html"
              style={{ display: 'none' }}
              onChange={(e) => {
                const f = e.target.files?.[0];
                if (f) void handleReplaceDocxFile(f);
                e.target.value = '';
              }}
            />
            {canEdit && (
              <button
                className="btn btn-ghost btn-sm"
                disabled={importingDocx}
                title="上传本地 .docx 高保真重新导入替换"
                onClick={() => docxFileInputRef.current?.click()}
              >
                <Upload size={14} /> {importingDocx ? '解析中...' : '重新导入'}
              </button>
            )}
            <button
              className="btn btn-primary btn-sm"
              disabled={exportingDocx}
              onClick={handleExportDocx}
              title="导出标准 Word (.docx) 文件，本地 Word/WPS 无损打开"
            >
              <Download size={14} /> {exportingDocx ? '导出中...' : '导出 Word'}
            </button>
            <button
              className="btn btn-ghost btn-sm"
              onClick={handleExportHtml}
              title="导出独立网页 HTML 文档"
            >
              <FileCode2 size={14} /> HTML
            </button>
          </div>
        </div>
      )}

      {canEdit && inTable && editor && (
        <div className="word-table-context-bar">
          <span className="word-table-bar-label">表格快捷操作：</span>
          <button
            type="button"
            className="btn btn-ghost btn-sm"
            onClick={() => editor.chain().focus().addRowAfter().run()}
          >
            + 下方插行
          </button>
          <button
            type="button"
            className="btn btn-ghost btn-sm"
            onClick={() => editor.chain().focus().addColumnAfter().run()}
          >
            + 右侧插列
          </button>
          <button
            type="button"
            className="btn btn-ghost btn-sm"
            onClick={() => editor.chain().focus().mergeOrSplit().run()}
          >
            合并/拆分单元格
          </button>
          <button
            type="button"
            className="btn btn-ghost btn-sm"
            onClick={() => editor.chain().focus().deleteRow().run()}
          >
            删行
          </button>
          <button
            type="button"
            className="btn btn-ghost btn-sm"
            onClick={() => editor.chain().focus().deleteColumn().run()}
          >
            删列
          </button>
          <button
            type="button"
            className="btn btn-ghost btn-sm danger-outline"
            onClick={() => editor.chain().focus().deleteTable().run()}
          >
            删除表格
          </button>
        </div>
      )}

      {findOpen && (
        <div className="in-doc-find-bar">
          <Search size={14} />
          <input
            ref={findInputRef}
            type="text"
            placeholder="输入关键词查找（回车跳转下一处，Esc 关闭）..."
            value={findQuery}
            onChange={(e) => setFindQuery(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                e.preventDefault();
                jumpToMatch(e.shiftKey ? matchCursor.current - 2 : matchCursor.current);
              }
            }}
          />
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
        </div>
      )}

      <div className="doc-workbench-body">
        {outlineOpen && (
          <aside className="doc-outline-sidebar">
            <div className="doc-outline-header">
              <span>文档大纲</span>
              <span className="muted-text">{wordCount.toLocaleString()} 字</span>
            </div>
            <div className="doc-outline-list">
              {outlineItems.length === 0 ? (
                <div className="doc-outline-empty">
                  添加 H1 / H2 / H3 标题后自动生成章节大纲导航
                </div>
              ) : (
                outlineItems.map((h, i) => (
                  <button
                    key={`${h.pos}-${i}`}
                    className={`doc-outline-item level-${Math.min(4, h.level)}${activeHeadingPos === h.pos ? ' active' : ''}`}
                    onClick={() => jumpToPos(h.pos)}
                    title={h.text}
                  >
                    {h.text}
                  </button>
                ))
              )}
            </div>
          </aside>
        )}

        <div className="editor-scroll-canvas">
          <div
            className={`editor-paper ${pageMode === 'a4' ? 'paper-a4' : 'paper-flow'}${zoom <= 1 ? ' zoom-fit-bound' : ''}`}
            style={
              zoom !== 1
                ? ({
                    '--doc-zoom': String(zoom),
                    ...(pageMode === 'a4'
                      ? {
                          width: `${Math.round(794 * zoom)}px`,
                          maxWidth: `${Math.round(794 * zoom)}px`,
                          padding: `${Math.round(72 * zoom)}px ${Math.round(76 * zoom)}px`,
                        }
                      : {
                          width: `min(${Math.round(1040 * zoom)}px, 100%)`,
                          maxWidth: `${Math.round(1040 * zoom)}px`,
                          padding: `${Math.round(36 * zoom)}px ${Math.round(48 * zoom)}px`,
                        }),
                  } as React.CSSProperties)
                : undefined
            }
          >
            <EditorContent editor={editor} />
          </div>
        </div>
      </div>

      {/* 划词悬浮气泡格式条（飞书/Notion 级体验） */}
      {bubbleState && editor && (
        <div
          className="word-bubble-menu"
          style={{ left: `${bubbleState.left}px`, top: `${bubbleState.top}px` }}
          onMouseDown={(e) => e.preventDefault()}
        >
          {canEdit && (
            <>
              <button
                type="button"
                className={editor.isActive('bold') ? 'active' : ''}
                title="加粗"
                onClick={() => editor.chain().focus().toggleBold().run()}
              >
                <Bold size={13} />
              </button>
              <button
                type="button"
                className={editor.isActive('italic') ? 'active' : ''}
                title="斜体"
                onClick={() => editor.chain().focus().toggleItalic().run()}
              >
                <Italic size={13} />
              </button>
              <button
                type="button"
                className={editor.isActive('underline') ? 'active' : ''}
                title="下划线"
                onClick={() => editor.chain().focus().toggleMark('underline').run()}
              >
                <UnderlineIcon size={13} />
              </button>
              <button
                type="button"
                className={editor.isActive('strike') ? 'active' : ''}
                title="删除线"
                onClick={() => editor.chain().focus().toggleStrike().run()}
              >
                <Strikethrough size={13} />
              </button>
              <span className="bubble-sep" />
              <button
                type="button"
                title="标红重点"
                onClick={() => applyTextStyleAttr({ color: '#DC2626' })}
              >
                <span className="bubble-dot" style={{ background: '#EF4444' }} />
              </button>
              <button
                type="button"
                title="黄色荧光高亮"
                onClick={() => applyTextStyleAttr({ backgroundColor: '#FEF08A' })}
              >
                <Highlighter size={13} style={{ color: '#FACC15' }} />
              </button>
              <span className="bubble-sep" />
            </>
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
              setBubbleState(null);
            }}
          >
            <MessageSquarePlus size={13} /> 评论
          </button>
        </div>
      )}

      {/* 「/」斜杠快捷块级插入菜单 */}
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
