import { useEffect, useMemo, useRef, useState } from 'react';
import { Extension, Mark, mergeAttributes } from '@tiptap/core';
import { EditorContent, useEditor } from '@tiptap/react';
import StarterKit from '@tiptap/starter-kit';
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  Bold,
  Italic,
  List,
  Minus,
  Plus,
  Strikethrough,
  Underline,
} from 'lucide-react';
import {
  type SlideElementData,
  type SlideParagraph,
  type SlideRichDocJson,
  areSlideParagraphsEqual,
  composeMetricSlideFontFamily,
  slideElementToTipTapDoc,
  tipTapDocToSlideParagraphs,
} from '@online-office/shared-schema';

const QUICK_COLORS = ['#0F172A', '#FFFFFF', '#2563EB', '#DC2626', '#059669', '#D97706'];

const SlideUnderlineMark = Mark.create({
  name: 'underline',
  parseHTML() {
    return [{ tag: 'u' }];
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

const SlideRunStyleMark = Mark.create({
  name: 'slideRunStyle',
  addAttributes() {
    return {
      color: { default: null },
      fontSize: { default: null },
      fontFamily: { default: null },
      letterSpacing: { default: null },
      textTransform: { default: null },
      smallCaps: { default: null },
      verticalAlign: { default: null },
      href: { default: null },
      slideJumpIndex: { default: null },
    };
  },
  parseHTML() {
    return [{ tag: 'span[data-slide-run]' }];
  },
  renderHTML({ HTMLAttributes }) {
    const styles: string[] = [];
    if (HTMLAttributes.color) styles.push(`color: ${HTMLAttributes.color}`);
    if (HTMLAttributes.fontSize !== null && HTMLAttributes.fontSize !== undefined) {
      styles.push(`font-size: ${HTMLAttributes.fontSize}px`);
    }
    if (HTMLAttributes.fontFamily) {
      const ff = composeMetricSlideFontFamily(String(HTMLAttributes.fontFamily));
      if (ff) styles.push(`font-family: ${ff}`);
    }
    if (HTMLAttributes.letterSpacing !== null && HTMLAttributes.letterSpacing !== undefined) {
      styles.push(`letter-spacing: ${HTMLAttributes.letterSpacing}px`);
    }
    if (HTMLAttributes.textTransform) styles.push(`text-transform: ${HTMLAttributes.textTransform}`);
    if (HTMLAttributes.smallCaps) styles.push('font-variant: small-caps');
    if (HTMLAttributes.verticalAlign) styles.push(`vertical-align: ${HTMLAttributes.verticalAlign}`);
    return [
      'span',
      {
        'data-slide-run': '1',
        ...(styles.length > 0 ? { style: styles.join('; ') } : {}),
      },
      0,
    ];
  },
});

const SlideParagraphAttrsExt = Extension.create({
  name: 'slideParagraphAttrs',
  addGlobalAttributes() {
    return [
      {
        types: ['paragraph'],
        attributes: {
          align: { default: null, rendered: false },
          bullet: { default: null, rendered: false },
          bulletColor: { default: null, rendered: false },
          bulletFontFamily: { default: null, rendered: false },
          bulletFontSize: { default: null, rendered: false },
          emptyFontSize: { default: null, rendered: false },
          level: { default: null, rendered: false },
          spaceBefore: { default: null, rendered: false },
          spaceAfter: { default: null, rendered: false },
          lineHeight: { default: null, rendered: false },
          lineHeightPx: { default: null, rendered: false },
          marginLeft: { default: null, rendered: false },
          indent: { default: null, rendered: false },
        },
      },
    ];
  },
});

function buildParagraphStyleAttr(attrs: Record<string, unknown>): Record<string, string> {
  const styles: string[] = [];
  if (attrs.align) styles.push(`text-align: ${attrs.align}`);
  if (attrs.marginLeft !== null && attrs.marginLeft !== undefined) {
    styles.push(`padding-left: ${attrs.marginLeft}px`);
  } else if (typeof attrs.level === 'number' && attrs.level > 0) {
    styles.push(`padding-left: ${attrs.level * 16}px`);
  }
  if (typeof attrs.indent === 'number' && attrs.indent !== 0) {
    styles.push(`text-indent: ${attrs.indent}px`);
  }
  if (typeof attrs.spaceBefore === 'number' && attrs.spaceBefore > 0) {
    styles.push(`margin-top: ${attrs.spaceBefore}px`);
  }
  if (typeof attrs.spaceAfter === 'number' && attrs.spaceAfter > 0) {
    styles.push(`margin-bottom: ${attrs.spaceAfter}px`);
  }
  if (typeof attrs.lineHeightPx === 'number' && attrs.lineHeightPx > 0) {
    styles.push(`line-height: ${attrs.lineHeightPx}px`);
  } else if (typeof attrs.lineHeight === 'number' && attrs.lineHeight > 0) {
    styles.push(`line-height: ${attrs.lineHeight}`);
  } else {
    styles.push('line-height: 1.15');
  }
  const out: Record<string, string> = { class: 'slide-rich-para' };
  if (styles.length > 0) out.style = styles.join('; ');
  if (typeof attrs.bullet === 'string' && attrs.bullet) {
    out['data-bullet'] = `${attrs.bullet} `;
  }
  return out;
}

const SlideParagraphExt = Extension.create({
  name: 'slideParagraphRender',
  addGlobalAttributes() {
    return [
      {
        types: ['paragraph'],
        attributes: {
          _slideRender: {
            default: null,
            renderHTML: (attrs) => buildParagraphStyleAttr(attrs),
          },
        },
      },
    ];
  },
});

interface SlideRichTextEditorProps {
  el: SlideElementData;
  scale: number;
  onRichChange: (content: string, paragraphs: SlideParagraph[]) => void;
  onEndEdit: () => void;
}

function expandNewlinesToHardBreaks(doc: SlideRichDocJson): Record<string, unknown> {
  return {
    type: 'doc',
    content: (doc.content ?? []).map((para) => {
      if (!para.content || para.content.length === 0) return para;
      const expanded: Array<Record<string, unknown>> = [];
      for (const node of para.content) {
        if (node.type !== 'text' || !node.text.includes('\n')) {
          expanded.push(node as unknown as Record<string, unknown>);
          continue;
        }
        const parts = node.text.split('\n');
        parts.forEach((part, idx) => {
          if (part.length > 0) {
            expanded.push({
              type: 'text',
              text: part,
              ...(node.marks ? { marks: node.marks } : {}),
            });
          }
          if (idx < parts.length - 1) {
            expanded.push({ type: 'hardBreak' });
          }
        });
      }
      return {
        ...para,
        content: expanded.length > 0 ? expanded : undefined,
      };
    }),
  };
}

function normalizeHardBreaksToNewlines(raw: Record<string, unknown>): SlideRichDocJson {
  const rawContent = Array.isArray(raw?.content) ? (raw.content as Array<Record<string, unknown>>) : [];
  return {
    type: 'doc',
    content: rawContent.map((para) => {
      const inline = Array.isArray(para?.content) ? (para.content as Array<Record<string, unknown>>) : [];
      const mapped = inline.flatMap((child) => {
        if (child?.type === 'hardBreak') {
          return [{ type: 'text' as const, text: '\n' }];
        }
        return [child];
      });
      return {
        ...(para as unknown as SlideRichDocJson['content'][number]),
        ...(mapped.length > 0
          ? { content: mapped as unknown as SlideRichDocJson['content'][number]['content'] }
          : {}),
      };
    }),
  };
}

export function SlideRichTextEditor({
  el,
  scale,
  onRichChange,
  onEndEdit,
}: SlideRichTextEditorProps) {
  const shellRef = useRef<HTMLDivElement | null>(null);
  const [, setToolbarTick] = useState(0);
  const initialRichDoc = useMemo(() => slideElementToTipTapDoc(el), [el.id]);
  const initialEditorDoc = useMemo(() => expandNewlinesToHardBreaks(initialRichDoc), [initialRichDoc]);
  const initialParagraphsRef = useRef<SlideParagraph[]>(
    tipTapDocToSlideParagraphs(initialRichDoc, el).paragraphs,
  );
  const initialContentRef = useRef<string>(el.content);
  const dirtyRef = useRef(false);
  const onRichChangeRef = useRef(onRichChange);
  const onEndEditRef = useRef(onEndEdit);
  onRichChangeRef.current = onRichChange;
  onEndEditRef.current = onEndEdit;

  const editor = useEditor({
    extensions: [
      StarterKit.configure({
        heading: false,
        blockquote: false,
        codeBlock: false,
        horizontalRule: false,
        bulletList: false,
        orderedList: false,
        listItem: false,
        code: false,
        hardBreak: {},
      }),
      SlideUnderlineMark,
      SlideRunStyleMark,
      SlideParagraphAttrsExt,
      SlideParagraphExt,
    ],
    content: initialEditorDoc,
    autofocus: 'end',
    onSelectionUpdate: () => {
      setToolbarTick((n) => n + 1);
    },
    onUpdate: ({ editor: ed }) => {
      setToolbarTick((n) => n + 1);
      const json = normalizeHardBreaksToNewlines(ed.getJSON() as Record<string, unknown>);
      const converted = tipTapDocToSlideParagraphs(json, el);
      const changed =
        converted.content !== initialContentRef.current ||
        !areSlideParagraphsEqual(converted.paragraphs, initialParagraphsRef.current);
      if (!changed && !dirtyRef.current) return;
      dirtyRef.current = true;
      onRichChangeRef.current(converted.content, converted.paragraphs);
    },
  });

  useEffect(() => {
    if (!editor) return;
    const dom = editor.view.dom;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        onEndEditRef.current();
      }
    };
    dom.addEventListener('keydown', onKeyDown);
    return () => dom.removeEventListener('keydown', onKeyDown);
  }, [editor]);

  const applySelectionStyle = (patch: Record<string, unknown>) => {
    if (!editor) return;
    const currentAttrs = editor.getAttributes('slideRunStyle') as Record<string, unknown>;
    const merged: Record<string, unknown> = { ...currentAttrs, ...patch };
    if (editor.state.selection.empty) {
      // Apply to whole element when no specific substring is highlighted
      editor.chain().focus().selectAll().setMark('slideRunStyle', merged).run();
    } else {
      editor.chain().focus().setMark('slideRunStyle', merged).run();
    }
  };

  const adjustSelectionFontSize = (delta: number) => {
    if (!editor) return;
    const currentAttrs = editor.getAttributes('slideRunStyle') as { fontSize?: number };
    const baseSize =
      typeof currentAttrs.fontSize === 'number' && Number.isFinite(currentAttrs.fontSize)
        ? currentAttrs.fontSize
        : (el.fontSize ?? 16);
    const nextSize = Math.max(8, Math.min(96, Math.round(baseSize + delta)));
    applySelectionStyle({ fontSize: nextSize });
  };

  const toggleParagraphBullet = () => {
    if (!editor) return;
    const cur = editor.getAttributes('paragraph') as { bullet?: string | null };
    const nextBullet = cur.bullet ? null : '•';
    editor.chain().focus().updateAttributes('paragraph', { bullet: nextBullet }).run();
  };

  const setParagraphAlign = (align: 'left' | 'center' | 'right') => {
    if (!editor) return;
    editor.chain().focus().updateAttributes('paragraph', { align }).run();
  };

  // Counter-scale the floating mini toolbar so buttons stay crisp at any zoom scale
  const invScale = Math.max(0.65, Math.min(2, 1 / Math.max(0.35, scale)));
  const placeBelow = el.y < 56;
  const alignRight = el.x > 580;
  const paraAttrs = (editor?.getAttributes('paragraph') ?? {}) as {
    align?: string | null;
    bullet?: string | null;
  };

  return (
    <div
      ref={shellRef}
      className="slide-rich-editor-shell"
      style={{
        color: el.textColor ?? '#0F172A',
        fontSize: `${el.fontSize ?? 16}px`,
        fontWeight: el.bold ? 700 : 400,
        fontStyle: el.italic ? 'italic' : 'normal',
        textAlign: el.align ?? 'left',
        fontFamily: composeMetricSlideFontFamily(el.fontFamily),
        textShadow: el.textShadow,
        writingMode: el.textOrientation === 'horizontal' ? undefined : el.textOrientation,
        textOrientation: el.textOrientation === 'horizontal' ? undefined : 'mixed',
      }}
      onClick={(e) => e.stopPropagation()}
      onPointerDown={(e) => e.stopPropagation()}
      onBlur={(e) => {
        const next = e.relatedTarget as Node | null;
        if (next && shellRef.current?.contains(next)) return;
        onEndEdit();
      }}
    >
      {editor && (
        <div
          className={`slide-rich-minibar ${placeBelow ? 'minibar-below' : ''} ${alignRight ? 'minibar-right' : ''}`}
          role="toolbar"
          aria-label="富文本格式工具条"
          style={{
            transform: `scale(${invScale})`,
            transformOrigin: `${placeBelow ? 'top' : 'bottom'} ${alignRight ? 'right' : 'left'}`,
          }}
          onMouseDown={(e) => e.preventDefault()}
        >
          <button
            type="button"
            className={`slide-minibar-btn ${editor.isActive('bold') ? 'active' : ''}`}
            title="加粗（Ctrl+B）"
            onClick={() => editor.chain().focus().toggleBold().run()}
          >
            <Bold size={12} />
          </button>
          <button
            type="button"
            className={`slide-minibar-btn ${editor.isActive('italic') ? 'active' : ''}`}
            title="斜体（Ctrl+I）"
            onClick={() => editor.chain().focus().toggleItalic().run()}
          >
            <Italic size={12} />
          </button>
          <button
            type="button"
            className={`slide-minibar-btn ${editor.isActive('underline') ? 'active' : ''}`}
            title="下划线（Ctrl+U）"
            onClick={() => editor.chain().focus().toggleMark('underline').run()}
          >
            <Underline size={12} />
          </button>
          <button
            type="button"
            className={`slide-minibar-btn ${editor.isActive('strike') ? 'active' : ''}`}
            title="删除线"
            onClick={() => editor.chain().focus().toggleStrike().run()}
          >
            <Strikethrough size={12} />
          </button>
          <span className="slide-minibar-sep" />
          <button
            type="button"
            className="slide-minibar-btn"
            title="缩小所选字号"
            onClick={() => adjustSelectionFontSize(-2)}
          >
            <Minus size={12} />
          </button>
          <button
            type="button"
            className="slide-minibar-btn"
            title="增大所选字号"
            onClick={() => adjustSelectionFontSize(2)}
          >
            <Plus size={12} />
          </button>
          <span className="slide-minibar-sep" />
          <button
            type="button"
            className={`slide-minibar-btn ${paraAttrs.bullet ? 'active' : ''}`}
            title="切换项目符号"
            onClick={toggleParagraphBullet}
          >
            <List size={12} />
          </button>
          <button
            type="button"
            className={`slide-minibar-btn ${paraAttrs.align === 'left' ? 'active' : ''}`}
            title="段落左对齐"
            onClick={() => setParagraphAlign('left')}
          >
            <AlignLeft size={12} />
          </button>
          <button
            type="button"
            className={`slide-minibar-btn ${paraAttrs.align === 'center' ? 'active' : ''}`}
            title="段落居中"
            onClick={() => setParagraphAlign('center')}
          >
            <AlignCenter size={12} />
          </button>
          <button
            type="button"
            className={`slide-minibar-btn ${paraAttrs.align === 'right' ? 'active' : ''}`}
            title="段落右对齐"
            onClick={() => setParagraphAlign('right')}
          >
            <AlignRight size={12} />
          </button>
          <span className="slide-minibar-sep" />
          {QUICK_COLORS.map((hex) => (
            <button
              key={hex}
              type="button"
              className="slide-minibar-swatch"
              style={{ backgroundColor: hex }}
              title={`文字颜色 ${hex}`}
              onClick={() => applySelectionStyle({ color: hex })}
            />
          ))}
        </div>
      )}
      <EditorContent editor={editor} className="slide-rich-editor-content" />
    </div>
  );
}
