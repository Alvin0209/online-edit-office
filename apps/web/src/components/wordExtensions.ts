import { Extension, Mark, Node, mergeAttributes, type AnyExtension } from '@tiptap/core';
import StarterKit from '@tiptap/starter-kit';
import Table from '@tiptap/extension-table';
import TableCell from '@tiptap/extension-table-cell';
import TableHeader from '@tiptap/extension-table-header';
import TableRow from '@tiptap/extension-table-row';
import TaskItem from '@tiptap/extension-task-item';
import TaskList from '@tiptap/extension-task-list';

export const UnderlineMark = Mark.create({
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

export const SuperscriptMark = Mark.create({
  name: 'superscript',
  parseHTML() {
    return [{ tag: 'sup' }];
  },
  renderHTML({ HTMLAttributes }) {
    return ['sup', mergeAttributes(HTMLAttributes), 0];
  },
});

export const SubscriptMark = Mark.create({
  name: 'subscript',
  parseHTML() {
    return [{ tag: 'sub' }];
  },
  renderHTML({ HTMLAttributes }) {
    return ['sub', mergeAttributes(HTMLAttributes), 0];
  },
});

export const LinkMark = Mark.create({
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
    const rawHref = typeof HTMLAttributes.href === 'string' ? HTMLAttributes.href.trim() : '';
    const safeHref = /^(https?:|mailto:|tel:|#)/i.test(rawHref) ? rawHref : '#';
    return [
      'a',
      mergeAttributes(
        {
          target: '_blank',
          rel: 'noopener noreferrer',
          class: 'doc-inline-link',
        },
        { ...HTMLAttributes, href: safeHref },
      ),
      0,
    ];
  },
});

export const TextStyleMark = Mark.create({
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

export const ParagraphLayoutExt = Extension.create({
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
          backgroundColor: {
            default: null,
            parseHTML: (el) => (el as HTMLElement).style.backgroundColor || null,
            renderHTML: (attrs) =>
              attrs.backgroundColor
                ? { style: `background-color: ${attrs.backgroundColor}; padding: 4px 8px; border-radius: 4px` }
                : {},
          },
          borderBottom: {
            default: null,
            renderHTML: (attrs) =>
              attrs.borderBottom && attrs.borderBottom !== 'none'
                ? { style: `border-bottom: ${attrs.borderBottom}; padding-bottom: 4px` }
                : {},
          },
          borderColor: {
            default: null,
            renderHTML: (attrs) =>
              attrs.borderColor
                ? { style: `border: 1.5px solid ${attrs.borderColor}; padding: 8px 12px; border-radius: 8px` }
                : {},
          },
        },
      },
      {
        types: ['orderedList'],
        attributes: {
          listStyleType: {
            default: null,
            parseHTML: (el) => (el as HTMLElement).style.listStyleType || null,
            renderHTML: (attrs) =>
              attrs.listStyleType ? { style: `list-style-type: ${attrs.listStyleType}` } : {},
          },
        },
      },
    ];
  },
});

const tableCellExtraAttrs = {
  backgroundColor: {
    default: null,
    parseHTML: (el: HTMLElement) => el.style.backgroundColor || null,
    renderHTML: (attrs: Record<string, any>) =>
      attrs.backgroundColor ? { style: `background-color: ${attrs.backgroundColor}` } : {},
  },
  borderTop: {
    default: null,
    renderHTML: (attrs: Record<string, any>) =>
      attrs.borderTop ? { style: `border-top: ${attrs.borderTop}` } : {},
  },
  borderRight: {
    default: null,
    renderHTML: (attrs: Record<string, any>) =>
      attrs.borderRight ? { style: `border-right: ${attrs.borderRight}` } : {},
  },
  borderBottom: {
    default: null,
    renderHTML: (attrs: Record<string, any>) =>
      attrs.borderBottom ? { style: `border-bottom: ${attrs.borderBottom}` } : {},
  },
  borderLeft: {
    default: null,
    renderHTML: (attrs: Record<string, any>) =>
      attrs.borderLeft ? { style: `border-left: ${attrs.borderLeft}` } : {},
  },
};

export const StyledTableCell = TableCell.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      ...tableCellExtraAttrs,
    };
  },
});

export const StyledTableHeader = TableHeader.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      ...tableCellExtraAttrs,
    };
  },
});

export const DocImageNode = Node.create({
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

export const PageBreakNode = Node.create({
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

/**
 * Canonical TipTap schema shared by both the live collaborative Word editor
 * and the read-only Snapshot Preview Modal (guarantees images, tables, colors,
 * task lists, and page breaks render identically everywhere).
 */
export function createWordBaseExtensions(extra: AnyExtension[] = []): AnyExtension[] {
  return [
    StarterKit.configure({ history: false }),
    UnderlineMark,
    SuperscriptMark,
    SubscriptMark,
    LinkMark,
    TextStyleMark,
    ParagraphLayoutExt,
    DocImageNode,
    PageBreakNode,
    Table.configure({ resizable: true }),
    TableRow,
    StyledTableHeader,
    StyledTableCell,
    TaskList,
    TaskItem.configure({ nested: true }),
    ...extra,
  ];
}
