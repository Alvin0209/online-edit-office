import { Extension, Mark, Node, mergeAttributes, type AnyExtension } from '@tiptap/core';
import StarterKit from '@tiptap/starter-kit';
import Table from '@tiptap/extension-table';
import TableCell from '@tiptap/extension-table-cell';
import TableHeader from '@tiptap/extension-table-header';
import TableRow from '@tiptap/extension-table-row';
import TaskItem from '@tiptap/extension-task-item';
import TaskList from '@tiptap/extension-task-list';
import { Plugin, PluginKey, type Transaction } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import type { Node as PmNode } from '@tiptap/pm/model';

declare module '@tiptap/core' {
  interface Commands<ReturnType> {
    paragraphLayout: {
      setTextAlign: (align: 'left' | 'center' | 'right' | 'justify') => ReturnType;
      setLineHeight: (lineHeight: string | null) => ReturnType;
      adjustIndent: (deltaPx: number) => ReturnType;
      toggleFirstLineIndent: () => ReturnType;
      setCellBackgroundColor: (color: string | null) => ReturnType;
    };
    callout: {
      insertCallout: (tone?: CalloutTone) => ReturnType;
      setCalloutTone: (tone: CalloutTone) => ReturnType;
    };
  }
}

export type CalloutTone = 'info' | 'warning' | 'success' | 'danger';

export interface DocSearchMatch {
  from: number;
  to: number;
}

export interface DocSearchPluginState {
  query: string;
  activeIndex: number;
  caseSensitive: boolean;
  matches: DocSearchMatch[];
  decorations: DecorationSet;
}

export const searchHighlightPluginKey = new PluginKey<DocSearchPluginState>('docSearchHighlight');

export function findCrossMarkMatches(
  doc: PmNode,
  query: string,
  caseSensitive = false,
): DocSearchMatch[] {
  const rawNeedle = query;
  if (!rawNeedle) return [];
  const needle = caseSensitive ? rawNeedle : rawNeedle.toLowerCase();
  const matches: DocSearchMatch[] = [];

  doc.descendants((node, pos) => {
    if (!node.isTextblock) return true;
    const chars: string[] = [];
    const posMap: number[] = [];
    node.descendants((child, childOffset) => {
      if (child.isText && child.text) {
        const basePos = pos + 1 + childOffset;
        for (let i = 0; i < child.text.length; i++) {
          chars.push(child.text[i]);
          posMap.push(basePos + i);
        }
      } else if (child.isLeaf && child.type.name === 'hardBreak') {
        chars.push('\n');
        posMap.push(pos + 1 + childOffset);
      }
      return false;
    });
    if (chars.length === 0) return false;
    const joined = chars.join('');
    const haystack = caseSensitive ? joined : joined.toLowerCase();
    let start = 0;
    while (start <= haystack.length - needle.length) {
      const idx = haystack.indexOf(needle, start);
      if (idx === -1) break;
      const from = posMap[idx];
      const to = posMap[idx + needle.length - 1] + 1;
      if (Number.isFinite(from) && Number.isFinite(to) && to > from) {
        matches.push({ from, to });
      }
      start = idx + Math.max(1, needle.length);
    }
    return false;
  });

  return matches;
}

function buildSearchDecorations(
  doc: PmNode,
  matches: DocSearchMatch[],
  activeIndex: number,
): DecorationSet {
  if (matches.length === 0) return DecorationSet.empty;
  const clampedActive = ((activeIndex % matches.length) + matches.length) % matches.length;
  const decos: Decoration[] = [];
  for (let i = 0; i < matches.length; i++) {
    const m = matches[i];
    if (m.from < 0 || m.to > doc.content.size || m.to <= m.from) continue;
    decos.push(
      Decoration.inline(m.from, m.to, {
        class: i === clampedActive ? 'doc-search-hit doc-search-hit-active' : 'doc-search-hit',
      }),
    );
  }
  return DecorationSet.create(doc, decos);
}

export function setDocSearchMeta(
  tr: Transaction,
  meta: { query: string; activeIndex: number; caseSensitive?: boolean },
): Transaction {
  return tr.setMeta(searchHighlightPluginKey, meta);
}

export const SearchHighlightExtension = Extension.create({
  name: 'searchHighlight',
  addProseMirrorPlugins() {
    return [
      new Plugin<DocSearchPluginState>({
        key: searchHighlightPluginKey,
        state: {
          init: () => ({
            query: '',
            activeIndex: 0,
            caseSensitive: false,
            matches: [],
            decorations: DecorationSet.empty,
          }),
          apply(tr, prev, _oldState, newState) {
            const meta = tr.getMeta(searchHighlightPluginKey) as
              | { query?: string; activeIndex?: number; caseSensitive?: boolean }
              | undefined;
            if (!meta && !tr.docChanged) return prev;

            const query = meta?.query !== undefined ? meta.query : prev.query;
            const caseSensitive =
              meta?.caseSensitive !== undefined ? meta.caseSensitive : prev.caseSensitive;
            const activeIndex = meta?.activeIndex !== undefined ? meta.activeIndex : prev.activeIndex;

            if (!query) {
              if (!prev.query && prev.matches.length === 0) return prev;
              return {
                query: '',
                activeIndex: 0,
                caseSensitive,
                matches: [],
                decorations: DecorationSet.empty,
              };
            }

            const queryChanged =
              query !== prev.query || caseSensitive !== prev.caseSensitive || tr.docChanged;
            const matches = queryChanged
              ? findCrossMarkMatches(newState.doc, query, caseSensitive)
              : prev.matches;
            const decorations = buildSearchDecorations(newState.doc, matches, activeIndex);
            return { query, activeIndex, caseSensitive, matches, decorations };
          },
        },
        props: {
          decorations(state) {
            return searchHighlightPluginKey.getState(state)?.decorations ?? DecorationSet.empty;
          },
        },
      }),
    ];
  },
});

function parsePxNumber(val: string | undefined | null): number | null {
  if (!val) return null;
  const n = parseFloat(val);
  return Number.isFinite(n) && n > 0 ? Math.round(n * 10) / 10 : null;
}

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
            parseHTML: (el) => {
              const h = el as HTMLElement;
              return parsePxNumber(h.getAttribute('data-indent') || h.style.paddingLeft);
            },
            renderHTML: (attrs) =>
              attrs.indent ? { 'data-indent': String(attrs.indent), style: `padding-left: ${attrs.indent}px` } : {},
          },
          firstLineIndent: {
            default: null,
            parseHTML: (el) => parsePxNumber((el as HTMLElement).style.textIndent),
            renderHTML: (attrs) =>
              attrs.firstLineIndent ? { style: `text-indent: ${attrs.firstLineIndent}px` } : {},
          },
          lineHeight: {
            default: null,
            parseHTML: (el) => (el as HTMLElement).style.lineHeight || null,
            renderHTML: (attrs) => (attrs.lineHeight ? { style: `line-height: ${attrs.lineHeight}` } : {}),
          },
          marginTop: {
            default: null,
            parseHTML: (el) => parsePxNumber((el as HTMLElement).style.marginTop),
            renderHTML: (attrs) =>
              attrs.marginTop !== null && attrs.marginTop !== undefined
                ? { style: `margin-top: ${attrs.marginTop}px` }
                : {},
          },
          marginBottom: {
            default: null,
            parseHTML: (el) => parsePxNumber((el as HTMLElement).style.marginBottom),
            renderHTML: (attrs) =>
              attrs.marginBottom !== null && attrs.marginBottom !== undefined
                ? { style: `margin-bottom: ${attrs.marginBottom}px` }
                : {},
          },
          backgroundColor: {
            default: null,
            parseHTML: (el) => (el as HTMLElement).style.backgroundColor || null,
            renderHTML: (attrs) => {
              if (!attrs.backgroundColor) return {};
              const styles = [`background-color: ${attrs.backgroundColor}`, 'border-radius: 6px'];
              if (!attrs.borderColor) {
                const leftPad = attrs.indent ? Number(attrs.indent) + 10 : 10;
                styles.push(`padding-top: 4px; padding-right: 10px; padding-bottom: 4px; padding-left: ${leftPad}px`);
              }
              return { style: styles.join('; ') };
            },
          },
          borderBottom: {
            default: null,
            parseHTML: (el) => {
              const b = (el as HTMLElement).style.borderBottom;
              return b && b !== 'none' ? b : null;
            },
            renderHTML: (attrs) =>
              attrs.borderBottom && attrs.borderBottom !== 'none'
                ? { style: `border-bottom: ${attrs.borderBottom}; padding-bottom: 4px` }
                : {},
          },
          borderColor: {
            default: null,
            parseHTML: (el) => {
              const h = el as HTMLElement;
              return h.getAttribute('data-border-color') || h.style.borderColor || null;
            },
            renderHTML: (attrs) => {
              if (!attrs.borderColor) return {};
              const leftPad = attrs.indent ? Number(attrs.indent) + 12 : 12;
              return {
                'data-border-color': attrs.borderColor,
                style: `border: 1.5px solid ${attrs.borderColor}; padding-top: 8px; padding-right: 12px; padding-bottom: 8px; padding-left: ${leftPad}px; border-radius: 8px`,
              };
            },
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
  addCommands() {
    return {
      setTextAlign:
        (align) =>
        ({ state, tr, dispatch }) => {
          const { from, to } = state.selection;
          let changed = false;
          state.doc.nodesBetween(from, to, (node, pos) => {
            if (node.type.name === 'paragraph' || node.type.name === 'heading') {
              tr.setNodeMarkup(pos, undefined, { ...node.attrs, textAlign: align });
              changed = true;
            } else if (node.type.name === 'docImage') {
              const imgAlign = align === 'justify' ? 'center' : align;
              tr.setNodeMarkup(pos, undefined, { ...node.attrs, align: imgAlign });
              changed = true;
            }
          });
          if (changed && dispatch) dispatch(tr);
          return changed;
        },
      setLineHeight:
        (lineHeight) =>
        ({ state, tr, dispatch }) => {
          const { from, to } = state.selection;
          let changed = false;
          state.doc.nodesBetween(from, to, (node, pos) => {
            if (node.type.name === 'paragraph' || node.type.name === 'heading') {
              tr.setNodeMarkup(pos, undefined, { ...node.attrs, lineHeight });
              changed = true;
            }
          });
          if (changed && dispatch) dispatch(tr);
          return changed;
        },
      adjustIndent:
        (deltaPx) =>
        ({ state, tr, dispatch }) => {
          const { from, to } = state.selection;
          let changed = false;
          state.doc.nodesBetween(from, to, (node, pos) => {
            if (node.type.name === 'paragraph' || node.type.name === 'heading') {
              const cur = Number(node.attrs.indent ?? 0);
              const next = Math.max(0, Math.min(240, (Number.isFinite(cur) ? cur : 0) + deltaPx));
              tr.setNodeMarkup(pos, undefined, { ...node.attrs, indent: next > 0 ? next : null });
              changed = true;
            }
          });
          if (changed && dispatch) dispatch(tr);
          return changed;
        },
      toggleFirstLineIndent:
        () =>
        ({ state, tr, dispatch }) => {
          const { from, to } = state.selection;
          let anyActive = false;
          state.doc.nodesBetween(from, to, (node) => {
            if ((node.type.name === 'paragraph' || node.type.name === 'heading') && Number(node.attrs.firstLineIndent) > 0) {
              anyActive = true;
            }
          });
          const nextVal = anyActive ? null : 30;
          let changed = false;
          state.doc.nodesBetween(from, to, (node, pos) => {
            if (node.type.name === 'paragraph' || node.type.name === 'heading') {
              tr.setNodeMarkup(pos, undefined, { ...node.attrs, firstLineIndent: nextVal });
              changed = true;
            }
          });
          if (changed && dispatch) dispatch(tr);
          return changed;
        },
      setCellBackgroundColor:
        (color) =>
        ({ commands }) => {
          return commands.setCellAttribute('backgroundColor', color);
        },
    };
  },
});

function parseCellBorderHtml(el: HTMLElement, side: 'Top' | 'Right' | 'Bottom' | 'Left'): string | null {
  const dataKey = `data-border-${side.toLowerCase()}`;
  const explicit = el.getAttribute(dataKey);
  if (explicit) return explicit;
  const val = el.style[`border${side}` as 'borderTop' | 'borderRight' | 'borderBottom' | 'borderLeft'];
  return val || null;
}

const tableCellExtraAttrs = {
  backgroundColor: {
    default: null,
    parseHTML: (el: HTMLElement) => el.style.backgroundColor || null,
    renderHTML: (attrs: Record<string, any>) =>
      attrs.backgroundColor ? { style: `background-color: ${attrs.backgroundColor}` } : {},
  },
  verticalAlign: {
    default: null,
    parseHTML: (el: HTMLElement) => el.style.verticalAlign || null,
    renderHTML: (attrs: Record<string, any>) =>
      attrs.verticalAlign ? { style: `vertical-align: ${attrs.verticalAlign}` } : {},
  },
  borderTop: {
    default: null,
    parseHTML: (el: HTMLElement) => parseCellBorderHtml(el, 'Top'),
    renderHTML: (attrs: Record<string, any>) =>
      attrs.borderTop
        ? { 'data-border-top': attrs.borderTop, style: `border-top: ${attrs.borderTop}` }
        : {},
  },
  borderRight: {
    default: null,
    parseHTML: (el: HTMLElement) => parseCellBorderHtml(el, 'Right'),
    renderHTML: (attrs: Record<string, any>) =>
      attrs.borderRight
        ? { 'data-border-right': attrs.borderRight, style: `border-right: ${attrs.borderRight}` }
        : {},
  },
  borderBottom: {
    default: null,
    parseHTML: (el: HTMLElement) => parseCellBorderHtml(el, 'Bottom'),
    renderHTML: (attrs: Record<string, any>) =>
      attrs.borderBottom
        ? { 'data-border-bottom': attrs.borderBottom, style: `border-bottom: ${attrs.borderBottom}` }
        : {},
  },
  borderLeft: {
    default: null,
    parseHTML: (el: HTMLElement) => parseCellBorderHtml(el, 'Left'),
    renderHTML: (attrs: Record<string, any>) =>
      attrs.borderLeft
        ? { 'data-border-left': attrs.borderLeft, style: `border-left: ${attrs.borderLeft}` }
        : {},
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
  selectable: true,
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
    return [
      {
        tag: 'figure.doc-image-figure',
        getAttrs: (el) => {
          const fig = el as HTMLElement;
          const img = fig.querySelector('img');
          if (!img) return false;
          const src = img.getAttribute('src');
          if (!src) return false;
          const justify = fig.style.justifyContent;
          const align =
            fig.getAttribute('data-align') ||
            (justify === 'center' ? 'center' : justify === 'flex-end' ? 'right' : 'left');
          const w = parsePxNumber(img.getAttribute('data-width') || img.style.width || img.getAttribute('width'));
          const h = parsePxNumber(img.getAttribute('data-height') || img.style.maxHeight || img.getAttribute('height'));
          return {
            src,
            alt: img.getAttribute('alt') || '',
            width: w,
            height: h,
            align,
          };
        },
      },
      {
        tag: 'img[src]',
        getAttrs: (el) => {
          const img = el as HTMLElement;
          const src = img.getAttribute('src');
          if (!src) return false;
          return {
            src,
            alt: img.getAttribute('alt') || '',
            width: parsePxNumber(img.style.width || img.getAttribute('width')),
            height: parsePxNumber(img.style.height || img.getAttribute('height')),
            align: 'left',
          };
        },
      },
    ];
  },
  renderHTML({ HTMLAttributes }) {
    const align = HTMLAttributes.align || 'left';
    const justify = align === 'center' ? 'center' : align === 'right' ? 'flex-end' : 'flex-start';
    const w = Number(HTMLAttributes.width);
    const h = Number(HTMLAttributes.height);
    const imgStyle: string[] = ['max-width: 100%', 'height: auto', 'border-radius: 6px'];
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
      {
        class: 'doc-image-figure',
        'data-align': align,
        style: `display: flex; justify-content: ${justify}; margin: 12px 0;`,
      },
      [
        'img',
        {
          src: HTMLAttributes.src,
          alt: HTMLAttributes.alt || '',
          ...(Number.isFinite(w) && w > 0 ? { 'data-width': String(Math.round(w)) } : {}),
          ...(Number.isFinite(h) && h > 0 ? { 'data-height': String(Math.round(h)) } : {}),
          style: imgStyle.join('; '),
        },
      ],
    ];
  },
});

export const CalloutNode = Node.create({
  name: 'callout',
  group: 'block',
  content: 'block+',
  defining: true,
  addAttributes() {
    return {
      tone: {
        default: 'info',
        parseHTML: (el) => (el as HTMLElement).getAttribute('data-callout-tone') || 'info',
        renderHTML: (attrs) => ({ 'data-callout-tone': attrs.tone || 'info' }),
      },
    };
  },
  parseHTML() {
    return [{ tag: 'div[data-callout-tone]' }];
  },
  renderHTML({ HTMLAttributes }) {
    const tone = (HTMLAttributes['data-callout-tone'] as string) || 'info';
    return [
      'div',
      mergeAttributes(HTMLAttributes, {
        class: `doc-callout doc-callout-${tone}`,
        'data-callout-tone': tone,
      }),
      0,
    ];
  },
  addCommands() {
    return {
      insertCallout:
        (tone: CalloutTone = 'info') =>
        ({ commands }) => {
          return commands.insertContent({
            type: 'callout',
            attrs: { tone },
            content: [{ type: 'paragraph' }],
          });
        },
      setCalloutTone:
        (tone: CalloutTone) =>
        ({ commands }) => {
          return commands.updateAttributes('callout', { tone });
        },
    };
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
 * callouts, task lists, search decorations, and page breaks render identically everywhere).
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
    CalloutNode,
    PageBreakNode,
    SearchHighlightExtension,
    Table.configure({ resizable: true }),
    TableRow,
    StyledTableHeader,
    StyledTableCell,
    TaskList,
    TaskItem.configure({ nested: true }),
    ...extra,
  ];
}
