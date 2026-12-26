import type { SlideElementData, SlideParagraph, SlideTextRun } from './types.js';

export interface SlideRichMarkJson {
  type: string;
  attrs?: Record<string, unknown>;
}

export interface SlideRichTextNodeJson {
  type: 'text';
  text: string;
  marks?: SlideRichMarkJson[];
}

export interface SlideRichParagraphNodeJson {
  type: 'paragraph';
  attrs?: {
    align?: SlideParagraph['align'] | null;
    bullet?: string | null;
    bulletColor?: string | null;
    bulletFontFamily?: string | null;
    bulletFontSize?: number | null;
    emptyFontSize?: number | null;
    level?: number | null;
    spaceBefore?: number | null;
    spaceAfter?: number | null;
    lineHeight?: number | null;
    lineHeightPx?: number | null;
    marginLeft?: number | null;
    indent?: number | null;
  };
  content?: SlideRichTextNodeJson[];
}

export interface SlideRichDocJson {
  type: 'doc';
  content: SlideRichParagraphNodeJson[];
}

function buildRunMarks(run: SlideTextRun): SlideRichMarkJson[] | undefined {
  const marks: SlideRichMarkJson[] = [];
  if (run.bold) marks.push({ type: 'bold' });
  if (run.italic) marks.push({ type: 'italic' });
  if (run.underline) marks.push({ type: 'underline' });
  if (run.strike) marks.push({ type: 'strike' });

  const styleAttrs: Record<string, unknown> = {};
  if (run.color) styleAttrs.color = run.color;
  if (run.fontSize !== undefined) styleAttrs.fontSize = run.fontSize;
  if (run.fontFamily) styleAttrs.fontFamily = run.fontFamily;
  if (run.letterSpacing !== undefined) styleAttrs.letterSpacing = run.letterSpacing;
  if (run.textTransform) styleAttrs.textTransform = run.textTransform;
  if (run.smallCaps) styleAttrs.smallCaps = true;
  if (run.verticalAlign) styleAttrs.verticalAlign = run.verticalAlign;
  if (run.href) styleAttrs.href = run.href;
  if (run.slideJumpIndex !== undefined) styleAttrs.slideJumpIndex = run.slideJumpIndex;

  if (Object.keys(styleAttrs).length > 0) {
    marks.push({ type: 'slideRunStyle', attrs: styleAttrs });
  }
  return marks.length > 0 ? marks : undefined;
}

/**
 * Losslessly converts a SlideElementData's rich paragraphs (or plain text fallback)
 * into a TipTap/ProseMirror JSON document for in-place rich-text editing.
 */
export function slideElementToTipTapDoc(el: SlideElementData): SlideRichDocJson {
  const sourceParagraphs: SlideParagraph[] =
    el.paragraphs && el.paragraphs.length > 0
      ? el.paragraphs
      : (el.content || '').split('\n').map((line) => ({
          align: el.align ?? 'left',
          runs: line
            ? [
                {
                  text: line,
                  color: el.textColor,
                  fontSize: el.fontSize,
                  fontFamily: el.fontFamily,
                  bold: el.bold,
                  italic: el.italic,
                },
              ]
            : [],
        }));

  const content: SlideRichParagraphNodeJson[] = sourceParagraphs.map((p) => {
    const textNodes: SlideRichTextNodeJson[] = [];
    for (const run of p.runs) {
      if (!run.text) continue;
      const marks = buildRunMarks(run);
      textNodes.push({
        type: 'text',
        text: run.text,
        ...(marks ? { marks } : {}),
      });
    }
    const attrs: NonNullable<SlideRichParagraphNodeJson['attrs']> = {};
    if (p.align) attrs.align = p.align;
    if (p.bullet) attrs.bullet = p.bullet;
    if (p.bulletColor) attrs.bulletColor = p.bulletColor;
    if (p.bulletFontFamily) attrs.bulletFontFamily = p.bulletFontFamily;
    if (p.bulletFontSize !== undefined) attrs.bulletFontSize = p.bulletFontSize;
    if (p.emptyFontSize !== undefined) attrs.emptyFontSize = p.emptyFontSize;
    if (p.level !== undefined) attrs.level = p.level;
    if (p.spaceBefore !== undefined) attrs.spaceBefore = p.spaceBefore;
    if (p.spaceAfter !== undefined) attrs.spaceAfter = p.spaceAfter;
    if (p.lineHeight !== undefined) attrs.lineHeight = p.lineHeight;
    if (p.lineHeightPx !== undefined) attrs.lineHeightPx = p.lineHeightPx;
    if (p.marginLeft !== undefined) attrs.marginLeft = p.marginLeft;
    if (p.indent !== undefined) attrs.indent = p.indent;

    return {
      type: 'paragraph',
      ...(Object.keys(attrs).length > 0 ? { attrs } : {}),
      ...(textNodes.length > 0 ? { content: textNodes } : {}),
    };
  });

  return {
    type: 'doc',
    content: content.length > 0 ? content : [{ type: 'paragraph' }],
  };
}

function sameRunStyle(a: SlideTextRun, b: SlideTextRun): boolean {
  return (
    Boolean(a.bold) === Boolean(b.bold) &&
    Boolean(a.italic) === Boolean(b.italic) &&
    Boolean(a.underline) === Boolean(b.underline) &&
    Boolean(a.strike) === Boolean(b.strike) &&
    (a.color ?? undefined) === (b.color ?? undefined) &&
    a.fontSize === b.fontSize &&
    (a.fontFamily ?? undefined) === (b.fontFamily ?? undefined) &&
    a.letterSpacing === b.letterSpacing &&
    a.textTransform === b.textTransform &&
    Boolean(a.smallCaps) === Boolean(b.smallCaps) &&
    a.verticalAlign === b.verticalAlign &&
    (a.href ?? undefined) === (b.href ?? undefined) &&
    a.slideJumpIndex === b.slideJumpIndex
  );
}

function cleanOptionalNumber(val: unknown): number | undefined {
  if (typeof val === 'number' && Number.isFinite(val)) return val;
  if (typeof val === 'string' && val.trim() !== '') {
    const n = Number(val);
    if (Number.isFinite(n)) return n;
  }
  return undefined;
}

/**
 * Losslessly converts an edited TipTap JSON document back into SlideParagraph[] + plain content,
 * merging adjacent runs with identical styling and preserving paragraph bullets/spacing/alignment.
 */
export function tipTapDocToSlideParagraphs(
  doc: SlideRichDocJson,
  fallbackEl?: Pick<SlideElementData, 'textColor' | 'fontSize' | 'fontFamily' | 'bold' | 'italic' | 'align'>,
): { content: string; paragraphs: SlideParagraph[] } {
  const nodes = Array.isArray(doc?.content) ? doc.content : [];
  const paragraphs: SlideParagraph[] = [];
  const plainLines: string[] = [];

  for (const node of nodes) {
    if (!node || node.type !== 'paragraph') continue;
    const attrs = node.attrs ?? {};
    const runs: SlideTextRun[] = [];
    const inlineNodes = Array.isArray(node.content) ? node.content : [];

    for (const child of inlineNodes) {
      if (!child || child.type !== 'text' || typeof child.text !== 'string' || child.text.length === 0) {
        continue;
      }
      const run: SlideTextRun = { text: child.text };
      for (const mark of child.marks ?? []) {
        if (mark.type === 'bold') run.bold = true;
        else if (mark.type === 'italic') run.italic = true;
        else if (mark.type === 'underline') run.underline = true;
        else if (mark.type === 'strike') run.strike = true;
        else if (mark.type === 'slideRunStyle' && mark.attrs) {
          if (typeof mark.attrs.color === 'string' && mark.attrs.color) run.color = mark.attrs.color;
          const fs = cleanOptionalNumber(mark.attrs.fontSize);
          if (fs !== undefined) run.fontSize = fs;
          if (typeof mark.attrs.fontFamily === 'string' && mark.attrs.fontFamily) {
            run.fontFamily = mark.attrs.fontFamily;
          }
          const ls = cleanOptionalNumber(mark.attrs.letterSpacing);
          if (ls !== undefined) run.letterSpacing = ls;
          if (mark.attrs.textTransform === 'uppercase') run.textTransform = 'uppercase';
          if (mark.attrs.smallCaps) run.smallCaps = true;
          if (mark.attrs.verticalAlign === 'super' || mark.attrs.verticalAlign === 'sub') {
            run.verticalAlign = mark.attrs.verticalAlign;
          }
          if (typeof mark.attrs.href === 'string' && mark.attrs.href) run.href = mark.attrs.href;
          const jump = cleanOptionalNumber(mark.attrs.slideJumpIndex);
          if (jump !== undefined) run.slideJumpIndex = jump;
        }
      }

      const prev = runs[runs.length - 1];
      if (prev && sameRunStyle(prev, run)) {
        prev.text += run.text;
      } else {
        runs.push(run);
      }
    }

    const para: SlideParagraph = {
      runs,
      ...(attrs.align ? { align: attrs.align } : fallbackEl?.align ? { align: fallbackEl.align } : {}),
      ...(attrs.bullet ? { bullet: attrs.bullet } : {}),
      ...(attrs.bulletColor ? { bulletColor: attrs.bulletColor } : {}),
      ...(attrs.bulletFontFamily ? { bulletFontFamily: attrs.bulletFontFamily } : {}),
      ...(cleanOptionalNumber(attrs.bulletFontSize) !== undefined
        ? { bulletFontSize: cleanOptionalNumber(attrs.bulletFontSize) }
        : {}),
      ...(cleanOptionalNumber(attrs.emptyFontSize) !== undefined
        ? { emptyFontSize: cleanOptionalNumber(attrs.emptyFontSize) }
        : {}),
      ...(cleanOptionalNumber(attrs.level) !== undefined ? { level: cleanOptionalNumber(attrs.level) } : {}),
      ...(cleanOptionalNumber(attrs.spaceBefore) !== undefined
        ? { spaceBefore: cleanOptionalNumber(attrs.spaceBefore) }
        : {}),
      ...(cleanOptionalNumber(attrs.spaceAfter) !== undefined
        ? { spaceAfter: cleanOptionalNumber(attrs.spaceAfter) }
        : {}),
      ...(cleanOptionalNumber(attrs.lineHeight) !== undefined
        ? { lineHeight: cleanOptionalNumber(attrs.lineHeight) }
        : {}),
      ...(cleanOptionalNumber(attrs.lineHeightPx) !== undefined
        ? { lineHeightPx: cleanOptionalNumber(attrs.lineHeightPx) }
        : {}),
      ...(cleanOptionalNumber(attrs.marginLeft) !== undefined
        ? { marginLeft: cleanOptionalNumber(attrs.marginLeft) }
        : {}),
      ...(cleanOptionalNumber(attrs.indent) !== undefined ? { indent: cleanOptionalNumber(attrs.indent) } : {}),
    };

    paragraphs.push(para);
    const lineText = runs.map((r) => r.text).join('');
    plainLines.push(para.bullet && lineText ? `${para.bullet} ${lineText}` : lineText);
  }

  return {
    content: plainLines.join('\n'),
    paragraphs,
  };
}

function normalizeParagraphsForCompare(paragraphs: SlideParagraph[] | undefined): SlideParagraph[] {
  if (!paragraphs) return [];
  return paragraphs.map((p) => ({
    align: p.align ?? 'left',
    bullet: p.bullet || undefined,
    bulletColor: p.bulletColor || undefined,
    bulletFontFamily: p.bulletFontFamily || undefined,
    bulletFontSize: p.bulletFontSize,
    emptyFontSize: p.emptyFontSize,
    level: p.level,
    spaceBefore: p.spaceBefore,
    spaceAfter: p.spaceAfter,
    lineHeight: p.lineHeight,
    lineHeightPx: p.lineHeightPx,
    marginLeft: p.marginLeft,
    indent: p.indent,
    runs: p.runs
      .filter((r) => r.text.length > 0)
      .map((r) => ({
        text: r.text,
        bold: r.bold || undefined,
        italic: r.italic || undefined,
        underline: r.underline || undefined,
        strike: r.strike || undefined,
        color: r.color || undefined,
        fontSize: r.fontSize,
        fontFamily: r.fontFamily || undefined,
        letterSpacing: r.letterSpacing,
        textTransform: r.textTransform,
        smallCaps: r.smallCaps || undefined,
        verticalAlign: r.verticalAlign,
        href: r.href || undefined,
        slideJumpIndex: r.slideJumpIndex,
      })),
  }));
}

export function areSlideParagraphsEqual(
  a: SlideParagraph[] | undefined,
  b: SlideParagraph[] | undefined,
): boolean {
  return JSON.stringify(normalizeParagraphsForCompare(a)) === JSON.stringify(normalizeParagraphsForCompare(b));
}
