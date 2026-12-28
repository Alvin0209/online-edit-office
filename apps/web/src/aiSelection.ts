import type { EditorState, Transaction } from '@tiptap/pm/state';
import type { Node as PmNode } from '@tiptap/pm/model';

export const MAX_AI_SELECTION_TEXT = 12_000;

// The API limit counts UTF-16 code units. Preserve whitespace including hard
// breaks, without truncating a surrogate pair or selecting only half the text.
export function normalizeAiSelection(raw: string): string | null {
  return raw.length <= MAX_AI_SELECTION_TEXT && raw.trim() && !/[\uD800-\uDFFF]/u.test(raw) ? raw : null;
}

export interface WordSelectionTarget {
  isCurrent(): boolean;
  replace(text: string): boolean;
}

interface WordEditor {
  readonly state: EditorState;
  readonly isDestroyed: boolean;
  readonly isEditable: boolean;
  readonly view: { dispatch(transaction: Transaction): void };
}

function readRange(doc: PmNode, from: number, to: number): string {
  return doc.textBetween(from, to, '\n', (node) => node.type.name === 'hardBreak' ? '\n' : '');
}

/**
 * Keep the editor, positions and undo handle in this local callback only.
 * A structural selection can be read, but must never be flattened by a rewrite.
 */
export function captureWordSelection(
  editor: WordEditor,
  undoManager?: { stopCapturing(): void },
): { text: string; target?: WordSelectionTarget } {
  if (editor.isDestroyed) return { text: '' };
  const { doc, selection } = editor.state;
  const { from, to, $from, $to } = selection;
  const text = readRange(doc, from, to);
  if (
    !editor.isEditable || !normalizeAiSelection(text) || selection.ranges.length !== 1 ||
    !$from.sameParent($to) || !$from.parent.isTextblock || to - from !== text.length
  ) return { text };

  const selected = doc.slice(from, to).content;
  let textOnly = true;
  let marks = selected.firstChild?.marks ?? [];
  selected.forEach((node) => {
    if (!node.isText) textOnly = false;
    // A link or other mark covering only part of the selection must not spread.
    marks = marks.filter((mark) => mark.isInSet(node.marks));
  });
  if (!textOnly) return { text };

  let used = false;
  const isCurrent = () =>
    !used && !editor.isDestroyed && editor.isEditable &&
    editor.state.doc === doc && editor.state.selection.eq(selection) &&
    readRange(editor.state.doc, from, to) === text;

  const replace = (raw: string): boolean => {
    const value = raw.replace(/\r\n?/g, '\n');
    if (!isCurrent() || !normalizeAiSelection(value) || value === text || value.includes('\0')) return false;
    const { schema, tr } = editor.state;
    const nodes: PmNode[] = [];
    const lines = $from.parent.type.spec.code ? [value] : value.split('\n');
    for (const [index, line] of lines.entries()) {
      if (index > 0) {
        if (!schema.nodes.hardBreak) return false;
        nodes.push(schema.nodes.hardBreak.create());
      }
      if (line) nodes.push(schema.text(line, marks));
    }
    // Build a native transaction from literal text nodes, without parsing HTML
    // or looking for another occurrence if a collaborator changed this range.
    tr.replaceWith(from, to, nodes);
    if (
      !tr.docChanged || tr.doc.content.size !== doc.content.size + value.length - (to - from) ||
      readRange(tr.doc, from, from + value.length) !== value
    ) return false;
    used = true;
    undoManager?.stopCapturing();
    try {
      editor.view.dispatch(tr);
      return editor.state.doc.eq(tr.doc);
    } finally {
      undoManager?.stopCapturing();
    }
  };
  return { text, target: { isCurrent, replace } };
}

export interface PdfSelectionAnchor {
  /** 1-based PDF page. Coordinates use the same unrotated space as annotations. */
  page: number;
  x: number;
  y: number;
}

export function pdfSelectionAnchor(
  page: number,
  firstRect: { x: number; y: number } | undefined,
): PdfSelectionAnchor | null {
  if (!Number.isSafeInteger(page) || page < 1 || !firstRect ||
      !Number.isFinite(firstRect.x) || !Number.isFinite(firstRect.y)) return null;
  // Rotating a glyph rectangle that straddles the CropBox can put its origin
  // just outside the visible page.
  return { page, x: Math.max(0, Math.min(1, firstRect.x)), y: Math.max(0, Math.min(1, firstRect.y)) };
}
