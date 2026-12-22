#!/usr/bin/env node
import readline from 'node:readline';
import * as Y from 'yjs';
import {
  type DocRole,
  type DocType,
  type ExcelTemplateMeta,
  type OrgNodeDto,
  PdfYjsModel,
  type SheetCellData,
  type SlideChartData,
  type SlideElementData,
  type SlideTableData,
  SlidesYjsModel,
  UniverYjsModel,
  YDOC_ROOTS,
  extractPlainTextExcerpt,
} from '@online-office/shared-schema';

// ============================================================================
// Constants & Configuration
// ============================================================================

const PROTOCOL_VERSION = '2024-11-05';
const SERVER_NAME = 'online-office-mcp';
const SERVER_VERSION = '0.4.0';
const DEFAULT_ALICE_USER_ID = '11111111-1111-4111-8111-111111111111';
const VALID_DOC_TYPES: readonly DocType[] = ['doc', 'sheet', 'slide', 'pdf'];
const UUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

const JSONRPC_ERRORS = {
  PARSE_ERROR: -32700,
  INVALID_REQUEST: -32600,
  METHOD_NOT_FOUND: -32601,
  INVALID_PARAMS: -32602,
  INTERNAL_ERROR: -32603,
} as const;

interface ServerConfig {
  apiUrl: string;
  userId: string;
  readOnly: boolean;
  timeoutMs: number;
}

function loadConfig(): ServerConfig {
  const rawApiUrl = (process.env.OFFICE_API_URL ?? 'http://127.0.0.1:4000').trim();
  const apiUrl = (rawApiUrl || 'http://127.0.0.1:4000').replace(/\/+$/, '');
  const rawUserId = (process.env.OFFICE_USER_ID ?? DEFAULT_ALICE_USER_ID).trim();
  const userId = rawUserId || DEFAULT_ALICE_USER_ID;
  const readOnly = process.env.MCP_READ_ONLY !== '0';
  const parsedTimeout = Number(process.env.OFFICE_API_TIMEOUT_MS);
  const timeoutMs =
    Number.isFinite(parsedTimeout) && parsedTimeout >= 1000 && parsedTimeout <= 120_000
      ? Math.round(parsedTimeout)
      : 15_000;

  return { apiUrl, userId, readOnly, timeoutMs };
}

const config = loadConfig();

function logStderr(message: string): void {
  process.stderr.write(`[${SERVER_NAME}] ${message}\n`);
}

// ============================================================================
// JSON-RPC 2.0 & MCP Types
// ============================================================================

type JsonRpcId = string | number | null;

interface JsonRpcRequest {
  jsonrpc: '2.0';
  id?: JsonRpcId;
  method: string;
  params?: unknown;
}

interface JsonRpcSuccessResponse {
  jsonrpc: '2.0';
  id: JsonRpcId;
  result: unknown;
}

interface JsonRpcErrorResponse {
  jsonrpc: '2.0';
  id: JsonRpcId;
  error: {
    code: number;
    message: string;
    data?: unknown;
  };
}

interface JsonSchemaProperty {
  type: string | string[];
  description: string;
  enum?: readonly string[];
  default?: unknown;
  minimum?: number;
  maximum?: number;
}

interface ToolDefinition {
  name: string;
  description: string;
  inputSchema: {
    type: 'object';
    properties: Record<string, JsonSchemaProperty>;
    required?: string[];
    additionalProperties?: boolean;
  };
}

interface McpToolResult {
  content: Array<{ type: 'text'; text: string }>;
  isError?: boolean;
}

class JsonRpcProtocolError extends Error {
  constructor(
    public readonly code: number,
    message: string,
    public readonly data?: unknown,
  ) {
    super(message);
    this.name = 'JsonRpcProtocolError';
  }
}

class ToolExecutionError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'ToolExecutionError';
  }
}

// ============================================================================
// REST API Client (Always Enforces Server-Side ACL via X-User-Id)
// ============================================================================

interface OrgNodesApiResponse {
  nodes: OrgNodeDto[];
  allDocCount: number;
  unassignedDocCount: number;
}

interface DocListItemDto {
  id: string;
  docType: DocType;
  title: string;
  docEpoch: number;
  latestVersionNo: number;
  isStarred: boolean;
  baseAssetId: string | null;
  parentFolderId: string | null;
  orgPath: string[];
  updatedAt: string;
  createdAt: string;
  deletedAt: string | null;
  role: DocRole;
  updatedByName: string;
}

interface DocsListApiResponse {
  user: {
    id: string;
    email: string;
    name: string;
    avatar_color?: string;
  };
  documents: DocListItemDto[];
}

interface DocOpenApiResponse {
  document: {
    id: string;
    docType: DocType;
    title: string;
    docEpoch: number;
    latestVersionNo: number;
    isStarred: boolean;
    baseAssetId: string | null;
    parentFolderId: string | null;
    orgPath: string[];
    updatedAt: string;
  };
  role: DocRole;
  user: {
    id: string;
    name: string;
    email: string;
    avatarColor: string;
  };
}

interface SnapshotSummaryDto {
  id: string;
  docEpoch: number;
  versionNo: number;
  snapshotKind: string;
  label: string | null;
  description: string | null;
  plainTextExcerpt: string | null;
  yjsByteSize: number;
  opsCount: number;
  isPinned: boolean;
  restoredFromSnapshotId: string | null;
  createdAt: string;
  createdByName: string | null;
}

interface SnapshotsListApiResponse {
  snapshots: SnapshotSummaryDto[];
}

interface SnapshotPayloadApiResponse {
  snapshot: {
    id: string;
    versionNo: number;
    docEpoch: number;
    label: string | null;
    snapshotKind: string;
    docType: DocType;
    plainTextExcerpt: string | null;
    createdAt: string;
  };
  yjsUpdateV2Base64: string;
}

interface ExcelTemplatesApiResponse {
  templates: ExcelTemplateMeta[];
}

interface CreateDocApiResponse {
  id: string;
  docType: DocType;
  title: string;
  docEpoch: number;
  versionNo: number;
  parentFolderId: string | null;
}

interface CreateSnapshotApiResponse {
  id: string;
  versionNo: number;
  label: string;
  yjsByteSize: number;
}

async function apiFetch<T>(
  path: string,
  options?: { method?: 'GET' | 'POST'; body?: unknown },
): Promise<T> {
  const url = `${config.apiUrl}${path}`;
  const method = options?.method ?? 'GET';
  const headers: Record<string, string> = {
    Accept: 'application/json',
    'X-User-Id': config.userId,
  };

  let serializedBody: string | undefined;
  if (options?.body !== undefined) {
    headers['Content-Type'] = 'application/json';
    serializedBody = JSON.stringify(options.body);
  }

  let res: Response;
  try {
    res = await fetch(url, {
      method,
      headers,
      body: serializedBody,
      signal: AbortSignal.timeout(config.timeoutMs),
    });
  } catch (err) {
    const detail = err instanceof Error ? err.message : String(err);
    throw new ToolExecutionError(
      `Failed to connect to Online Office API (${method} ${url}): ${detail}`,
    );
  }

  const rawText = await res.text();
  if (!res.ok) {
    let errMsg = res.statusText || 'Request failed';
    if (rawText) {
      try {
        const parsed = JSON.parse(rawText) as Record<string, unknown>;
        if (typeof parsed.message === 'string' && parsed.message) {
          errMsg = parsed.message;
        } else if (typeof parsed.error === 'string' && parsed.error) {
          errMsg = parsed.error;
        }
      } catch {
        errMsg = rawText.slice(0, 300);
      }
    }
    throw new ToolExecutionError(
      `Online Office API error (HTTP ${res.status} on ${method} ${path}): ${errMsg}`,
    );
  }

  if (!rawText) {
    return {} as T;
  }

  try {
    return JSON.parse(rawText) as T;
  } catch {
    throw new ToolExecutionError(
      `Online Office API returned non-JSON response on ${method} ${path}`,
    );
  }
}

// ============================================================================
// Argument Validation Helpers
// ============================================================================

function isPlainObject(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function requireUuid(args: Record<string, unknown>, field: string): string {
  const val = args[field];
  if (typeof val !== 'string' || !UUID_RE.test(val.trim())) {
    throw new ToolExecutionError(`Invalid "${field}": expected a valid UUID string.`);
  }
  return val.trim();
}

function optionalUuidOrNull(
  args: Record<string, unknown>,
  field: string,
): string | null | undefined {
  const val = args[field];
  if (val === undefined) return undefined;
  if (val === null || val === '') return null;
  if (typeof val !== 'string' || !UUID_RE.test(val.trim())) {
    throw new ToolExecutionError(`Invalid "${field}": expected a valid UUID string or null.`);
  }
  return val.trim();
}

function optionalString(args: Record<string, unknown>, field: string): string | undefined {
  const val = args[field];
  if (val === undefined || val === null) return undefined;
  if (typeof val !== 'string') {
    throw new ToolExecutionError(`Invalid "${field}": expected a string.`);
  }
  return val;
}

function optionalBoolean(args: Record<string, unknown>, field: string): boolean | undefined {
  const val = args[field];
  if (val === undefined || val === null) return undefined;
  if (typeof val !== 'boolean') {
    throw new ToolExecutionError(`Invalid "${field}": expected a boolean.`);
  }
  return val;
}

function optionalInt(
  args: Record<string, unknown>,
  field: string,
  defaultValue: number,
  min: number,
  max: number,
): number {
  const val = args[field];
  if (val === undefined || val === null) return defaultValue;
  if (typeof val !== 'number' || !Number.isFinite(val)) {
    throw new ToolExecutionError(`Invalid "${field}": expected a finite number.`);
  }
  return Math.max(min, Math.min(max, Math.floor(val)));
}

function optionalDocType(args: Record<string, unknown>, field: string): DocType | undefined {
  const val = args[field];
  if (val === undefined || val === null || val === '') return undefined;
  if (typeof val !== 'string' || !VALID_DOC_TYPES.includes(val as DocType)) {
    throw new ToolExecutionError(
      `Invalid "${field}": expected one of ${VALID_DOC_TYPES.join(', ')}.`,
    );
  }
  return val as DocType;
}

// ============================================================================
// Y.Doc Content Extractors (Read-Only, Pure MIT, Bounded Output)
// ============================================================================

function wrapMarkdownMark(text: string, prefix: string, suffix: string): string {
  const match = /^(\s*)([\s\S]*?)(\s*)$/.exec(text);
  if (!match || !match[2]) return text;
  return `${match[1]}${prefix}${match[2]}${suffix}${match[3]}`;
}

function renderXmlTextMarkdown(xmlText: Y.XmlText, plain = false): string {
  const delta = xmlText.toDelta() as Array<{
    insert: unknown;
    attributes?: Record<string, unknown>;
  }>;
  if (!Array.isArray(delta) || delta.length === 0) {
    return '';
  }

  let out = '';
  for (const op of delta) {
    if (typeof op.insert !== 'string') continue;
    let chunk = op.insert;
    if (!plain && op.attributes) {
      const attrs = op.attributes;
      if (attrs.code) {
        const fence = chunk.includes('`') ? '``' : '`';
        chunk = wrapMarkdownMark(chunk, fence, fence);
      } else {
        if (attrs.bold) chunk = wrapMarkdownMark(chunk, '**', '**');
        if (attrs.italic) chunk = wrapMarkdownMark(chunk, '*', '*');
        if (attrs.strike) chunk = wrapMarkdownMark(chunk, '~~', '~~');
      }
      const linkObj = attrs.link;
      if (
        isPlainObject(linkObj) &&
        typeof linkObj.href === 'string' &&
        linkObj.href.trim().length > 0 &&
        chunk.trim().length > 0
      ) {
        const href = linkObj.href.trim();
        chunk = `[${chunk.trim()}](${href})`;
      }
    }
    out += chunk;
  }
  return out;
}

function renderInlineChildren(el: Y.XmlElement, plain = false): string {
  let out = '';
  for (let i = 0; i < el.length; i++) {
    const child = el.get(i);
    if (child instanceof Y.XmlText) {
      out += renderXmlTextMarkdown(child, plain);
    } else if (child instanceof Y.XmlElement) {
      if (child.nodeName === 'hardBreak') {
        out += '\n';
      } else if (child.nodeName === 'docImage' || child.nodeName === 'image') {
        const src = String(child.getAttribute('src') ?? '').trim();
        const alt = String(child.getAttribute('alt') ?? 'image').trim();
        if (src) out += `![${alt}](${src})`;
      } else {
        out += renderInlineChildren(child, plain);
      }
    }
  }
  return out;
}

function renderTableMarkdown(tableEl: Y.XmlElement): string {
  const rows: string[][] = [];
  for (let r = 0; r < tableEl.length; r++) {
    const rowNode = tableEl.get(r);
    if (!(rowNode instanceof Y.XmlElement) || rowNode.nodeName !== 'tableRow') continue;
    const cells: string[] = [];
    for (let c = 0; c < rowNode.length; c++) {
      const cellNode = rowNode.get(c);
      if (!(cellNode instanceof Y.XmlElement)) continue;
      const cellParts: string[] = [];
      for (let p = 0; p < cellNode.length; p++) {
        const inner = cellNode.get(p);
        if (inner instanceof Y.XmlElement) {
          const txt = renderInlineChildren(inner, false).trim();
          if (txt) cellParts.push(txt);
        } else if (inner instanceof Y.XmlText) {
          const txt = renderXmlTextMarkdown(inner, false).trim();
          if (txt) cellParts.push(txt);
        }
      }
      const normalized = cellParts
        .join(' / ')
        .replace(/\r?\n+/g, ' ')
        .replace(/\|/g, '\\|')
        .trim();
      cells.push(normalized);
    }
    if (cells.length > 0) rows.push(cells);
  }
  if (rows.length === 0) return '';

  const maxCols = rows.reduce((m, r) => Math.max(m, r.length), 0);
  const padRow = (r: string[]): string =>
    `| ${Array.from({ length: maxCols }, (_, i) => r[i] ?? '').join(' | ')} |`;

  const lines: string[] = [
    padRow(rows[0]),
    `| ${Array.from({ length: maxCols }, () => '---').join(' | ')} |`,
  ];
  for (let i = 1; i < rows.length; i++) {
    lines.push(padRow(rows[i]));
  }
  return lines.join('\n');
}

function renderListMarkdown(
  listEl: Y.XmlElement,
  kind: 'bullet' | 'ordered' | 'task',
  depth: number,
): string {
  const indent = '  '.repeat(depth);
  const lines: string[] = [];
  let itemIndex = 1;

  for (let i = 0; i < listEl.length; i++) {
    const item = listEl.get(i);
    if (!(item instanceof Y.XmlElement)) continue;
    const marker =
      kind === 'ordered'
        ? `${itemIndex++}. `
        : kind === 'task'
          ? String(item.getAttribute('checked')) === 'true'
            ? '- [x] '
            : '- [ ] '
          : '- ';

    const itemLines: string[] = [];
    const nestedBlocks: string[] = [];

    for (let j = 0; j < item.length; j++) {
      const child = item.get(j);
      if (child instanceof Y.XmlElement) {
        if (child.nodeName === 'bulletList') {
          nestedBlocks.push(renderListMarkdown(child, 'bullet', depth + 1));
        } else if (child.nodeName === 'orderedList') {
          nestedBlocks.push(renderListMarkdown(child, 'ordered', depth + 1));
        } else if (child.nodeName === 'taskList') {
          nestedBlocks.push(renderListMarkdown(child, 'task', depth + 1));
        } else {
          const text = renderInlineChildren(child, false).trim();
          if (text) itemLines.push(text);
        }
      } else if (child instanceof Y.XmlText) {
        const text = renderXmlTextMarkdown(child, false).trim();
        if (text) itemLines.push(text);
      }
    }

    lines.push(`${indent}${marker}${itemLines.join(' ')}`);
    for (const nested of nestedBlocks) {
      if (nested) lines.push(nested);
    }
  }

  return lines.join('\n');
}

function renderProseMirrorBlock(node: Y.XmlElement, depth = 0): string {
  switch (node.nodeName) {
    case 'heading': {
      const rawLevel = Number(node.getAttribute('level') ?? 1);
      const level = Number.isFinite(rawLevel) ? Math.max(1, Math.min(6, Math.round(rawLevel))) : 1;
      const text = renderInlineChildren(node, false).trim();
      return text ? `${'#'.repeat(level)} ${text}` : '';
    }
    case 'paragraph': {
      return renderInlineChildren(node, false).trim();
    }
    case 'bulletList':
      return renderListMarkdown(node, 'bullet', depth);
    case 'orderedList':
      return renderListMarkdown(node, 'ordered', depth);
    case 'taskList':
      return renderListMarkdown(node, 'task', depth);
    case 'blockquote': {
      const inner: string[] = [];
      for (let i = 0; i < node.length; i++) {
        const child = node.get(i);
        if (child instanceof Y.XmlElement) {
          const block = renderProseMirrorBlock(child, depth);
          if (block) inner.push(block);
        } else if (child instanceof Y.XmlText) {
          const txt = renderXmlTextMarkdown(child, false).trim();
          if (txt) inner.push(txt);
        }
      }
      return inner
        .join('\n')
        .split('\n')
        .map((line) => `> ${line}`)
        .join('\n');
    }
    case 'codeBlock': {
      const lang = String(node.getAttribute('language') ?? '').trim();
      const code = renderInlineChildren(node, true);
      return `\`\`\`${lang}\n${code}\n\`\`\``;
    }
    case 'table':
      return renderTableMarkdown(node);
    case 'horizontalRule':
    case 'pageBreak':
      return '---';
    case 'docImage':
    case 'image': {
      const src = String(node.getAttribute('src') ?? '').trim();
      const alt = String(node.getAttribute('alt') ?? 'image').trim();
      return src ? `![${alt}](${src})` : '';
    }
    default: {
      const blocks: string[] = [];
      for (let i = 0; i < node.length; i++) {
        const child = node.get(i);
        if (child instanceof Y.XmlElement) {
          const rendered = renderProseMirrorBlock(child, depth);
          if (rendered) blocks.push(rendered);
        } else if (child instanceof Y.XmlText) {
          const txt = renderXmlTextMarkdown(child, false).trim();
          if (txt) blocks.push(txt);
        }
      }
      return blocks.join('\n\n');
    }
  }
}

function extractWordContent(
  ydoc: Y.Doc,
  maxChars: number,
): {
  markdown: string;
  plainTextExcerpt: string;
  totalChars: number;
  truncated: boolean;
} {
  const fragment = ydoc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
  const blocks: string[] = [];

  for (let i = 0; i < fragment.length; i++) {
    const child = fragment.get(i);
    if (child instanceof Y.XmlElement) {
      const rendered = renderProseMirrorBlock(child, 0);
      if (rendered) blocks.push(rendered);
    } else if (child instanceof Y.XmlText) {
      const txt = renderXmlTextMarkdown(child, false).trim();
      if (txt) blocks.push(txt);
    }
  }

  const fullMarkdown = blocks.join('\n\n').trim();
  const excerpt = extractPlainTextExcerpt(ydoc, Math.min(maxChars, 800));
  const truncated = fullMarkdown.length > maxChars;
  const markdown = truncated ? `${fullMarkdown.slice(0, maxChars)}\n...[truncated]` : fullMarkdown;

  return {
    markdown,
    plainTextExcerpt: excerpt,
    totalChars: fullMarkdown.length,
    truncated,
  };
}

function colIndexToLetter(colIdx: number): string {
  let n = colIdx + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function formatSheetCellValue(cell: SheetCellData | undefined): string | number | boolean | null {
  if (!cell) return null;

  let displayVal: string | number | boolean | null =
    cell.v !== undefined && cell.v !== null ? cell.v : null;

  if (displayVal === null && isPlainObject(cell.p)) {
    const body = cell.p.body;
    if (isPlainObject(body) && typeof body.dataStream === 'string') {
      const cleaned = body.dataStream.replace(/\r?\n+$/g, '').trim();
      if (cleaned) displayVal = cleaned;
    }
  }

  if (typeof cell.f === 'string' && cell.f.trim().length > 0) {
    const formula = cell.f.trim();
    return displayVal !== null ? `${displayVal} (${formula})` : formula;
  }

  return displayVal;
}

function extractSheetContent(
  ydoc: Y.Doc,
  opts: { sheetName?: string; maxRows: number; maxCols: number },
): {
  workbookName: string;
  sheets: Array<{
    id: string;
    name: string;
    populatedCells: number;
    usedRows: number;
    usedCols: number;
    mergeCount: number;
  }>;
  selectedSheet: {
    id: string;
    name: string;
    columns: string[];
    usedRows: number;
    usedCols: number;
    returnedRows: number;
    returnedCols: number;
    truncatedRows: boolean;
    truncatedCols: boolean;
    merges: string[];
    rows: Array<{ row: number; values: Array<string | number | boolean | null> }>;
  } | null;
} {
  const model = new UniverYjsModel(ydoc);
  const wb = model.toWorkbookSnapshot();

  const sheetSummaries = wb.sheetOrder
    .map((sheetId) => wb.sheets[sheetId])
    .filter((sheet): sheet is NonNullable<typeof sheet> => Boolean(sheet))
    .map((sheet) => {
      let populatedCells = 0;
      let maxRowIdx = -1;
      let maxColIdx = -1;

      for (const [rKey, rowCells] of Object.entries(sheet.cellData)) {
        const r = Number(rKey);
        if (!Number.isInteger(r) || r < 0) continue;
        for (const [cKey, cell] of Object.entries(rowCells)) {
          const c = Number(cKey);
          if (!Number.isInteger(c) || c < 0) continue;
          if (formatSheetCellValue(cell) !== null) {
            populatedCells++;
            if (r > maxRowIdx) maxRowIdx = r;
            if (c > maxColIdx) maxColIdx = c;
          }
        }
      }

      return {
        id: sheet.id,
        name: sheet.name,
        populatedCells,
        usedRows: maxRowIdx + 1,
        usedCols: maxColIdx + 1,
        mergeCount: sheet.mergeData.length,
      };
    });

  if (sheetSummaries.length === 0) {
    return {
      workbookName: wb.name,
      sheets: [],
      selectedSheet: null,
    };
  }

  let targetId: string | undefined;
  if (opts.sheetName && opts.sheetName.trim().length > 0) {
    const wanted = opts.sheetName.trim();
    const wantedLower = wanted.toLowerCase();
    const match =
      sheetSummaries.find((s) => s.name === wanted) ??
      sheetSummaries.find((s) => s.name.toLowerCase() === wantedLower) ??
      sheetSummaries.find((s) => s.id === wanted);
    if (!match) {
      throw new ToolExecutionError(
        `Sheet "${wanted}" not found. Available sheets: ${sheetSummaries.map((s) => s.name).join(', ')}`,
      );
    }
    targetId = match.id;
  } else {
    targetId =
      wb.activeSheetId && wb.sheets[wb.activeSheetId]
        ? wb.activeSheetId
        : sheetSummaries[0].id;
  }

  const targetSheet = wb.sheets[targetId];
  const targetSummary = sheetSummaries.find((s) => s.id === targetId)!;

  const returnedCols = Math.min(targetSummary.usedCols, opts.maxCols);
  const returnedRows = Math.min(targetSummary.usedRows, opts.maxRows);
  const columns = Array.from({ length: returnedCols }, (_, c) => colIndexToLetter(c));

  const rows: Array<{ row: number; values: Array<string | number | boolean | null> }> = [];
  for (let r = 0; r < returnedRows; r++) {
    const rowCells = targetSheet.cellData[r];
    if (!rowCells) continue;
    const values: Array<string | number | boolean | null> = [];
    let lastNonNull = -1;
    for (let c = 0; c < returnedCols; c++) {
      const val = formatSheetCellValue(rowCells[c]);
      values.push(val);
      if (val !== null) lastNonNull = c;
    }
    if (lastNonNull >= 0) {
      rows.push({
        row: r + 1,
        values: values.slice(0, lastNonNull + 1),
      });
    }
  }

  const merges = targetSheet.mergeData
    .slice(0, 50)
    .map(
      (m) =>
        `${colIndexToLetter(m.startColumn)}${m.startRow + 1}:${colIndexToLetter(m.endColumn)}${m.endRow + 1}`,
    );

  return {
    workbookName: wb.name,
    sheets: sheetSummaries,
    selectedSheet: {
      id: targetSheet.id,
      name: targetSheet.name,
      columns,
      usedRows: targetSummary.usedRows,
      usedCols: targetSummary.usedCols,
      returnedRows: rows.length,
      returnedCols,
      truncatedRows: targetSummary.usedRows > opts.maxRows,
      truncatedCols: targetSummary.usedCols > opts.maxCols,
      merges,
      rows,
    },
  };
}

function extractSlideElementText(el: SlideElementData): string {
  const fromContent = (el.content ?? '').trim();
  if (Array.isArray(el.paragraphs) && el.paragraphs.length > 0) {
    const paraLines = el.paragraphs
      .map((para) => {
        const text = (para.runs ?? []).map((r) => r.text).join('').trim();
        if (!text) return '';
        return para.bullet ? `${para.bullet} ${text}` : text;
      })
      .filter((line) => line.length > 0);
    const fromParas = paraLines.join('\n').trim();
    if (fromParas.length > fromContent.length) {
      return fromParas;
    }
  }
  return fromContent;
}

function summarizeSlideTable(table: SlideTableData): string[][] {
  return table.rows.slice(0, 30).map((row) =>
    row
      .filter((cell) => !cell.hidden)
      .slice(0, 20)
      .map((cell) => (cell.text ?? '').trim()),
  );
}

function summarizeSlideChart(chart: SlideChartData): Record<string, unknown> {
  return {
    chartType: chart.chartType,
    title: chart.title ?? null,
    categories: chart.categories.slice(0, 30),
    series: chart.series.slice(0, 12).map((s) => ({
      name: s.name,
      values: s.values.slice(0, 30),
    })),
  };
}

function extractSlideContent(
  ydoc: Y.Doc,
  maxChars: number,
): {
  slideCount: number;
  returnedSlides: number;
  truncated: boolean;
  slides: Array<{
    index: number;
    id: string;
    title: string;
    notes: string | null;
    elements: Array<Record<string, unknown>>;
  }>;
} {
  const model = new SlidesYjsModel(ydoc);
  const pages = model.listSlides();
  const slides: Array<{
    index: number;
    id: string;
    title: string;
    notes: string | null;
    elements: Array<Record<string, unknown>>;
  }> = [];

  let charBudgetUsed = 0;
  let truncated = false;

  for (let i = 0; i < pages.length; i++) {
    const page = pages[i];
    const elements: Array<Record<string, unknown>> = [];

    for (const el of page.elements) {
      const text = extractSlideElementText(el);
      if (el.fromMaster && !text && !el.table && !el.chart) continue;

      if (text) {
        charBudgetUsed += text.length;
        elements.push({ type: el.type, text });
      } else if (el.table) {
        const rows = summarizeSlideTable(el.table);
        charBudgetUsed += JSON.stringify(rows).length;
        elements.push({ type: 'table', rows });
      } else if (el.chart) {
        const chartSummary = summarizeSlideChart(el.chart);
        charBudgetUsed += JSON.stringify(chartSummary).length;
        elements.push({ type: 'chart', chart: chartSummary });
      } else if (el.type === 'image') {
        elements.push({
          type: 'image',
          imageAssetId: el.imageAssetId ?? null,
          imageUrl: el.imageUrl ?? null,
        });
      }
    }

    const notes = (page.notes ?? '').trim() || null;
    if (notes) charBudgetUsed += notes.length;
    charBudgetUsed += (page.title ?? '').length;

    slides.push({
      index: i + 1,
      id: page.id,
      title: page.title,
      notes,
      elements,
    });

    if (charBudgetUsed >= maxChars && i < pages.length - 1) {
      truncated = true;
      break;
    }
  }

  return {
    slideCount: pages.length,
    returnedSlides: slides.length,
    truncated,
    slides,
  };
}

function extractPdfContent(
  ydoc: Y.Doc,
  baseAssetId: string | null,
  maxChars: number,
): {
  baseAssetId: string | null;
  globalRotation: 0 | 90 | 180 | 270;
  annotationCount: number;
  returnedAnnotations: number;
  truncated: boolean;
  annotations: Array<{
    id: string;
    pageNumber: number;
    type: string;
    quote: string | null;
    content: string | null;
    authorId: string;
    createdAt: number;
    updatedAt: number;
  }>;
} {
  const model = new PdfYjsModel(ydoc);
  const all = model.listAnnotations();
  const annotations: Array<{
    id: string;
    pageNumber: number;
    type: string;
    quote: string | null;
    content: string | null;
    authorId: string;
    createdAt: number;
    updatedAt: number;
  }> = [];

  let chars = 0;
  let truncated = false;
  for (let i = 0; i < all.length; i++) {
    const ann = all[i];
    const quote = ann.textQuote?.exact?.trim() || null;
    const content = ann.content?.trim() || null;
    chars += (quote?.length ?? 0) + (content?.length ?? 0) + 64;
    annotations.push({
      id: ann.id,
      pageNumber: ann.pageNumber,
      type: ann.type,
      quote,
      content,
      authorId: ann.authorId,
      createdAt: ann.createdAt,
      updatedAt: ann.updatedAt,
    });
    if (chars >= maxChars && i < all.length - 1) {
      truncated = true;
      break;
    }
  }

  return {
    baseAssetId,
    globalRotation: model.getRotation('global'),
    annotationCount: all.length,
    returnedAnnotations: annotations.length,
    truncated,
    annotations,
  };
}

// ============================================================================
// Tool Definitions & Handlers
// ============================================================================

interface RegisteredTool {
  definition: ToolDefinition;
  writeOnly: boolean;
  handler: (args: Record<string, unknown>) => Promise<unknown>;
}

interface OrgTreeNode {
  id: string;
  name: string;
  nodeType: OrgNodeDto['nodeType'];
  parentId: string | null;
  directDocCount: number;
  totalDocCount: number;
  path: string[];
  children: OrgTreeNode[];
}

function buildOrgTree(nodes: OrgNodeDto[]): { tree: OrgTreeNode[]; treeText: string } {
  const byParent = new Map<string | null, OrgNodeDto[]>();
  for (const node of nodes) {
    const list = byParent.get(node.parentId) ?? [];
    list.push(node);
    byParent.set(node.parentId, list);
  }
  for (const list of byParent.values()) {
    list.sort((a, b) => a.sortOrder - b.sortOrder || a.name.localeCompare(b.name));
  }

  const lines: string[] = [];
  const visit = (parentId: string | null, parentPath: string[], depth: number): OrgTreeNode[] => {
    const children = byParent.get(parentId) ?? [];
    return children.map((node) => {
      const path = [...parentPath, node.name];
      const indent = '  '.repeat(depth);
      lines.push(
        `${indent}- [${node.nodeType}] ${node.name} (id: ${node.id}, direct: ${node.directDocCount}, total: ${node.totalDocCount})`,
      );
      return {
        id: node.id,
        name: node.name,
        nodeType: node.nodeType,
        parentId: node.parentId,
        directDocCount: node.directDocCount,
        totalDocCount: node.totalDocCount,
        path,
        children: visit(node.id, path, depth + 1),
      };
    });
  };

  const tree = visit(null, [], 0);
  return { tree, treeText: lines.join('\n') };
}

const TOOL_REGISTRY: readonly RegisteredTool[] = [
  {
    writeOnly: false,
    definition: {
      name: 'office_list_org_tree',
      description:
        'List the Online Office organization hierarchy (departments, teams, folders) with direct and subtree document counts visible to the authenticated user.',
      inputSchema: {
        type: 'object',
        properties: {},
        additionalProperties: false,
      },
    },
    handler: async () => {
      const data = await apiFetch<OrgNodesApiResponse>('/api/org-nodes');
      const { tree, treeText } = buildOrgTree(data.nodes ?? []);
      return {
        allDocCount: data.allDocCount,
        unassignedDocCount: data.unassignedDocCount,
        nodeCount: data.nodes.length,
        treeText,
        tree,
      };
    },
  },
  {
    writeOnly: false,
    definition: {
      name: 'office_search_docs',
      description:
        'Search and list accessible Online Office documents (Word/doc, Excel/sheet, PowerPoint/slide, PDF/pdf) with RBAC filtering and compact metadata.',
      inputSchema: {
        type: 'object',
        properties: {
          q: {
            type: 'string',
            description: 'Optional case-insensitive title search query.',
          },
          docType: {
            type: 'string',
            enum: VALID_DOC_TYPES,
            description: 'Optional document type filter: doc, sheet, slide, or pdf.',
          },
          orgNodeId: {
            type: 'string',
            description:
              'Optional organization node UUID from office_list_org_tree, or "unassigned" for uncategorized documents.',
          },
          includeSubtree: {
            type: 'boolean',
            default: true,
            description: 'When filtering by orgNodeId, include documents in descendant folders (default true).',
          },
          starred: {
            type: 'boolean',
            description: 'When true, return only starred documents.',
          },
          limit: {
            type: 'integer',
            default: 50,
            minimum: 1,
            maximum: 200,
            description: 'Maximum number of documents to return (default 50, max 200).',
          },
        },
        additionalProperties: false,
      },
    },
    handler: async (args) => {
      const q = optionalString(args, 'q')?.trim();
      const docType = optionalDocType(args, 'docType');
      const orgNodeId = optionalString(args, 'orgNodeId')?.trim();
      const includeSubtree = optionalBoolean(args, 'includeSubtree');
      const starred = optionalBoolean(args, 'starred');
      const limit = optionalInt(args, 'limit', 50, 1, 200);

      if (orgNodeId && orgNodeId !== 'unassigned' && !UUID_RE.test(orgNodeId)) {
        throw new ToolExecutionError(
          'Invalid "orgNodeId": expected a valid UUID or "unassigned".',
        );
      }

      const params = new URLSearchParams();
      if (q) params.set('q', q);
      if (docType) params.set('docType', docType);
      if (orgNodeId) params.set('orgNodeId', orgNodeId);
      if (includeSubtree === false) params.set('includeSubtree', 'false');
      if (starred === true) params.set('starred', 'true');

      const qs = params.toString();
      const data = await apiFetch<DocsListApiResponse>(`/api/docs${qs ? `?${qs}` : ''}`);
      const allDocs = data.documents ?? [];
      const sliced = allDocs.slice(0, limit);

      return {
        user: {
          id: data.user.id,
          name: data.user.name,
          email: data.user.email,
        },
        totalMatched: allDocs.length,
        returned: sliced.length,
        truncated: allDocs.length > limit,
        documents: sliced.map((d) => ({
          id: d.id,
          title: d.title,
          docType: d.docType,
          role: d.role,
          orgPath: d.orgPath ?? [],
          isStarred: d.isStarred,
          updatedAt: d.updatedAt,
          updatedByName: d.updatedByName,
          version: d.latestVersionNo,
          docEpoch: d.docEpoch,
        })),
      };
    },
  },
  {
    writeOnly: false,
    definition: {
      name: 'office_read_doc',
      description:
        'Read and decode an Online Office document (Word Markdown, Excel bounded cell matrix, Slide outline, or PDF annotations) by reconstructing its read-only Y.Doc snapshot.',
      inputSchema: {
        type: 'object',
        properties: {
          docId: {
            type: 'string',
            description: 'Target document UUID (required).',
          },
          snapshotId: {
            type: 'string',
            description: 'Optional snapshot UUID to read a specific historical version (defaults to latest snapshot).',
          },
          maxChars: {
            type: 'integer',
            default: 12000,
            minimum: 200,
            maximum: 100000,
            description: 'Character limit for text/outline extraction (default 12000).',
          },
          sheetName: {
            type: 'string',
            description: 'For spreadsheets (sheet): optional worksheet name or ID to read (defaults to active/first sheet).',
          },
          maxRows: {
            type: 'integer',
            default: 100,
            minimum: 1,
            maximum: 500,
            description: 'For spreadsheets (sheet): max rows to return (default 100, max 500).',
          },
          maxCols: {
            type: 'integer',
            default: 26,
            minimum: 1,
            maximum: 100,
            description: 'For spreadsheets (sheet): max columns to return (default 26, max 100).',
          },
        },
        required: ['docId'],
        additionalProperties: false,
      },
    },
    handler: async (args) => {
      const docId = requireUuid(args, 'docId');
      const requestedSnapshotId = optionalUuidOrNull(args, 'snapshotId');
      const maxChars = optionalInt(args, 'maxChars', 12_000, 200, 100_000);
      const sheetName = optionalString(args, 'sheetName');
      const maxRows = optionalInt(args, 'maxRows', 100, 1, 500);
      const maxCols = optionalInt(args, 'maxCols', 26, 1, 100);

      const safeDocId = encodeURIComponent(docId);
      const [openData, snapsData] = await Promise.all([
        apiFetch<DocOpenApiResponse>(`/api/docs/${safeDocId}/open`),
        apiFetch<SnapshotsListApiResponse>(`/api/docs/${safeDocId}/snapshots`),
      ]);

      const snapshots = snapsData.snapshots ?? [];
      const targetSnapId = requestedSnapshotId ?? snapshots[0]?.id;

      if (!targetSnapId) {
        return {
          document: {
            id: openData.document.id,
            title: openData.document.title,
            docType: openData.document.docType,
            role: openData.role,
            orgPath: openData.document.orgPath,
            version: openData.document.latestVersionNo,
            docEpoch: openData.document.docEpoch,
            updatedAt: openData.document.updatedAt,
          },
          snapshot: null,
          content: null,
          note: 'No persisted snapshot found for this document yet.',
        };
      }

      const payload = await apiFetch<SnapshotPayloadApiResponse>(
        `/api/docs/${safeDocId}/snapshots/${encodeURIComponent(targetSnapId)}/payload`,
      );

      const docType = openData.document.docType ?? payload.snapshot.docType;
      const ydoc = new Y.Doc();
      try {
        const rawBytes = Buffer.from(payload.yjsUpdateV2Base64, 'base64');
        if (rawBytes.byteLength > 0) {
          Y.applyUpdateV2(ydoc, new Uint8Array(rawBytes));
        }

        let content: unknown;
        if (docType === 'doc') {
          content = extractWordContent(ydoc, maxChars);
        } else if (docType === 'sheet') {
          content = extractSheetContent(ydoc, { sheetName, maxRows, maxCols });
        } else if (docType === 'slide') {
          content = extractSlideContent(ydoc, maxChars);
        } else {
          content = extractPdfContent(ydoc, openData.document.baseAssetId, maxChars);
        }

        return {
          document: {
            id: openData.document.id,
            title: openData.document.title,
            docType,
            role: openData.role,
            orgPath: openData.document.orgPath,
            version: openData.document.latestVersionNo,
            docEpoch: openData.document.docEpoch,
            updatedAt: openData.document.updatedAt,
          },
          snapshot: {
            id: payload.snapshot.id,
            versionNo: payload.snapshot.versionNo,
            docEpoch: payload.snapshot.docEpoch,
            label: payload.snapshot.label,
            snapshotKind: payload.snapshot.snapshotKind,
            createdAt: payload.snapshot.createdAt,
          },
          content,
        };
      } finally {
        ydoc.destroy();
      }
    },
  },
  {
    writeOnly: false,
    definition: {
      name: 'office_list_snapshots',
      description:
        'List version history and snapshots for a document (newest first), including version number, kind, label, excerpt, author, and byte size.',
      inputSchema: {
        type: 'object',
        properties: {
          docId: {
            type: 'string',
            description: 'Target document UUID (required).',
          },
          limit: {
            type: 'integer',
            default: 20,
            minimum: 1,
            maximum: 100,
            description: 'Maximum number of snapshots to return (default 20, max 100).',
          },
        },
        required: ['docId'],
        additionalProperties: false,
      },
    },
    handler: async (args) => {
      const docId = requireUuid(args, 'docId');
      const limit = optionalInt(args, 'limit', 20, 1, 100);
      const data = await apiFetch<SnapshotsListApiResponse>(
        `/api/docs/${encodeURIComponent(docId)}/snapshots`,
      );
      const all = data.snapshots ?? [];
      const sliced = all.slice(0, limit);
      return {
        docId,
        total: all.length,
        returned: sliced.length,
        truncated: all.length > limit,
        snapshots: sliced.map((s) => ({
          id: s.id,
          versionNo: s.versionNo,
          docEpoch: s.docEpoch,
          snapshotKind: s.snapshotKind,
          label: s.label,
          description: s.description,
          plainTextExcerpt: s.plainTextExcerpt,
          yjsByteSize: s.yjsByteSize,
          isPinned: s.isPinned,
          createdByName: s.createdByName,
          createdAt: s.createdAt,
        })),
      };
    },
  },
  {
    writeOnly: false,
    definition: {
      name: 'office_list_excel_templates',
      description:
        'List the built-in MIT-licensed enterprise Excel spreadsheet templates available for creating new workbooks.',
      inputSchema: {
        type: 'object',
        properties: {
          category: {
            type: 'string',
            description: 'Optional template category filter (e.g. "项目管理", "财务预算").',
          },
        },
        additionalProperties: false,
      },
    },
    handler: async (args) => {
      const category = optionalString(args, 'category')?.trim();
      const data = await apiFetch<ExcelTemplatesApiResponse>('/api/templates/excel');
      const all = data.templates ?? [];
      const filtered = category
        ? all.filter((t) => t.category === category || t.category.includes(category))
        : all;

      return {
        total: filtered.length,
        templates: filtered.map((t) => ({
          id: t.id,
          name: t.name,
          category: t.category,
          description: t.description,
          sheetNames: t.sheetNames,
          formulaCount: t.formulaCount,
          tags: t.tags,
          previewHeaders: t.previewHeaders,
        })),
      };
    },
  },
  {
    writeOnly: true,
    definition: {
      name: 'office_create_doc',
      description:
        'Create a new Online Office document (doc, sheet, slide, or pdf), optionally seeded from an Excel template or initial text and placed in an organization folder. Requires MCP_READ_ONLY=0.',
      inputSchema: {
        type: 'object',
        properties: {
          title: {
            type: 'string',
            description: 'Document title (optional; defaults to suite-specific untitled name).',
          },
          docType: {
            type: 'string',
            enum: VALID_DOC_TYPES,
            default: 'doc',
            description: 'Document type: doc, sheet, slide, or pdf (default "doc").',
          },
          initialText: {
            type: 'string',
            description: 'Optional starter paragraph text for Word ("doc") documents.',
          },
          templateId: {
            type: 'string',
            description:
              'Optional Excel template ID from office_list_excel_templates (applies when docType is "sheet").',
          },
          parentFolderId: {
            type: ['string', 'null'],
            description:
              'Optional organization node UUID from office_list_org_tree, or null for unassigned.',
          },
        },
        additionalProperties: false,
      },
    },
    handler: async (args) => {
      const title = optionalString(args, 'title')?.trim();
      const docType = optionalDocType(args, 'docType') ?? 'doc';
      const initialText = optionalString(args, 'initialText');
      const templateId = optionalString(args, 'templateId')?.trim();
      const parentFolderId = optionalUuidOrNull(args, 'parentFolderId');

      const body: Record<string, unknown> = { docType };
      if (title) body.title = title;
      if (initialText !== undefined) body.initialText = initialText;
      if (templateId) body.templateId = templateId;
      if (parentFolderId !== undefined) body.parentFolderId = parentFolderId;

      return await apiFetch<CreateDocApiResponse>('/api/docs', {
        method: 'POST',
        body,
      });
    },
  },
  {
    writeOnly: true,
    definition: {
      name: 'office_create_snapshot',
      description:
        'Flush active edits and create a pinned named milestone snapshot checkpoint for a document before edits. Requires owner/editor role and MCP_READ_ONLY=0.',
      inputSchema: {
        type: 'object',
        properties: {
          docId: {
            type: 'string',
            description: 'Target document UUID (required).',
          },
          label: {
            type: 'string',
            description: 'Optional human-readable milestone label (e.g. "Pre-AI review checkpoint").',
          },
          description: {
            type: 'string',
            description: 'Optional detailed description for this checkpoint.',
          },
        },
        required: ['docId'],
        additionalProperties: false,
      },
    },
    handler: async (args) => {
      const docId = requireUuid(args, 'docId');
      const label = optionalString(args, 'label')?.trim();
      const description = optionalString(args, 'description')?.trim();

      const body: Record<string, unknown> = {};
      if (label) body.label = label;
      if (description) body.description = description;

      return await apiFetch<CreateSnapshotApiResponse>(
        `/api/docs/${encodeURIComponent(docId)}/snapshots`,
        { method: 'POST', body },
      );
    },
  },
];

const TOOL_BY_NAME = new Map<string, RegisteredTool>(
  TOOL_REGISTRY.map((entry) => [entry.definition.name, entry]),
);

function getActiveTools(): ToolDefinition[] {
  return TOOL_REGISTRY.filter((t) => !config.readOnly || !t.writeOnly).map((t) => t.definition);
}

// ============================================================================
// JSON-RPC Request Router
// ============================================================================

async function handleRequest(req: JsonRpcRequest): Promise<unknown> {
  switch (req.method) {
    case 'initialize': {
      return {
        protocolVersion: PROTOCOL_VERSION,
        capabilities: {
          tools: {},
        },
        serverInfo: {
          name: SERVER_NAME,
          version: SERVER_VERSION,
        },
        instructions: config.readOnly
          ? 'Online Office MCP Server running in READ-ONLY mode (MCP_READ_ONLY!=0). Use office_list_org_tree, office_search_docs, office_read_doc, office_list_snapshots, and office_list_excel_templates.'
          : 'Online Office MCP Server running with guarded write tools enabled (MCP_READ_ONLY=0). Always create a checkpoint via office_create_snapshot before major document changes.',
      };
    }

    case 'notifications/initialized':
    case 'initialized':
    case 'notifications/cancelled': {
      return {};
    }

    case 'ping': {
      return {};
    }

    case 'tools/list': {
      return {
        tools: getActiveTools(),
      };
    }

    case 'tools/call': {
      if (!isPlainObject(req.params)) {
        throw new JsonRpcProtocolError(
          JSONRPC_ERRORS.INVALID_PARAMS,
          'Invalid params: expected an object with "name" and optional "arguments".',
        );
      }

      const toolName = req.params.name;
      if (typeof toolName !== 'string' || toolName.trim().length === 0) {
        throw new JsonRpcProtocolError(
          JSONRPC_ERRORS.INVALID_PARAMS,
          'Invalid params: "name" must be a non-empty string.',
        );
      }

      const rawArgs = req.params.arguments;
      if (rawArgs !== undefined && !isPlainObject(rawArgs)) {
        throw new JsonRpcProtocolError(
          JSONRPC_ERRORS.INVALID_PARAMS,
          'Invalid params: "arguments" must be a JSON object.',
        );
      }

      const tool = TOOL_BY_NAME.get(toolName);
      if (!tool) {
        throw new JsonRpcProtocolError(
          JSONRPC_ERRORS.INVALID_PARAMS,
          `Unknown tool: ${toolName}`,
        );
      }

      if (tool.writeOnly && config.readOnly) {
        const blocked: McpToolResult = {
          isError: true,
          content: [
            {
              type: 'text',
              text: `Write tool "${toolName}" is disabled in read-only mode. Set MCP_READ_ONLY=0 to enable write tools.`,
            },
          ],
        };
        return blocked;
      }

      try {
        const result = await tool.handler(rawArgs ?? {});
        const ok: McpToolResult = {
          content: [
            {
              type: 'text',
              text: JSON.stringify(result, null, 2),
            },
          ],
        };
        return ok;
      } catch (err) {
        const message =
          err instanceof Error ? err.message : 'Unexpected tool execution failure.';
        const failed: McpToolResult = {
          isError: true,
          content: [
            {
              type: 'text',
              text: message,
            },
          ],
        };
        return failed;
      }
    }

    default: {
      throw new JsonRpcProtocolError(
        JSONRPC_ERRORS.METHOD_NOT_FOUND,
        `Method not found: ${req.method}`,
      );
    }
  }
}

// ============================================================================
// Stdio Framing Loop (Line-Delimited JSON-RPC 2.0, Never Logs to stdout)
// ============================================================================

function writeJsonRpc(payload: JsonRpcSuccessResponse | JsonRpcErrorResponse): void {
  process.stdout.write(`${JSON.stringify(payload)}\n`);
}

function sendError(id: JsonRpcId, code: number, message: string, data?: unknown): void {
  const errObj: JsonRpcErrorResponse['error'] =
    data !== undefined ? { code, message, data } : { code, message };
  writeJsonRpc({ jsonrpc: '2.0', id, error: errObj });
}

async function processLine(rawLine: string): Promise<void> {
  const line = rawLine.trim();
  if (!line) return;

  let parsed: unknown;
  try {
    parsed = JSON.parse(line);
  } catch {
    sendError(null, JSONRPC_ERRORS.PARSE_ERROR, 'Parse error: invalid JSON');
    return;
  }

  if (!isPlainObject(parsed)) {
    sendError(null, JSONRPC_ERRORS.INVALID_REQUEST, 'Invalid Request: expected a JSON object');
    return;
  }

  const hasId = 'id' in parsed && parsed.id !== undefined;
  const rawId = parsed.id;
  const isValidId =
    rawId === null || typeof rawId === 'string' || typeof rawId === 'number';
  const id: JsonRpcId = isValidId ? rawId : null;

  if (parsed.jsonrpc !== '2.0') {
    if (hasId) {
      sendError(id, JSONRPC_ERRORS.INVALID_REQUEST, 'Invalid Request: jsonrpc must be "2.0"');
    }
    return;
  }

  // Silently ignore JSON-RPC responses sent by clients (no method field)
  if (typeof parsed.method !== 'string') {
    if ('result' in parsed || 'error' in parsed) {
      return;
    }
    if (hasId) {
      sendError(id, JSONRPC_ERRORS.INVALID_REQUEST, 'Invalid Request: method must be a string');
    }
    return;
  }

  if (hasId && !isValidId) {
    sendError(null, JSONRPC_ERRORS.INVALID_REQUEST, 'Invalid Request: invalid id type');
    return;
  }

  const request: JsonRpcRequest = {
    jsonrpc: '2.0',
    id: hasId ? id : undefined,
    method: parsed.method,
    params: parsed.params,
  };

  // Notifications have no "id" and MUST NOT receive a JSON-RPC response
  if (!hasId) {
    try {
      await handleRequest(request);
    } catch (err) {
      logStderr(
        `Notification "${request.method}" error: ${err instanceof Error ? err.message : String(err)}`,
      );
    }
    return;
  }

  try {
    const result = await handleRequest(request);
    writeJsonRpc({ jsonrpc: '2.0', id, result });
  } catch (err) {
    if (err instanceof JsonRpcProtocolError) {
      sendError(id, err.code, err.message, err.data);
    } else {
      const msg = err instanceof Error ? err.message : 'Internal server error';
      logStderr(`Unhandled error on "${request.method}": ${msg}`);
      sendError(id, JSONRPC_ERRORS.INTERNAL_ERROR, msg);
    }
  }
}

function main(): void {
  process.stdout.on('error', (err: NodeJS.ErrnoException) => {
    if (err.code === 'EPIPE') {
      process.exit(0);
    }
    logStderr(`stdout error: ${err.message}`);
  });

  logStderr(
    `Started v${SERVER_VERSION} (protocol ${PROTOCOL_VERSION}, api=${config.apiUrl}, user=${config.userId}, mode=${config.readOnly ? 'READ_ONLY' : 'READ_WRITE'})`,
  );

  const rl = readline.createInterface({
    input: process.stdin,
    crlfDelay: Infinity,
    terminal: false,
  });

  let queue: Promise<void> = Promise.resolve();

  rl.on('line', (line: string) => {
    queue = queue.then(() => processLine(line));
  });

  rl.on('close', () => {
    queue.catch((err) => {
      logStderr(`Queue shutdown error: ${err instanceof Error ? err.message : String(err)}`);
    });
  });
}

main();
