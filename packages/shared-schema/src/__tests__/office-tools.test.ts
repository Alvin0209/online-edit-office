import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import {
  PdfYjsModel,
  SlidesYjsModel,
  UniverYjsModel,
  YDOC_ROOTS,
  applyPdfOperations,
  applyPdfToolAnnotation,
  applySheetOperations,
  applySlideOperations,
  applySlideToolEdit,
  applyWordMarkdownEdit,
  applyWordOperations,
  colIndexToLetters,
  colLettersToIndex,
  getSheetOverview,
  initializeUnifiedYDoc,
  normalizeSheetOperation,
  parseA1Cell,
  parseA1Range,
  querySheetCells,
  readSheetRange,
  shiftFormulaReferences,
} from '../index.js';

function createSeededSheetDoc(): Y.Doc {
  const ydoc = new Y.Doc();
  initializeUnifiedYDoc(ydoc, { docId: 'test-sheet', docType: 'sheet', title: '销售台账' });
  const model = new UniverYjsModel(ydoc);
  const snap = model.toWorkbookSnapshot();
  const sid = snap.sheetOrder[0];
  model.setRangeCells(sid, [
    { row: 0, col: 0, cell: { v: '部门', t: 1 } },
    { row: 0, col: 1, cell: { v: '产品', t: 1 } },
    { row: 0, col: 2, cell: { v: '单价', t: 1 } },
    { row: 0, col: 3, cell: { v: '数量', t: 1 } },
    { row: 0, col: 4, cell: { v: '小计', t: 1 } },

    { row: 1, col: 0, cell: { v: '华南区', t: 1 } },
    { row: 1, col: 1, cell: { v: 'A型设备', t: 1 } },
    { row: 1, col: 2, cell: { v: 100, t: 2 } },
    { row: 1, col: 3, cell: { v: 3, t: 2 } },

    { row: 2, col: 0, cell: { v: '华东区', t: 1 } },
    { row: 2, col: 1, cell: { v: 'B型设备', t: 1 } },
    { row: 2, col: 2, cell: { v: 250, t: 2 } },
    { row: 2, col: 3, cell: { v: 2, t: 2 } },

    { row: 3, col: 0, cell: { v: '华南区', t: 1 } },
    { row: 3, col: 1, cell: { v: 'A型设备', t: 1 } },
    { row: 3, col: 2, cell: { v: 100, t: 2 } },
    { row: 3, col: 3, cell: { v: 3, t: 2 } },

    { row: 4, col: 0, cell: { v: '华北区', t: 1 } },
    { row: 4, col: 1, cell: { v: 'C型设备', t: 1 } },
    { row: 4, col: 2, cell: { v: '#DIV/0!', t: 1, f: '=100/0' } },
    { row: 4, col: 3, cell: { v: 5, t: 2 } },
  ]);
  return ydoc;
}

describe('office-tools: A1 coordinates & formula shifting', () => {
  it('converts column indices and parses A1 cells/ranges accurately', () => {
    expect(colIndexToLetters(0)).toBe('A');
    expect(colIndexToLetters(25)).toBe('Z');
    expect(colIndexToLetters(26)).toBe('AA');
    expect(colLettersToIndex('AA')).toBe(26);
    expect(parseA1Cell("'Q1 汇总'!$C$12")).toEqual({ sheetName: 'Q1 汇总', row: 11, col: 2 });
    expect(parseA1Range('Sheet2!B2:E10')).toEqual({
      sheetName: 'Sheet2',
      startRow: 1,
      startCol: 1,
      endRow: 9,
      endCol: 4,
    });
  });

  it('shifts relative formula references while preserving $ locks and quoted strings', () => {
    expect(shiftFormulaReferences('=C2*D2+$A$1', 3, 0)).toBe('=C5*D5+$A$1');
    expect(shiftFormulaReferences('=SUM(B2:B10)+IF(A2="B2",1,0)', 1, 2)).toBe(
      '=SUM(D3:D11)+IF(C3="B2",1,0)',
    );
    expect(shiftFormulaReferences('=SUMIF(Q1!$A$2:$A$10, A2, Q1!D2:D10)', 2, 0)).toBe(
      '=SUMIF(Q1!$A$2:$A$10, A4, Q1!D4:D12)',
    );
  });
});

describe('office-tools: Spreadsheet introspection & deterministic batch operations', () => {
  it('detects headers, numeric stats, and formula errors in overview & query', () => {
    const ydoc = createSeededSheetDoc();
    try {
      const overview = getSheetOverview(ydoc);
      expect(overview.sheets.length).toBe(1);
      expect(overview.sheets[0].usedRows).toBe(5);
      expect(overview.sheets[0].errorCells).toHaveLength(1);
      expect(overview.sheets[0].errorCells[0].ref).toBe('C5');

      const errs = querySheetCells(ydoc, { errorsOnly: true });
      expect(errs.matchCount).toBe(1);
      expect(errs.matches[0].formula).toBe('=100/0');

      const range = readSheetRange(ydoc, { range: 'A1:D3' });
      expect(range.rows.length).toBe(3);
      expect(range.rows[0].values).toEqual(['部门', '产品', '单价', '数量']);
    } finally {
      ydoc.destroy();
    }
  });

  it('supports dryRun without mutating Y.Doc and applies full batch atomically when dryRun=false', () => {
    const ydoc = createSeededSheetDoc();
    try {
      const beforeBytes = Y.encodeStateAsUpdateV2(ydoc);
      const ops = [
        { op: 'write_range' as const, startCell: 'C5', values: [[180]] },
        { op: 'fill_formula' as const, sourceCell: 'E2', targetRange: 'E2:E5', formula: '=C2*D2' },
        { op: 'format_range' as const, range: 'A1:E1', style: { bold: true, bgColor: '#EFF6FF', align: 'center' as const } },
        { op: 'set_freeze' as const, rows: 1, cols: 0 },
        { op: 'deduplicate_rows' as const, range: 'A1:E5', keyCols: ['A', 'B'], hasHeader: true },
        { op: 'sort_range' as const, range: 'A1:E4', sortByCol: 'C', order: 'desc' as const, hasHeader: true },
        {
          op: 'create_summary_sheet' as const,
          targetSheetName: '部门汇总',
          groupByCol: 'A',
          valueCols: ['D'],
          aggregation: 'SUM' as const,
        },
      ];

      // 1. Dry-Run must NOT mutate original Y.Doc
      const dry = applySheetOperations(ydoc, ops, { dryRun: true });
      expect(dry.dryRun).toBe(true);
      expect(dry.operationsApplied).toBe(ops.length);
      expect(dry.summaryLines.length).toBe(ops.length);
      expect(Y.encodeStateAsUpdateV2(ydoc)).toEqual(beforeBytes);

      // 2. Real apply mutates atomically
      const live = applySheetOperations(ydoc, ops, { dryRun: false, origin: 'test-ai' });
      expect(live.dryRun).toBe(false);
      expect(live.operationsApplied).toBe(ops.length);

      const wb = new UniverYjsModel(ydoc).toWorkbookSnapshot();
      expect(wb.sheetOrder.length).toBe(2);
      const firstSheet = wb.sheets[wb.sheetOrder[0]];
      expect(firstSheet.freeze?.ySplit).toBe(1);
      // Sorted desc by column C (250 -> 180 -> 100)
      expect(firstSheet.cellData[1]?.[2]?.v).toBe(250);
      expect(firstSheet.cellData[2]?.[2]?.v).toBe(180);
      expect(firstSheet.cellData[3]?.[2]?.v).toBe(100);
      // Filled formulas shifted properly
      expect(firstSheet.cellData[1]?.[4]?.f).toBe('=C3*D3');

      const summarySheet = wb.sheets[wb.sheetOrder[1]];
      expect(summarySheet.name).toBe('部门汇总');
      expect(summarySheet.cellData[1]?.[2]?.f).toContain('=SUMIF(');
    } finally {
      ydoc.destroy();
    }
  });
});

describe('office-tools: Word / Slide / PDF structured CRDT edits', () => {
  it('writes Word Markdown with explicit null mark stops (no mark bleeding)', () => {
    const ydoc = new Y.Doc();
    initializeUnifiedYDoc(ydoc, { docId: 'test-doc', docType: 'doc', title: '测试文档' });
    try {
      const res = applyWordMarkdownEdit(ydoc, {
        mode: 'replace_all',
        markdown: '# 总结\n\n这是**加粗**后面的普通文本\n\n- 第一条\n- 第二条',
      });
      expect(res.blocksInserted).toBe(3);
      const frag = ydoc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
      const para = frag.get(1) as Y.XmlElement;
      const xt = para.get(0) as Y.XmlText;
      const delta = xt.toDelta() as Array<{ insert: string; attributes?: Record<string, unknown> }>;
      expect(delta.some((d) => d.insert === '加粗' && Boolean(d.attributes?.bold))).toBe(true);
      const trailing = delta.find((d) => d.insert.includes('后面的普通文本'));
      expect(trailing).toBeDefined();
      expect(trailing?.attributes?.bold).toBeFalsy();
    } finally {
      ydoc.destroy();
    }
  });

  it('adds slides and PDF review notes cleanly via CRDT models', () => {
    const slideDoc = new Y.Doc();
    initializeUnifiedYDoc(slideDoc, { docId: 'test-slide', docType: 'slide', title: '演示' });
    const sRes = applySlideToolEdit(slideDoc, {
      action: 'add_slide',
      title: '季度复盘',
      bodyText: '核心指标达成 118%',
      notes: '强调华东区增长',
    });
    expect(sRes.slideCount).toBeGreaterThanOrEqual(2);
    expect(new SlidesYjsModel(slideDoc).listSlides().some((s) => s.notes === '强调华东区增长')).toBe(true);
    slideDoc.destroy();

    const pdfDoc = new Y.Doc();
    initializeUnifiedYDoc(pdfDoc, { docId: 'test-pdf', docType: 'pdf', title: '合同.pdf' });
    const pRes = applyPdfToolAnnotation(pdfDoc, {
      kind: 'note',
      page: 1,
      x: 0.2,
      y: 0.3,
      text: '此处违约金比例偏高',
      authorId: 'u1',
      authorName: 'AI 审阅',
    });
    expect(pRes.annotationId).toBeTruthy();
    expect(new PdfYjsModel(pdfDoc).listAnnotations()).toHaveLength(1);
    pdfDoc.destroy();
  });
});


describe('office-tools: LLM alias normalization, no-op guards & multi-suite batch ops', () => {
  it('normalizes LLM aliases (set_freeze cell, create_sheet sheetName, write_range range) and blocks no-op rename_sheet', () => {
    expect(normalizeSheetOperation({ op: 'set_freeze', cell: 'A4' })).toEqual({
      op: 'set_freeze',
      rows: 3,
      cols: 0,
    });
    expect(normalizeSheetOperation({ op: 'create_sheet', sheetName: '财务摘要' })).toEqual({
      op: 'create_sheet',
      name: '财务摘要',
    });
    expect(
      normalizeSheetOperation({
        op: 'write_range',
        sheetName: '财务摘要',
        range: 'A1:B2',
        values: [['指标', '金额'], ['营收', "='利润表'!C4"]],
      }),
    ).toMatchObject({ op: 'write_range', sheetName: '财务摘要', startCell: 'A1' });

    const ydoc = createSeededSheetDoc();
    try {
      const sheetName = getSheetOverview(ydoc).activeSheetName;
      expect(() =>
        applySheetOperations(
          ydoc,
          [{ op: 'rename_sheet', sheetName, newName: sheetName }],
          { dryRun: true },
        ),
      ).toThrow(/rename_document/);
    } finally {
      ydoc.destroy();
    }
  });

  it('executes Word find_replace/insert_table, Slide add_element/duplicate, and PDF batch ops cleanly', () => {
    const wdoc = new Y.Doc();
    initializeUnifiedYDoc(wdoc, { docId: 'w2', docType: 'doc', title: '方案' });
    const wRes = applyWordOperations(wdoc, [
      { op: 'replace_all_markdown', markdown: '# 背景\n\n旧版本系统需要升级。' },
      { op: 'find_replace', find: '旧版本', replace: 'V2.0' },
      { op: 'insert_table', headers: ['阶段', '负责人'], rows: [['联调', '张明']] },
      { op: 'generate_toc' },
    ]);
    expect(wRes.operationsApplied).toBe(4);
    expect(wRes.summaryLines[1]).toContain('替换「旧版本」→「V2.0」');
    wdoc.destroy();

    const sdoc = new Y.Doc();
    initializeUnifiedYDoc(sdoc, { docId: 's2', docType: 'slide', title: '汇报' });
    const sRes = applySlideOperations(sdoc, [
      { op: 'add_slide', title: '业绩亮点', bodyText: '• 增长 35%', notes: '语速放慢' },
      { op: 'add_element', slideIndex: 2, elementType: 'card', content: '核心 KPI 达成' },
      { op: 'duplicate_slide', slideIndex: 2 },
    ]);
    expect(sRes.operationsApplied).toBe(3);
    expect(new SlidesYjsModel(sdoc).listSlides().length).toBeGreaterThanOrEqual(4);
    sdoc.destroy();

    const pdoc = new Y.Doc();
    initializeUnifiedYDoc(pdoc, { docId: 'p2', docType: 'pdf', title: '审阅.pdf' });
    const pRes = applyPdfOperations(
      pdoc,
      [
        { op: 'add_note', page: 1, x: 0.15, y: 0.2, text: '核对金额' },
        { op: 'add_highlight', page: 1, x: 0.1, y: 0.3, width: 0.4, height: 0.03 },
      ],
      { authorId: 'u1', authorName: 'AI' },
    );
    expect(pRes.operationsApplied).toBe(2);
    expect(new PdfYjsModel(pdoc).listAnnotations()).toHaveLength(2);
    pdoc.destroy();
  });
});
