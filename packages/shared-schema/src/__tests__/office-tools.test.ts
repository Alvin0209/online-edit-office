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
  auditSlideLayout,
  colIndexToLetters,
  colLettersToIndex,
  getSheetOverview,
  initializeUnifiedYDoc,
  normalizeSheetOperation,
  normalizeSlideOperation,
  parseA1Cell,
  parseA1Range,
  preflightOfficeOperations,
  preflightYDocMutation,
  querySheetCells,
  readSheetRange,
  sanitizeExcelFormulaSheetRefs,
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
  it('preflights mixed office operations on one isolated clone without mutating the source', () => {
    const ydoc = new Y.Doc();
    initializeUnifiedYDoc(ydoc, { docId: 'mixed-preflight', docType: 'doc', title: '混合批次' });
    try {
      const before = Y.encodeStateAsUpdateV2(ydoc);
      preflightOfficeOperations(
        ydoc,
        {
          sheetOps: [],
          wordOps: [{ op: 'append_markdown', markdown: '预检段落' }],
          slideOps: [],
          pdfOps: [{ op: 'add_note', page: 1, x: 0.1, y: 0.1, text: '预检批注' }],
        },
        { authorId: 'ai-user', authorName: 'AI' },
      );
      expect(Y.encodeStateAsUpdateV2(ydoc)).toEqual(before);
    } finally {
      ydoc.destroy();
    }
  });

  it('fails a later operation during mixed preflight before any live write', () => {
    const ydoc = new Y.Doc();
    initializeUnifiedYDoc(ydoc, { docId: 'mixed-preflight-failure', docType: 'slide', title: '混合批次' });
    try {
      const before = Y.encodeStateAsUpdateV2(ydoc);
      expect(() =>
        preflightOfficeOperations(
          ydoc,
          {
            sheetOps: [],
            wordOps: [],
            slideOps: [
              { op: 'add_slide', title: '预检页' },
              { op: 'add_element', slideIndex: 1, content: '' },
            ],
            pdfOps: [],
          },
          { authorId: 'ai-user', authorName: 'AI' },
        ),
      ).toThrow();
      expect(Y.encodeStateAsUpdateV2(ydoc)).toEqual(before);
    } finally {
      ydoc.destroy();
    }
  });

  it('preflights arbitrary model mutations without changing the source document', () => {
    const ydoc = new Y.Doc();
    initializeUnifiedYDoc(ydoc, { docId: 'generic-preflight', docType: 'doc', title: '通用预检' });
    try {
      const before = Y.encodeStateAsUpdateV2(ydoc);
      preflightYDocMutation(ydoc, (targetDoc) => {
        targetDoc.getMap(YDOC_ROOTS.META).set('title', '只存在于预检克隆');
      });
      expect(Y.encodeStateAsUpdateV2(ydoc)).toEqual(before);
    } finally {
      ydoc.destroy();
    }
  });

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

  it('keeps PDF AI proposals dry-run and applies them through the same CRDT path', () => {
    const pdoc = new Y.Doc();
    initializeUnifiedYDoc(pdoc, { docId: 'pdf-dry-run', docType: 'pdf', title: '提案.pdf' });
    const dry = applyPdfOperations(
      pdoc,
      [{ op: 'add_highlight', page: 2, x: 0.2, y: 0.3, width: 0.4, height: 0.04, text: '金额' }],
      { authorId: 'ai-user', authorName: 'AI', dryRun: true, origin: 'proposal-preview' },
    );
    expect(dry.dryRun).toBe(true);
    expect(new PdfYjsModel(pdoc).listAnnotations()).toHaveLength(0);
    const applied = applyPdfOperations(
      pdoc,
      [{ op: 'add_highlight', page: 2, x: 0.2, y: 0.3, width: 0.4, height: 0.04, text: '金额' }],
      { authorId: 'ai-user', authorName: 'AI', origin: 'proposal-accept' },
    );
    expect(applied.dryRun).toBe(false);
    expect(new PdfYjsModel(pdoc).listAnnotations(2)).toHaveLength(1);
    pdoc.destroy();
  });

  it('supports WPS charts (add/update/delete + Chinese aliases), auto_fit, filter, CF, notes, auto-quoting, and #VALUE! trap guard', () => {
    // 1. Auto-quoting CJK sheet references
    expect(sanitizeExcelFormulaSheetRefs('=利润表!C4-利润表!D4', ['利润表'])).toBe(
      "='利润表'!C4-'利润表'!D4",
    );
    expect(sanitizeExcelFormulaSheetRefs("='利润表'!C4", ['利润表'])).toBe("='利润表'!C4");

    // 2. Chinese chart type alias normalization
    expect(
      normalizeSheetOperation({ op: 'add_chart', chartType: '柱状图', title: '营收', dataRange: 'A1:D5' }),
    ).toMatchObject({ op: 'add_chart', chartType: 'column', title: '营收', dataRange: 'A1:D5' });
    expect(
      normalizeSheetOperation({ op: 'add_chart', chartType: '柱折组合图', title: '双轴', dataRange: 'A1:D5' }),
    ).toMatchObject({ op: 'add_chart', chartType: 'combo' });

    const ydoc = createSeededSheetDoc();
    try {
      const res = applySheetOperations(ydoc, [
        { op: 'create_sheet', name: '经营看板' },
        {
          op: 'write_range',
          sheetName: '经营看板',
          startCell: 'A1',
          values: [
            ['指标', '本期金额', '上期金额', '增长率', '详细说明'],
            ['营业收入', 520000, 410000, '=IFERROR((B2-C2)/C2,0)', '包含软件订阅、企业私有化部署及年度运维服务收入汇总说明'],
            ['净利润', 138000, 96000, '=IFERROR((B3-C3)/C3,0)', '扣除研发与销售费用后的税后净利润'],
          ],
        },
        {
          op: 'format_range',
          sheetName: '经营看板',
          range: 'E2:E3',
          style: { wrapText: true },
        },
        {
          op: 'add_chart',
          sheetName: '经营看板',
          chartType: 'column',
          title: '营收与利润对比',
          dataRange: 'A1:C3',
          showDataLabels: true,
        },
        {
          op: 'add_chart',
          sheetName: '经营看板',
          chartType: 'pie',
          title: '结构占比',
          dataRange: 'A1:B3',
        },
        { op: 'auto_fit', sheetName: '经营看板' },
        { op: 'set_filter', sheetName: '经营看板', range: 'A1:E3' },
        { op: 'add_conditional_format', sheetName: '经营看板', range: 'B2:B3', ruleType: 'dataBar' },
        { op: 'set_cell_note', sheetName: '经营看板', cell: 'D2', note: '同比增长 26.8%' },
      ]);
      expect(res.operationsApplied).toBe(9);
      const wb = new UniverYjsModel(ydoc).toWorkbookSnapshot();
      expect(wb.charts?.length).toBe(2);
      // 2 charts must be auto-anchored to non-overlapping Excel grid cells beside the data table
      expect(wb.charts![0].anchorCol).toBeGreaterThanOrEqual(5);
      expect(wb.charts![1].anchorRow).toBeGreaterThan(wb.charts![0].anchorRow!);

      const boardSheet = wb.sheets[wb.sheetOrder[1]];
      expect(boardSheet.columnData?.[0]?.w).toBeGreaterThanOrEqual(76);
      expect(boardSheet.rowData?.[1]?.h).toBeGreaterThan(26); // wrapped long text auto-bumped height!
      expect(wb.resources?.some((r) => r.name === 'SHEET_FILTER_PLUGIN')).toBe(true);
      expect(wb.resources?.some((r) => r.name === 'SHEET_CONDITIONAL_FORMATTING_PLUGIN')).toBe(true);
      expect(wb.resources?.some((r) => r.name === 'SHEET_NOTE_PLUGIN')).toBe(true);

      const ov = getSheetOverview(ydoc);
      expect(ov.sheets[1].charts).toHaveLength(2);

      // Update & delete chart
      applySheetOperations(ydoc, [
        { op: 'update_chart', sheetName: '经营看板', titleMatch: '结构占比', chartType: 'doughnut' },
        { op: 'delete_chart', sheetName: '经营看板', titleMatch: '营收与利润对比' },
      ]);
      const wbAfter = new UniverYjsModel(ydoc).toWorkbookSnapshot();
      expect(wbAfter.charts).toHaveLength(1);
      expect(wbAfter.charts![0].chartType).toBe('doughnut');

      // #VALUE! pitfall guard: IFERROR(..., "-") referenced by arithmetic
      const trapDry = applySheetOperations(
        ydoc,
        [
          {
            op: 'write_range',
            sheetName: '经营看板',
            startCell: 'B10',
            values: [['=IFERROR(B2/0,"-")', '=IFERROR(C2/0,"-")', '=B10-C10']],
          },
        ],
        { dryRun: true },
      );
      expect(trapDry.warnings.some((w) => w.includes('公式 #VALUE! 风险预警'))).toBe(true);
    } finally {
      ydoc.destroy();
    }
  });

  it('builds rich PPT dashboard slides (native chart, table, preset shape, line, update/delete) and detects overlaps & overflow', () => {
    // 1. Alias normalization for LLM outputs
    expect(
      normalizeSlideOperation({
        op: 'add_chart',
        type: 'donut',
        title: '部门占比',
        labels: ['研发', '产品'],
        series: [{ name: '占比', data: [60, 40] }],
        x: 40,
        y: 200,
        width: 420,
        height: 260,
      }),
    ).toMatchObject({
      op: 'add_chart',
      chartType: 'doughnut',
      categories: ['研发', '产品'],
      w: 420,
      h: 260,
    });

    const ydoc = new Y.Doc();
    initializeUnifiedYDoc(ydoc, { docId: 'ppt-dashboard', docType: 'slide', title: '统计看板' });
    try {
      // 2. Clean 960x540 dashboard with native chart + table + KPI cards + preset shape + divider -> 0 layout issues
      const clean = applySlideOperations(ydoc, [
        {
          op: 'add_slide',
          title: '数据统计看板：协同效率提升 42%',
          subtitle: '2026 Q1 · 覆盖 8 个部门 · 1,286 名活跃协作者',
          background: '#FFFFFF',
          notes: '重点汇报效率提升和延迟优化。',
        },
        {
          op: 'add_element',
          elementType: 'card',
          content: '协同效率提升\n+42.8%\n同比 2025 Q4',
          x: 40,
          y: 104,
          w: 208,
          h: 84,
          bgColor: '#EFF6FF',
          textColor: '#1E3A8A',
          fontSize: 13,
        },
        {
          op: 'add_element',
          elementType: 'card',
          content: '平均收敛延迟\n86 ms\n目标 ≤120ms',
          x: 264,
          y: 104,
          w: 208,
          h: 84,
          bgColor: '#ECFDF5',
          textColor: '#065F46',
          fontSize: 13,
        },
        {
          op: 'add_shape',
          presetGeom: 'chevron',
          content: '目标达成',
          x: 488,
          y: 112,
          w: 180,
          h: 64,
          bgColor: '#2563EB',
          textColor: '#FFFFFF',
        },
        {
          op: 'add_line',
          presetGeom: 'bentConnector3',
          x: 680,
          y: 144,
          w: 200,
          h: 2,
          color: '#2563EB',
          endArrow: true,
        },
        {
          op: 'add_chart',
          chartType: 'col',
          title: '周度协同编辑量',
          categories: ['W1', 'W4', 'W8', 'W12'],
          series: [{ name: '编辑次数', values: [5120, 6480, 8760, 10240] }],
          x: 40,
          y: 204,
          w: 432,
          h: 280,
        },
        {
          op: 'add_table',
          headers: ['部门', '占比', 'P95延迟'],
          rows: [
            ['研发', '38%', '74ms'],
            ['产品', '22%', '82ms'],
            ['设计', '16%', '91ms'],
          ],
          x: 488,
          y: 204,
          w: 432,
          h: 280,
        },
        {
          op: 'add_element',
          elementType: 'text',
          content: '注：本页数据为模拟演示数据。',
          x: 40,
          y: 496,
          w: 880,
          h: 24,
          fontSize: 11,
          textColor: '#64748B',
        },
      ]);
      expect(clean.layoutIssues).toEqual([]);

      const slides = new SlidesYjsModel(ydoc).listSlides();
      const dash = slides[slides.length - 1];
      expect(dash.elements.some((e) => e.type === 'chart' && e.chart?.chartType === 'col')).toBe(true);
      expect(dash.elements.some((e) => e.type === 'table' && e.table?.rows.length === 4)).toBe(true);
      const chevron = dash.elements.find((e) => e.presetGeom === 'chevron');
      expect(chevron).toBeDefined();

      // 3. update_element and delete_element work by id
      const updRes = applySlideOperations(ydoc, [
        { op: 'update_element', slideIndex: slides.length, elementId: chevron!.id, content: '已达标' },
        { op: 'delete_element', slideIndex: slides.length, elementId: chevron!.id },
      ]);
      expect(updRes.operationsApplied).toBe(2);
      expect(new SlidesYjsModel(ydoc).listSlides()[slides.length - 1].elements.find((e) => e.id === chevron!.id)).toBeUndefined();

      // 4. Layout audit catches add_slide.bodyText overlapping custom cards AND out-of-bounds footer (exact user bug!)
      const broken = applySlideOperations(
        ydoc,
        [
          {
            op: 'add_slide',
            title: '有缺陷的统计页',
            bodyText: '• 模拟周期 2026 Q1\n• 覆盖 8 个部门',
          },
          {
            op: 'add_element',
            elementType: 'card',
            content: 'KPI 1',
            x: 40,
            y: 120,
            w: 208,
            h: 100,
          },
          {
            op: 'add_element',
            elementType: 'text',
            content: '掉出底部的注脚',
            x: 40,
            y: 550,
            w: 880,
            h: 28,
          },
        ],
        { dryRun: true },
      );
      expect(broken.layoutIssues?.some((m) => m.includes('版面重叠') && m.includes('bodyText'))).toBe(true);
      expect(broken.layoutIssues?.some((m) => m.includes('版面越界') && m.includes('540'))).toBe(true);
      expect(auditSlideLayout(dash, slides.length).issues).toEqual([]);
    } finally {
      ydoc.destroy();
    }
  });
});
