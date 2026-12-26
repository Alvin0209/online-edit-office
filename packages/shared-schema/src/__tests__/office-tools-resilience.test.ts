import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import {
  PdfYjsModel,
  SlidesYjsModel,
  UniverYjsModel,
  YDOC_ROOTS,
  applyPdfOperations,
  applySheetOperations,
  applySlideOperations,
  applyWordOperations,
  auditSlideLayout,
  buildProseMirrorNodesFromMarkdown,
  initializeUnifiedYDoc,
  normalizeA1Ref,
  normalizeExcelFormula,
  normalizePdfOperation,
  normalizePdfOperationsBatch,
  normalizeSheetOperation,
  normalizeSlideOperation,
  normalizeSlideOperationsBatch,
  normalizeWordOperation,
  parseA1Cell,
  parseA1Range,
  shiftFormulaReferences,
} from '../index.js';

function createSheetDoc(title = '测试台账'): Y.Doc {
  const ydoc = new Y.Doc();
  initializeUnifiedYDoc(ydoc, { docId: 'resilience-sheet', docType: 'sheet', title });
  return ydoc;
}

function createWordDoc(title = '测试文档'): Y.Doc {
  const ydoc = new Y.Doc();
  initializeUnifiedYDoc(ydoc, { docId: 'resilience-doc', docType: 'doc', title });
  return ydoc;
}

function createSlideDoc(title = '测试演示'): Y.Doc {
  const ydoc = new Y.Doc();
  initializeUnifiedYDoc(ydoc, { docId: 'resilience-slide', docType: 'slide', title });
  return ydoc;
}

function createPdfDoc(title = '测试合同.pdf'): Y.Doc {
  const ydoc = new Y.Doc();
  initializeUnifiedYDoc(ydoc, { docId: 'resilience-pdf', docType: 'pdf', title });
  return ydoc;
}

function collectXmlText(node: Y.XmlElement | Y.XmlFragment): string {
  let out = '';
  for (let i = 0; i < node.length; i++) {
    const ch = node.get(i);
    if (ch instanceof Y.XmlText) out += ch.toString();
    else if (ch instanceof Y.XmlElement) out += collectXmlText(ch);
  }
  return out;
}

// ============================================================================
// 1. WORD RESILIENCE & MARKDOWN / NATIVE OPS
// ============================================================================

describe('Word resilience: rich Markdown parser, aliases, native ops & cross-mark find_replace', () => {
  it('parses fenced code blocks, GFM pipe tables, task lists, GitHub callouts, merged blockquotes, strike & bold+italic', () => {
    const md = [
      '# 架构说明',
      '',
      '包含 ***强斜体***、~~已废弃~~ 和普通文本。',
      '',
      '```ts',
      'const x = 42;',
      'console.log(x);',
      '```',
      '',
      '| 模块 | 状态 | 负责人 |',
      '| --- | :---: | ---: |',
      '| API | **完成** | 张三 |',
      '| Web | ~~延期~~ | 李四 |',
      '',
      '- [x] 完成 CRDT 同步',
      '- [ ] 补全压测报告',
      '',
      '> [!WARNING] 关键风险',
      '> 生产环境严禁关闭快照备份。',
      '',
      '> 第一行引用',
      '> 第二行引用',
    ].join('\n');

    const ydoc = createWordDoc();
    try {
      const frag = ydoc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
      ydoc.transact(() => {
        if (frag.length > 0) frag.delete(0, frag.length);
        frag.insert(0, buildProseMirrorNodesFromMarkdown(md));
      });

      const nodeNames: string[] = [];
      for (let i = 0; i < frag.length; i++) {
        const n = frag.get(i);
        if (n instanceof Y.XmlElement) nodeNames.push(n.nodeName);
      }
      expect(nodeNames).toEqual([
        'heading',
        'paragraph',
        'codeBlock',
        'table',
        'taskList',
        'callout',
        'blockquote',
      ]);

      // Inline marks check (***bold+italic***, ~~strike~~, no bleeding into plain tail)
      const para = frag.get(1) as Y.XmlElement;
      const delta = (para.get(0) as Y.XmlText).toDelta() as Array<{
        insert: string;
        attributes?: Record<string, unknown>;
      }>;
      expect(delta.some((d) => d.insert === '强斜体' && Boolean(d.attributes?.bold) && Boolean(d.attributes?.italic))).toBe(true);
      expect(delta.some((d) => d.insert === '已废弃' && Boolean(d.attributes?.strike))).toBe(true);
      const tail = delta.find((d) => d.insert.includes('和普通文本'));
      expect(tail?.attributes?.bold).toBeFalsy();
      expect(tail?.attributes?.italic).toBeFalsy();
      expect(tail?.attributes?.strike).toBeFalsy();

      // Fenced codeBlock language + content
      const codeBlock = frag.get(2) as Y.XmlElement;
      expect(codeBlock.getAttribute('language')).toBe('ts');
      expect(collectXmlText(codeBlock)).toBe('const x = 42;\nconsole.log(x);');

      // GFM table structure
      const table = frag.get(3) as Y.XmlElement;
      expect(table.length).toBe(3); // 1 header + 2 body rows
      const headerRow = table.get(0) as Y.XmlElement;
      expect((headerRow.get(0) as Y.XmlElement).nodeName).toBe('tableHeader');
      const bodyRow = table.get(1) as Y.XmlElement;
      expect((bodyRow.get(0) as Y.XmlElement).nodeName).toBe('tableCell');

      // Task list checked flags
      const taskList = frag.get(4) as Y.XmlElement;
      expect(taskList.length).toBe(2);
      expect((taskList.get(0) as Y.XmlElement).getAttribute('checked')).toBe(true);
      expect((taskList.get(1) as Y.XmlElement).getAttribute('checked')).toBe(false);

      // Admonition callout tone
      const callout = frag.get(5) as Y.XmlElement;
      expect(callout.getAttribute('tone')).toBe('warning');
      expect(collectXmlText(callout)).toContain('关键风险');
      expect(collectXmlText(callout)).toContain('快照备份');

      // Multi-line blockquote merged into one node with both lines
      const bq = frag.get(6) as Y.XmlElement;
      expect(bq.length).toBe(2);
      expect(collectXmlText(bq)).toContain('第一行引用');
      expect(collectXmlText(bq)).toContain('第二行引用');
    } finally {
      ydoc.destroy();
    }
  });

  it('normalizes weak-model Word op aliases and field aliases, stripping leading # from headingMatch', () => {
    expect(normalizeWordOperation({ op: 'add_heading', title: '### 三级章节' })).toEqual({
      op: 'insert_heading',
      level: 3,
      text: '三级章节',
    });
    expect(normalizeWordOperation({ op: 'add_text', content: '一段正文', textAlign: 'center' })).toEqual({
      op: 'insert_paragraph',
      markdown: '一段正文',
      align: 'center',
    });
    expect(normalizeWordOperation({ op: 'replace_all', body: '# 新标题' })).toEqual({
      op: 'replace_all_markdown',
      markdown: '# 新标题',
    });
    expect(
      normalizeWordOperation({ op: 'insert_markdown', heading: '## 第一章', content: '补充说明' }),
    ).toEqual({
      op: 'insert_after_heading',
      headingMatch: '第一章',
      markdown: '补充说明',
    });
    expect(
      normalizeWordOperation({
        op: 'create_table',
        columns: ['项目', '预算'],
        data: [['云服务', '12万']],
        section: '## 成本预算',
      }),
    ).toMatchObject({
      op: 'insert_table',
      headers: ['项目', '预算'],
      rows: [['云服务', '12万']],
      afterHeading: '成本预算',
    });
    expect(
      normalizeWordOperation({ op: 'replace_text', oldText: '旧称', newText: '新称' }),
    ).toEqual({
      op: 'find_replace',
      find: '旧称',
      replace: '新称',
    });
    expect(
      normalizeWordOperation({ op: 'callout', tone: 'alert', title: '警告', text: '注意风险' }),
    ).toEqual({
      op: 'insert_callout',
      tone: 'danger',
      title: '警告',
      text: '注意风险',
    });
    expect(
      normalizeWordOperation({ op: 'add_list', listType: 'todo', items: [{ label: '上线', done: true }] }),
    ).toEqual({
      op: 'insert_list',
      style: 'task',
      items: [{ text: '上线', checked: true }],
    });
    expect(normalizeWordOperation({ op: 'page_break', targetHeading: '# 附录' })).toEqual({
      op: 'insert_page_break',
      afterHeading: '附录',
    });
    expect(
      normalizeWordOperation({ op: 'replace_section', heading: '## 旧章节', body: '全新内容' }),
    ).toEqual({
      op: 'replace_section',
      headingMatch: '旧章节',
      markdown: '全新内容',
    });
  });

  it('executes native Word ops, styled tables, replace_section boundaries, cross-mark find_replace, and heading diagnostics', () => {
    const ydoc = createWordDoc();
    try {
      const res = applyWordOperations(ydoc, [
        { op: 'replace_all_markdown', markdown: '# 综述\n\n初始正文。\n\n## 第一节\n\n旧段落一。\n\n### 子节\n\n子节内容。\n\n## 第二节\n\n保留的第二节。' },
        { op: 'replace_section', headingMatch: '## 第一节', markdown: '全新第一节内容。', keepHeading: true },
        { op: 'insert_callout', tone: 'success', title: '验收通过', text: '全部指标达标', afterHeading: '第二节' },
        { op: 'insert_list', style: 'task', items: [{ text: '回归测试', checked: true }, '发版公告'] },
        { op: 'insert_table', headers: ['项', '值'], rows: [['A', '1'], ['B', '2']], headerBgColor: 'navy', stripeBgColor: '#F8FAFC', colWidths: [180, 120] },
        { op: 'insert_page_break' },
        { op: 'insert_heading', level: 2, text: '附录' },
        { op: 'insert_paragraph', text: '居中说明文字', align: 'center' },
        // Missing heading on insert_after_heading falls back to end with warning
        { op: 'insert_after_heading', headingMatch: '不存在的章节', markdown: '兜底追加内容' },
      ]);

      expect(res.operationsApplied).toBe(9);
      expect(res.warnings?.some((w) => w.includes('不存在的章节') && w.includes('综述'))).toBe(true);

      const frag = ydoc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
      const fullText = collectXmlText(frag);
      expect(fullText).toContain('全新第一节内容');
      expect(fullText).not.toContain('旧段落一');
      expect(fullText).not.toContain('子节内容'); // H3 under H2 was replaced until next H2!
      expect(fullText).toContain('保留的第二节');
      expect(fullText).toContain('验收通过');
      expect(fullText).toContain('兜底追加内容');

      // Verify styled table attributes & pageBreak & paragraph textAlign
      let foundStyledHeader = false;
      let foundStripeCell = false;
      let foundPageBreak = false;
      let foundCenteredPara = false;
      for (let i = 0; i < frag.length; i++) {
        const el = frag.get(i);
        if (!(el instanceof Y.XmlElement)) continue;
        if (el.nodeName === 'pageBreak') foundPageBreak = true;
        if (el.nodeName === 'paragraph' && el.getAttribute('textAlign') === 'center') foundCenteredPara = true;
        if (el.nodeName === 'table') {
          const r0 = el.get(0) as Y.XmlElement;
          const th0 = r0.get(0) as Y.XmlElement;
          if (th0.getAttribute('backgroundColor') === '#1E3A8A') foundStyledHeader = true;
          const r2 = el.get(2) as Y.XmlElement; // 2nd body row (odd bodyIdx=1)
          const td0 = r2.get(0) as Y.XmlElement;
          if (td0.getAttribute('backgroundColor') === '#F8FAFC') foundStripeCell = true;
        }
      }
      expect(foundStyledHeader).toBe(true);
      expect(foundStripeCell).toBe(true);
      expect(foundPageBreak).toBe(true);
      expect(foundCenteredPara).toBe(true);

      // Missing heading on replace_section throws helpful error listing available headings
      expect(() =>
        applyWordOperations(ydoc, [
          { op: 'replace_section', headingMatch: '神秘章节', markdown: '测试' },
        ]),
      ).toThrow(/综述/);

      // Cross-split-XmlText find_replace inside a paragraph
      ydoc.transact(() => {
        const p = new Y.XmlElement('paragraph');
        p.insert(0, [new Y.XmlText('跨节点'), new Y.XmlText('加粗目标'), new Y.XmlText('后缀')]);
        frag.insert(frag.length, [p]);
      });
      const frRes = applyWordOperations(ydoc, [
        { op: 'find_replace', find: '跨节点加粗目标', replace: '已替换目标' },
      ]);
      expect(frRes.summaryLines[0]).toContain('共 1 处');
      expect(collectXmlText(frag)).toContain('已替换目标后缀');
    } finally {
      ydoc.destroy();
    }
  });
});

// ============================================================================
// 2. EXCEL RESILIENCE, FORMULA NORMALIZATION, MACROS & STATIC GUARDRAILS
// ============================================================================

describe('Excel resilience: A1/formula normalization, aliases, macros & static guardrails', () => {
  it('normalizes fullwidth A1 refs and parses them cleanly without breaking quoted sheet spaces', () => {
    expect(normalizeA1Ref('  Ｓｈｅｅｔ１ ！ ａ１ ： ｃ１０  ')).toBe('Sheet1!a1:c10');
    expect(normalizeA1Ref("'Q1 汇总' ！ ＄Ｃ＄１２")).toBe("'Q1 汇总'!$C$12");
    expect(parseA1Cell('＄ｂ＄３')).toEqual({ sheetName: undefined, row: 2, col: 1 });
    expect(parseA1Range('Ｓｈｅｅｔ２ ！ ｂ２ ： ｅ１０')).toEqual({
      sheetName: 'Sheet2',
      startRow: 1,
      startCol: 1,
      endRow: 9,
      endCol: 4,
    });
  });

  it('normalizes Chinese formulas, fullwidth punctuation, smart quotes, and unquoted CJK/spaced sheet refs', () => {
    expect(normalizeExcelFormula('＝求和（Ａ２：Ａ１０）')).toBe('=SUM(A2:A10)');
    expect(normalizeExcelFormula('＝如果（Ｂ２＞１００，“达标：＋１”，“未达标”）')).toBe(
      '=IF(B2>100,"达标：＋１","未达标")',
    );
    expect(
      normalizeExcelFormula(
        '=平均值(B2:B10)+平均(C2:C10)+计数(D2:D10)+最大值(E2:E10)+最小值(F2:F10)+四舍五入(G2,2)',
      ),
    ).toBe('=AVERAGE(B2:B10)+AVERAGE(C2:C10)+COUNT(D2:D10)+MAX(E2:E10)+MIN(F2:F10)+ROUND(G2,2)');
    expect(
      normalizeExcelFormula('=多条件求和(销售明细!C2:C10, 销售明细!A2:A10, "华东")+条件求和(利润表!A2:A5,"A",利润表!B2:B5)'),
    ).toBe("=SUMIFS('销售明细'!C2:C10, '销售明细'!A2:A10, \"华东\")+SUMIF('利润表'!A2:A5,\"A\",'利润表'!B2:B5)");
    expect(
      normalizeExcelFormula('=SUM(Q1 Summary!A2:A10) + "Q1 Summary!A2"', ['Q1 Summary']),
    ).toBe('=SUM(\'Q1 Summary\'!A2:A10) + "Q1 Summary!A2"');
  });

  it('shifts lowercase formula references case-insensitively and normalizes columns to uppercase', () => {
    expect(shiftFormulaReferences('=c2*d2+$a$1', 3, 0)).toBe('=C5*D5+$A$1');
    expect(shiftFormulaReferences('=sum(b2:b10)', 1, 2)).toBe('=sum(D3:D11)');
    expect(shiftFormulaReferences("='B2 Sheet'!a2+log10(b2)", 2, 0)).toBe("='B2 Sheet'!A4+log10(B4)");
  });

  it('normalizes weak-model Excel op aliases, sheet name aliases, and flat style/color aliases', () => {
    expect(
      normalizeSheetOperation({ action: 'set_cell', sheet_name: '利润表', cell: 'Ｂ２', value: 500 }),
    ).toEqual({
      op: 'write_range',
      sheetName: '利润表',
      startCell: 'B2',
      values: [[500]],
    });
    expect(
      normalizeSheetOperation({ type: 'set_formula', worksheet: 'Sheet1', cell: 'E2', formula: '=C2*D2' }),
    ).toEqual({
      op: 'fill_formula',
      sheetName: 'Sheet1',
      sourceCell: 'E2',
      targetRange: 'E2',
      formula: '=C2*D2',
    });
    expect(normalizeSheetOperation({ op: 'add_sheet', tabName: '成本表' })).toEqual({
      op: 'create_sheet',
      name: '成本表',
    });
    expect(
      normalizeSheetOperation({
        op: 'style_range',
        sheetId: 's1',
        range: 'A1:D1',
        bold: true,
        color: 'white',
        backgroundColor: '#00f',
        textAlign: 'center',
        vAlign: 'middle',
        wrap: true,
        numFmt: '0.00%',
      }),
    ).toEqual({
      op: 'format_range',
      sheetName: 's1',
      range: 'A1:D1',
      style: {
        bold: true,
        textColor: 'white',
        bgColor: '#00f',
        align: 'center',
        verticalAlign: 'middle',
        wrapText: true,
        numberFormat: '0.00%',
      },
    });
    expect(
      normalizeSheetOperation({ op: 'chart', type: '饼图', title: '占比', dataRange: 'A1:B5' }),
    ).toMatchObject({ op: 'add_chart', chartType: 'pie', title: '占比', dataRange: 'A1:B5' });
    expect(normalizeSheetOperation({ op: 'freeze', rows: 1, cols: 1 })).toEqual({
      op: 'set_freeze',
      rows: 1,
      cols: 1,
    });
    expect(normalizeSheetOperation({ op: 'autofit', worksheetName: 'Sheet1' })).toEqual({
      op: 'auto_fit',
      sheetName: 'Sheet1',
    });
  });

  it('executes create_styled_table, add_calculated_column, and add_total_row macros with live formulas and colors', () => {
    const ydoc = createSheetDoc();
    try {
      const res = applySheetOperations(ydoc, [
        { op: 'create_sheet', name: '销售表' },
        {
          op: 'create_styled_table',
          sheetName: '销售表',
          headers: ['区域', '单价', '销量'],
          rows: [
            ['华东', 120, 10],
            ['华南', 200, 15],
            ['华北', 150, 8],
          ],
          theme: 'emerald',
          numberFormats: { 单价: '¥#,##0', 销量: '#,##0' },
          totalRow: false,
          freezeHeader: true,
          autoFit: true,
        },
        {
          op: 'add_calculated_column',
          sheetName: '销售表',
          header: '销售额',
          formula: '＝b2*c2',
          numberFormat: '¥#,##0',
        },
        {
          op: 'add_total_row',
          sheetName: '销售表',
          label: '总计',
        },
        { op: 'create_sheet', name: '内置合计表' },
        {
          op: 'create_styled_table',
          sheetName: '内置合计表',
          headers: ['项目', '金额'],
          rows: [
            ['研发', 300],
            ['市场', 200],
          ],
          totalRow: true,
          totalLabel: '合计',
          theme: 'slate',
        },
      ]);

      expect(res.operationsApplied).toBe(6);
      const wb = new UniverYjsModel(ydoc).toWorkbookSnapshot();
      const sh = Object.values(wb.sheets).find((s) => s.name === '销售表')!;
      expect(sh).toBeDefined();
      expect(sh.freeze?.ySplit).toBe(1);
      // Calculated column D has shifted uppercase live formulas
      expect(sh.cellData[0]?.[3]?.v).toBe('销售额');
      expect(sh.cellData[1]?.[3]?.f).toBe('=b2*c2');
      expect(sh.cellData[2]?.[3]?.f).toBe('=B3*C3');
      expect(sh.cellData[3]?.[3]?.f).toBe('=B4*C4');
      // Total row (row 5 -> idx 4) has live =SUM(...) formulas
      expect(sh.cellData[4]?.[0]?.v).toBe('总计');
      expect(sh.cellData[4]?.[1]?.f).toBe('=SUM(B2:B4)');
      expect(sh.cellData[4]?.[2]?.f).toBe('=SUM(C2:C4)');
      expect(sh.cellData[4]?.[3]?.f).toBe('=SUM(D2:D4)');

      const builtInTotalSheet = Object.values(wb.sheets).find((s) => s.name === '内置合计表')!;
      expect(builtInTotalSheet.cellData[3]?.[0]?.v).toBe('合计');
      expect(builtInTotalSheet.cellData[3]?.[1]?.f).toBe('=SUM(B2:B3)');

      // Named color + 3-char hex compilation in format_range
      applySheetOperations(ydoc, [
        {
          op: 'format_range',
          sheetName: '销售表',
          range: 'A1:A1',
          style: { textColor: '#fff', bgColor: 'red' },
        },
      ]);
      const wb2 = new UniverYjsModel(ydoc).toWorkbookSnapshot();
      const sh2 = Object.values(wb2.sheets).find((s) => s.name === '销售表')!;
      const stId = sh2.cellData[0]?.[0]?.s;
      const compiled = stId ? wb2.styles?.[stId] : undefined;
      expect(compiled?.cl).toEqual({ rgb: '#FFFFFF' });
      expect(compiled?.bg).toEqual({ rgb: '#DC2626' });
    } finally {
      ydoc.destroy();
    }
  });

  it('fires static guardrails for missing cross-sheet #REF!, circular refs, unprotected #DIV/0!, static totals, and empty/missing chart ranges', () => {
    const ydoc = createSheetDoc();
    try {
      const res = applySheetOperations(
        ydoc,
        [
          {
            op: 'write_range',
            startCell: 'A1',
            values: [
              ['项目', '分子', '分母', '比率', '跨表', '循环'],
              ['A', 100, 0, '=B2/C2', "='NonExistent'!A1", '=F2+1'],
              ['B', 200, 10, '=IFERROR(B3/C3, 0)', 10, 20],
              ['合计', 300, 10, 0, 0, '=SUM(F2:F4)'],
            ],
          },
        ],
        { dryRun: true },
      );

      expect(res.warnings.some((w) => w.includes('#REF!') && w.includes('NonExistent'))).toBe(true);
      expect(res.warnings.some((w) => w.includes('循环引用') && w.includes('F2'))).toBe(true);
      expect(res.warnings.some((w) => w.includes('循环引用') && w.includes('F4'))).toBe(true);
      expect(res.warnings.some((w) => w.includes('#DIV/0!') && w.includes('D2'))).toBe(true);
      // Protected D3 (=IFERROR(B3/C3, 0)) must NOT be flagged as #DIV/0!
      expect(res.warnings.some((w) => w.includes('#DIV/0!') && w.includes('D3'))).toBe(false);
      // Static total 300 in B4 under 100 & 200 flagged
      expect(res.warnings.some((w) => w.includes('静态汇总值预警') && w.includes('B4'))).toBe(true);

      // Chart referencing empty range on a blank sheet throws clear error
      expect(() =>
        applySheetOperations(
          ydoc,
          [
            { op: 'create_sheet', name: '空白页' },
            { op: 'add_chart', sheetName: '空白页', chartType: 'column', title: '空图表', dataRange: 'A1:C5' },
          ],
          { dryRun: true },
        ),
      ).toThrow(/完全为空/);

      // Chart referencing non-existent sheet throws clear error
      expect(() =>
        applySheetOperations(
          ydoc,
          [{ op: 'add_chart', chartType: 'column', title: '断表图', dataRange: "'幽灵表'!A1:C5" }],
          { dryRun: true },
        ),
      ).toThrow(/not found|幽灵表/);
    } finally {
      ydoc.destroy();
    }
  });
});

// ============================================================================
// 3. PPT RESILIENCE, 5 SEMANTIC TEMPLATES, AUTO-HEAL & LAYOUT AUDIT
// ============================================================================

describe('PPT resilience: 5 semantic templates, aliases, Safe-Canvas Auto-Heal & enhanced audit', () => {
  it('renders all 5 semantic composite slides across light/dark/executive themes with 0 layout issues and 0 warnings', () => {
    const ydoc = createSlideDoc();
    try {
      const res = applySlideOperations(ydoc, [
        {
          op: 'build_cover_slide',
          title: '2026 年度业务增长复盘',
          subtitle: '聚焦协同办公产品力与企业级交付效率',
          presenter: '产品增长团队',
          date: '2026 Q2',
          theme: 'executive',
          notes: '开场 30 秒介绍背景。',
        },
        {
          op: 'build_dashboard_slide',
          title: '核心运营指标总览',
          subtitle: '2026 Q1 实绩 · 同比高速增长',
          theme: 'dark',
          kpis: [
            { label: '活跃团队', value: '1,280', delta: '+42% YoY', tone: 'blue' },
            { label: '付费转化率', value: '18.6%', delta: '+3.2pt', tone: 'green' },
            { label: 'P95 同步延迟', value: '82ms', delta: '-24ms', tone: 'purple' },
            { label: '工单满意度', value: '98.4%', delta: '历史新高', tone: 'amber' },
          ],
          left: {
            kind: 'chart',
            title: '季度营收增长（万元）',
            chartType: 'col',
            categories: ['Q1', 'Q2', 'Q3', 'Q4'],
            series: [{ name: '营收', values: [420, 580, 740, 960] }],
          },
          right: {
            kind: 'table',
            title: '重点区域达成明细',
            headers: ['区域', '营收', '同比'],
            rows: [
              ['华东', '380万', '+46%'],
              ['华南', '290万', '+38%'],
              ['华北', '210万', '+31%'],
            ],
          },
          footer: '数据来源：BI 经营月报（截至 2026-03-31）',
        },
        {
          op: 'build_comparison_slide',
          title: '三种部署架构方案对比',
          subtitle: '面向中大型政企客户的安全与成本权衡',
          theme: 'light',
          columns: [
            { title: '公有云 SaaS', badge: '最快上线', points: ['零运维部署', '按席位弹性扩容', '每周自动升级'] },
            { title: '混合专有云', badge: '推荐方案', highlight: true, points: ['核心数据本地落盘', '满足等保三级要求', '支持私有模型接入'] },
            { title: '全离线私有化', points: ['完全内网隔离', '支持信创生态', '定制交付周期 2 周'] },
          ],
          conclusion: '结论：优先推荐混合专有云架构，兼顾合规底线与敏捷迭代能力。',
        },
        {
          op: 'build_timeline_slide',
          title: '四阶段项目交付路线图',
          subtitle: '12 周完成全员切换与稳定运行',
          theme: 'executive',
          steps: [
            { phase: 'Phase 1 · W1-W2', title: '现状诊断', detail: '梳理现有文档体系与权限模型', metric: '100% 资产盘点' },
            { phase: 'Phase 2 · W3-W6', title: '核心集成', detail: '对接 SSO、组织架构与对象存储', metric: '5 个核心接口' },
            { phase: 'Phase 3 · W7-W9', title: '试点推广', detail: '研发与财务 200 人先行试点', metric: 'NPS ≥ 85' },
            { phase: 'Phase 4 · W10-W12', title: '全员上线', detail: '双轨平滑迁移并建立值班机制', metric: '99.95% SLA' },
          ],
          footer: '里程碑评审会固定每周五下午召开',
        },
        {
          op: 'build_two_column_slide',
          title: '客户反馈洞察与下季度动作',
          theme: 'light',
          left: {
            kind: 'bullets',
            title: '高频客户痛点',
            items: ['跨表公式报错难以定位', 'PPT 手动排布耗时过长', '长合同 PDF 审阅效率低'],
          },
          right: {
            kind: 'cards',
            title: 'Q2 核心应对动作',
            items: ['上线 Excel 静态公式体检引擎', '推出 5 类高颜值语义模板页', '支持 PDF 全量 6 类原生批注'],
          },
          footer: '负责人：协同办公产品部',
        },
      ]);

      expect(res.operationsApplied).toBe(5);
      expect(res.layoutIssues).toEqual([]);
      expect(res.warnings).toEqual([]);

      const slides = new SlidesYjsModel(ydoc).listSlides();
      // Verify timeline slide contains native chevron, roundRect, and connector arrows
      const timelineSlide = slides.find((s) => s.title === '四阶段项目交付路线图');
      expect(timelineSlide).toBeDefined();
      expect(timelineSlide!.elements.some((e) => e.presetGeom === 'chevron')).toBe(true);
      expect(timelineSlide!.elements.some((e) => e.presetGeom === 'roundRect')).toBe(true);
      expect(timelineSlide!.elements.some((e) => e.type === 'line' && e.lineEndArrow === true)).toBe(true);
    } finally {
      ydoc.destroy();
    }
  });

  it('parses formatted numeric strings, Chinese chart types, op aliases, and shifts 0-based slideIndex batches', () => {
    const chartOp = normalizeSlideOperation({
      op: 'create_chart',
      type: '折线图',
      title: '增长趋势',
      labels: ['Q1', 'Q2', 'Q3', 'Q4'],
      series: [{ name: '增幅', data: ['42%', '1,280', '¥500', '+12.5'] }],
    });
    expect(chartOp).toMatchObject({
      op: 'add_chart',
      chartType: 'line',
      series: [{ name: '增幅', values: [42, 1280, 500, 12.5] }],
    });

    expect(normalizeSlideOperation({ op: 'add_chart', chartType: '柱状图', categories: ['A'], series: [{ name: 'S', values: [1] }] })).toMatchObject({ chartType: 'col' });
    expect(normalizeSlideOperation({ op: 'add_chart', chartType: '条形图', categories: ['A'], series: [{ name: 'S', values: [1] }] })).toMatchObject({ chartType: 'bar' });
    expect(normalizeSlideOperation({ op: 'add_chart', chartType: '饼图', categories: ['A'], series: [{ name: 'S', values: [1] }] })).toMatchObject({ chartType: 'pie' });
    expect(normalizeSlideOperation({ op: 'add_chart', chartType: '环形图', categories: ['A'], series: [{ name: 'S', values: [1] }] })).toMatchObject({ chartType: 'doughnut' });
    expect(normalizeSlideOperation({ op: 'add_chart', chartType: '面积图', categories: ['A'], series: [{ name: 'S', values: [1] }] })).toMatchObject({ chartType: 'area' });

    expect(normalizeSlideOperation({ op: 'create_slide', title: '新页' })).toMatchObject({ op: 'add_slide', title: '新页' });
    expect(normalizeSlideOperation({ op: 'add_kpi', label: '收入', value: '¥120万', delta: '+18%' })).toMatchObject({
      op: 'add_element',
      elementType: 'card',
      content: '收入\n¥120万\n+18%',
    });
    expect(normalizeSlideOperation({ op: 'add_arrow', x: 100, y: 200, w: 120, h: 2 })).toMatchObject({
      op: 'add_line',
      endArrow: true,
    });

    const batch = normalizeSlideOperationsBatch([
      { op: 'update_notes', slideIndex: 0, notes: '首页备注' },
      { op: 'add_card', slideIndex: 1, content: '第二页卡片' },
    ]);
    expect(batch.warnings.some((w) => w.includes('0-based'))).toBe(true);
    expect((batch.operations[0] as { slideIndex?: number }).slideIndex).toBe(1);
    expect((batch.operations[1] as { slideIndex?: number }).slideIndex).toBe(2);
  });

  it('auto-heals colliding bodyText placeholders, small <=48px overshoots, and omitted x/y coordinates', () => {
    const ydoc = createSlideDoc();
    try {
      const healed = applySlideOperations(ydoc, [
        {
          op: 'add_slide',
          title: '自愈测试页',
          bodyText: '• 周期 2026 Q1\n• 覆盖 8 个部门',
        },
        // Omitted x/y on multiple elements -> auto-slotted without stacking!
        { op: 'add_element', elementType: 'card', content: 'KPI A\n120%' },
        { op: 'add_element', elementType: 'card', content: 'KPI B\n86ms' },
        {
          op: 'add_chart',
          chartType: 'col',
          title: '自动排布图表',
          categories: ['W1', 'W2'],
          series: [{ name: '数值', values: [10, 20] }],
        },
        // Slight bottom overshoot (y=535, h=30 -> bottom=565, overshoot 25px <= 48px) -> clamped cleanly!
        {
          op: 'add_element',
          elementType: 'text',
          content: '轻微越界注脚',
          x: 40,
          y: 535,
          w: 880,
          h: 30,
          fontSize: 11,
        },
      ]);

      expect(healed.layoutIssues).toEqual([]);
      expect(healed.warnings?.some((w) => w.includes('画布自愈') && w.includes('副标题'))).toBe(true);
      expect(healed.warnings?.some((w) => w.includes('画布自愈') && w.includes('48px'))).toBe(true);

      // Large overflow (> 48px) is NOT silently hidden and MUST be rejected by auditSlideLayout
      const largeOverflow = applySlideOperations(
        ydoc,
        [
          { op: 'add_slide', title: '严重越界页' },
          { op: 'add_element', elementType: 'card', content: '超大溢出', x: 40, y: 480, w: 400, h: 140 },
        ],
        { dryRun: true },
      );
      expect(largeOverflow.layoutIssues?.some((m) => m.includes('版面越界'))).toBe(true);
    } finally {
      ydoc.destroy();
    }
  });

  it('audits tiny unreadable boxes, extreme text-density overflow, and dark-on-dark / light-on-light contrast', () => {
    const audit = auditSlideLayout(
      {
        id: 'sl_audit',
        title: '质检测试',
        background: '#0F172A',
        slideWidth: 960,
        slideHeight: 540,
        elements: [
          {
            id: 'tiny',
            type: 'card',
            x: 40,
            y: 40,
            w: 24,
            h: 12,
            content: '微',
            bgColor: '#EFF6FF',
            textColor: '#1E3A8A',
          },
          {
            id: 'dark_on_dark',
            type: 'text',
            x: 40,
            y: 100,
            w: 300,
            h: 40,
            content: '深底深字看不清',
            bgColor: '#0F172A',
            textColor: '#1E293B',
            fontSize: 14,
          },
          {
            id: 'light_on_light',
            type: 'card',
            x: 40,
            y: 160,
            w: 300,
            h: 40,
            content: '浅底浅字看不清',
            bgColor: '#FFFFFF',
            textColor: '#F1F5F9',
            fontSize: 14,
          },
          {
            id: 'dense',
            type: 'card',
            x: 400,
            y: 100,
            w: 180,
            h: 50,
            content: '这是一段极其冗长且远远超过小卡片可读承载极限的连续正文内容，'.repeat(8),
            bgColor: '#EFF6FF',
            textColor: '#1E3A8A',
            fontSize: 15,
          },
        ],
      },
      1,
    );

    expect(audit.issues.some((i) => i.includes('元素过小'))).toBe(true);
    expect(audit.issues.filter((i) => i.includes('对比度不足')).length).toBe(2);
    expect(audit.warnings.some((w) => w.includes('文字密度过高'))).toBe(true);
  });
});

// ============================================================================
// 4. PDF RESILIENCE: ALL 6 ANNOTATION TYPES, SCALE DETECTION & BATCH STAGGER
// ============================================================================

describe('PDF resilience: 6 annotation types, aliases, coordinate scaling, 0-based page shift & stagger', () => {
  it('normalizes aliases and smart coordinate scales (0..1, % string, 0..100, A4 pt, missing/NaN)', () => {
    // 0..1 kept verbatim
    expect(
      normalizePdfOperation({ op: 'sticky_note', pageNumber: 2, left: 0.12, top: 0.25, content: '核对条款' }),
    ).toMatchObject({ op: 'add_note', page: 2, x: 0.12, y: 0.25, text: '核对条款' });

    // Percentage string "25%" -> 0.25
    expect(
      normalizePdfOperation({ op: 'highlight', pageNum: 1, x: '25%', y: '40%', w: '30%', h: '3%' }),
    ).toMatchObject({ op: 'add_highlight', page: 1, x: 0.25, y: 0.4, width: 0.3, height: 0.03 });

    // 0..100 numeric scale -> /100 + warning
    const pctBatch = normalizePdfOperationsBatch([
      { op: 'underline', p: 1, x: 15, y: 30, width: 40, height: 3, color: 'blue' },
    ]);
    expect(pctBatch.operations[0]).toMatchObject({
      op: 'add_underline',
      page: 1,
      x: 0.15,
      y: 0.3,
      width: 0.4,
      height: 0.03,
      color: '#2563EB',
    });
    expect(pctBatch.warnings.some((w) => w.includes('100'))).toBe(true);

    // A4 point coordinates (> 100) -> divide by 595 x 842 + warning
    const ptBatch = normalizePdfOperationsBatch([
      { op: 'rectangle', page: 1, x: 119, y: 168.4, w: 238, h: 84.2 },
    ]);
    expect(ptBatch.operations[0].op).toBe('add_rect');
    expect(ptBatch.operations[0].x).toBeCloseTo(0.2, 2);
    expect(ptBatch.operations[0].y).toBeCloseTo(0.2, 2);
    expect(ptBatch.operations[0].width).toBeCloseTo(0.4, 2);
    expect(ptBatch.operations[0].height).toBeCloseTo(0.1, 2);
    expect(ptBatch.warnings.some((w) => w.includes('595×842'))).toBe(true);

    // Missing / NaN coordinates -> default (0.08, 0.12)
    expect(normalizePdfOperation({ op: 'stamp', page: 1, x: Number.NaN, text: '已核准' })).toMatchObject({
      op: 'add_stamp',
      page: 1,
      x: 0.08,
      y: 0.12,
      text: '已核准',
    });
  });

  it('detects 0-based page numbers, staggers colliding coordinates, and writes all 6 native annotation types', () => {
    const pdoc = createPdfDoc();
    try {
      const res = applyPdfOperations(
        pdoc,
        [
          { op: 'note', page: 0, text: '风险 1：违约金过高' },
          { op: 'comment', page: 0, text: '风险 2：付款周期过长' },
          { op: 'highlight', page: 0, x: 0.1, y: 0.35, width: 0.4, height: 0.03, textQuote: '违约金按30%计算' },
          { op: 'underline', page: 1, x: 0.1, y: 0.2, width: 0.35, height: 0.025, color: 'blue' },
          { op: 'strikethrough', page: 1, x: 0.1, y: 0.4, width: 0.35, height: 0.025, color: 'red' },
          { op: 'box', page: 1, x: 0.1, y: 0.55, width: 0.5, height: 0.12, strokeWidth: 3 },
          { op: 'stamp', page: 1, x: 0.7, y: 0.8, text: '法务复核通过', opacity: 0.85 },
        ] as never,
        { authorId: 'ai-1', authorName: 'AI 审阅' },
      );

      expect(res.operationsApplied).toBe(7);
      expect(res.warnings?.some((w) => w.includes('0-based'))).toBe(true);
      expect(res.warnings?.some((w) => w.includes('错峰排布'))).toBe(true);

      const anns = new PdfYjsModel(pdoc).listAnnotations();
      expect(anns).toHaveLength(7);

      // Page 0 shifted to page 1; page 1 shifted to page 2
      const page1Anns = anns.filter((a) => a.pageNumber === 1);
      const page2Anns = anns.filter((a) => a.pageNumber === 2);
      expect(page1Anns).toHaveLength(3);
      expect(page2Anns).toHaveLength(4);

      // First two notes defaulted to (0.08, 0.12) and got staggered vertically by +0.085
      const notes = page1Anns.filter((a) => a.type === 'freetext');
      expect(notes).toHaveLength(2);
      expect(Math.abs(notes[1].rects[0].y - notes[0].rects[0].y)).toBeCloseTo(0.085, 3);

      // Highlight preserved textQuote
      const hl = page1Anns.find((a) => a.type === 'highlight');
      expect(hl?.textQuote?.exact).toBe('违约金按30%计算');

      // All 6 native PdfAnnotationType kinds persisted
      const types = new Set(anns.map((a) => a.type));
      expect(types).toEqual(new Set(['freetext', 'highlight', 'underline', 'strikeout', 'rect', 'stamp']));
      const rectAnn = page2Anns.find((a) => a.type === 'rect');
      expect(rectAnn?.style.strokeWidth).toBe(3);
      const stampAnn = page2Anns.find((a) => a.type === 'stamp');
      expect(stampAnn?.style.opacity).toBeCloseTo(0.85, 2);
    } finally {
      pdoc.destroy();
    }
  });
});
