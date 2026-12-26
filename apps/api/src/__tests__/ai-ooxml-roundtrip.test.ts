import JSZip from 'jszip';
import { SaxesParser } from 'saxes';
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
  initializeUnifiedYDoc,
  normalizeExcelFormula,
  normalizePdfOperationsBatch,
  normalizeSlideOperationsBatch,
  normalizeWordOperation,
  normalizedRectToPdfPointsWithBox,
} from '@online-office/shared-schema';
import { parseDocxHighFidelity } from '../docx-importer.js';
import { populateSlideYDocFromPptxHighFidelity } from '../pptx-importer.js';
import { populateSheetYDocFromXlsxHighFidelity } from '../xlsx-importer.js';
import { exportTipTapJsonToDocxBlob } from '../../../web/src/exporters/docxExporter.js';
import { exportSlidesToPptxBlob } from '../../../web/src/exporters/pptxExporter.js';
import { exportXlsx } from '../../../web/src/exporters/xlsxExporter.js';

/**
 * Converts a Yjs ProseMirror `Y.XmlFragment` into standard TipTap JSON so it can be fed
 * directly into `exportTipTapJsonToDocxBlob` without requiring a browser DOM.
 */
function yXmlNodeToTipTapJson(node: Y.XmlElement | Y.XmlText): unknown[] {
  if (node instanceof Y.XmlText) {
    const deltas = node.toDelta() as Array<{ insert?: unknown; attributes?: Record<string, unknown> }>;
    const out: unknown[] = [];
    for (const d of deltas) {
      if (typeof d.insert !== 'string' || d.insert.length === 0) continue;
      const marks: Array<{ type: string; attrs?: Record<string, unknown> }> = [];
      if (d.attributes && typeof d.attributes === 'object') {
        for (const [key, val] of Object.entries(d.attributes)) {
          if (val === false || val === null || val === undefined) continue;
          if (val && typeof val === 'object') {
            marks.push({ type: key, attrs: val as Record<string, unknown> });
          } else {
            marks.push({ type: key });
          }
        }
      }
      out.push({
        type: 'text',
        text: d.insert,
        ...(marks.length > 0 ? { marks } : {}),
      });
    }
    return out;
  }

  const attrs = node.getAttributes();
  const content: unknown[] = [];
  for (let i = 0; i < node.length; i++) {
    const ch = node.get(i);
    if (ch instanceof Y.XmlElement || ch instanceof Y.XmlText) {
      content.push(...yXmlNodeToTipTapJson(ch));
    }
  }
  return [
    {
      type: node.nodeName,
      ...(Object.keys(attrs).length > 0 ? { attrs } : {}),
      ...(content.length > 0 ? { content } : {}),
    },
  ];
}

function yXmlFragmentToTipTapJson(frag: Y.XmlFragment): { type: 'doc'; content: unknown[] } {
  const content: unknown[] = [];
  for (let i = 0; i < frag.length; i++) {
    const ch = frag.get(i);
    if (ch instanceof Y.XmlElement || ch instanceof Y.XmlText) {
      content.push(...yXmlNodeToTipTapJson(ch));
    }
  }
  return { type: 'doc', content };
}

async function assertAllZipXmlWellFormed(zip: JSZip): Promise<void> {
  const xmlEntries = zip.file(/\.(?:xml|rels)$/);
  expect(xmlEntries.length).toBeGreaterThan(0);
  for (const entry of xmlEntries) {
    const xmlStr = await entry.async('string');
    const parser = new SaxesParser({ xmlns: true });
    parser.on('error', (err) => {
      throw new Error(`Malformed XML in ${entry.name}: ${err.message}`);
    });
    parser.write(xmlStr).close();
  }
}

describe('End-to-End AI -> Y.Doc -> OOXML Binary Export -> XML Audit -> High-Fidelity Re-Import', () => {
  // --------------------------------------------------------------------------
  // 1. Word (.docx) Full Roundtrip
  // --------------------------------------------------------------------------
  it('roundtrips AI Word ops (headings, GFM table, callout, task list, code block, page break, TOC) through DOCX export & re-import', async () => {
    const ydoc = new Y.Doc();
    initializeUnifiedYDoc(ydoc, {
      docId: 'e2e-word-1',
      docType: 'doc',
      title: '2026 Q1 技术交付报告',
    });

    const rawWordOps = [
      { op: 'insert_heading', level: 2, text: '核心交付成果' },
      {
        op: 'append_markdown',
        markdown: [
          '本季度完成全部协同与智能底座升级。',
          '',
          '| 子系统 | 负责人 | 验收状态 |',
          '| --- | --- | --- |',
          '| JSON 修复器 | 工程师B | 已通过 |',
          '| OOXML 往返 | 工程师A | 已通过 |',
          '',
          '```ts',
          'export const VERIFIED_ROUNDTRIP = true;',
          '```',
        ].join('\n'),
      },
      {
        op: 'insert_callout',
        tone: 'warning',
        title: '上线前风控检查',
        text: '高危写操作必须先通过 dryRun 预演并留存快照。',
      },
      {
        op: 'insert_list',
        style: 'task',
        items: [
          { text: '完成权限红线回归验收', checked: true },
          { text: '完成生产灰度放量', checked: false },
        ],
      },
      {
        op: 'insert_table',
        headers: ['指标', '目标值', '实际值'],
        rows: [
          ['可用性', '99.95%', '99.99%'],
          ['同步延迟', '<100ms', '74ms'],
        ],
        headerBgColor: '#1E3A8A',
        stripeBgColor: '#F8FAFC',
      },
      { op: 'insert_page_break' },
      { op: 'insert_heading', level: 2, text: '下季度展望' },
      { op: 'insert_paragraph', text: '聚焦多文档联合分析与自动化巡检。' },
      { op: 'generate_toc' },
    ];

    const normalizedOps = rawWordOps.map((o) => normalizeWordOperation(o));
    const applyRes = applyWordOperations(ydoc, normalizedOps, { origin: 'ai-e2e-test' });
    expect(applyRes.operationsApplied).toBe(rawWordOps.length);

    const frag = ydoc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
    const docJson = yXmlFragmentToTipTapJson(frag);
    const blob = await exportTipTapJsonToDocxBlob(docJson);
    const buf = Buffer.from(await blob.arrayBuffer());

    // Strict ZIP & XML audit
    const zip = await JSZip.loadAsync(buf);
    await assertAllZipXmlWellFormed(zip);
    const documentXml = await zip.file('word/document.xml')!.async('string');

    expect(documentXml).toContain('核心交付成果');
    expect(documentXml).toContain('上线前风控检查');
    expect(documentXml).toContain('FFFBEB'); // warning callout shading
    expect(documentXml).toContain('D97706'); // warning callout accent border
    expect(documentXml).toContain('☑ ');
    expect(documentXml).toContain('☐ ');
    expect(documentXml).toContain('VERIFIED_ROUNDTRIP');
    expect(documentXml).toContain('<w:br w:type="page"/>');
    expect(documentXml).toContain('1E3A8A'); // styled table header fill
    expect(documentXml).toContain('目录导航');

    // Verify ZERO duplicate <w:pPr> inside any <w:p>
    const paraMatches = documentXml.match(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/g) ?? [];
    expect(paraMatches.length).toBeGreaterThan(5);
    for (const pXml of paraMatches) {
      const pPrCount = (pXml.match(/<w:pPr>/g) ?? []).length;
      expect(pPrCount).toBeLessThanOrEqual(1);
    }

    // High-fidelity re-import into a fresh Y.Doc
    const reimported = new Y.Doc();
    try {
      const parsed = await parseDocxHighFidelity({ ydoc: reimported, buffer: buf });
      expect(parsed.tableCount).toBeGreaterThanOrEqual(2);
      const reFrag = reimported.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
      reFrag.insert(0, parsed.elements);
      const serialized = reFrag.toString();
      expect(serialized).toContain('核心交付成果');
      expect(serialized).toContain('上线前风控检查');
      expect(serialized).toContain('VERIFIED_ROUNDTRIP');
      expect(serialized).toContain('完成权限红线回归验收');
      expect(serialized).toContain('下季度展望');
    } finally {
      reimported.destroy();
      ydoc.destroy();
    }
  });

  // --------------------------------------------------------------------------
  // 2. Excel (.xlsx) 3-Sheet Financial Model Roundtrip
  // --------------------------------------------------------------------------
  it('roundtrips AI 3-sheet Excel financial model (styled table, fullwidth formula repair, total row, summary sheet, column + combo charts) through XLSX export & re-import', async () => {
    const ydoc = new Y.Doc();
    initializeUnifiedYDoc(ydoc, {
      docId: 'e2e-xlsx-1',
      docType: 'sheet',
      title: '2026财务经营模型',
    });
    new UniverYjsModel(ydoc).renameSheet('sheet_01', '营收明细');

    // Verify fullwidth-chaos formula normalizer directly
    const repairedGrowthFormula = normalizeExcelFormula('＝IFERROR（（C2－B2）／B2，0）', ['营收明细']);
    expect(repairedGrowthFormula.startsWith('=')).toBe(true);
    expect(repairedGrowthFormula).not.toMatch(/[＝（）－／，]/);

    const applyRes = applySheetOperations(
      ydoc,
      [
        // Sheet 1: styled table + repaired calculated column + total row + auto_fit
        {
          op: 'create_styled_table',
          sheetName: '营收明细',
          startCell: 'A1',
          headers: ['部门', 'Q1营收', 'Q2营收', 'Q2成本'],
          rows: [
            ['华东', 1200, 1560, 780],
            ['华南', 980, 1180, 610],
            ['华北', 860, 1040, 540],
            ['华东', 420, 510, 260],
          ],
          theme: 'business',
          freezeHeader: true,
          autoFit: true,
        },
        {
          op: 'add_calculated_column',
          sheetName: '营收明细',
          header: '环比增速',
          formula: '＝IFERROR（（C2－B2）／B2，0）',
          numberFormat: '0.0%;-0.0%;"—"',
        },
        {
          op: 'add_total_row',
          sheetName: '营收明细',
          label: '总计',
        },
        // Sheet 2: live SUMIF summary sheet + column chart
        {
          op: 'create_summary_sheet',
          sourceSheetName: '营收明细',
          targetSheetName: '部门汇总',
          groupByCol: 'A',
          valueCols: ['B', 'C'],
          aggregation: 'SUM',
          headerRow: 1,
        },
        {
          op: 'add_chart',
          sheetName: '部门汇总',
          chartType: 'column',
          title: '各部门 Q1/Q2 汇总营收',
          dataRange: 'A1:C4',
          showDataLabels: true,
        },
        { op: 'auto_fit', sheetName: '部门汇总' },
        // Sheet 3: executive dashboard with cross-sheet formulas + combo chart + freeze
        { op: 'create_sheet', name: '经营看板' },
        {
          op: 'write_range',
          sheetName: '经营看板',
          startCell: 'A1',
          values: [
            ['季度阶段', '总营收(万)', '毛利率'],
            ['Q1 实际', 3460, 0.46],
            ['Q2 实际', 4290, 0.49],
            ['Q3 预测', 4950, 0.51],
            ['引用总营收', "='营收明细'!C6", "=IFERROR(('营收明细'!C6-'营收明细'!D6)/'营收明细'!C6, 0)"],
          ],
        },
        {
          op: 'add_chart',
          sheetName: '经营看板',
          chartType: 'combo',
          title: '营收规模与毛利率双轴趋势',
          categoriesRange: 'A2:A4',
          series: [
            { name: '总营收(万)', valuesRange: 'B2:B4', seriesType: 'column', yAxis: 'left' },
            { name: '毛利率', valuesRange: 'C2:C4', seriesType: 'line', yAxis: 'right' },
          ],
          showLegend: true,
        },
        { op: 'set_freeze', sheetName: '经营看板', rows: 1, cols: 0 },
        { op: 'auto_fit', sheetName: '经营看板' },
      ],
      { origin: 'ai-e2e-test' },
    );
    expect(applyRes.operationsApplied).toBeGreaterThanOrEqual(10);

    const snap = new UniverYjsModel(ydoc).toWorkbookSnapshot();
    expect(snap.sheetOrder).toHaveLength(3);
    expect(snap.charts?.length).toBe(2);

    const exported = await exportXlsx(snap);
    expect(exported.nativeCount).toBe(2);
    expect(exported.fallbackCount).toBe(0);

    const zip = await JSZip.loadAsync(exported.buffer);
    await assertAllZipXmlWellFormed(zip);

    // Verify native charts XML exist (column + combo dual-axis)
    const chart1Xml = await zip.file('xl/charts/chart1.xml')!.async('string');
    const chart2Xml = await zip.file('xl/charts/chart2.xml')!.async('string');
    const allChartXml = `${chart1Xml}\n${chart2Xml}`;
    expect(allChartXml).toContain('<c:barChart>');
    expect(allChartXml).toContain('<c:lineChart>');

    // Verify live <f> formulas and freeze pane in worksheet XMLs
    const wsFiles = zip.file(/^xl\/worksheets\/sheet\d+\.xml$/);
    expect(wsFiles).toHaveLength(3);
    const allWsXml = (await Promise.all(wsFiles.map((f) => f.async('string')))).join('\n');
    expect(allWsXml).toContain('<f>IFERROR(');
    expect(allWsXml).toContain('<f>SUM(');
    expect(allWsXml).toContain('<f>SUMIF(');
    expect(allWsXml).toContain('<pane ');

    // High-fidelity re-import into fresh Y.Doc
    const reimported = new Y.Doc();
    try {
      await populateSheetYDocFromXlsxHighFidelity({
        ydoc: reimported,
        docId: 'e2e-xlsx-reimport',
        title: '2026财务经营模型',
        buffer: Buffer.from(exported.buffer),
      });
      const reSnap = new UniverYjsModel(reimported).toWorkbookSnapshot();
      expect(reSnap.sheetOrder).toHaveLength(3);
      const sheetNames = reSnap.sheetOrder.map((id) => reSnap.sheets[id].name);
      expect(sheetNames).toEqual(['营收明细', '部门汇总', '经营看板']);

      // Verify formulas & freeze pane survived re-import
      const detailSheet = Object.values(reSnap.sheets).find((s) => s.name === '营收明细')!;
      expect(detailSheet.freeze?.ySplit).toBe(1);
      const detailFormulas: string[] = [];
      for (const rowObj of Object.values(detailSheet.cellData)) {
        for (const cell of Object.values(rowObj)) {
          if (cell.f) detailFormulas.push(cell.f);
        }
      }
      expect(detailFormulas.some((f) => f.startsWith('=IFERROR('))).toBe(true);
      expect(detailFormulas.some((f) => f.startsWith('=SUM('))).toBe(true);
      expect(reSnap.charts?.length ?? 0).toBeGreaterThanOrEqual(2);
    } finally {
      reimported.destroy();
      ydoc.destroy();
    }
  });

  // --------------------------------------------------------------------------
  // 3. PowerPoint (.pptx) 4-Slide Executive Deck Roundtrip
  // --------------------------------------------------------------------------
  it('roundtrips AI 4-slide executive PPT deck (cover, dashboard, comparison, timeline) through PPTX export & re-import with zero out-of-bounds EMUs', async () => {
    const ydoc = new Y.Doc();
    initializeUnifiedYDoc(ydoc, {
      docId: 'e2e-pptx-1',
      docType: 'slide',
      title: '2026战略复盘',
    });

    const rawSlideOps = [
      {
        op: 'build_cover_slide',
        title: '2026 Q1 战略复盘与 Q2 规划',
        subtitle: '全套件智能化升级与企业级交付验收',
        presenter: '架构与产品委员会',
        date: '2026年4月',
        theme: 'executive',
        notes: '封面开场白：聚焦 Q1 三项关键成果与 Q2 落地节奏。',
      },
      {
        op: 'build_dashboard_slide',
        title: '协同效率同比提升 42%，研发与产品领跑',
        subtitle: '统计周期：2026 Q1',
        theme: 'light',
        kpis: [
          { label: '效率提升', value: '+42.8%', delta: '环比 +8.2pp', tone: 'blue' },
          { label: '月活协作者', value: '1,480', delta: '同比 +31%', tone: 'green' },
          { label: '同步延迟', value: '74ms', delta: '下降 28ms', tone: 'purple' },
        ],
        left: {
          kind: 'chart',
          chartType: 'col',
          title: '月度协同编辑量',
          categories: ['1月', '2月', '3月'],
          series: [{ name: '编辑量', values: [5120, 7930, 10240], color: '#2563EB' }],
        },
        right: {
          kind: 'table',
          headers: ['部门', '活跃人数', '效率提升'],
          rows: [
            ['研发部', '486', '+46%'],
            ['产品部', '280', '+39%'],
            ['运营部', '210', '+34%'],
          ],
        },
        footer: '数据口径：企业协同平台 2026 Q1 审计汇总',
        notes: '左侧柱状图呈现连续增长态势，右侧表格展示核心部门贡献。',
      },
      {
        op: 'build_comparison_slide',
        title: '双引擎协作方案对比：自研 CRDT 全面胜出',
        subtitle: '从延迟、离线能力与许可合规三维度评估',
        theme: 'light',
        columns: [
          {
            title: '传统锁表方案',
            badge: '历史架构',
            points: ['多人同时编辑冲突频发', '弱网断线易丢稿', '导出排版失真'],
          },
          {
            title: '自研 Yjs CRDT 引擎',
            badge: '推荐主方案',
            points: ['毫秒级无冲突收敛', '全栈纯 MIT 可私有化闭源商用', '原生 OOXML 双向高保真'],
            highlight: true,
          },
        ],
        conclusion: '结论：全面采用 CRDT 架构并配合纪元号回滚护栏。',
        notes: '重点强调纯宽松许可证与原生 OOXML 往返保真度。',
      },
      {
        op: 'build_timeline_slide',
        title: 'Q2 三阶段交付路线图',
        subtitle: '按月推进关键技术里程碑',
        theme: 'light',
        steps: [
          { phase: '4月', title: '内核加固', detail: '状态机 JSON 修复与全量压测', metric: '0 回归' },
          { phase: '5月', title: '模板体系', detail: '上线全套零重叠专业版式', metric: '5 大模板' },
          { phase: '6月', title: '规模推广', detail: '客户验收与私有化交付', metric: 'SLA 99.99%' },
        ],
        footer: '路线图评审责任人：技术委员会',
        notes: '收尾页明确每个月的可量化验收标准。',
      },
    ];

    const normalized = normalizeSlideOperationsBatch(rawSlideOps);
    const applyRes = applySlideOperations(ydoc, normalized.operations, { origin: 'ai-e2e-test' });
    // High-level builders must guarantee ZERO layout issues!
    expect(applyRes.layoutIssues ?? []).toEqual([]);

    // Export the 4 newly generated executive slides (skip the 2 default starter slides)
    const allSlides = new SlidesYjsModel(ydoc).listSlides();
    const executiveSlides = allSlides.slice(-4);
    expect(executiveSlides).toHaveLength(4);

    // Every element strictly inside 960x540 logical canvas
    for (const slide of executiveSlides) {
      const sw = slide.slideWidth ?? 960;
      const sh = slide.slideHeight ?? 540;
      for (const el of slide.elements) {
        expect(el.x).toBeGreaterThanOrEqual(-1);
        expect(el.y).toBeGreaterThanOrEqual(-1);
        expect(el.x + el.w).toBeLessThanOrEqual(sw + 1);
        expect(el.y + el.h).toBeLessThanOrEqual(sh + 1);
      }
    }

    const blob = await exportSlidesToPptxBlob(executiveSlides, '2026 Q1 战略复盘');
    const buf = Buffer.from(await blob.arrayBuffer());
    const zip = await JSZip.loadAsync(buf);
    await assertAllZipXmlWellFormed(zip);

    // Verify native chart, native table, chevron shapes, and speaker notes XML parts
    const chartParts = zip.file(/^ppt\/charts\/chart\d+\.xml$/);
    expect(chartParts.length).toBeGreaterThanOrEqual(1);
    const chartXml = await chartParts[0].async('string');
    expect(chartXml).toContain('<c:barChart>');

    const presXml = await zip.file('ppt/presentation.xml')!.async('string');
    const sldSzMatch = presXml.match(/<p:sldSz\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"/);
    expect(sldSzMatch).not.toBeNull();
    const maxCx = Number(sldSzMatch![1]);
    const maxCy = Number(sldSzMatch![2]);

    const slideParts = zip.file(/^ppt\/slides\/slide\d+\.xml$/);
    expect(slideParts).toHaveLength(4);
    let combinedSlidesXml = '';
    for (const part of slideParts) {
      const sXml = await part.async('string');
      combinedSlidesXml += `\n${sXml}`;
      // Verify zero out-of-bounds EMUs on every <a:xfrm><a:off .../><a:ext .../></a:xfrm>
      const xfrmRe = /<a:off x="(-?\d+)" y="(-?\d+)"\s*\/>\s*<a:ext cx="(\d+)" cy="(\d+)"\s*\/>/g;
      let xm: RegExpExecArray | null;
      while ((xm = xfrmRe.exec(sXml)) !== null) {
        const ox = Number(xm[1]);
        const oy = Number(xm[2]);
        const cx = Number(xm[3]);
        const cy = Number(xm[4]);
        expect(ox).toBeGreaterThanOrEqual(-10_000);
        expect(oy).toBeGreaterThanOrEqual(-10_000);
        expect(ox + cx).toBeLessThanOrEqual(maxCx + 20_000);
        expect(oy + cy).toBeLessThanOrEqual(maxCy + 20_000);
      }
    }
    expect(combinedSlidesXml).toContain('<a:tbl>');
    expect(combinedSlidesXml).toContain('prst="chevron"');

    const notesParts = zip.file(/^ppt\/notesSlides\/notesSlide\d+\.xml$/);
    expect(notesParts.length).toBeGreaterThanOrEqual(4);
    const allNotesXml = (await Promise.all(notesParts.map((f) => f.async('string')))).join('\n');
    expect(allNotesXml).toContain('封面开场白');

    // High-fidelity re-import into fresh Y.Doc
    const reimported = new Y.Doc();
    try {
      reimported.getMap(YDOC_ROOTS.META).set('docType', 'slide');
      reimported.getMap(YDOC_ROOTS.META).set('title', '2026 Q1 战略复盘');
      await populateSlideYDocFromPptxHighFidelity({ ydoc: reimported, buffer: buf });

      const reSlides = new SlidesYjsModel(reimported).listSlides();
      expect(reSlides).toHaveLength(4);
      const allReEls = reSlides.flatMap((s) => s.elements);
      expect(allReEls.some((e) => e.type === 'chart')).toBe(true);
      expect(allReEls.some((e) => e.type === 'table')).toBe(true);
      expect(allReEls.some((e) => e.presetGeom === 'chevron' || e.shapeKind === 'chevron')).toBe(true);
      expect(reSlides.some((s) => (s.notes ?? '').includes('封面开场白'))).toBe(true);
    } finally {
      reimported.destroy();
      ydoc.destroy();
    }
  });

  // --------------------------------------------------------------------------
  // 4. PDF 6-Type Chaotic Coordinate Normalization & 4-Rotation Matrix
  // --------------------------------------------------------------------------
  it('normalizes chaotic 6-type PDF annotations (pixel, percent, 0-based page, collisions) into clean [0,1] rects and verifies all 4 PDF rotations', () => {
    const ydoc = new Y.Doc();
    initializeUnifiedYDoc(ydoc, {
      docId: 'e2e-pdf-1',
      docType: 'pdf',
      title: '企业采购协议.pdf',
    });

    const chaoticPdfOps = [
      // 0-based page + pixel coordinates (A4 595x842)
      { op: 'add_note', page: 0, x: 120, y: 180, text: '核对甲方主体资格', color: '#FEF08A' },
      // Colliding exact same coords on page 0 -> must stagger vertically (zero pileup!)
      { op: 'add_highlight', page: 0, x: 120, y: 180, width: 240, height: 22, color: '#FDE047' },
      // Percentage coordinates (0..100)
      { op: 'add_underline', page: 0, x: 15, y: 42, width: 55, height: 3, color: '#2563EB' },
      // Normal 0..1 coordinates
      { op: 'add_strikeout', page: 1, x: 0.12, y: 0.35, width: 0.4, height: 0.025, color: '#DC2626' },
      // Out-of-bounds negative / oversized values -> safely clamped
      { op: 'add_rect', page: 1, x: -0.2, y: 0.6, width: 1.5, height: 0.2, text: '签章核验区', color: '#EA580C' },
      // Stamp annotation
      { op: 'add_stamp', page: 1, x: 0.7, y: 0.08, width: 0.22, height: 0.06, text: '已审核', color: '#16A34A' },
    ];

    const normalized = normalizePdfOperationsBatch(chaoticPdfOps);
    expect(normalized.operations).toHaveLength(6);
    expect(normalized.warnings.length).toBeGreaterThan(0);

    const applyRes = applyPdfOperations(ydoc, normalized.operations, {
      authorId: 'reviewer-1',
      authorName: '法务审阅',
      origin: 'ai-e2e-test',
    });
    expect(applyRes.operationsApplied).toBe(6);

    const annotations = new PdfYjsModel(ydoc).listAnnotations();
    expect(annotations).toHaveLength(6);

    // Verify all 6 distinct native PDF annotation types were persisted
    const types = new Set(annotations.map((a) => a.type));
    expect(types).toEqual(new Set(['freetext', 'highlight', 'underline', 'strikeout', 'rect', 'stamp']));

    // Verify zero 0-based pages, zero NaN, every rect strictly inside [0, 1]
    const page1Origins: Array<{ x: number; y: number }> = [];
    for (const ann of annotations) {
      expect(ann.pageNumber).toBeGreaterThanOrEqual(1);
      expect(ann.rects.length).toBeGreaterThan(0);
      for (const rect of ann.rects) {
        expect(Number.isFinite(rect.x)).toBe(true);
        expect(Number.isFinite(rect.y)).toBe(true);
        expect(Number.isFinite(rect.w)).toBe(true);
        expect(Number.isFinite(rect.h)).toBe(true);
        expect(rect.x).toBeGreaterThanOrEqual(0);
        expect(rect.y).toBeGreaterThanOrEqual(0);
        expect(rect.w).toBeGreaterThan(0);
        expect(rect.h).toBeGreaterThan(0);
        expect(rect.x + rect.w).toBeLessThanOrEqual(1.0001);
        expect(rect.y + rect.h).toBeLessThanOrEqual(1.0001);
      }
      if (ann.pageNumber === 1) {
        page1Origins.push({ x: ann.rects[0].x, y: ann.rects[0].y });
      }
    }

    // Verify the two colliding page-1 annotations were staggered (no exact pileup!)
    for (let i = 0; i < page1Origins.length; i++) {
      for (let j = i + 1; j < page1Origins.length; j++) {
        const dist = Math.hypot(page1Origins[i].x - page1Origins[j].x, page1Origins[i].y - page1Origins[j].y);
        expect(dist).toBeGreaterThan(0.01);
      }
    }

    // Verify PDF point projection with non-zero CropBox across ALL 4 rotations (0°, 90°, 180°, 270°)
    const cropBox = { x: 18, y: 24, width: 595, height: 842 };
    for (const rotation of [0, 90, 180, 270] as const) {
      for (const ann of annotations) {
        const ptRect = normalizedRectToPdfPointsWithBox(ann.rects[0], cropBox, rotation);
        expect(Number.isFinite(ptRect.x)).toBe(true);
        expect(Number.isFinite(ptRect.y)).toBe(true);
        expect(Number.isFinite(ptRect.width)).toBe(true);
        expect(Number.isFinite(ptRect.height)).toBe(true);
        expect(ptRect.width).toBeGreaterThan(0);
        expect(ptRect.height).toBeGreaterThan(0);
        expect(ptRect.x).toBeGreaterThanOrEqual(cropBox.x - 0.05);
        expect(ptRect.y).toBeGreaterThanOrEqual(cropBox.y - 0.05);
        expect(ptRect.x + ptRect.width).toBeLessThanOrEqual(cropBox.x + cropBox.width + 0.05);
        expect(ptRect.y + ptRect.height).toBeLessThanOrEqual(cropBox.y + cropBox.height + 0.05);
      }
    }

    ydoc.destroy();
  });
});
