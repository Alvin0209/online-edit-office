import * as Y from 'yjs';
import { type SheetCellData, YDOC_ROOTS } from './types.js';
import { type SheetFreezeConfig, UniverYjsModel } from './univer-bridge.js';

export type ExcelTemplateCategory =
  | '项目管理'
  | '财务预算'
  | '绩效管理'
  | '销售运营'
  | '供应链'
  | '研发测试'
  | '人事行政'
  | '生产制造';

export interface ExcelTemplateMeta {
  id: string;
  name: string;
  category: ExcelTemplateCategory;
  description: string;
  accent: string;
  sheetNames: string[];
  formulaCount: number;
  tags: string[];
  previewHeaders: string[];
  previewRows: string[][];
}

interface TemplateSheetSpec {
  id: string;
  name: string;
  colWidths: number[];
  rowHeights?: Record<number, number>;
  freeze?: SheetFreezeConfig;
  merges?: Array<{ sr: number; er: number; sc: number; ec: number }>;
  cells: Array<{ r: number; c: number; cell: SheetCellData }>;
}

// ============================================================================
// Unified Enterprise Univer Style Palette (Pure MIT, 1:1 Excel Styling)
// ============================================================================
const THIN_BORDER = { s: 1, cl: { rgb: '#CBD5E1' } };
const HEADER_BORDER = { s: 1, cl: { rgb: '#94A3B8' } };
const ALL_BORDERS = { t: THIN_BORDER, b: THIN_BORDER, l: THIN_BORDER, r: THIN_BORDER };
const TOTAL_BORDERS = {
  t: { s: 2, cl: { rgb: '#334155' } },
  b: { s: 2, cl: { rgb: '#334155' } },
  l: THIN_BORDER,
  r: THIN_BORDER,
};

const SHARED_TEMPLATE_STYLES: Record<string, Record<string, unknown>> = {
  title_navy: {
    bg: { rgb: '#1E3A5F' },
    cl: { rgb: '#FFFFFF' },
    bl: 1,
    fs: 14,
    ff: 'Microsoft YaHei',
    ht: 1,
    vt: 2,
  },
  title_teal: {
    bg: { rgb: '#0F766E' },
    cl: { rgb: '#FFFFFF' },
    bl: 1,
    fs: 14,
    ff: 'Microsoft YaHei',
    ht: 1,
    vt: 2,
  },
  title_blue: {
    bg: { rgb: '#1D4ED8' },
    cl: { rgb: '#FFFFFF' },
    bl: 1,
    fs: 14,
    ff: 'Microsoft YaHei',
    ht: 1,
    vt: 2,
  },
  title_orange: {
    bg: { rgb: '#C2410C' },
    cl: { rgb: '#FFFFFF' },
    bl: 1,
    fs: 14,
    ff: 'Microsoft YaHei',
    ht: 1,
    vt: 2,
  },
  title_purple: {
    bg: { rgb: '#6D28D9' },
    cl: { rgb: '#FFFFFF' },
    bl: 1,
    fs: 14,
    ff: 'Microsoft YaHei',
    ht: 1,
    vt: 2,
  },
  subtitle: {
    bg: { rgb: '#F1F5F9' },
    cl: { rgb: '#475569' },
    fs: 10,
    ff: 'Microsoft YaHei',
    ht: 1,
    vt: 2,
  },
  hdr: {
    bg: { rgb: '#E2E8F0' },
    cl: { rgb: '#0F172A' },
    bl: 1,
    fs: 11,
    ff: 'Microsoft YaHei',
    ht: 2,
    vt: 2,
    tb: 3,
    bd: { t: HEADER_BORDER, b: HEADER_BORDER, l: HEADER_BORDER, r: HEADER_BORDER },
  },
  hdr_blue: {
    bg: { rgb: '#DBEAFE' },
    cl: { rgb: '#1E3A8A' },
    bl: 1,
    fs: 11,
    ff: 'Microsoft YaHei',
    ht: 2,
    vt: 2,
    tb: 3,
    bd: { t: HEADER_BORDER, b: HEADER_BORDER, l: HEADER_BORDER, r: HEADER_BORDER },
  },
  hdr_green: {
    bg: { rgb: '#D1FAE5' },
    cl: { rgb: '#065F46' },
    bl: 1,
    fs: 11,
    ff: 'Microsoft YaHei',
    ht: 2,
    vt: 2,
    tb: 3,
    bd: { t: HEADER_BORDER, b: HEADER_BORDER, l: HEADER_BORDER, r: HEADER_BORDER },
  },
  cell: {
    bg: { rgb: '#FFFFFF' },
    cl: { rgb: '#1E293B' },
    fs: 10,
    ff: 'Microsoft YaHei',
    ht: 1,
    vt: 2,
    tb: 3,
    bd: ALL_BORDERS,
  },
  cell_alt: {
    bg: { rgb: '#F8FAFC' },
    cl: { rgb: '#1E293B' },
    fs: 10,
    ff: 'Microsoft YaHei',
    ht: 1,
    vt: 2,
    tb: 3,
    bd: ALL_BORDERS,
  },
  cell_ctr: {
    bg: { rgb: '#FFFFFF' },
    cl: { rgb: '#1E293B' },
    fs: 10,
    ff: 'Microsoft YaHei',
    ht: 2,
    vt: 2,
    bd: ALL_BORDERS,
  },
  cell_ctr_alt: {
    bg: { rgb: '#F8FAFC' },
    cl: { rgb: '#1E293B' },
    fs: 10,
    ff: 'Microsoft YaHei',
    ht: 2,
    vt: 2,
    bd: ALL_BORDERS,
  },
  num: {
    bg: { rgb: '#FFFFFF' },
    cl: { rgb: '#0F172A' },
    fs: 10,
    ff: 'Microsoft YaHei',
    ht: 3,
    vt: 2,
    n: { pattern: '#,##0' },
    bd: ALL_BORDERS,
  },
  num_alt: {
    bg: { rgb: '#F8FAFC' },
    cl: { rgb: '#0F172A' },
    fs: 10,
    ff: 'Microsoft YaHei',
    ht: 3,
    vt: 2,
    n: { pattern: '#,##0' },
    bd: ALL_BORDERS,
  },
  cny: {
    bg: { rgb: '#FFFFFF' },
    cl: { rgb: '#0F172A' },
    fs: 10,
    ff: 'Microsoft YaHei',
    ht: 3,
    vt: 2,
    n: { pattern: '¥#,##0.00' },
    bd: ALL_BORDERS,
  },
  cny_alt: {
    bg: { rgb: '#F8FAFC' },
    cl: { rgb: '#0F172A' },
    fs: 10,
    ff: 'Microsoft YaHei',
    ht: 3,
    vt: 2,
    n: { pattern: '¥#,##0.00' },
    bd: ALL_BORDERS,
  },
  pct: {
    bg: { rgb: '#FFFFFF' },
    cl: { rgb: '#0F766E' },
    bl: 1,
    fs: 10,
    ff: 'Microsoft YaHei',
    ht: 3,
    vt: 2,
    n: { pattern: '0.0%' },
    bd: ALL_BORDERS,
  },
  pct_alt: {
    bg: { rgb: '#F8FAFC' },
    cl: { rgb: '#0F766E' },
    bl: 1,
    fs: 10,
    ff: 'Microsoft YaHei',
    ht: 3,
    vt: 2,
    n: { pattern: '0.0%' },
    bd: ALL_BORDERS,
  },
  badge_ok: {
    bg: { rgb: '#DCFCE7' },
    cl: { rgb: '#166534' },
    bl: 1,
    fs: 10,
    ff: 'Microsoft YaHei',
    ht: 2,
    vt: 2,
    bd: ALL_BORDERS,
  },
  badge_warn: {
    bg: { rgb: '#FEF3C7' },
    cl: { rgb: '#92400E' },
    bl: 1,
    fs: 10,
    ff: 'Microsoft YaHei',
    ht: 2,
    vt: 2,
    bd: ALL_BORDERS,
  },
  badge_blue: {
    bg: { rgb: '#DBEAFE' },
    cl: { rgb: '#1E40AF' },
    bl: 1,
    fs: 10,
    ff: 'Microsoft YaHei',
    ht: 2,
    vt: 2,
    bd: ALL_BORDERS,
  },
  total_lbl: {
    bg: { rgb: '#EEF2FF' },
    cl: { rgb: '#1E3A8A' },
    bl: 1,
    fs: 11,
    ff: 'Microsoft YaHei',
    ht: 2,
    vt: 2,
    bd: TOTAL_BORDERS,
  },
  total_num: {
    bg: { rgb: '#EEF2FF' },
    cl: { rgb: '#1E3A8A' },
    bl: 1,
    fs: 11,
    ff: 'Microsoft YaHei',
    ht: 3,
    vt: 2,
    n: { pattern: '#,##0' },
    bd: TOTAL_BORDERS,
  },
  total_cny: {
    bg: { rgb: '#EEF2FF' },
    cl: { rgb: '#1E3A8A' },
    bl: 1,
    fs: 11,
    ff: 'Microsoft YaHei',
    ht: 3,
    vt: 2,
    n: { pattern: '¥#,##0.00' },
    bd: TOTAL_BORDERS,
  },
  total_pct: {
    bg: { rgb: '#EEF2FF' },
    cl: { rgb: '#0F766E' },
    bl: 1,
    fs: 11,
    ff: 'Microsoft YaHei',
    ht: 3,
    vt: 2,
    n: { pattern: '0.0%' },
    bd: TOTAL_BORDERS,
  },
  kpi_lbl: {
    bg: { rgb: '#F8FAFC' },
    cl: { rgb: '#475569' },
    bl: 1,
    fs: 10,
    ff: 'Microsoft YaHei',
    ht: 2,
    vt: 2,
    bd: ALL_BORDERS,
  },
  kpi_val: {
    bg: { rgb: '#FFFFFF' },
    cl: { rgb: '#1D4ED8' },
    bl: 1,
    fs: 13,
    ff: 'Microsoft YaHei',
    ht: 2,
    vt: 2,
    n: { pattern: '#,##0.##' },
    bd: ALL_BORDERS,
  },
  kpi_cny: {
    bg: { rgb: '#FFFFFF' },
    cl: { rgb: '#0F766E' },
    bl: 1,
    fs: 13,
    ff: 'Microsoft YaHei',
    ht: 2,
    vt: 2,
    n: { pattern: '¥#,##0.00' },
    bd: ALL_BORDERS,
  },
  kpi_pct: {
    bg: { rgb: '#FFFFFF' },
    cl: { rgb: '#059669' },
    bl: 1,
    fs: 13,
    ff: 'Microsoft YaHei',
    ht: 2,
    vt: 2,
    n: { pattern: '0.0%' },
    bd: ALL_BORDERS,
  },
};

function addBannerAndHeader(
  cells: Array<{ r: number; c: number; cell: SheetCellData }>,
  title: string,
  subtitle: string,
  headers: string[],
  titleStyle: string,
  hdrStyle = 'hdr_blue',
): Array<{ sr: number; er: number; sc: number; ec: number }> {
  const lastCol = Math.max(0, headers.length - 1);
  cells.push({ r: 0, c: 0, cell: { v: title, s: titleStyle } });
  cells.push({ r: 1, c: 0, cell: { v: subtitle, s: 'subtitle' } });
  headers.forEach((h, idx) => {
    cells.push({ r: 2, c: idx, cell: { v: h, s: hdrStyle } });
  });
  return [
    { sr: 0, er: 0, sc: 0, ec: lastCol },
    { sr: 1, er: 1, sc: 0, ec: lastCol },
  ];
}

// ============================================================================
// 10 Curated Open-Source Inspired Enterprise Excel Templates (Pure MIT)
// ============================================================================
export const EXCEL_TEMPLATES: ExcelTemplateMeta[] = [
  {
    id: 'project-gantt',
    name: '项目进度甘特图与里程碑追踪表',
    category: '项目管理',
    description: '适用于研发/交付项目排期：自动计算计划工期、延期预警与整体平均进度，附里程碑统计看板。',
    accent: '#1D4ED8',
    sheetNames: ['任务排期追踪', '里程碑总览'],
    formulaCount: 22,
    tags: ['甘特排期', '进度汇总', '自动预警'],
    previewHeaders: ['编号', '任务名称', '负责人', '进度', '状态判定'],
    previewRows: [
      ['T-01', '需求评审与架构设计', '张明', '100%', '已完成'],
      ['T-02', '核心模块协同引擎开发', '李华', '85%', '推进中'],
      ['T-03', '集成压测与灰度发布', '王芳', '40%', '推进中'],
    ],
  },
  {
    id: 'dept-budget',
    name: '年度部门预算与实际支出对比看板',
    category: '财务预算',
    description: '多科目年度预算控制模型：实时核算预算差异、执行率与超支预警，附季度经营汇总表。',
    accent: '#0F766E',
    sheetNames: ['费用预算明细', '费用执行汇总'],
    formulaCount: 28,
    tags: ['预算管控', '超支预警', '货币格式'],
    previewHeaders: ['费用科目', '年度预算', '实际支出', '执行率', '风控状态'],
    previewRows: [
      ['云服务器与存储', '¥240,000', '¥198,500', '82.7%', '正常'],
      ['研发外包与咨询', '¥180,000', '¥192,000', '106.7%', '已超支'],
      ['市场推广与展会', '¥150,000', '¥112,000', '74.7%', '正常'],
    ],
  },
  {
    id: 'team-okr-kpi',
    name: '团队 OKR 与季度 KPI 绩效考核表',
    category: '绩效管理',
    description: '季度目标拆解与绩效打分表：自动校验权重总和=100%、计算加权得分与 S/A/B/C 绩效评级。',
    accent: '#6D28D9',
    sheetNames: ['季度KPI考核', '团队评级分布'],
    formulaCount: 21,
    tags: ['OKR/KPI', '权重校验', '自动评级'],
    previewHeaders: ['考核维度', '权重', '目标值', '达成率', '加权得分'],
    previewRows: [
      ['核心项目按期交付率', '35%', '95%', '98.0%', '34.3'],
      ['线上严重缺陷数控制', '25%', '≤2个', '100.0%', '25.0'],
      ['自动化测试覆盖率', '20%', '85%', '92.0%', '18.4'],
    ],
  },
  {
    id: 'sales-crm',
    name: '销售漏斗 CRM 与回款业绩统计表',
    category: '销售运营',
    description: 'B2B 商机管道与合同回款追踪：自动计算赢单概率加权金额、回款率，并按销售人员 SUMIF 汇总排名。',
    accent: '#C2410C',
    sheetNames: ['商机与回款明细', '销售业绩排名'],
    formulaCount: 29,
    tags: ['CRM漏斗', 'SUMIF汇总', '回款追踪'],
    previewHeaders: ['客户名称', '销售', '合同额', '赢率', '加权预测'],
    previewRows: [
      ['华南智能装备集团', '陈晨', '¥680,000', '100%', '¥680,000'],
      ['东海精密制造', '林涛', '¥420,000', '80%', '¥336,000'],
      ['星辰新能源科技', '陈晨', '¥550,000', '60%', '¥330,000'],
    ],
  },
  {
    id: 'inventory-alert',
    name: '企业进销存与安全库存预警表',
    category: '供应链',
    description: 'SKU 物料出入库动态台账：公式自动核算期末结存、库存总货值，低于安全库存即时提示“需补货”。',
    accent: '#059669',
    sheetNames: ['实时库存台账', '补货预警看板'],
    formulaCount: 26,
    tags: ['进销存', '安全库存', '自动补货'],
    previewHeaders: ['物料编码', '品名规格', '期末结存', '安全库存', '库存状态'],
    previewRows: [
      ['SKU-1001', '伺服电机 750W', '42', '30', '库存充足'],
      ['SKU-1002', '工业光电传感器', '18', '50', '需补货'],
      ['SKU-1003', 'PLC主控模块', '26', '20', '库存充足'],
    ],
  },
  {
    id: 'qa-bug-tracker',
    name: '研发缺陷（Bug）与测试用例跟踪台账',
    category: '研发测试',
    description: '软件质量闭环管理：记录缺陷等级、模块、复现状态与修复工时，自动统计 P0/P1 分布与修复闭环率。',
    accent: '#DC2626',
    sheetNames: ['缺陷跟踪清单', '质量度量看板'],
    formulaCount: 16,
    tags: ['Bug台账', 'COUNTIF统计', '闭环率'],
    previewHeaders: ['编号', '模块', '严重度', '状态', '修复耗时(h)'],
    previewRows: [
      ['BUG-101', '协同网关', 'P0-阻塞', '已关闭', '3.5'],
      ['BUG-102', '表格公式引擎', 'P1-严重', '已修复', '2.0'],
      ['BUG-103', 'PDF批注导出', 'P2-一般', '处理中', '1.5'],
    ],
  },
  {
    id: 'hr-payroll',
    name: '月度员工考勤与薪资核算表',
    category: '人事行政',
    description: 'HR 月度薪酬核算模板：根据基本工资、绩效奖金、加班补贴、社保公积金与扣款自动核算应发与实发薪资。',
    accent: '#2563EB',
    sheetNames: ['月度薪资明细', '部门人力成本'],
    formulaCount: 30,
    tags: ['薪资核算', '社保扣除', '人力成本'],
    previewHeaders: ['姓名', '部门', '应发合计', '五险一金', '实发薪资'],
    previewRows: [
      ['张明', '研发中心', '¥24,800', '¥3,650', '¥20,320'],
      ['李华', '研发中心', '¥21,500', '¥3,200', '¥17,680'],
      ['王芳', '产品部', '¥19,600', '¥2,980', '¥16,110'],
    ],
  },
  {
    id: 'business-quote',
    name: '商务报价单与成本毛利测算表',
    category: '销售运营',
    description: '对外报价与内部毛利同步测算：自动计算折后价、13% 增值税额、含税总价及每项产品毛利率。',
    accent: '#0891B2',
    sheetNames: ['商务报价与毛利测算'],
    formulaCount: 26,
    tags: ['报价单', '增值税', '毛利率'],
    previewHeaders: ['项目名称', '数量', '折后单价', '含税小计', '毛利率'],
    previewRows: [
      ['协同办公企业版授权', '1', '¥114,000', '¥128,820', '66.7%'],
      ['私有化部署与调优', '1', '¥38,000', '¥42,940', '52.6%'],
      ['定制接口开发', '15', '¥2,400', '¥40,680', '50.0%'],
    ],
  },
  {
    id: 'factory-oee',
    name: '智能制造产线 OEE 与设备维保日报',
    category: '生产制造',
    description: 'MOM/MES 车间综合设备效率（OEE）核算表：自动计算时间开动率、性能开动率、良品率与综合 OEE。',
    accent: '#0F766E',
    sheetNames: ['产线OEE日报', '车间达标统计'],
    formulaCount: 29,
    tags: ['产线OEE', '良品率', 'MES制造'],
    previewHeaders: ['产线/机台', '时间开动率', '性能开动率', '良品率', '综合OEE'],
    previewRows: [
      ['SMT-01线', '93.8%', '95.2%', '99.1%', '88.5%'],
      ['CNC-02精加工', '89.6%', '92.0%', '98.4%', '81.1%'],
      ['装配总成A线', '95.8%', '96.5%', '99.5%', '92.0%'],
    ],
  },
  {
    id: 'weekly-shift',
    name: '团队周排班与工时负载分配表',
    category: '项目管理',
    description: '研发/运维团队每周工时计划表：按周一至周日汇总个人总工时、负载饱和度并自动标记超时风险。',
    accent: '#4F46E5',
    sheetNames: ['周排班与负载表'],
    formulaCount: 24,
    tags: ['工时排班', '负载饱和度', '超时预警'],
    previewHeaders: ['成员', '岗位', '周总工时', '饱和度', '负载状态'],
    previewRows: [
      ['张明', '前端负责人', '42', '105.0%', '轻度超载'],
      ['李华', '后端开发', '40', '100.0%', '满负荷'],
      ['王芳', '测试工程师', '36', '90.0%', '健康'],
    ],
  },
];

function buildTemplateSheets(templateId: string): TemplateSheetSpec[] {
  switch (templateId) {
    case 'project-gantt': {
      const cells: Array<{ r: number; c: number; cell: SheetCellData }> = [];
      const merges = addBannerAndHeader(
        cells,
        '项目进度甘特图与里程碑追踪表（2026）',
        '公式自动计算计划天数、剩余工期与状态；支持多人在线协同实时更新进度',
        ['任务编号', '所属阶段', '任务名称', '负责人', '计划人天', '已完成人天', '完成进度', '状态判定', '风险备注'],
        'title_blue',
      );
      const data = [
        ['T-01', '规划阶段', '项目需求调研与PRD评审', '张明', 5, 5, '已完成基线归档'],
        ['T-02', '架构阶段', '协同CRDT存储与网关设计', '李华', 6, 6, '架构评审通过'],
        ['T-03', '研发阶段', '前端多端渲染引擎核心开发', '张明', 14, 13, '进入细节打磨'],
        ['T-04', '研发阶段', '表格公式Worker与模板库', '王芳', 10, 9, '待补充财务模板'],
        ['T-05', '研发阶段', 'PPT/Word高保真OOXML解析', '李华', 12, 12, '1:1视觉对齐完成'],
        ['T-06', '测试阶段', '20人并发复杂数据压测', '赵敏', 6, 4, '压测指标达标中'],
        ['T-07', '上线阶段', '生产私有化部署与运维培训', '陈晨', 5, 1, '等待测试验收报告'],
      ];
      data.forEach((row, i) => {
        const r = 3 + i;
        const alt = i % 2 === 1;
        const cs = alt ? 'cell_alt' : 'cell';
        const ctr = alt ? 'cell_ctr_alt' : 'cell_ctr';
        const ns = alt ? 'num_alt' : 'num';
        const ps = alt ? 'pct_alt' : 'pct';
        const excelR = r + 1;
        cells.push(
          { r, c: 0, cell: { v: row[0], s: ctr } },
          { r, c: 1, cell: { v: row[1], s: ctr } },
          { r, c: 2, cell: { v: row[2], s: cs } },
          { r, c: 3, cell: { v: row[3], s: ctr } },
          { r, c: 4, cell: { v: row[4], s: ns } },
          { r, c: 5, cell: { v: row[5], s: ns } },
          { r, c: 6, cell: { f: `=IF(E${excelR}=0,0,F${excelR}/E${excelR})`, s: ps } },
          { r, c: 7, cell: { f: `=IF(G${excelR}>=1,"已完成",IF(G${excelR}>=0.5,"推进中","待提速"))`, s: 'badge_blue' } },
          { r, c: 8, cell: { v: row[6], s: cs } },
        );
      });
      const tr = 3 + data.length;
      cells.push(
        { r: tr, c: 0, cell: { v: '合计 / 均值', s: 'total_lbl' } },
        { r: tr, c: 1, cell: { f: `=COUNTA(C4:C${tr})&"项任务"`, s: 'total_lbl' } },
        { r: tr, c: 2, cell: { v: '整体项目投入与综合完成度', s: 'total_lbl' } },
        { r: tr, c: 3, cell: { v: '-', s: 'total_lbl' } },
        { r: tr, c: 4, cell: { f: `=SUM(E4:E${tr})`, s: 'total_num' } },
        { r: tr, c: 5, cell: { f: `=SUM(F4:F${tr})`, s: 'total_num' } },
        { r: tr, c: 6, cell: { f: `=F${tr + 1}/E${tr + 1}`, s: 'total_pct' } },
        { r: tr, c: 7, cell: { f: `=COUNTIF(H4:H${tr},"已完成")&"项已完成"`, s: 'total_lbl' } },
        { r: tr, c: 8, cell: { v: '自动联动计算', s: 'total_lbl' } },
      );

      const s2Cells: Array<{ r: number; c: number; cell: SheetCellData }> = [];
      const s2Merges = addBannerAndHeader(
        s2Cells,
        '项目关键指标与里程碑看板',
        '所有汇总数据通过跨工作表公式实时同步',
        ['关键度量指标', '实时计算结果', '指标说明'],
        'title_navy',
      );
      const kpis: Array<[string, string, string, string]> = [
        ['总任务数', `=COUNTA('任务排期追踪'!C4:C10)`, 'kpi_val', '当前纳入追踪的计划任务总数'],
        ['已完成任务数', `=COUNTIF('任务排期追踪'!H4:H10,"已完成")`, 'kpi_val', '完成进度达到 100% 的任务数'],
        ['总投入计划人天', `=SUM('任务排期追踪'!E4:E10)`, 'kpi_val', '全部任务估算工时之和'],
        ['综合完成率', `='任务排期追踪'!G11`, 'kpi_pct', '已完成人天 ÷ 计划总人天'],
      ];
      kpis.forEach(([label, formula, style, desc], i) => {
        const r = 3 + i;
        s2Cells.push(
          { r, c: 0, cell: { v: label, s: 'kpi_lbl' } },
          { r, c: 1, cell: { f: formula, s: style } },
          { r, c: 2, cell: { v: desc, s: 'cell' } },
        );
      });

      return [
        {
          id: 'sheet_01',
          name: '任务排期追踪',
          colWidths: [92, 100, 230, 88, 96, 106, 98, 98, 190],
          rowHeights: { 0: 36, 1: 24, 2: 32 },
          freeze: { xSplit: 0, ySplit: 3, startRow: 3, startColumn: 0 },
          merges,
          cells,
        },
        {
          id: 'sheet_02',
          name: '里程碑总览',
          colWidths: [180, 140, 320],
          rowHeights: { 0: 36, 1: 24, 2: 32 },
          merges: s2Merges,
          cells: s2Cells,
        },
      ];
    }

    case 'dept-budget': {
      const cells: Array<{ r: number; c: number; cell: SheetCellData }> = [];
      const merges = addBannerAndHeader(
        cells,
        '2026 年度部门预算与实际支出对比表',
        '修改预算或实际支出后，差异额、执行率与超支风控状态自动重算',
        ['科目编号', '费用科目', '归属类别', '年度预算(¥)', '实际支出(¥)', '预算结余(¥)', '执行率', '风控预警'],
        'title_teal',
        'hdr_green',
      );
      const rows = [
        ['B-01', '云服务器与对象存储', '基础设施', 240000, 198500],
        ['B-02', '软件订阅与安全证书', '基础设施', 85000, 76200],
        ['B-03', '研发外包与技术咨询', '研发费用', 180000, 192000],
        ['B-04', '测试设备与硬件采购', '研发费用', 120000, 94500],
        ['B-05', '市场推广与行业展会', '市场费用', 150000, 112000],
        ['B-06', '团队培训与差旅招待', '行政运营', 90000, 68400],
        ['B-07', '办公耗材与日常福利', '行政运营', 60000, 51200],
      ];
      rows.forEach((row, i) => {
        const r = 3 + i;
        const alt = i % 2 === 1;
        const excelR = r + 1;
        cells.push(
          { r, c: 0, cell: { v: row[0], s: alt ? 'cell_ctr_alt' : 'cell_ctr' } },
          { r, c: 1, cell: { v: row[1], s: alt ? 'cell_alt' : 'cell' } },
          { r, c: 2, cell: { v: row[2], s: alt ? 'cell_ctr_alt' : 'cell_ctr' } },
          { r, c: 3, cell: { v: row[3], s: alt ? 'cny_alt' : 'cny' } },
          { r, c: 4, cell: { v: row[4], s: alt ? 'cny_alt' : 'cny' } },
          { r, c: 5, cell: { f: `=D${excelR}-E${excelR}`, s: alt ? 'cny_alt' : 'cny' } },
          { r, c: 6, cell: { f: `=IF(D${excelR}=0,0,E${excelR}/D${excelR})`, s: alt ? 'pct_alt' : 'pct' } },
          { r, c: 7, cell: { f: `=IF(E${excelR}>D${excelR},"已超支",IF(G${excelR}>=0.85,"临近预警","正常可控"))`, s: 'badge_warn' } },
        );
      });
      const tr = 3 + rows.length;
      cells.push(
        { r: tr, c: 0, cell: { v: '年度总计', s: 'total_lbl' } },
        { r: tr, c: 1, cell: { v: '全部科目合计', s: 'total_lbl' } },
        { r: tr, c: 2, cell: { f: `=COUNTIF(H4:H${tr},"已超支")&"项超支"`, s: 'total_lbl' } },
        { r: tr, c: 3, cell: { f: `=SUM(D4:D${tr})`, s: 'total_cny' } },
        { r: tr, c: 4, cell: { f: `=SUM(E4:E${tr})`, s: 'total_cny' } },
        { r: tr, c: 5, cell: { f: `=SUM(F4:F${tr})`, s: 'total_cny' } },
        { r: tr, c: 6, cell: { f: `=E${tr + 1}/D${tr + 1}`, s: 'total_pct' } },
        { r: tr, c: 7, cell: { f: `=IF(F${tr + 1}<0,"总预算超支","总预算安全")`, s: 'total_lbl' } },
      );

      const s2: Array<{ r: number; c: number; cell: SheetCellData }> = [];
      const s2Merges = addBannerAndHeader(
        s2,
        '按费用大类预算执行汇总（SUMIF 跨表联动）',
        '自动按类别汇总年度预算与实际支出',
        ['费用大类', '类别预算(¥)', '实际支出(¥)', '类别结余(¥)', '执行率'],
        'title_navy',
      );
      ['基础设施', '研发费用', '市场费用', '行政运营'].forEach((cat, i) => {
        const r = 3 + i;
        const er = r + 1;
        s2.push(
          { r, c: 0, cell: { v: cat, s: 'cell_ctr' } },
          { r, c: 1, cell: { f: `=SUMIF('费用预算明细'!C4:C10,A${er},'费用预算明细'!D4:D10)`, s: 'cny' } },
          { r, c: 2, cell: { f: `=SUMIF('费用预算明细'!C4:C10,A${er},'费用预算明细'!E4:E10)`, s: 'cny' } },
          { r, c: 3, cell: { f: `=B${er}-C${er}`, s: 'cny' } },
          { r, c: 4, cell: { f: `=IF(B${er}=0,0,C${er}/B${er})`, s: 'pct' } },
        );
      });

      return [
        {
          id: 'sheet_01',
          name: '费用预算明细',
          colWidths: [92, 196, 108, 126, 126, 126, 98, 112],
          rowHeights: { 0: 36, 1: 24, 2: 32 },
          freeze: { xSplit: 0, ySplit: 3, startRow: 3, startColumn: 0 },
          merges,
          cells,
        },
        {
          id: 'sheet_02',
          name: '费用执行汇总',
          colWidths: [140, 140, 140, 140, 110],
          rowHeights: { 0: 36, 1: 24, 2: 32 },
          merges: s2Merges,
          cells: s2,
        },
      ];
    }

    case 'team-okr-kpi': {
      const cells: Array<{ r: number; c: number; cell: SheetCellData }> = [];
      const merges = addBannerAndHeader(
        cells,
        '季度 OKR 与 KPI 绩效考核评分表',
        '支持自动校验权重合计 100%、按权重折算得分并评定 S/A/B/C 等级',
        ['维度', '关键结果(KR) / 指标描述', '权重', '自评分(100)', '主管评分(100)', '综合得分', '加权得分', '单项评价'],
        'title_purple',
      );
      const rows = [
        ['项目交付', '核心版本按里程碑高质量上线，延期率为 0', 0.35, 94, 96],
        ['质量保障', '线上 P0 事故数为 0，自动化回归通过率 ≥98%', 0.25, 92, 95],
        ['技术创新', '完成前端渲染性能优化，核心页面稳定 60FPS', 0.2, 90, 92],
        ['团队协作', '沉淀组件文档、代码评审与新人带教贡献', 0.1, 88, 90],
        ['客户满意', '业务方需求响应及时，季度满意度调研 ≥90分', 0.1, 91, 93],
      ];
      rows.forEach((row, i) => {
        const r = 3 + i;
        const alt = i % 2 === 1;
        const er = r + 1;
        cells.push(
          { r, c: 0, cell: { v: row[0], s: alt ? 'cell_ctr_alt' : 'cell_ctr' } },
          { r, c: 1, cell: { v: row[1], s: alt ? 'cell_alt' : 'cell' } },
          { r, c: 2, cell: { v: row[2], s: alt ? 'pct_alt' : 'pct' } },
          { r, c: 3, cell: { v: row[3], s: alt ? 'num_alt' : 'num' } },
          { r, c: 4, cell: { v: row[4], s: alt ? 'num_alt' : 'num' } },
          { r, c: 5, cell: { f: `=D${er}*0.3+E${er}*0.7`, s: alt ? 'num_alt' : 'num' } },
          { r, c: 6, cell: { f: `=F${er}*C${er}`, s: alt ? 'num_alt' : 'num' } },
          { r, c: 7, cell: { f: `=IF(F${er}>=95,"S-卓越",IF(F${er}>=88,"A-优秀",IF(F${er}>=75,"B-良好","C-待改进")))`, s: 'badge_ok' } },
        );
      });
      const tr = 3 + rows.length;
      cells.push(
        { r: tr, c: 0, cell: { v: '综合结果', s: 'total_lbl' } },
        { r: tr, c: 1, cell: { f: `=IF(ABS(SUM(C4:C${tr})-1)<0.001,"权重校验通过(100%)","注意：权重合计不为100%")`, s: 'total_lbl' } },
        { r: tr, c: 2, cell: { f: `=SUM(C4:C${tr})`, s: 'total_pct' } },
        { r: tr, c: 3, cell: { f: `=AVERAGE(D4:D${tr})`, s: 'total_num' } },
        { r: tr, c: 4, cell: { f: `=AVERAGE(E4:E${tr})`, s: 'total_num' } },
        { r: tr, c: 5, cell: { f: `=AVERAGE(F4:F${tr})`, s: 'total_num' } },
        { r: tr, c: 6, cell: { f: `=SUM(G4:G${tr})`, s: 'total_num' } },
        { r: tr, c: 7, cell: { f: `=IF(G${tr + 1}>=93,"最终评级：S",IF(G${tr + 1}>=85,"最终评级：A","最终评级：B"))`, s: 'total_lbl' } },
      );

      const s2: Array<{ r: number; c: number; cell: SheetCellData }> = [];
      const s2Merges = addBannerAndHeader(
        s2,
        '绩效评级标准与结果概览',
        '依据季度加权总分自动输出最终绩效等级',
        ['汇总项', '当前数值', '评定规则说明'],
        'title_navy',
      );
      s2.push(
        { r: 3, c: 0, cell: { v: '加权最终总分', s: 'kpi_lbl' } },
        { r: 3, c: 1, cell: { f: `='季度KPI考核'!G9`, s: 'kpi_val' } },
        { r: 3, c: 2, cell: { v: '自评占30% + 主管评占70%，再按各维度权重求和', s: 'cell' } },
        { r: 4, c: 0, cell: { v: '最高单项得分', s: 'kpi_lbl' } },
        { r: 4, c: 1, cell: { f: `=MAX('季度KPI考核'!F4:F8)`, s: 'kpi_val' } },
        { r: 4, c: 2, cell: { v: '用于识别员工最突出的核心优势维度', s: 'cell' } },
        { r: 5, c: 0, cell: { v: '最低单项得分', s: 'kpi_lbl' } },
        { r: 5, c: 1, cell: { f: `=MIN('季度KPI考核'!F4:F8)`, s: 'kpi_val' } },
        { r: 5, c: 2, cell: { v: '用于制定下季度重点改进与发展计划', s: 'cell' } },
      );

      return [
        {
          id: 'sheet_01',
          name: '季度KPI考核',
          colWidths: [104, 280, 82, 102, 108, 96, 96, 120],
          rowHeights: { 0: 36, 1: 24, 2: 32 },
          freeze: { xSplit: 0, ySplit: 3, startRow: 3, startColumn: 0 },
          merges,
          cells,
        },
        {
          id: 'sheet_02',
          name: '团队评级分布',
          colWidths: [160, 140, 340],
          rowHeights: { 0: 36, 1: 24, 2: 32 },
          merges: s2Merges,
          cells: s2,
        },
      ];
    }

    case 'sales-crm': {
      const cells: Array<{ r: number; c: number; cell: SheetCellData }> = [];
      const merges = addBannerAndHeader(
        cells,
        'B2B 销售漏斗 CRM 与回款业绩统计表',
        '自动计算概率加权预测金额、回款率，并在第二张表按销售代表 SUMIF 汇总排名',
        ['商机号', '客户名称', '销售代表', '所处阶段', '合同金额(¥)', '赢单率', '加权预测(¥)', '已回款(¥)', '回款率'],
        'title_orange',
      );
      const rows = [
        ['OPP-01', '华南智能装备集团', '陈晨', '已签约', 680000, 1.0, 544000],
        ['OPP-02', '东海精密制造', '林涛', '商务谈判', 420000, 0.8, 0],
        ['OPP-03', '星辰新能源科技', '陈晨', '方案演示', 550000, 0.6, 0],
        ['OPP-04', '中科工业互联', '周凯', '已签约', 360000, 1.0, 360000],
        ['OPP-05', '大湾区自动化股份', '林涛', '已签约', 490000, 1.0, 294000],
        ['OPP-06', '恒信医疗器械', '周凯', '需求确认', 280000, 0.4, 0],
      ];
      rows.forEach((row, i) => {
        const r = 3 + i;
        const alt = i % 2 === 1;
        const er = r + 1;
        cells.push(
          { r, c: 0, cell: { v: row[0], s: alt ? 'cell_ctr_alt' : 'cell_ctr' } },
          { r, c: 1, cell: { v: row[1], s: alt ? 'cell_alt' : 'cell' } },
          { r, c: 2, cell: { v: row[2], s: alt ? 'cell_ctr_alt' : 'cell_ctr' } },
          { r, c: 3, cell: { v: row[3], s: row[3] === '已签约' ? 'badge_ok' : 'badge_blue' } },
          { r, c: 4, cell: { v: row[4], s: alt ? 'cny_alt' : 'cny' } },
          { r, c: 5, cell: { v: row[5], s: alt ? 'pct_alt' : 'pct' } },
          { r, c: 6, cell: { f: `=E${er}*F${er}`, s: alt ? 'cny_alt' : 'cny' } },
          { r, c: 7, cell: { v: row[6], s: alt ? 'cny_alt' : 'cny' } },
          { r, c: 8, cell: { f: `=IF(E${er}=0,0,H${er}/E${er})`, s: alt ? 'pct_alt' : 'pct' } },
        );
      });
      const tr = 3 + rows.length;
      cells.push(
        { r: tr, c: 0, cell: { v: '合计', s: 'total_lbl' } },
        { r: tr, c: 1, cell: { f: `=COUNTA(B4:B${tr})&"个商机"`, s: 'total_lbl' } },
        { r: tr, c: 2, cell: { v: '-', s: 'total_lbl' } },
        { r: tr, c: 3, cell: { f: `=COUNTIF(D4:D${tr},"已签约")&"单已签"`, s: 'total_lbl' } },
        { r: tr, c: 4, cell: { f: `=SUM(E4:E${tr})`, s: 'total_cny' } },
        { r: tr, c: 5, cell: { f: `=AVERAGE(F4:F${tr})`, s: 'total_pct' } },
        { r: tr, c: 6, cell: { f: `=SUM(G4:G${tr})`, s: 'total_cny' } },
        { r: tr, c: 7, cell: { f: `=SUM(H4:H${tr})`, s: 'total_cny' } },
        { r: tr, c: 8, cell: { f: `=H${tr + 1}/E${tr + 1}`, s: 'total_pct' } },
      );

      const s2: Array<{ r: number; c: number; cell: SheetCellData }> = [];
      const s2Merges = addBannerAndHeader(
        s2,
        '销售代表业绩汇总（SUMIF 跨表联动）',
        '按销售人员实时统计商机数、加权预测额与已回款业绩',
        ['销售代表', '跟进商机数', '商机总额(¥)', '加权预测额(¥)', '已回款金额(¥)', '回款达成率'],
        'title_navy',
      );
      ['陈晨', '林涛', '周凯'].forEach((rep, i) => {
        const r = 3 + i;
        const er = r + 1;
        s2.push(
          { r, c: 0, cell: { v: rep, s: 'cell_ctr' } },
          { r, c: 1, cell: { f: `=COUNTIF('商机与回款明细'!C4:C9,A${er})`, s: 'num' } },
          { r, c: 2, cell: { f: `=SUMIF('商机与回款明细'!C4:C9,A${er},'商机与回款明细'!E4:E9)`, s: 'cny' } },
          { r, c: 3, cell: { f: `=SUMIF('商机与回款明细'!C4:C9,A${er},'商机与回款明细'!G4:G9)`, s: 'cny' } },
          { r, c: 4, cell: { f: `=SUMIF('商机与回款明细'!C4:C9,A${er},'商机与回款明细'!H4:H9)`, s: 'cny' } },
          { r, c: 5, cell: { f: `=IF(C${er}=0,0,E${er}/C${er})`, s: 'pct' } },
        );
      });

      return [
        {
          id: 'sheet_01',
          name: '商机与回款明细',
          colWidths: [88, 178, 90, 96, 122, 82, 122, 122, 92],
          rowHeights: { 0: 36, 1: 24, 2: 32 },
          freeze: { xSplit: 0, ySplit: 3, startRow: 3, startColumn: 0 },
          merges,
          cells,
        },
        {
          id: 'sheet_02',
          name: '销售业绩排名',
          colWidths: [110, 108, 136, 136, 136, 112],
          rowHeights: { 0: 36, 1: 24, 2: 32 },
          merges: s2Merges,
          cells: s2,
        },
      ];
    }

    case 'inventory-alert': {
      const cells: Array<{ r: number; c: number; cell: SheetCellData }> = [];
      const merges = addBannerAndHeader(
        cells,
        '企业进销存与安全库存预警台账',
        '输入入库/出库数量，系统自动核算期末结存、库存总价值并触发补货提醒',
        ['SKU编码', '物料品名与规格', '期初库存', '本月入库', '本月出库', '期末结存', '安全库存', '采购单价(¥)', '库存货值(¥)', '库存状态'],
        'title_teal',
        'hdr_green',
      );
      const rows = [
        ['SKU-1001', '伺服电机 750W', 35, 25, 18, 30, 1680],
        ['SKU-1002', '工业光电传感器', 40, 10, 32, 50, 145],
        ['SKU-1003', 'PLC主控模块 32路', 22, 15, 11, 20, 2450],
        ['SKU-1004', '直线导轨 1200mm', 60, 40, 52, 45, 520],
        ['SKU-1005', '工业触控屏 10.1寸', 15, 5, 12, 15, 1890],
        ['SKU-1006', '气动电磁阀组', 80, 30, 45, 40, 210],
      ];
      rows.forEach((row, i) => {
        const r = 3 + i;
        const alt = i % 2 === 1;
        const er = r + 1;
        cells.push(
          { r, c: 0, cell: { v: row[0], s: alt ? 'cell_ctr_alt' : 'cell_ctr' } },
          { r, c: 1, cell: { v: row[1], s: alt ? 'cell_alt' : 'cell' } },
          { r, c: 2, cell: { v: row[2], s: alt ? 'num_alt' : 'num' } },
          { r, c: 3, cell: { v: row[3], s: alt ? 'num_alt' : 'num' } },
          { r, c: 4, cell: { v: row[4], s: alt ? 'num_alt' : 'num' } },
          { r, c: 5, cell: { f: `=C${er}+D${er}-E${er}`, s: alt ? 'num_alt' : 'num' } },
          { r, c: 6, cell: { v: row[5], s: alt ? 'num_alt' : 'num' } },
          { r, c: 7, cell: { v: row[6], s: alt ? 'cny_alt' : 'cny' } },
          { r, c: 8, cell: { f: `=F${er}*H${er}`, s: alt ? 'cny_alt' : 'cny' } },
          { r, c: 9, cell: { f: `=IF(F${er}<G${er},"需补货","库存充足")`, s: 'badge_warn' } },
        );
      });
      const tr = 3 + rows.length;
      cells.push(
        { r: tr, c: 0, cell: { v: '汇总', s: 'total_lbl' } },
        { r: tr, c: 1, cell: { f: `=COUNTA(A4:A${tr})&"种物料"`, s: 'total_lbl' } },
        { r: tr, c: 2, cell: { f: `=SUM(C4:C${tr})`, s: 'total_num' } },
        { r: tr, c: 3, cell: { f: `=SUM(D4:D${tr})`, s: 'total_num' } },
        { r: tr, c: 4, cell: { f: `=SUM(E4:E${tr})`, s: 'total_num' } },
        { r: tr, c: 5, cell: { f: `=SUM(F4:F${tr})`, s: 'total_num' } },
        { r: tr, c: 6, cell: { f: `=SUM(G4:G${tr})`, s: 'total_num' } },
        { r: tr, c: 7, cell: { v: '-', s: 'total_lbl' } },
        { r: tr, c: 8, cell: { f: `=SUM(I4:I${tr})`, s: 'total_cny' } },
        { r: tr, c: 9, cell: { f: `=COUNTIF(J4:J${tr},"需补货")&"项预警"`, s: 'total_lbl' } },
      );

      const s2: Array<{ r: number; c: number; cell: SheetCellData }> = [];
      const s2Merges = addBannerAndHeader(
        s2,
        '库存健康与补货预警概览',
        '实时汇总仓库货值与缺货物料数量',
        ['监控指标', '实时数值', '建议动作'],
        'title_navy',
      );
      s2.push(
        { r: 3, c: 0, cell: { v: '库存总货值', s: 'kpi_lbl' } },
        { r: 3, c: 1, cell: { f: `='实时库存台账'!I10`, s: 'kpi_cny' } },
        { r: 3, c: 2, cell: { v: '按当前期末结存 × 采购单价实时计算', s: 'cell' } },
        { r: 4, c: 0, cell: { v: '触发补货预警SKU数', s: 'kpi_lbl' } },
        { r: 4, c: 1, cell: { f: `=COUNTIF('实时库存台账'!J4:J9,"需补货")`, s: 'kpi_val' } },
        { r: 4, c: 2, cell: { v: '请及时向采购部发起补货单', s: 'cell' } },
      );

      return [
        {
          id: 'sheet_01',
          name: '实时库存台账',
          colWidths: [96, 178, 86, 86, 86, 86, 86, 108, 120, 96],
          rowHeights: { 0: 36, 1: 24, 2: 32 },
          freeze: { xSplit: 0, ySplit: 3, startRow: 3, startColumn: 0 },
          merges,
          cells,
        },
        {
          id: 'sheet_02',
          name: '补货预警看板',
          colWidths: [170, 150, 300],
          rowHeights: { 0: 36, 1: 24, 2: 32 },
          merges: s2Merges,
          cells: s2,
        },
      ];
    }

    case 'qa-bug-tracker': {
      const cells: Array<{ r: number; c: number; cell: SheetCellData }> = [];
      const merges = addBannerAndHeader(
        cells,
        '研发缺陷（Bug）与质量回归跟踪台账',
        '实时统计 P0/P1/P2 分布、关闭率与平均修复工时',
        ['缺陷ID', '所属模块', '缺陷标题摘要', '严重级别', '经办人', '当前状态', '修复耗时(h)'],
        'title_navy',
      );
      const rows = [
        ['BUG-101', '协同网关', '断网重连后旧纪元缓存拦截校验', 'P0-阻塞', '李华', '已关闭', 3.5],
        ['BUG-102', '表格引擎', '5000行批量粘贴公式重算耗时优化', 'P1-严重', '张明', '已关闭', 4.0],
        ['BUG-103', 'PPT引擎', '原生横向柱状图标签顺序对齐', 'P1-严重', '张明', '已关闭', 2.5],
        ['BUG-104', 'PDF批注', '中文便利贴导出边缘裁切修复', 'P1-严重', '王芳', '已关闭', 2.0],
        ['BUG-105', 'Word排版', '合并单元格表格底纹样式继承', 'P2-一般', '赵敏', '处理中', 1.5],
        ['BUG-106', '权限体系', '评论者角色隐藏上传替换按钮', 'P2-一般', '陈晨', '待验证', 1.0],
      ];
      rows.forEach((row, i) => {
        const r = 3 + i;
        const alt = i % 2 === 1;
        cells.push(
          { r, c: 0, cell: { v: row[0], s: alt ? 'cell_ctr_alt' : 'cell_ctr' } },
          { r, c: 1, cell: { v: row[1], s: alt ? 'cell_ctr_alt' : 'cell_ctr' } },
          { r, c: 2, cell: { v: row[2], s: alt ? 'cell_alt' : 'cell' } },
          { r, c: 3, cell: { v: row[3], s: row[3] === 'P0-阻塞' ? 'badge_warn' : 'badge_blue' } },
          { r, c: 4, cell: { v: row[4], s: alt ? 'cell_ctr_alt' : 'cell_ctr' } },
          { r, c: 5, cell: { v: row[5], s: row[5] === '已关闭' ? 'badge_ok' : 'badge_warn' } },
          { r, c: 6, cell: { v: row[6], s: alt ? 'num_alt' : 'num' } },
        );
      });
      const tr = 3 + rows.length;
      cells.push(
        { r: tr, c: 0, cell: { v: '汇总', s: 'total_lbl' } },
        { r: tr, c: 1, cell: { f: `=COUNTA(A4:A${tr})&"条缺陷"`, s: 'total_lbl' } },
        { r: tr, c: 2, cell: { f: `="已关闭 "&COUNTIF(F4:F${tr},"已关闭")&" 条"`, s: 'total_lbl' } },
        { r: tr, c: 3, cell: { f: `="P0: "&COUNTIF(D4:D${tr},"P0-阻塞")`, s: 'total_lbl' } },
        { r: tr, c: 4, cell: { v: '平均耗时', s: 'total_lbl' } },
        { r: tr, c: 5, cell: { f: `=COUNTIF(F4:F${tr},"已关闭")/COUNTA(A4:A${tr})`, s: 'total_pct' } },
        { r: tr, c: 6, cell: { f: `=AVERAGE(G4:G${tr})`, s: 'total_num' } },
      );

      const s2: Array<{ r: number; c: number; cell: SheetCellData }> = [];
      const s2Merges = addBannerAndHeader(
        s2,
        '版本质量度量看板',
        '实时汇总缺陷闭环率与严重度分布',
        ['质量指标', '实时数值', '发布准入门槛'],
        'title_blue',
      );
      s2.push(
        { r: 3, c: 0, cell: { v: '缺陷总数', s: 'kpi_lbl' } },
        { r: 3, c: 1, cell: { f: `=COUNTA('缺陷跟踪清单'!A4:A9)`, s: 'kpi_val' } },
        { r: 3, c: 2, cell: { v: '本迭代累计登记缺陷总数', s: 'cell' } },
        { r: 4, c: 0, cell: { v: 'P0 阻塞级遗留数', s: 'kpi_lbl' } },
        { r: 4, c: 1, cell: { f: `=COUNTIF('缺陷跟踪清单'!D4:D9,"P0-阻塞")-COUNTIF('缺陷跟踪清单'!F4:F9,"已关闭")`, s: 'kpi_val' } },
        { r: 4, c: 2, cell: { v: '发布门槛：P0 遗留必须 ≤ 0', s: 'cell' } },
        { r: 5, c: 0, cell: { v: '缺陷关闭闭环率', s: 'kpi_lbl' } },
        { r: 5, c: 1, cell: { f: `='缺陷跟踪清单'!F10`, s: 'kpi_pct' } },
        { r: 5, c: 2, cell: { v: '上线前建议达到 90% 以上', s: 'cell' } },
      );

      return [
        {
          id: 'sheet_01',
          name: '缺陷跟踪清单',
          colWidths: [92, 108, 280, 98, 86, 94, 104],
          rowHeights: { 0: 36, 1: 24, 2: 32 },
          freeze: { xSplit: 0, ySplit: 3, startRow: 3, startColumn: 0 },
          merges,
          cells,
        },
        {
          id: 'sheet_02',
          name: '质量度量看板',
          colWidths: [170, 140, 300],
          rowHeights: { 0: 36, 1: 24, 2: 32 },
          merges: s2Merges,
          cells: s2,
        },
      ];
    }

    case 'hr-payroll': {
      const cells: Array<{ r: number; c: number; cell: SheetCellData }> = [];
      const merges = addBannerAndHeader(
        cells,
        '月度员工考勤与薪资核算明细表',
        '自动核算应发合计、五险一金个人代扣及实发薪资，附部门人力成本汇总表',
        ['工号', '姓名', '部门', '基本薪资(¥)', '绩效奖金(¥)', '餐交补贴(¥)', '应发合计(¥)', '社保公积金(¥)', '个税预扣(¥)', '实发薪资(¥)'],
        'title_blue',
      );
      const rows = [
        ['E001', '张明', '研发中心', 19000, 4800, 1000, 3650, 830],
        ['E002', '李华', '研发中心', 16500, 4000, 1000, 3200, 620],
        ['E003', '王芳', '产品设计部', 15000, 3600, 1000, 2980, 510],
        ['E004', '赵敏', '测试质量部', 14000, 3200, 1000, 2750, 420],
        ['E005', '陈晨', '市场销售部', 13500, 5200, 1000, 2820, 540],
      ];
      rows.forEach((row, i) => {
        const r = 3 + i;
        const alt = i % 2 === 1;
        const er = r + 1;
        cells.push(
          { r, c: 0, cell: { v: row[0], s: alt ? 'cell_ctr_alt' : 'cell_ctr' } },
          { r, c: 1, cell: { v: row[1], s: alt ? 'cell_ctr_alt' : 'cell_ctr' } },
          { r, c: 2, cell: { v: row[2], s: alt ? 'cell_ctr_alt' : 'cell_ctr' } },
          { r, c: 3, cell: { v: row[3], s: alt ? 'cny_alt' : 'cny' } },
          { r, c: 4, cell: { v: row[4], s: alt ? 'cny_alt' : 'cny' } },
          { r, c: 5, cell: { v: row[5], s: alt ? 'cny_alt' : 'cny' } },
          { r, c: 6, cell: { f: `=SUM(D${er}:F${er})`, s: alt ? 'cny_alt' : 'cny' } },
          { r, c: 7, cell: { v: row[6], s: alt ? 'cny_alt' : 'cny' } },
          { r, c: 8, cell: { v: row[7], s: alt ? 'cny_alt' : 'cny' } },
          { r, c: 9, cell: { f: `=G${er}-H${er}-I${er}`, s: alt ? 'cny_alt' : 'cny' } },
        );
      });
      const tr = 3 + rows.length;
      cells.push(
        { r: tr, c: 0, cell: { v: '合计', s: 'total_lbl' } },
        { r: tr, c: 1, cell: { f: `=COUNTA(B4:B${tr})&"人"`, s: 'total_lbl' } },
        { r: tr, c: 2, cell: { v: '全员汇总', s: 'total_lbl' } },
        { r: tr, c: 3, cell: { f: `=SUM(D4:D${tr})`, s: 'total_cny' } },
        { r: tr, c: 4, cell: { f: `=SUM(E4:E${tr})`, s: 'total_cny' } },
        { r: tr, c: 5, cell: { f: `=SUM(F4:F${tr})`, s: 'total_cny' } },
        { r: tr, c: 6, cell: { f: `=SUM(G4:G${tr})`, s: 'total_cny' } },
        { r: tr, c: 7, cell: { f: `=SUM(H4:H${tr})`, s: 'total_cny' } },
        { r: tr, c: 8, cell: { f: `=SUM(I4:I${tr})`, s: 'total_cny' } },
        { r: tr, c: 9, cell: { f: `=SUM(J4:J${tr})`, s: 'total_cny' } },
      );

      const s2: Array<{ r: number; c: number; cell: SheetCellData }> = [];
      const s2Merges = addBannerAndHeader(
        s2,
        '部门人力成本汇总（SUMIF 自动统计）',
        '按部门汇总人数、应发薪资总额与实发总额',
        ['部门名称', '在编人数', '应发总额(¥)', '实发总额(¥)'],
        'title_navy',
      );
      ['研发中心', '产品设计部', '测试质量部', '市场销售部'].forEach((dept, i) => {
        const r = 3 + i;
        const er = r + 1;
        s2.push(
          { r, c: 0, cell: { v: dept, s: 'cell_ctr' } },
          { r, c: 1, cell: { f: `=COUNTIF('月度薪资明细'!C4:C8,A${er})`, s: 'num' } },
          { r, c: 2, cell: { f: `=SUMIF('月度薪资明细'!C4:C8,A${er},'月度薪资明细'!G4:G8)`, s: 'cny' } },
          { r, c: 3, cell: { f: `=SUMIF('月度薪资明细'!C4:C8,A${er},'月度薪资明细'!J4:J8)`, s: 'cny' } },
        );
      });

      return [
        {
          id: 'sheet_01',
          name: '月度薪资明细',
          colWidths: [74, 84, 108, 112, 112, 106, 116, 116, 106, 118],
          rowHeights: { 0: 36, 1: 24, 2: 32 },
          freeze: { xSplit: 0, ySplit: 3, startRow: 3, startColumn: 0 },
          merges,
          cells,
        },
        {
          id: 'sheet_02',
          name: '部门人力成本',
          colWidths: [140, 100, 140, 140],
          rowHeights: { 0: 36, 1: 24, 2: 32 },
          merges: s2Merges,
          cells: s2,
        },
      ];
    }

    case 'business-quote': {
      const cells: Array<{ r: number; c: number; cell: SheetCellData }> = [];
      const merges = addBannerAndHeader(
        cells,
        '企业级商务报价单与内部毛利测算表',
        '支持自动核算折后未税价、13% 增值税额、含税总计及单项/综合毛利率',
        ['序号', '产品/服务项', '数量', '标准单价(¥)', '折扣', '未税小计(¥)', '含税总价(13%)', '内部成本(¥)', '毛利率'],
        'title_teal',
        'hdr_blue',
      );
      const rows = [
        [1, '云协办公协同平台企业版授权', 1, 120000, 0.95, 38000],
        [2, '私有化集群部署与性能调优', 1, 40000, 0.95, 18000],
        [3, '企业单点登录与OA系统集成（人天）', 15, 2500, 0.96, 18000],
        [4, '年度 7×24 原厂技术维保服务', 1, 24000, 1.0, 9000],
      ];
      rows.forEach((row, i) => {
        const r = 3 + i;
        const alt = i % 2 === 1;
        const er = r + 1;
        cells.push(
          { r, c: 0, cell: { v: row[0], s: alt ? 'cell_ctr_alt' : 'cell_ctr' } },
          { r, c: 1, cell: { v: row[1], s: alt ? 'cell_alt' : 'cell' } },
          { r, c: 2, cell: { v: row[2], s: alt ? 'num_alt' : 'num' } },
          { r, c: 3, cell: { v: row[3], s: alt ? 'cny_alt' : 'cny' } },
          { r, c: 4, cell: { v: row[4], s: alt ? 'pct_alt' : 'pct' } },
          { r, c: 5, cell: { f: `=C${er}*D${er}*E${er}`, s: alt ? 'cny_alt' : 'cny' } },
          { r, c: 6, cell: { f: `=F${er}*1.13`, s: alt ? 'cny_alt' : 'cny' } },
          { r, c: 7, cell: { v: row[5], s: alt ? 'cny_alt' : 'cny' } },
          { r, c: 8, cell: { f: `=IF(F${er}=0,0,(F${er}-H${er})/F${er})`, s: alt ? 'pct_alt' : 'pct' } },
        );
      });
      const tr = 3 + rows.length;
      cells.push(
        { r: tr, c: 0, cell: { v: '总计', s: 'total_lbl' } },
        { r: tr, c: 1, cell: { v: '整单商务报价汇总与综合毛利率', s: 'total_lbl' } },
        { r: tr, c: 2, cell: { f: `=SUM(C4:C${tr})`, s: 'total_num' } },
        { r: tr, c: 3, cell: { v: '-', s: 'total_lbl' } },
        { r: tr, c: 4, cell: { v: '-', s: 'total_lbl' } },
        { r: tr, c: 5, cell: { f: `=SUM(F4:F${tr})`, s: 'total_cny' } },
        { r: tr, c: 6, cell: { f: `=SUM(G4:G${tr})`, s: 'total_cny' } },
        { r: tr, c: 7, cell: { f: `=SUM(H4:H${tr})`, s: 'total_cny' } },
        { r: tr, c: 8, cell: { f: `=(F${tr + 1}-H${tr + 1})/F${tr + 1}`, s: 'total_pct' } },
      );

      return [
        {
          id: 'sheet_01',
          name: '商务报价与毛利测算',
          colWidths: [64, 240, 74, 114, 78, 124, 128, 118, 96],
          rowHeights: { 0: 36, 1: 24, 2: 32 },
          freeze: { xSplit: 0, ySplit: 3, startRow: 3, startColumn: 0 },
          merges,
          cells,
        },
      ];
    }

    case 'factory-oee': {
      const cells: Array<{ r: number; c: number; cell: SheetCellData }> = [];
      const merges = addBannerAndHeader(
        cells,
        '智能制造产线 OEE（设备综合效率）日报表',
        'OEE = 时间开动率 × 性能开动率 × 良品率，自动标定世界级（≥85%）达标状态',
        ['产线/机台', '计划时长(分)', '停机时长(分)', '实际产量', '理论产能', '良品数', '时间开动率', '性能开动率', '良品率', '综合OEE', '达标判定'],
        'title_navy',
        'hdr_green',
      );
      const rows = [
        ['SMT-01 贴片线', 480, 30, 4284, 4500, 4245],
        ['CNC-02 精加工', 480, 50, 395, 430, 389],
        ['装配总成 A 线', 480, 20, 1110, 1150, 1104],
        ['激光焊接 03 站', 480, 45, 760, 820, 748],
        ['自动检测包装线', 480, 15, 2260, 2325, 2248],
      ];
      rows.forEach((row, i) => {
        const r = 3 + i;
        const alt = i % 2 === 1;
        const er = r + 1;
        cells.push(
          { r, c: 0, cell: { v: row[0], s: alt ? 'cell_alt' : 'cell' } },
          { r, c: 1, cell: { v: row[1], s: alt ? 'num_alt' : 'num' } },
          { r, c: 2, cell: { v: row[2], s: alt ? 'num_alt' : 'num' } },
          { r, c: 3, cell: { v: row[3], s: alt ? 'num_alt' : 'num' } },
          { r, c: 4, cell: { v: row[4], s: alt ? 'num_alt' : 'num' } },
          { r, c: 5, cell: { v: row[5], s: alt ? 'num_alt' : 'num' } },
          { r, c: 6, cell: { f: `=(B${er}-C${er})/B${er}`, s: alt ? 'pct_alt' : 'pct' } },
          { r, c: 7, cell: { f: `=D${er}/E${er}`, s: alt ? 'pct_alt' : 'pct' } },
          { r, c: 8, cell: { f: `=F${er}/D${er}`, s: alt ? 'pct_alt' : 'pct' } },
          { r, c: 9, cell: { f: `=G${er}*H${er}*I${er}`, s: alt ? 'pct_alt' : 'pct' } },
          { r, c: 10, cell: { f: `=IF(J${er}>=0.85,"标杆达标",IF(J${er}>=0.75,"正常运行","需点检改善"))`, s: 'badge_ok' } },
        );
      });
      const tr = 3 + rows.length;
      cells.push(
        { r: tr, c: 0, cell: { v: '车间均值/合计', s: 'total_lbl' } },
        { r: tr, c: 1, cell: { f: `=SUM(B4:B${tr})`, s: 'total_num' } },
        { r: tr, c: 2, cell: { f: `=SUM(C4:C${tr})`, s: 'total_num' } },
        { r: tr, c: 3, cell: { f: `=SUM(D4:D${tr})`, s: 'total_num' } },
        { r: tr, c: 4, cell: { f: `=SUM(E4:E${tr})`, s: 'total_num' } },
        { r: tr, c: 5, cell: { f: `=SUM(F4:F${tr})`, s: 'total_num' } },
        { r: tr, c: 6, cell: { f: `=AVERAGE(G4:G${tr})`, s: 'total_pct' } },
        { r: tr, c: 7, cell: { f: `=AVERAGE(H4:H${tr})`, s: 'total_pct' } },
        { r: tr, c: 8, cell: { f: `=AVERAGE(I4:I${tr})`, s: 'total_pct' } },
        { r: tr, c: 9, cell: { f: `=AVERAGE(J4:J${tr})`, s: 'total_pct' } },
        { r: tr, c: 10, cell: { f: `=COUNTIF(K4:K${tr},"标杆达标")&"线达标"`, s: 'total_lbl' } },
      );

      const s2: Array<{ r: number; c: number; cell: SheetCellData }> = [];
      const s2Merges = addBannerAndHeader(
        s2,
        '车间生产效率达标概览',
        '与产线OEE日报自动联动',
        ['车间KPI', '当日值', '目标基线'],
        'title_teal',
      );
      s2.push(
        { r: 3, c: 0, cell: { v: '车间平均综合 OEE', s: 'kpi_lbl' } },
        { r: 3, c: 1, cell: { f: `='产线OEE日报'!J9`, s: 'kpi_pct' } },
        { r: 3, c: 2, cell: { v: '目标 ≥ 85.0%', s: 'cell' } },
        { r: 4, c: 0, cell: { v: '当日总停机损失（分钟）', s: 'kpi_lbl' } },
        { r: 4, c: 1, cell: { f: `='产线OEE日报'!C9`, s: 'kpi_val' } },
        { r: 4, c: 2, cell: { v: '重点关注停机超过 40 分钟的机台', s: 'cell' } },
      );

      return [
        {
          id: 'sheet_01',
          name: '产线OEE日报',
          colWidths: [148, 96, 96, 90, 90, 88, 96, 96, 86, 94, 108],
          rowHeights: { 0: 36, 1: 24, 2: 32 },
          freeze: { xSplit: 1, ySplit: 3, startRow: 3, startColumn: 1 },
          merges,
          cells,
        },
        {
          id: 'sheet_02',
          name: '车间达标统计',
          colWidths: [180, 140, 280],
          rowHeights: { 0: 36, 1: 24, 2: 32 },
          merges: s2Merges,
          cells: s2,
        },
      ];
    }

    case 'weekly-shift':
    default: {
      const cells: Array<{ r: number; c: number; cell: SheetCellData }> = [];
      const merges = addBannerAndHeader(
        cells,
        '研发团队周排班与工时负载分配表',
        '标准周工时按 40 小时核算；自动统计个人饱和度与超时预警',
        ['成员姓名', '角色岗位', '周一(h)', '周二(h)', '周三(h)', '周四(h)', '周五(h)', '周六(h)', '周总工时', '负载饱和度', '负载状态'],
        'title_blue',
      );
      const rows = [
        ['张明', '前端负责人', 8, 9, 8, 9, 8, 0],
        ['李华', '后端架构师', 8, 8, 8, 8, 8, 0],
        ['王芳', '测试工程师', 8, 7, 8, 7, 6, 0],
        ['赵敏', 'UI/UE设计', 8, 8, 8, 8, 6, 0],
        ['陈晨', '项目经理', 8, 8, 9, 8, 8, 4],
      ];
      rows.forEach((row, i) => {
        const r = 3 + i;
        const alt = i % 2 === 1;
        const er = r + 1;
        cells.push(
          { r, c: 0, cell: { v: row[0], s: alt ? 'cell_ctr_alt' : 'cell_ctr' } },
          { r, c: 1, cell: { v: row[1], s: alt ? 'cell_ctr_alt' : 'cell_ctr' } },
          { r, c: 2, cell: { v: row[2], s: alt ? 'num_alt' : 'num' } },
          { r, c: 3, cell: { v: row[3], s: alt ? 'num_alt' : 'num' } },
          { r, c: 4, cell: { v: row[4], s: alt ? 'num_alt' : 'num' } },
          { r, c: 5, cell: { v: row[5], s: alt ? 'num_alt' : 'num' } },
          { r, c: 6, cell: { v: row[6], s: alt ? 'num_alt' : 'num' } },
          { r, c: 7, cell: { v: row[7], s: alt ? 'num_alt' : 'num' } },
          { r, c: 8, cell: { f: `=SUM(C${er}:H${er})`, s: alt ? 'num_alt' : 'num' } },
          { r, c: 9, cell: { f: `=I${er}/40`, s: alt ? 'pct_alt' : 'pct' } },
          { r, c: 10, cell: { f: `=IF(I${er}>44,"严重超载",IF(I${er}>40,"轻度超载",IF(I${er}>=36,"健康满载","可承接新任务")))`, s: 'badge_blue' } },
        );
      });
      const tr = 3 + rows.length;
      cells.push(
        { r: tr, c: 0, cell: { v: '团队汇总', s: 'total_lbl' } },
        { r: tr, c: 1, cell: { f: `=COUNTA(A4:A${tr})&"人"`, s: 'total_lbl' } },
        { r: tr, c: 2, cell: { f: `=SUM(C4:C${tr})`, s: 'total_num' } },
        { r: tr, c: 3, cell: { f: `=SUM(D4:D${tr})`, s: 'total_num' } },
        { r: tr, c: 4, cell: { f: `=SUM(E4:E${tr})`, s: 'total_num' } },
        { r: tr, c: 5, cell: { f: `=SUM(F4:F${tr})`, s: 'total_num' } },
        { r: tr, c: 6, cell: { f: `=SUM(G4:G${tr})`, s: 'total_num' } },
        { r: tr, c: 7, cell: { f: `=SUM(H4:H${tr})`, s: 'total_num' } },
        { r: tr, c: 8, cell: { f: `=SUM(I4:I${tr})`, s: 'total_num' } },
        { r: tr, c: 9, cell: { f: `=AVERAGE(J4:J${tr})`, s: 'total_pct' } },
        { r: tr, c: 10, cell: { v: '人均负载率', s: 'total_lbl' } },
      );

      return [
        {
          id: 'sheet_01',
          name: '周排班与负载表',
          colWidths: [94, 112, 74, 74, 74, 74, 74, 74, 92, 98, 116],
          rowHeights: { 0: 36, 1: 24, 2: 32 },
          freeze: { xSplit: 2, ySplit: 3, startRow: 3, startColumn: 2 },
          merges,
          cells,
        },
      ];
    }
  }
}

export function getExcelTemplateMeta(templateId: string): ExcelTemplateMeta | undefined {
  return EXCEL_TEMPLATES.find((t) => t.id === templateId);
}

/**
 * Populates a brand-new collaborative Y.Doc from a curated enterprise Excel template,
 * including styles, column widths, row heights, frozen panes, merged headers & live formulas.
 */
export function populateYDocFromExcelTemplate(params: {
  ydoc: Y.Doc;
  docId: string;
  title: string;
  templateId: string;
}): { summary: string; templateName: string } {
  const meta = getExcelTemplateMeta(params.templateId);
  if (!meta) {
    throw Object.assign(new Error(`未找到指定的 Excel 模板：${params.templateId}`), { statusCode: 400 });
  }

  const sheetSpecs = buildTemplateSheets(meta.id);
  const { ydoc } = params;

  ydoc.transact(() => {
    const docMeta = ydoc.getMap<unknown>(YDOC_ROOTS.META);
    docMeta.set('schemaVersion', '1.0');
    docMeta.set('docId', params.docId);
    docMeta.set('docType', 'sheet');
    docMeta.set('title', params.title);
    docMeta.set('docEpoch', 1);
    ydoc.getMap(YDOC_ROOTS.COMMENTS);
    ydoc.getMap(YDOC_ROOTS.ASSETS);

    const wb = ydoc.getMap<unknown>(YDOC_ROOTS.WORKBOOK);
    wb.set('id', `wb_${params.docId.slice(0, 8)}`);
    wb.set('name', params.title);
    wb.set('styles', SHARED_TEMPLATE_STYLES);

    const sheetOrder = new Y.Array<string>();
    const sheetsMap = new Y.Map<Y.Map<unknown>>();
    wb.set('sheetOrder', sheetOrder);
    wb.set('sheets', sheetsMap);

    for (const spec of sheetSpecs) {
      const sheetMap = new Y.Map<unknown>();
      const sMeta = new Y.Map<unknown>();
      sMeta.set('id', spec.id);
      sMeta.set('name', spec.name);

      const columnData: Record<number, { w: number }> = {};
      spec.colWidths.forEach((w, idx) => {
        columnData[idx] = { w };
      });
      sMeta.set('columnData', columnData);

      if (spec.rowHeights) {
        const rowData: Record<number, { h: number }> = {};
        for (const [rKey, h] of Object.entries(spec.rowHeights)) {
          rowData[Number(rKey)] = { h };
        }
        sMeta.set('rowData', rowData);
      }
      if (spec.freeze) {
        sMeta.set('freeze', spec.freeze);
      }

      sheetMap.set('meta', sMeta);
      sheetMap.set('rowOrder', new Y.Array<string>());
      sheetMap.set('colOrder', new Y.Array<string>());
      sheetMap.set('cells', new Y.Map<SheetCellData>());
      sheetMap.set('mergeData', new Y.Map<Record<string, string>>());

      sheetsMap.set(spec.id, sheetMap);
      sheetOrder.push([spec.id]);
    }
  }, 'system-template');

  const model = new UniverYjsModel(ydoc);
  let totalCells = 0;

  for (const spec of sheetSpecs) {
    const updates = spec.cells.map((item) => ({ row: item.r, col: item.c, cell: item.cell }));
    if (updates.length > 0) {
      model.setRangeCells(spec.id, updates, 'system-template');
      totalCells += updates.length;
    }

    if (spec.merges && spec.merges.length > 0) {
      ydoc.transact(() => {
        const sheetMap = model.getSheetMap(spec.id);
        const rowOrder = sheetMap.get('rowOrder') as Y.Array<string>;
        const colOrder = sheetMap.get('colOrder') as Y.Array<string>;
        const mergeMap = sheetMap.get('mergeData') as Y.Map<Record<string, string>>;
        spec.merges!.forEach((m, idx) => {
          if (m.er >= rowOrder.length || m.ec >= colOrder.length) {
            model.setRangeCells(spec.id, [{ row: m.er, col: m.ec, cell: null }], 'system-template');
          }
          const startRowId = rowOrder.get(m.sr);
          const endRowId = rowOrder.get(m.er);
          const startColId = colOrder.get(m.sc);
          const endColId = colOrder.get(m.ec);
          if (startRowId && endRowId && startColId && endColId) {
            mergeMap.set(`tm_${idx}`, { startRowId, endRowId, startColId, endColId });
          }
        });
      }, 'system-template');
    }
  }

  return {
    templateName: meta.name,
    summary: `已套用模板「${meta.name}」（${sheetSpecs.length} 个工作表，${totalCells} 个预设单元格与 ${meta.formulaCount}+ 动态公式）`,
  };
}
