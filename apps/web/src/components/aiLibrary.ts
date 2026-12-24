import { AI_EXPERTS_BY_DOC, isAiExpertForDoc, type DocType } from '@online-office/shared-schema';
import { FolderTree, Search, TextSearch, type LucideIcon } from 'lucide-react';
import type { AiExpertId, AiMcpTool } from '../api';

interface Expert {
  description: string;
  tags: [string, string, string];
  prompts: Array<[label: string, instruction: string]>;
}

export const EXPERTS: Record<AiExpertId, Expert> = {
  word: {
    description: '整理章节结构，补充内容',
    tags: ['目录', '摘要', '表格'],
    prompts: [
      ['提炼摘要', '提炼全文核心要点，在文档开头插入简短的执行摘要。'],
      ['整理目录', '根据现有各级标题生成文档目录，清理多余空行。'],
      ['制作计划表', '提取文中的里程碑，在末尾插入任务、负责人和日期表，缺失项标为待确认。'],
    ],
  },
  sheet: {
    description: '核对公式、汇总数据、搭建看板',
    tags: ['公式', '汇总', '看板'],
    prompts: [
      ['检查公式', '排查当前工作簿的公式错误，定位异常单元格并给出修复方案。保留公式和原始数据。'],
      ['生成图表', '在当前工作表插入两张不同的图表，分别展示关键指标的对比和变化，标明单位和数据标签。'],
      ['制作看板', '新建经营看板工作表，用跨表公式汇总核心指标，插入合适的图表并自动调整列宽。'],
      ['美化表格', '冻结并突出显示表头，按列统一数字格式，调整列宽和行高。'],
    ],
  },
  slide: {
    description: '梳理内容，补充备注和总结',
    tags: ['提纲', '标题', '备注'],
    prompts: [
      ['梳理大纲', '根据现有幻灯片整理逐页大纲，用一句话概括每页的核心结论。'],
      ['补充演讲稿', '为第一页补充简洁自然的演讲备注，保留已有重要信息。'],
      ['新增总结页', '基于现有内容新增一页总结，突出关键结论和下一步行动，沿用已有风格。'],
    ],
  },
  pdf: {
    description: '整理批注，标记待核实位置',
    tags: ['批注', '便签', '高亮'],
    prompts: [
      ['整理批注', '按页梳理已有 PDF 批注，合并重复意见并保留来源页码。'],
      ['列出待办', '从现有批注中提取待处理事项，注明页码和待确认问题。'],
      ['添加便签', '在第 1 页左上方添加一条审阅便签，提醒核对关键数据及其来源。'],
    ],
  },
  charts: {
    description: '制作对比图和趋势图',
    tags: ['柱状图', '折线图', '多图'],
    prompts: [
      ['生成两张图', '在当前工作表中添加两张用途不同的图表，引用已有数据，排除重复的合计行，标明指标和单位。'],
      ['对比关键指标', '在当前表中用柱状图对比同一口径的关键指标，显示数值标签。'],
      ['绘制变化趋势', '按时间顺序绘制关键指标折线图，缺少可比的时间序列时先说明。'],
    ],
  },
  formulas: {
    description: '追踪错误，核对引用和合计',
    tags: ['排错', '引用', '填充'],
    prompts: [
      ['定位错误', '按工作表列出公式错误及其引用的源单元格，说明根因，暂不改动。'],
      ['检查合计', '核对合计范围，检查漏行、重复计算和循环引用。'],
      ['补齐缺失公式', '对照上下行补齐当前选区中缺失的公式，跳过手工值和例外行。'],
    ],
  },
  cleaning: {
    description: '识别重复、缺失和格式异常',
    tags: ['查重', '空值', '格式'],
    prompts: [
      ['找出重复记录', '检查当前表中的疑似重复记录，列出判重依据和行号，不删除数据。'],
      ['检查缺失值', '检查当前表各列的空值和格式异常，按列列出数量和示例位置，标明实际检查范围。'],
      ['清理空格', '清除选区内文本首尾多余空格，保留公式、编号前导零与格式。'],
    ],
  },
  variance: {
    description: '对照预算与实际，定位差额',
    tags: ['预算', '环比', '差额'],
    prompts: [
      ['对比预算与实际', '按同一期间和单位对齐预算与实际，列出绝对差额、差异率及差额最大的三项。'],
      ['核对两期变化', '比较相邻两期同口径指标，注明来源位置、变化额和变化率，基期为零时标为不可比。'],
      ['插入差额公式', '核对实际与预算列，在空白列用公式计算差额并标明口径，保留原始数据。'],
    ],
  },
  minutes: {
    description: '梳理决议、分歧和待办',
    tags: ['议题', '决议', '跟进'],
    prompts: [
      ['整理会议纪要', '将现有会议记录按议题整理成纪要，区分决议和待确认问题，追加到文末。'],
      ['提取会议决议', '列出明确通过的决议、适用条件和出处，单独列出讨论中的建议。'],
      ['追加跟进表', '在文末插入会议跟进表，包含任务、责任人、期限和验收标准。缺项标为待确认。'],
    ],
  },
  polish: {
    description: '精简措辞，保留事实与原意',
    tags: ['精简', '语气', '措辞'],
    prompts: [
      ['精简开头', '在不改变事实、数字和条件的前提下，精简开头的第一段正文。'],
      ['调整正式语气', '找出不适合正式公文的措辞，逐项提供原句、改写和理由，暂不替换。'],
      ['检查长句', '找出全文最难读的三个长句，给出更清楚的分句方案。'],
    ],
  },
  sop: {
    description: '编写操作步骤和验收标准',
    tags: ['流程', '交接', '验收'],
    prompts: [
      ['编写操作流程', '根据文档在末尾追加标准操作流程，按输入、责任岗位、执行步骤、检查点和输出编排。'],
      ['列出交接条件', '将已有流程中的责任人、输入、交付物和交接条件整理成表格，插入文末。'],
      ['检查流程缺口', '检查流程中未明确的审批条件、异常处理和验收标准，按步骤列出缺口。'],
    ],
  },
  story: {
    description: '串联论点，核对结论与证据',
    tags: ['叙事', '逻辑', '提纲'],
    prompts: [
      ['优化叙事顺序', '根据已有页面给出适合决策汇报的讲述顺序，保留原页码，指出缺失证据。'],
      ['拟定逐页标题', '按页给出简明且有证据支持的结论式标题建议，暂不修改。'],
      ['追加决策页', '在末尾新增一页，归纳已知结论和需要听众决定的事项。'],
    ],
  },
  speaker: {
    description: '分配时长，撰写逐页讲稿',
    tags: ['口播', '转场', '时长'],
    prompts: [
      ['补充讲者备注', '为前三页补充简短的口语化演讲备注和转场句，保留已有备注，不修改正文。'],
      ['三分钟讲稿', '按现有页序撰写三分钟口播稿，注明每页用时和过渡句。'],
      ['设计开场白', '根据标题和主要结论，为第一页追加一段约 20 秒的开场备注。'],
    ],
  },
  layout: {
    description: '检查越界、间距和疑似遮挡',
    tags: ['对齐', '越界', '重叠'],
    prompts: [
      ['检查版面', '按页核对现有元素的坐标、尺寸及画布边界，标出越界和疑似遮挡，给出调整建议。'],
      ['核对对齐方式', '对比同类元素的边距和对齐位置，按页码列出可核实的偏差。'],
    ],
  },
  triage: {
    description: '归类意见，标出重复与分歧',
    tags: ['归类', '去重', '分歧'],
    prompts: [
      ['合并相似意见', '按主题梳理已有批注，在回复中合并同义意见，保留页码和作者。'],
      ['查找分歧', '逐页对照批注中相互矛盾的建议，列出原意见和待确认的决定。'],
    ],
  },
  notes: {
    description: '在指定页添加审阅便签',
    tags: ['页码', '定位', '提醒'],
    prompts: [
      ['添加核对提醒', '在第 1 页右上方添加一条便签，提醒复核版本和日期，避开已有批注。'],
      ['起草审阅便签', '从已有批注中找出未解决的问题，按页码拟写简短便签，暂不写入。'],
    ],
  },
  review: {
    description: '核对数字、日期和术语',
    tags: ['口径', '术语', '校对'],
    prompts: [
      ['核对数据', '核对可见内容中日期、金额和单位是否一致，列出位置与证据，暂不修改。'],
      ['统一术语', '标出专名和术语前后不一致的位置，建议统一写法，暂不修改。'],
      ['审校清单', '按影响程度列出问题、所在位置和修改建议，把存疑项单独标注。'],
    ],
  },
  briefing: {
    description: '归纳进展，提炼决策要点',
    tags: ['周报', '进展', '风险'],
    prompts: [
      ['撰写周报', '根据可见内容整理本周进展、风险和下周计划，不确定的时间和负责人标为待确认。'],
      ['汇报提纲', '为管理层准备一份三分钟汇报提纲，先给出结论，再说明依据和需要的决策。'],
      ['行动清单', '提取后续行动、责任人和截止时间，标出信息来源，不要推断缺失项。'],
    ],
  },
  actions: {
    description: '提取任务、负责人和截止日',
    tags: ['待办', '责任人', '期限'],
    prompts: [
      ['整理待办事项', '从可见内容中提取明确承诺，列出任务、责任人、期限和出处，缺项标为待确认。'],
      ['查找遗漏信息', '找出缺少负责人、时间或验收条件的事项，注明需要补充的内容和位置。'],
    ],
  },
  translation: {
    description: '翻译可见文字，统一术语',
    tags: ['中英', '对照', '术语'],
    prompts: [
      ['中英对照', '将可见的中文内容译成英文，按原文顺序列出双语对照，保留数字、单位和公式。'],
      ['整理术语表', '提取反复出现的专业术语，整理中英对照表，标注需确认的专名。'],
      ['译成中文', '将可见英文译为自然的中文，保留原文中的专名、单位、公式与段落顺序。'],
    ],
  },
};

export const MCP_READ_TOOLS: Array<{
  id: AiMcpTool; icon: LucideIcon; name: string; description: string;
}> = [
  { id: 'office_list_org_tree', icon: FolderTree, name: '查看组织目录', description: '查找部门与文件夹，用于定位归档位置。' },
  { id: 'office_search_docs', icon: Search, name: '搜索工作区', description: '按标题或类型查找你有权访问的文件。' },
  { id: 'office_read_doc', icon: TextSearch, name: '读取其他文件', description: '引用其他授权文件的内容，供模型对照分析。' },
];

// Remember explicit choices only for this user and document in the current tab.
export function readAssistantChoices(key: string, docType: DocType) {
  const tools = MCP_READ_TOOLS.map((t) => t.id);
  const defaultIds: AiExpertId[] = [AI_EXPERTS_BY_DOC[docType][0]];
  const defaults = { expertIds: defaultIds, tools, headersOnly: false };
  try {
    const raw = sessionStorage.getItem(key);
    if (!raw) return defaults;
    const saved = JSON.parse(raw);
    const candidates: unknown[] = Array.isArray(saved.expertIds) ? saved.expertIds : [saved.expertId];
    const valid = candidates.filter((id): id is AiExpertId => isAiExpertForDoc(docType, id));
    return {
      expertIds: valid.length ? [...new Set(valid)] : defaultIds,
      tools: Array.isArray(saved.tools) ? tools.filter((id) => saved.tools.includes(id)) : tools,
      headersOnly: docType === 'sheet' && saved.headersOnly === true,
    };
  } catch {
    return defaults;
  }
}
