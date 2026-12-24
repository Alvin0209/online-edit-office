import type { DocType } from './types.js';

// Shared by the picker and the API. Only the server defines model instructions.
export const AI_EXPERT_NAMES = {
  word: 'Word 专家',
  sheet: 'Excel 专家',
  slide: 'PPT 专家',
  pdf: 'PDF 专家',
  charts: '图表专家',
  formulas: '公式专家',
  cleaning: '数据清洗专家',
  variance: '差异分析专家',
  minutes: '会议纪要专家',
  polish: '文档润色专家',
  sop: '流程编写专家',
  story: '演示策划专家',
  speaker: '演讲稿专家',
  layout: '版式审查专家',
  triage: '批注整理专家',
  notes: '审阅便签专家',
  review: '内容审校专家',
  briefing: '工作汇报专家',
  actions: '待办提取专家',
  translation: '双语翻译专家',
} as const;

export type AiExpertId = keyof typeof AI_EXPERT_NAMES;
const general = ['review', 'briefing', 'actions', 'translation'] as const;

// The first entry is also the default when no explicit selection was made.
export const AI_EXPERTS_BY_DOC = {
  doc: ['word', 'minutes', 'polish', 'sop', ...general],
  sheet: ['sheet', 'charts', 'formulas', 'cleaning', 'variance', ...general],
  slide: ['slide', 'story', 'speaker', 'layout', ...general],
  pdf: ['pdf', 'triage', 'notes', ...general],
} as const satisfies Record<DocType, readonly AiExpertId[]>;

export function isAiExpertForDoc(docType: DocType, value: unknown): value is AiExpertId {
  return AI_EXPERTS_BY_DOC[docType].some((id) => id === value);
}
