import type { DocRole, DocType } from '@online-office/shared-schema';

export const ROLE_LABELS: Record<DocRole, string> = {
  owner: '所有者',
  editor: '编辑者',
  commenter: '评论者',
  viewer: '只读成员',
};

export const DOC_TYPE_LABELS: Record<DocType, string> = {
  doc: 'Word 文档',
  sheet: 'Excel 表格',
  slide: 'PPT 演示',
  pdf: 'PDF 文档',
};

export const DOC_TYPE_SHORT_LABELS: Record<DocType, string> = {
  doc: 'Word',
  sheet: 'Excel',
  slide: 'PPT',
  pdf: 'PDF',
};

export const DOC_TYPE_DESCRIPTIONS: Record<DocType, string> = {
  doc: '多人实时富文本编辑、大纲导航、内嵌表格与 .docx 导出',
  sheet: '高性能画布电子表格、公式实时计算、稳定行列协同与 .xlsx 导出',
  slide: '多页协同幻灯片设计、拖拽排版、全屏放映与 .pptx 导出',
  pdf: '高清 PDF 分页预览、多人实时高亮/手绘墨迹/便利贴批注与固化导出',
};

export const SNAPSHOT_KIND_LABELS: Record<string, string> = {
  initial: '初始版本',
  auto_checkpoint: '自动快照',
  named_version: '命名版本',
  pre_restore_backup: '回滚前备份',
  approval_freeze: '审批冻结',
};

export function formatByteSize(bytes: number): string {
  if (!Number.isFinite(bytes) || bytes < 0) return '0 B';
  if (bytes < 1024) return `${Math.round(bytes)} B`;
  if (bytes < 1024 * 1024) {
    const kb = bytes / 1024;
    return `${kb >= 100 ? kb.toFixed(0) : kb.toFixed(1)} KB`;
  }
  if (bytes < 1024 * 1024 * 1024) {
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }
  return `${(bytes / (1024 * 1024 * 1024)).toFixed(2)} GB`;
}

export function formatRelativeTime(iso?: string | null): string {
  if (!iso) return '';
  const ts = new Date(iso).getTime();
  if (!Number.isFinite(ts)) return '';
  const diffSec = Math.floor((Date.now() - ts) / 1000);
  if (diffSec < 60) return '刚刚';
  if (diffSec < 3600) return `${Math.floor(diffSec / 60)} 分钟前`;
  if (diffSec < 86400) return `${Math.floor(diffSec / 3600)} 小时前`;
  if (diffSec < 172800) return '昨天';
  const d = new Date(ts);
  const m = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  return `${m}-${day}`;
}

export function translateServerReason(reason?: string): string {
  if (!reason) return '无权限执行当前操作';
  if (reason.includes('EPOCH_MISMATCH')) return '文档版本已更新，正在自动同步最新内容';
  if (reason.includes('Document deleted')) return '当前文档已被移入回收站';
  if (reason.includes('Viewer role')) return '只读成员无法修改文档内容';
  if (reason.includes('Commenter cannot modify')) return '评论者仅可发表评论，无法修改正文';
  if (reason.includes('Role updated') || reason.includes('Access revoked')) {
    return '文档访问权限已变更';
  }
  if (reason.includes('frozen')) return '文档正在执行版本回滚，请稍候重试';
  if (reason.includes('expired') || reason.includes('JWT')) return '协同会话已过期，正在重新连接';
  return '权限校验未通过';
}
