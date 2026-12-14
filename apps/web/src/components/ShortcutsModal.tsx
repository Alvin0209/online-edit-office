import type { DocType } from '@online-office/shared-schema';
import { Keyboard, X } from 'lucide-react';
import { DOC_TYPE_LABELS } from '../i18n';

interface ShortcutsModalProps {
  activeDocType?: DocType;
  onClose: () => void;
}

interface ShortcutGroup {
  id: string;
  title: string;
  docType?: DocType;
  items: Array<{ keys: string[]; desc: string }>;
}

const SHORTCUT_GROUPS: ShortcutGroup[] = [
  {
    id: 'global',
    title: '全局通用（全家桶生效）',
    items: [
      { keys: ['Ctrl', 'S'], desc: '立即保存当前版本快照（拦截浏览器默认保存）' },
      { keys: ['Ctrl', '/'], desc: '打开 / 关闭快捷键速查表（或按 F1）' },
      { keys: ['Ctrl', 'Shift', 'F'], desc: '聚焦左侧文档搜索框' },
      { keys: ['Ctrl', 'Alt', 'N'], desc: '新建办公全家桶文档' },
      { keys: ['Ctrl', 'Alt', 'U'], desc: '批量上传 Word / Excel / PPT / PDF 本地文件' },
      { keys: ['Ctrl', 'Shift', 'H'], desc: '展开 / 收起版本历史抽屉' },
      { keys: ['Ctrl', 'Shift', 'M'], desc: '展开 / 收起协同评论抽屉' },
      { keys: ['Ctrl', 'P'], desc: '打印当前页面 / 输出打印版式' },
    ],
  },
  {
    id: 'doc',
    title: 'Word 文档快捷键',
    docType: 'doc',
    items: [
      { keys: ['Ctrl', 'Z'], desc: '个人独立撤销（不误撤他人编辑）' },
      { keys: ['Ctrl', 'Y'], desc: '个人独立重做（或 Ctrl + Shift + Z）' },
      { keys: ['Ctrl', 'B'], desc: '加粗选中文字' },
      { keys: ['Ctrl', 'I'], desc: '斜体选中文字' },
      { keys: ['Ctrl', 'U'], desc: '下划线' },
      { keys: ['Ctrl', 'Shift', 'X'], desc: '删除线' },
      { keys: ['Ctrl', 'E'], desc: '行内代码 / 切换代码样式' },
      { keys: ['Ctrl', 'Alt', '1 / 2 / 3'], desc: '设为一级 / 二级 / 三级标题（0 还原正文）' },
      { keys: ['Ctrl', 'Shift', '7 / 8 / 9'], desc: '有序列表 / 无序列表 / 任务清单' },
      { keys: ['Ctrl', 'Shift', 'B'], desc: '引用块' },
      { keys: ['Ctrl', 'F'], desc: '文档内快速查找与高亮跳转' },
    ],
  },
  {
    id: 'sheet',
    title: 'Excel 表格快捷键',
    docType: 'sheet',
    items: [
      { keys: ['Ctrl', 'S'], desc: '立即落盘所有单元格改动并保存快照' },
      { keys: ['Ctrl', 'C / X / V'], desc: '复制 / 剪切 / 粘贴单元格与公式区域' },
      { keys: ['F2'], desc: '进入当前单元格编辑态' },
      { keys: ['Enter / Tab'], desc: '确认并下移 / 右移单元格（加 Shift 反向）' },
      { keys: ['Alt', 'Enter'], desc: '单元格内强制换行' },
      { keys: ['Ctrl', 'B / I / U'], desc: '加粗 / 斜体 / 下划线' },
      { keys: ['Ctrl', '方向键'], desc: '快速跳转至数据区域边缘' },
      { keys: ['Delete'], desc: '清空选中单元格内容' },
      { keys: ['Ctrl', 'Shift', 'E'], desc: '一键导出标准电子表格文件' },
    ],
  },
  {
    id: 'slide',
    title: 'PPT 演示快捷键',
    docType: 'slide',
    items: [
      { keys: ['Ctrl', 'M'], desc: '在当前页后新建一页幻灯片' },
      { keys: ['Ctrl', 'D'], desc: '复制当前选中元素（无选中时复制当前页）' },
      { keys: ['F5'], desc: '从第一页开始全屏放映' },
      { keys: ['Shift', 'F5'], desc: '从当前页开始全屏放映' },
      { keys: ['Esc'], desc: '退出放映 / 取消元素选中' },
      { keys: ['方向键'], desc: '微调选中元素位置（按住 Shift 快速移动）' },
      { keys: ['Delete'], desc: '删除当前选中元素' },
      { keys: ['PageUp / PageDown'], desc: '切换上一页 / 下一页幻灯片' },
      { keys: ['Ctrl', 'B'], desc: '切换选中元素文字加粗' },
      { keys: ['Ctrl', '[ / ]'], desc: '缩小 / 增大选中元素字号' },
      { keys: ['Ctrl', 'Z / Y'], desc: '个人独立撤销 / 重做' },
    ],
  },
  {
    id: 'pdf',
    title: 'PDF 文档快捷键',
    docType: 'pdf',
    items: [
      { keys: ['← / →'], desc: '翻至上一页 / 下一页（支持 PageUp / PageDown）' },
      { keys: ['Home / End'], desc: '快速跳至第一页 / 最后一页' },
      { keys: ['Ctrl', '+ / - / 0'], desc: '放大 / 缩小 / 还原默认缩放比例' },
      { keys: ['V / H / P / N / E'], desc: '快捷切换：浏览 / 高亮 / 墨迹 / 便利贴 / 橡皮擦' },
      { keys: ['Ctrl', 'Z / Y'], desc: '撤销 / 重做自己的协同批注' },
      { keys: ['Esc'], desc: '取消当前操作并切回浏览模式' },
    ],
  },
];

export function ShortcutsModal({ activeDocType, onClose }: ShortcutsModalProps) {
  // Show Global + active engine first for instant lookup
  const orderedGroups = [...SHORTCUT_GROUPS].sort((a, b) => {
    if (a.id === 'global') return -1;
    if (b.id === 'global') return 1;
    if (a.docType === activeDocType) return -1;
    if (b.docType === activeDocType) return 1;
    return 0;
  });

  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div className="modal-panel" onClick={(e) => e.stopPropagation()}>
        <div className="modal-header">
          <div>
            <h3>
              <Keyboard size={17} style={{ verticalAlign: 'middle', marginRight: 7 }} />
              办公全家桶快捷键速查表
              {activeDocType ? ` · 当前：${DOC_TYPE_LABELS[activeDocType]}` : ''}
            </h3>
            <p className="muted-text">
              兼容原版桌面办公软件肌肉记忆（苹果电脑请将 Ctrl 替换为 Command）
            </p>
          </div>
          <button className="btn btn-ghost" title="关闭（Esc）" onClick={onClose}>
            <X size={16} />
          </button>
        </div>

        <div className="modal-body shortcuts-grid">
          {orderedGroups.map((group) => (
            <div
              key={group.id}
              className={`shortcut-group-card ${group.docType && group.docType === activeDocType ? 'highlighted' : ''}`}
            >
              <h4>{group.title}</h4>
              <div className="shortcut-rows">
                {group.items.map((item, idx) => (
                  <div key={idx} className="shortcut-row">
                    <span className="shortcut-desc">{item.desc}</span>
                    <span className="shortcut-keys">
                      {item.keys.map((k, i) => (
                        <kbd key={i}>{k}</kbd>
                      ))}
                    </span>
                  </div>
                ))}
              </div>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}
