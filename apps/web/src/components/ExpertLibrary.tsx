import { useState } from 'react';
import { Check, Search, X } from 'lucide-react';
import { AI_EXPERT_NAMES, AI_EXPERTS_BY_DOC, type AiExpertId, type DocType } from '@online-office/shared-schema';
import { EXPERTS } from './aiLibrary';
import { ExpertAvatar } from './ExpertAvatar';

export function ExpertLibrary({ docType, selected, onChange, headersOnly }: {
  docType: DocType;
  selected: AiExpertId[];
  onChange: (ids: AiExpertId[]) => void;
  headersOnly: boolean;
}) {
  const [search, setSearch] = useState('');
  const all = AI_EXPERTS_BY_DOC[docType];
  const keyword = search.trim().toLowerCase();
  const matches = all.filter((id) => {
    const { tags, description } = EXPERTS[id];
    return [AI_EXPERT_NAMES[id], description, ...tags].some((text) => text.toLowerCase().includes(keyword));
  });
  const select = (id: AiExpertId) => {
    if (selected.includes(id)) {
      onChange(selected.filter((item) => item !== id));
    } else {
      onChange([...selected, id]);
    }
  };
  return (
    <div className="expert-library">
      <div className="expert-library-controls">
        <strong>选择专家 <span>可多选</span></strong>
        <div className="expert-search">
          <Search size={14} />
          <input type="text" value={search} onChange={(e) => setSearch(e.target.value)}
            aria-label="搜索专家或技能" placeholder="搜索专家或技能" />
          {search && <button type="button" aria-label="清除搜索" onClick={() => setSearch('')}><X size={14} /></button>}
        </div>
      </div>
      {docType === 'pdf' && <p className="assistant-note">可审阅已有批注和你提供的文字，无法直接读取 PDF 正文。</p>}
      {headersOnly && <p className="assistant-note">仅传表头已开启，检查具体数值或公式前需在对话中关闭此选项。</p>}
      <div className="expert-grid" role="group" aria-label="选择专家">
        {matches.map((id) => {
          const { description, tags } = EXPERTS[id];
          const active = selected.includes(id);
          return (
            <button type="button" key={id} className="expert-tile" aria-pressed={active}
              aria-label={AI_EXPERT_NAMES[id]} aria-describedby={`expert-desc-${id}`} onClick={() => select(id)}>
              <span className="expert-tile-head">
                <ExpertAvatar id={id} />
                <strong>{AI_EXPERT_NAMES[id]}</strong>
                <span className="expert-choice">{active && <Check size={12} strokeWidth={3} />}</span>
              </span>
              <span className="expert-intro" id={`expert-desc-${id}`}>{description}</span>
              <span className="expert-tags">{tags.map((tag) => <span key={tag}>{tag}</span>)}</span>
            </button>
          );
        })}
      </div>
      {!matches.length && (
        <div className="expert-empty" role="status">
          没有匹配的专家
          <button type="button" className="btn-link" onClick={() => setSearch('')}>查看全部</button>
        </div>
      )}
    </div>
  );
}

export function ExpertSelection({ selected, defaultId, onChange, onDone }: {
  selected: AiExpertId[];
  defaultId: AiExpertId;
  onChange: (ids: AiExpertId[]) => void;
  onDone: () => void;
}) {
  return (
    <footer className="expert-selection">
      <div className="expert-selected-label">
        <strong aria-live="polite">已选 {selected.length} 位</strong>
        <button type="button" className="btn-link" onClick={() => onChange([defaultId])}>恢复默认</button>
      </div>
      <div className="expert-selected-list" aria-label="已选专家">
        {selected.map((id) => (
          <button key={id} type="button" aria-label={`移除${AI_EXPERT_NAMES[id]}`}
            onClick={() => onChange(selected.filter((item) => item !== id))}>
            {AI_EXPERT_NAMES[id]}<X size={12} />
          </button>
        ))}
        {!selected.length && <span>未选择时使用「{AI_EXPERT_NAMES[defaultId]}」</span>}
      </div>
      <button type="button" className="btn btn-primary" onClick={onDone}>
        <Check size={15} />完成选择
      </button>
    </footer>
  );
}
