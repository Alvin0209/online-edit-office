import { ChevronDown, Loader2, RotateCcw } from 'lucide-react';
import type { Doc } from 'yjs';
import type { SheetAgentTraceStep } from '../api';

export interface AssistantTurn {
  question: string;
  expert: string;
  selection?: string;
  status: 'running' | 'answered' | 'pending' | 'applied' | 'discarded' | 'incomplete' | 'failed' | 'stopped';
  reply: string;
  steps: SheetAgentTraceStep[];
  changes?: string[];
  excluded?: boolean;
  provider: string;
}

const labels: Record<AssistantTurn['status'], string> = {
  running: '处理中',
  answered: '',
  pending: '待确认',
  applied: '已应用',
  discarded: '未应用',
  incomplete: '未执行',
  failed: '请求失败',
  stopped: '已停止',
};

// Keep only text and trace data for the lifetime of this open document.
// A remount can never restore a write callback or an unfinished request.
const sessions = new WeakMap<Doc, { key: string; turns: AssistantTurn[] }>();

export function rememberConversation(doc: Doc, key: string, turns: AssistantTurn[]) {
  sessions.set(doc, { key, turns });
}

export function restoreConversation(doc: Doc, key: string): AssistantTurn[] {
  const session = sessions.get(doc);
  if (!session || session.key !== key) return [];
  return session.turns.map((turn) => {
    if (turn.status === 'running') return { ...turn, status: 'stopped', reply: '上次请求已停止。' };
    if (turn.status === 'pending') return { ...turn, status: 'discarded' };
    return turn;
  });
}

export function modelHistory(turns: AssistantTurn[], provider: string) {
  // Mirror the server's 8-message / 1500-character limit, keeping turns paired.
  return turns.filter((turn) => !turn.excluded && turn.provider === provider &&
    ['answered', 'applied', 'discarded', 'incomplete'].includes(turn.status))
    .slice(-4).flatMap((turn) => {
      const context = turn.selection ? `[当时选区 ${turn.selection}] ` : '';
      const state = labels[turn.status];
      const reply = [state && `[${state}]`, turn.reply, ...(turn.changes ?? [])].filter(Boolean).join('\n');
      return [
        { role: 'user' as const, content: (context + turn.question).slice(0, 1500) },
        { role: 'assistant' as const, content: reply.slice(0, 1500) },
      ];
    });
}

export function AssistantConversation({ turns, onRetry, disabled }: {
  turns: AssistantTurn[];
  onRetry: (question: string) => void;
  disabled: boolean;
}) {
  return (
    <div className="assistant-conversation" role="log" aria-label="对话记录" aria-relevant="additions text">
      {turns.map((turn, index) => {
        const running = turn.status === 'running';
        const canRetry = ['failed', 'incomplete', 'stopped'].includes(turn.status);
        const latest = turn.steps.at(-1);
        return (
          <article className="assistant-turn" key={index} aria-label={`第 ${index + 1} 轮`}>
            <div className="assistant-question" aria-label="我的提问">{turn.question}</div>
            <div className="assistant-byline">
              <strong>{turn.expert}</strong>
              {turn.selection && <span title={turn.selection}>{turn.selection}</span>}
              {labels[turn.status] && <b data-status={turn.status}>{labels[turn.status]}</b>}
            </div>
            {running && (
              <div className="assistant-progress">
                <Loader2 className="spin-icon" size={14} />
                <span>{latest?.kind === 'tool_call' || latest?.kind === 'self_fix' ? latest.summary : '正在分析文件…'}</span>
              </div>
            )}
            {turn.reply && <div className="assistant-answer">{turn.reply}</div>}
            <div className="assistant-turn-actions">
              {turn.steps.length > 0 && (
                <details className="assistant-trace">
                  <summary><ChevronDown size={13} />处理过程</summary>
                  <div className="ai-trace-box">
                    {turn.steps.map((step, i) => (
                      <div key={i} className={`ai-trace-step ${step.ok === false ? 'self_fix' : step.kind}`}>
                        <span className="ai-trace-dot" /><span>{step.summary}</span>
                      </div>
                    ))}
                  </div>
                </details>
              )}
              {turn.status !== 'pending' && Boolean(turn.changes?.length) && (
                <details className="assistant-trace">
                  <summary><ChevronDown size={13} />变更明细</summary>
                  {turn.changes?.map((change, i) => <div key={i}>{change}</div>)}
                </details>
              )}
              {canRetry && (
                <button className="assistant-retry" type="button" disabled={disabled} onClick={() => onRetry(turn.question)}>
                  <RotateCcw size={12} />重试
                </button>
              )}
            </div>
          </article>
        );
      })}
    </div>
  );
}
