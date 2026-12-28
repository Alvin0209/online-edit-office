import { useEffect, useRef, useState } from 'react';
import {
  AlertTriangle,
  Brain,
  ChevronDown,
  Loader2,
  RotateCcw,
  Settings2,
} from 'lucide-react';
import type { Doc } from 'yjs';
import type { AiUsageMetrics, SheetAgentTraceStep } from '../api';

export interface AssistantTurn {
  question: string;
  expert: string;
  selection?: string;
  status: 'running' | 'answered' | 'pending' | 'applied' | 'discarded' | 'incomplete' | 'failed' | 'stopped';
  reply: string;
  reasoning?: string;
  streamingReasoning?: boolean;
  steps: SheetAgentTraceStep[];
  changes?: string[];
  usage?: AiUsageMetrics;
  modelName?: string;
  errorHint?: string;
  errorCode?: string;
  truncated?: boolean;
  fallbackUsed?: boolean;
  excluded?: boolean;
  /** The turn used an explicit selection and must not survive a remount. */
  sensitiveSelection?: boolean;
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
  // Selected source text may be echoed by a model. Keep that turn visible in
  // the current React tree, but never retain its answer in the document session.
  sessions.set(doc, { key, turns: turns.filter((turn) => !turn.sensitiveSelection) });
}

export function restoreConversation(doc: Doc, key: string): AssistantTurn[] {
  const session = sessions.get(doc);
  if (!session || session.key !== key) return [];
  return session.turns.map((turn) => {
    if (turn.status === 'running') {
      return { ...turn, status: 'stopped', streamingReasoning: false, reply: '上次请求已停止。' };
    }
    if (turn.status === 'pending') return { ...turn, status: 'discarded' };
    return turn;
  });
}

export function modelHistory(turns: AssistantTurn[], provider: string) {
  // Mirror the server's 8-message / 1500-character limit, keeping turns paired.
  return turns
    .filter(
      (turn) =>
        !turn.excluded &&
        !turn.sensitiveSelection &&
        turn.provider === provider &&
        ['answered', 'applied', 'discarded', 'incomplete'].includes(turn.status),
    )
    .slice(-4)
    .flatMap((turn) => {
      const context = turn.selection ? `[当时选区 ${turn.selection}] ` : '';
      const state = labels[turn.status];
      const reply = [state && `[${state}]`, turn.reply, ...(turn.changes ?? [])].filter(Boolean).join('\n');
      return [
        { role: 'user' as const, content: (context + turn.question).slice(0, 1500) },
        { role: 'assistant' as const, content: reply.slice(0, 1500) },
      ];
    });
}

function formatCompactTokens(n: number): string {
  if (n >= 100_000) return `${Math.round(n / 1000)}k`;
  if (n >= 1_000) return `${(n / 1000).toFixed(1)}k`;
  return String(n);
}

function formatTelemetry(turn: AssistantTurn): string {
  const parts: string[] = [];
  const model = turn.usage?.model || turn.modelName;
  if (model) {
    parts.push(turn.fallbackUsed ? `${model} (备用)` : model);
  }
  const ms = turn.usage?.durationMs;
  if (typeof ms === 'number' && ms > 0) {
    parts.push(`${(ms / 1000).toFixed(1)}s`);
  }
  if (turn.usage && (turn.usage.inputTokens > 0 || turn.usage.outputTokens > 0)) {
    parts.push(
      `↑${formatCompactTokens(turn.usage.inputTokens)} ↓${formatCompactTokens(turn.usage.outputTokens)} tok`,
    );
    if (turn.usage.cachedInputTokens && turn.usage.inputTokens > 0) {
      const pct = Math.min(100, Math.round((turn.usage.cachedInputTokens / turn.usage.inputTokens) * 100));
      if (pct > 0) parts.push(`缓存 ${pct}%`);
    }
  }
  const usd = turn.usage?.estimatedCostUsd;
  if (typeof usd === 'number' && usd > 0) {
    parts.push(usd < 0.001 ? '<$0.001' : `~$${usd.toFixed(3)}`);
  }
  return parts.join(' · ');
}

function ThinkingDisclosure({ reasoning, active }: { reasoning: string; active: boolean }) {
  const [open, setOpen] = useState(active);
  const prevActive = useRef(active);

  useEffect(() => {
    if (active && !prevActive.current) {
      setOpen(true);
    } else if (!active && prevActive.current) {
      setOpen(false);
    }
    prevActive.current = active;
  }, [active]);

  return (
    <details className={`assistant-thinking${active ? ' is-active' : ''}`} open={open}>
      <summary
        onClick={(e) => {
          e.preventDefault();
          setOpen((v) => !v);
        }}
      >
        <Brain size={13} />
        <span>{active ? '正在深度思考…' : '思考过程'}</span>
        <small>{reasoning.length} 字</small>
        <ChevronDown size={13} className="assistant-thinking-caret" />
      </summary>
      <div className="assistant-thinking-body">{reasoning}</div>
    </details>
  );
}

export function AssistantConversation({
  turns,
  onRetry,
  onOpenSettings,
  disabled,
}: {
  turns: AssistantTurn[];
  onRetry: (question: string) => void;
  onOpenSettings?: () => void;
  disabled: boolean;
}) {
  return (
    <div className="assistant-conversation" role="log" aria-label="对话记录" aria-relevant="additions text">
      {turns.map((turn, index) => {
        const running = turn.status === 'running';
        const isFailed = turn.status === 'failed';
        const canRetry = ['incomplete', 'stopped'].includes(turn.status);
        const latest = turn.steps.at(-1);
        const thinkingActive = running && (!turn.reply || Boolean(turn.streamingReasoning));
        const telemetryText = !running ? formatTelemetry(turn) : '';

        return (
          <article className="assistant-turn" key={index} aria-label={`第 ${index + 1} 轮`}>
            <div className="assistant-question" aria-label="我的提问">{turn.question}</div>
            <div className="assistant-byline">
              <strong>{turn.expert}</strong>
              {turn.selection && <span title={turn.selection}>{turn.selection}</span>}
              {labels[turn.status] && <b data-status={turn.status}>{labels[turn.status]}</b>}
            </div>

            {turn.reasoning && (
              <ThinkingDisclosure reasoning={turn.reasoning} active={thinkingActive} />
            )}

            {running && !turn.reply && (
              <div className="assistant-progress">
                <Loader2 className="spin-icon" size={14} />
                <span>
                  {thinkingActive && turn.reasoning
                    ? '正在整理最终方案…'
                    : latest?.kind === 'tool_call' || latest?.kind === 'self_fix'
                      ? latest.summary
                      : '正在分析文件…'}
                </span>
              </div>
            )}

            {isFailed ? (
              <div className="assistant-error-card" role="alert">
                <div className="assistant-error-head">
                  <AlertTriangle size={15} />
                  <strong>{turn.reply || 'AI 助手请求失败'}</strong>
                </div>
                {turn.errorHint && <p className="assistant-error-hint">{turn.errorHint}</p>}
                <div className="assistant-error-actions">
                  <button
                    type="button"
                    className="btn btn-ghost btn-sm"
                    disabled={disabled}
                    onClick={() => onRetry(turn.question)}
                  >
                    <RotateCcw size={12} />重试
                  </button>
                  {onOpenSettings && (
                    <button
                      type="button"
                      className="btn btn-primary btn-sm"
                      disabled={disabled}
                      onClick={onOpenSettings}
                    >
                      <Settings2 size={12} />打开模型设置
                    </button>
                  )}
                </div>
              </div>
            ) : (
              turn.reply && (
                <div className={`assistant-answer${running ? ' is-streaming' : ''}`}>
                  {turn.reply}
                </div>
              )
            )}

            {!running && (telemetryText || turn.truncated) && (
              <div className="assistant-telemetry">
                {telemetryText && <span>{telemetryText}</span>}
                {turn.truncated && (
                  <span className="assistant-truncation-badge" title="响应触及最大 Token 上限">
                    输出可能截断
                  </span>
                )}
              </div>
            )}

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
                <button
                  className="assistant-retry"
                  type="button"
                  disabled={disabled}
                  onClick={() => onRetry(turn.question)}
                >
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
