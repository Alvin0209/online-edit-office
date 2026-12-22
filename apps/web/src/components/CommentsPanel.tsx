import { memo, useEffect, useMemo, useRef, useState } from 'react';
import * as Y from 'yjs';
import { YDOC_ROOTS } from '@online-office/shared-schema';
import {
  AtSign,
  Bookmark,
  CheckCircle2,
  CornerDownRight,
  MessageSquarePlus,
  RotateCw,
  Send,
  X,
} from 'lucide-react';
import type { WorkspaceUser } from '../api';

export interface CommentReply {
  id: string;
  authorId: string;
  authorName: string;
  avatarColor: string;
  body: string;
  createdAt: number;
}

export interface CommentEntry {
  id: string;
  authorId: string;
  authorName: string;
  avatarColor: string;
  body: string;
  anchorText?: string;
  status: 'open' | 'resolved';
  replies?: CommentReply[];
  createdAt: number;
}

interface CommentsPanelProps {
  ydoc: Y.Doc;
  canComment: boolean;
  currentUser: { id: string; name: string; avatarColor: string };
  workspaceUsers?: WorkspaceUser[];
  pendingAnchorText?: string | null;
  onClearPendingAnchor?: () => void;
  onOpenCountChange?: (count: number) => void;
}

function renderMentionText(text: string | undefined | null) {
  const safe = typeof text === 'string' ? text : String(text ?? '');
  const parts = safe.split(/(@[\u4e00-\u9fa5A-Za-z0-9_（）()]+)/g);
  return parts.map((part, i) =>
    part.startsWith('@') && part.length > 1 ? (
      <span key={i} className="comment-mention-pill">
        {part}
      </span>
    ) : (
      <span key={i}>{part}</span>
    ),
  );
}

function normalizeCommentEntry(raw: unknown): CommentEntry | null {
  if (!raw || typeof raw !== 'object') return null;
  const obj = raw as Record<string, unknown>;
  if (typeof obj.id !== 'string') return null;
  const rawReplies = Array.isArray(obj.replies) ? obj.replies : [];
  const replies: CommentReply[] = rawReplies
    .filter((r): r is Record<string, unknown> => Boolean(r && typeof r === 'object'))
    .map((r, idx) => ({
      id: typeof r.id === 'string' ? r.id : `rep_${idx}`,
      authorId: typeof r.authorId === 'string' ? r.authorId : '',
      authorName: typeof r.authorName === 'string' ? r.authorName : '协作者',
      avatarColor:
        typeof r.avatarColor === 'string'
          ? r.avatarColor
          : typeof r.authorColor === 'string'
            ? r.authorColor
            : '#2563EB',
      body:
        typeof r.body === 'string'
          ? r.body
          : typeof r.content === 'string'
            ? r.content
            : '',
      createdAt: typeof r.createdAt === 'number' ? r.createdAt : Date.now(),
    }));

  return {
    id: obj.id,
    authorId: typeof obj.authorId === 'string' ? obj.authorId : '',
    authorName: typeof obj.authorName === 'string' ? obj.authorName : '协作者',
    avatarColor:
      typeof obj.avatarColor === 'string'
        ? obj.avatarColor
        : typeof obj.authorColor === 'string'
          ? obj.authorColor
          : '#2563EB',
    body:
      typeof obj.body === 'string'
        ? obj.body
        : typeof obj.content === 'string'
          ? obj.content
          : '',
    anchorText: typeof obj.anchorText === 'string' ? obj.anchorText : undefined,
    status: obj.status === 'resolved' ? 'resolved' : 'open',
    replies,
    createdAt: typeof obj.createdAt === 'number' ? obj.createdAt : Date.now(),
  };
}

function CommentsPanelImpl({
  ydoc,
  canComment,
  currentUser,
  workspaceUsers = [],
  pendingAnchorText,
  onClearPendingAnchor,
  onOpenCountChange,
}: CommentsPanelProps) {
  const [comments, setComments] = useState<CommentEntry[]>([]);
  const [filter, setFilter] = useState<'open' | 'resolved' | 'all'>('open');
  const [draft, setDraft] = useState('');
  const [showMentionBar, setShowMentionBar] = useState(false);
  const [replyingId, setReplyingId] = useState<string | null>(null);
  const [replyDraft, setReplyDraft] = useState('');
  const draftInputRef = useRef<HTMLTextAreaElement | null>(null);

  useEffect(() => {
    if (pendingAnchorText) {
      draftInputRef.current?.focus();
    }
  }, [pendingAnchorText]);

  useEffect(() => {
    const commentsMap = ydoc.getMap<CommentEntry>(YDOC_ROOTS.COMMENTS);
    const syncList = () => {
      const items: CommentEntry[] = [];
      commentsMap.forEach((val) => {
        const norm = normalizeCommentEntry(val);
        if (norm) items.push(norm);
      });
      items.sort((a, b) => b.createdAt - a.createdAt);
      setComments(items);
      onOpenCountChange?.(items.filter((c) => c.status === 'open').length);
    };

    syncList();
    commentsMap.observe(syncList);
    return () => commentsMap.unobserve(syncList);
  }, [ydoc, onOpenCountChange]);

  const counts = useMemo(() => {
    let open = 0;
    let resolved = 0;
    for (const c of comments) {
      if (c.status === 'open') open++;
      else resolved++;
    }
    return { open, resolved, all: comments.length };
  }, [comments]);

  const visibleComments = useMemo(() => {
    if (filter === 'all') return comments;
    return comments.filter((c) => c.status === filter);
  }, [comments, filter]);

  const insertMention = (name: string) => {
    const shortName = name.replace(/（.*?）/, '').trim() || name;
    setDraft((prev) => `${prev}${prev && !prev.endsWith(' ') ? ' ' : ''}@${shortName} `);
    setShowMentionBar(false);
    draftInputRef.current?.focus();
  };

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const text = draft.trim();
    if (!text || !canComment) return;
    const id = `cmt_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
    ydoc.transact(() => {
      ydoc.getMap<CommentEntry>(YDOC_ROOTS.COMMENTS).set(id, {
        id,
        authorId: currentUser.id,
        authorName: currentUser.name,
        avatarColor: currentUser.avatarColor,
        body: text,
        anchorText: pendingAnchorText?.trim() || undefined,
        status: 'open',
        replies: [],
        createdAt: Date.now(),
      });
    }, 'local-comment');
    setDraft('');
    setFilter('open');
    onClearPendingAnchor?.();
  };

  const handleReplySubmit = (item: CommentEntry) => {
    const text = replyDraft.trim();
    if (!text || !canComment) return;
    const reply: CommentReply = {
      id: `rep_${Date.now()}_${Math.random().toString(36).slice(2, 5)}`,
      authorId: currentUser.id,
      authorName: currentUser.name,
      avatarColor: currentUser.avatarColor,
      body: text,
      createdAt: Date.now(),
    };
    ydoc.transact(() => {
      ydoc.getMap<CommentEntry>(YDOC_ROOTS.COMMENTS).set(item.id, {
        ...item,
        replies: [...(item.replies ?? []), reply],
      });
    }, 'local-comment');
    setReplyDraft('');
    setReplyingId(null);
  };

  const toggleStatus = (item: CommentEntry) => {
    if (!canComment) return;
    ydoc.transact(() => {
      ydoc.getMap<CommentEntry>(YDOC_ROOTS.COMMENTS).set(item.id, {
        ...item,
        status: item.status === 'open' ? 'resolved' : 'open',
      });
    }, 'local-comment');
  };

  return (
    <div className="drawer-section">
      <div className="comment-filter-tabs">
        <button
          type="button"
          className={filter === 'open' ? 'active' : ''}
          onClick={() => setFilter('open')}
        >
          未解决 ({counts.open})
        </button>
        <button
          type="button"
          className={filter === 'resolved' ? 'active' : ''}
          onClick={() => setFilter('resolved')}
        >
          已解决 ({counts.resolved})
        </button>
        <button
          type="button"
          className={filter === 'all' ? 'active' : ''}
          onClick={() => setFilter('all')}
        >
          全部 ({counts.all})
        </button>
      </div>

      {canComment ? (
        <form className="comment-form" onSubmit={handleSubmit}>
          {pendingAnchorText && (
            <div className="comment-anchor-quote">
              <Bookmark size={12} />
              <span title={pendingAnchorText}>引用定位：「{pendingAnchorText}」</span>
              {onClearPendingAnchor && (
                <button type="button" onClick={onClearPendingAnchor} title="清除引用">
                  <X size={12} />
                </button>
              )}
            </div>
          )}
          <textarea
            ref={draftInputRef}
            rows={3}
            placeholder="输入评论内容，支持 @成员 提醒（Ctrl+Enter 快速发表）..."
            value={draft}
            onChange={(e) => setDraft(e.target.value)}
            onKeyDown={(e) => {
              if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') {
                e.preventDefault();
                e.stopPropagation();
                handleSubmit(e);
              }
            }}
          />
          {showMentionBar && workspaceUsers.length > 0 && (
            <div className="mention-picker-bar">
              {workspaceUsers.map((u) => (
                <button
                  key={u.id}
                  type="button"
                  className="mention-user-chip"
                  onClick={() => insertMention(u.name)}
                >
                  <span className="dot" style={{ background: u.avatar_color }} />
                  {u.name}
                </button>
              ))}
            </div>
          )}
          <div className="comment-form-actions">
            {workspaceUsers.length > 0 && (
              <button
                type="button"
                className={`btn btn-ghost btn-sm ${showMentionBar ? 'active' : ''}`}
                onClick={() => setShowMentionBar((v) => !v)}
                title="快捷 @提及 协作成员"
              >
                <AtSign size={13} /> 提及成员
              </button>
            )}
            <button type="submit" className="btn btn-primary btn-sm" disabled={!draft.trim()}>
              <MessageSquarePlus size={14} />
              发表评论
            </button>
          </div>
        </form>
      ) : (
        <div className="info-banner">当前为只读成员角色，无法发表或回复评论。</div>
      )}

      <div className="comment-list">
        {visibleComments.length === 0 && (
          <div className="empty-hint">
            {filter === 'open' ? '当前没有未解决的评论' : '暂无协同评论'}
          </div>
        )}
        {visibleComments.map((item) => (
          <div
            key={item.id}
            className={`comment-card ${item.status === 'resolved' ? 'resolved' : ''}`}
          >
            <div className="comment-card-header">
              <span className="comment-author">
                <span className="dot" style={{ background: item.avatarColor }} />
                {item.authorName}
              </span>
              <span className="muted-text">
                {new Date(item.createdAt).toLocaleTimeString('zh-CN', {
                  hour: '2-digit',
                  minute: '2-digit',
                })}
              </span>
            </div>

            {item.anchorText && (
              <div className="comment-card-anchor">
                <Bookmark size={11} />
                <span>{item.anchorText}</span>
              </div>
            )}

            <p className="comment-body">{renderMentionText(item.body)}</p>

            {/* 线程回复列表 */}
            {item.replies && item.replies.length > 0 && (
              <div className="comment-replies">
                {item.replies.map((rep) => (
                  <div key={rep.id} className="comment-reply-item">
                    <div className="comment-reply-head">
                      <span className="comment-author">
                        <span className="dot" style={{ background: rep.avatarColor }} />
                        {rep.authorName}
                      </span>
                      <span className="muted-text">
                        {new Date(rep.createdAt).toLocaleTimeString('zh-CN', {
                          hour: '2-digit',
                          minute: '2-digit',
                        })}
                      </span>
                    </div>
                    <div className="comment-reply-body">{renderMentionText(rep.body)}</div>
                  </div>
                ))}
              </div>
            )}

            {canComment && replyingId === item.id && (
              <div className="comment-reply-box">
                <input
                  type="text"
                  autoFocus
                  placeholder="输入回复内容并回车..."
                  value={replyDraft}
                  onChange={(e) => setReplyDraft(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') handleReplySubmit(item);
                    if (e.key === 'Escape') setReplyingId(null);
                  }}
                />
                <button
                  type="button"
                  className="btn btn-primary btn-sm"
                  disabled={!replyDraft.trim()}
                  onClick={() => handleReplySubmit(item)}
                >
                  <Send size={12} />
                </button>
              </div>
            )}

            {canComment && (
              <div className="comment-card-footer">
                <button
                  type="button"
                  className="btn-link"
                  onClick={() => {
                    setReplyingId((prev) => (prev === item.id ? null : item.id));
                    setReplyDraft('');
                  }}
                >
                  <CornerDownRight size={12} /> 回复
                </button>
                <button type="button" className="btn-link" onClick={() => toggleStatus(item)}>
                  {item.status === 'open' ? (
                    <>
                      <CheckCircle2 size={12} /> 解决
                    </>
                  ) : (
                    <>
                      <RotateCw size={12} /> 重开
                    </>
                  )}
                </button>
              </div>
            )}
          </div>
        ))}
      </div>
    </div>
  );
}

export const CommentsPanel = memo(CommentsPanelImpl);
