import { useEffect, useState } from 'react';
import * as Y from 'yjs';
import { YDOC_ROOTS } from '@online-office/shared-schema';
import { CheckCircle2, MessageSquarePlus, RotateCw } from 'lucide-react';

interface CommentEntry {
  id: string;
  authorId: string;
  authorName: string;
  avatarColor: string;
  body: string;
  status: 'open' | 'resolved';
  createdAt: number;
}

interface CommentsPanelProps {
  ydoc: Y.Doc;
  canComment: boolean;
  currentUser: { id: string; name: string; avatarColor: string };
}

export function CommentsPanel({ ydoc, canComment, currentUser }: CommentsPanelProps) {
  const [comments, setComments] = useState<CommentEntry[]>([]);
  const [draft, setDraft] = useState('');

  useEffect(() => {
    const commentsMap = ydoc.getMap<CommentEntry>(YDOC_ROOTS.COMMENTS);
    const syncList = () => {
      const items: CommentEntry[] = [];
      commentsMap.forEach((val) => {
        if (val && typeof val === 'object' && 'id' in val) {
          items.push(val);
        }
      });
      items.sort((a, b) => b.createdAt - a.createdAt);
      setComments(items);
    };

    syncList();
    commentsMap.observe(syncList);
    return () => commentsMap.unobserve(syncList);
  }, [ydoc]);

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
        status: 'open',
        createdAt: Date.now(),
      });
    }, 'local-comment');
    setDraft('');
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
      <div className="drawer-subtitle">
        实时协同评论区（评论者角色可正常发表与回复评论，服务端严格拦截对正文的越权修改）
      </div>

      {canComment ? (
        <form className="comment-form" onSubmit={handleSubmit}>
          <textarea
            rows={3}
            placeholder="输入协同评论内容（实时同步给所有在线协作者）..."
            value={draft}
            onChange={(e) => setDraft(e.target.value)}
          />
          <button type="submit" className="btn btn-primary" disabled={!draft.trim()}>
            <MessageSquarePlus size={15} />
            发表评论
          </button>
        </form>
      ) : (
        <div className="info-banner">当前为只读成员角色，无法发表评论。</div>
      )}

      <div className="comment-list">
        {comments.length === 0 && <div className="empty-hint">暂无协同评论</div>}
        {comments.map((item) => (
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
                {new Date(item.createdAt).toLocaleTimeString('zh-CN')}
              </span>
            </div>
            <p className="comment-body">{item.body}</p>
            {canComment && (
              <button
                className="btn-link"
                onClick={() => toggleStatus(item)}
              >
                {item.status === 'open' ? (
                  <>
                    <CheckCircle2 size={13} /> 标记为已解决
                  </>
                ) : (
                  <>
                    <RotateCw size={13} /> 重新打开
                  </>
                )}
              </button>
            )}
          </div>
        ))}
      </div>
    </div>
  );
}
