import { useState } from 'react';
import type { Conversation, ConversationStore } from '../../core/conversations';

interface Props {
  store: ConversationStore;
  conversations: Conversation[];
  activeId: string | null;
  busy: boolean;
  onClose: () => void;
}

function formatTime(t: number) {
  const d = new Date(t);
  const today = new Date();
  const sameDay = d.toDateString() === today.toDateString();
  const pad = (n: number) => String(n).padStart(2, '0');
  return sameDay ? `${pad(d.getHours())}:${pad(d.getMinutes())}` : `${d.getMonth() + 1}/${d.getDate()}`;
}

/** History drawer: switch, rename and delete conversations (no window.confirm: blocked in Office WebViews). */
export function ConversationList({ store, conversations, activeId, busy, onClose }: Props) {
  const [renaming, setRenaming] = useState<{ id: string; title: string } | null>(null);
  const [confirmDelete, setConfirmDelete] = useState<string | null>(null);

  const commitRename = () => {
    if (renaming) store.rename(renaming.id, renaming.title);
    setRenaming(null);
  };

  return (
    <section className="conv-list" aria-label="历史会话">
      <div className="panel-head">
        <h2>历史会话</h2>
        <button type="button" className="btn ghost sm" onClick={onClose}>
          收起
        </button>
      </div>
      {!conversations.length && <p className="muted empty">还没有会话</p>}
      <ul>
        {conversations.map((c) => (
          <li key={c.id} className={c.id === activeId ? 'active' : ''}>
            {renaming?.id === c.id ? (
              <form
                className="row grow"
                onSubmit={(e) => {
                  e.preventDefault();
                  commitRename();
                }}
              >
                <input
                  aria-label="会话名称"
                  autoFocus
                  value={renaming.title}
                  onChange={(e) => setRenaming({ ...renaming, title: e.target.value })}
                  onKeyDown={(e) => e.key === 'Escape' && setRenaming(null)}
                />
                <button type="submit" className="btn sm primary">
                  保存
                </button>
              </form>
            ) : (
              <button
                type="button"
                className="conv-main"
                onClick={() => {
                  store.setActive(c.id);
                  onClose();
                }}
                title={c.title}
              >
                <span className="conv-title">{c.title}</span>
                <small className="muted">
                  {c.messages.length} 条 · {formatTime(c.updatedAt)}
                </small>
              </button>
            )}
            {renaming?.id !== c.id && (
              <>
                <button type="button" className="btn ghost sm" aria-label={`重命名 ${c.title}`} onClick={() => setRenaming({ id: c.id, title: c.title })}>
                  重命名
                </button>
                {confirmDelete === c.id ? (
                  <button
                    type="button"
                    className="btn sm danger"
                    disabled={busy && c.id === activeId}
                    onClick={() => {
                      store.remove(c.id);
                      setConfirmDelete(null);
                    }}
                  >
                    确认删除
                  </button>
                ) : (
                  <button type="button" className="btn ghost sm danger" aria-label={`删除 ${c.title}`} onClick={() => setConfirmDelete(c.id)}>
                    删除
                  </button>
                )}
              </>
            )}
          </li>
        ))}
      </ul>
    </section>
  );
}
