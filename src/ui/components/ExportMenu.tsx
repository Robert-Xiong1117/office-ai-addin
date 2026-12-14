import { useState } from 'react';
import type { Conversation } from '../../core/conversations';
import { conversationToMarkdown, copyMarkdown, downloadMarkdown, exportFileName } from '../../core/exportConversation';
import '../templates.css';

interface Props {
  conversation: Conversation | undefined;
  /** Configured API keys, redacted verbatim if they ever appear in a message. */
  secrets?: readonly (string | undefined)[];
  host?: string;
  /** Result feedback ("已下载 …" / errors). */
  onResult: (message: string, ok: boolean) => void;
  /** Injection points for tests. */
  download?: (markdown: string, fileName: string) => boolean;
  copy?: (markdown: string) => Promise<boolean>;
}

/** "导出" button in the chat header: download the current conversation as .md, or copy it. */
export function ExportMenu({ conversation, secrets, host, onResult, download = downloadMarkdown, copy = copyMarkdown }: Props) {
  const [open, setOpen] = useState(false);
  const empty = !conversation || !conversation.messages.length;
  const build = () => conversationToMarkdown(conversation!, { secrets, host });

  return (
    <div className="export-menu">
      <button type="button" className="btn ghost sm" aria-label="导出 Markdown" title="导出当前会话为 Markdown" aria-haspopup="menu" aria-expanded={open} disabled={empty} onClick={() => setOpen(!open)}>
        导出
      </button>
      {open && !empty && (
        <div role="menu" aria-label="导出方式">
          <button
            type="button"
            role="menuitem"
            className="btn ghost sm"
            onClick={() => {
              setOpen(false);
              const name = exportFileName(conversation!);
              const ok = download(build(), name);
              onResult(ok ? `✓ 已导出 ${name}` : '当前环境不支持下载，请改用「复制 Markdown」', ok);
            }}
          >
            下载 .md 文件
          </button>
          <button
            type="button"
            role="menuitem"
            className="btn ghost sm"
            onClick={() => {
              setOpen(false);
              void copy(build()).then((ok) => onResult(ok ? '✓ 已复制 Markdown 到剪贴板' : '无法访问剪贴板，请改用「下载 .md 文件」', ok));
            }}
          >
            复制 Markdown
          </button>
        </div>
      )}
    </div>
  );
}
