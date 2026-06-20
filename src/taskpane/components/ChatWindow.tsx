import { useState, useRef, useEffect, type KeyboardEvent } from 'react';
import { MessageBubble } from './MessageBubble';

interface Message {
  role: 'user' | 'assistant';
  content: string;
  agent?: string;
}

interface Props {
  messages: Message[];
  isStreaming: boolean;
  error: string | null;
  onSend: (content: string) => void;
}

export function ChatWindow({ messages, isStreaming, error, onSend }: Props) {
  const [input, setInput] = useState('');
  const bottomRef = useRef<HTMLDivElement>(null);
  const textareaRef = useRef<HTMLTextAreaElement>(null);

  useEffect(() => {
    bottomRef.current?.scrollIntoView({ behavior: 'smooth' });
  }, [messages, isStreaming]);

  const handleSend = () => {
    const text = input.trim();
    if (!text || isStreaming) return;
    onSend(text);
    setInput('');
  };

  const handleKeyDown = (e: KeyboardEvent<HTMLTextAreaElement>) => {
    if (e.key === 'Enter' && !e.shiftKey) {
      e.preventDefault();
      handleSend();
    }
  };

  // 快速指令建议
  const quickPrompts = [
    '按引用顺序重排参考文献',
    '检查公式编号是否连续',
    '把所有标题改为黑体三号',
    '统一段落行距为1.5倍',
  ];

  return (
    <div className="chat-container">
      <div className="chat-messages">
        {messages.length === 0 && (
          <div className="chat-hint">
            <p>👋 你好！我是你的 Word 排版助手。</p>
            <p>你可以告诉我：</p>
            <ul>
              {quickPrompts.map((p, i) => (
                <li key={i}>
                  <button
                    className="quick-prompt-btn"
                    onClick={() => onSend(p)}
                    disabled={isStreaming}
                  >
                    {p}
                  </button>
                </li>
              ))}
            </ul>
          </div>
        )}

        {messages.map((msg, i) => (
          <MessageBubble
            key={i}
            role={msg.role}
            content={msg.content}
            agent={msg.agent}
          />
        ))}

        {isStreaming && (
          <div className="message message-assistant streaming">
            <div className="typing-indicator">
              <span></span><span></span><span></span>
            </div>
          </div>
        )}

        {error && (
          <div className="message message-error">
            ⚠️ {error}
          </div>
        )}

        <div ref={bottomRef} />
      </div>

      <div className="chat-input-bar">
        <textarea
          ref={textareaRef}
          className="chat-input"
          value={input}
          onChange={(e) => setInput(e.target.value)}
          onKeyDown={handleKeyDown}
          placeholder="输入排版指令，回车发送，Shift+回车换行..."
          rows={2}
          disabled={isStreaming}
        />
        <button
          className="btn btn-send"
          onClick={handleSend}
          disabled={isStreaming || !input.trim()}
        >
          {isStreaming ? '...' : '发送'}
        </button>
      </div>
    </div>
  );
}
