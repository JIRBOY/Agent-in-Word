import React from 'react';

export interface MessageBubbleProps {
  role: 'user' | 'assistant' | 'error';
  content: string;
  agent?: string;
}

export function MessageBubble({ role, content, agent }: MessageBubbleProps) {
  return (
    <div className={`message message-${role}`}>
      {role === 'assistant' && agent && (
        <span className="message-agent">{agent}</span>
      )}
      <div className="message-content">
        {formatMessage(content)}
      </div>
    </div>
  );
}

/** 简单的 markdown 式格式化 */
function formatMessage(text: string): React.ReactNode {
  // 将 ```doc-commands 代码块高亮显示
  const parts = text.split(/(```doc-commands[\s\S]*?```)/g);
  return parts.map((part, i) => {
    if (part.startsWith('```doc-commands')) {
      const code = part.replace(/```doc-commands\s*\n?/, '').replace(/\n?```$/, '');
      return (
        <pre key={i} className="code-block doc-commands">
          {code}
        </pre>
      );
    }
    if (part.startsWith('```')) {
      const code = part.replace(/```\w*\s*\n?/, '').replace(/\n?```$/, '');
      return <pre key={i} className="code-block">{code}</pre>;
    }
    return <span key={i}>{part}</span>;
  });
}
