import { useState, useRef, useCallback, useEffect } from 'react';
import type { StreamMessage, DocCommand, UserMessage } from '../../types';

interface Message {
  role: 'user' | 'assistant';
  content: string;
  agent?: string;
}

interface Options {
  agent: 'claude' | 'codex';
  onCommand: (cmd: DocCommand) => void;
}

const BRIDGE_PORT = Number((import.meta as any).env?.VITE_BRIDGE_PORT || 3001);
const WS_URL = `ws://localhost:${BRIDGE_PORT}/ws`;

export function useConnector({ agent, onCommand }: Options) {
  const [messages, setMessages] = useState<Message[]>([]);
  const [isStreaming, setIsStreaming] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const wsRef = useRef<WebSocket | null>(null);
  const bufferRef = useRef('');

  // 建立 WebSocket 连接
  useEffect(() => {
    const ws = new WebSocket(WS_URL);
    wsRef.current = ws;

    ws.onopen = () => {
      console.log('[ws] connected to bridge');
      setError(null);
    };

    ws.onmessage = (event) => {
      const msg: StreamMessage = JSON.parse(event.data);

      switch (msg.type) {
        case 'text_delta':
          bufferRef.current += msg.delta || '';
          // 更新最后一条 assistant 消息
          setMessages((prev) => {
            const updated = [...prev];
            const last = updated[updated.length - 1];
            if (last?.role === 'assistant') {
              updated[updated.length - 1] = { ...last, content: bufferRef.current };
            }
            return updated;
          });
          break;

        case 'command':
          if (msg.command) onCommand(msg.command);
          break;

        case 'error':
          setError(msg.error || '未知错误');
          setIsStreaming(false);
          break;

        case 'done':
          setIsStreaming(false);
          setMessages((prev) => {
            const updated = [...prev];
            const last = updated[updated.length - 1];
            if (last?.role === 'assistant') {
              updated[updated.length - 1] = { ...last, agent: msg.agent };
            }
            return updated;
          });
          break;
      }
    };

    ws.onclose = () => {
      console.log('[ws] disconnected');
    };

    ws.onerror = () => {
      setError('无法连接到 Bridge 服务，请确认已启动');
    };

    return () => {
      ws.close();
    };
  }, [onCommand]);

  const sendMessage = useCallback(
    (content: string) => {
      const ws = wsRef.current;
      if (!ws || ws.readyState !== WebSocket.OPEN) {
        setError('未连接到 Bridge 服务');
        return;
      }

      setError(null);
      setIsStreaming(true);
      bufferRef.current = '';

      // 添加用户消息和空的 assistant 消息占位
      setMessages((prev) => [
        ...prev,
        { role: 'user', content },
        { role: 'assistant', content: '' },
      ]);

      const msg: UserMessage = { type: 'chat', content, agent };
      ws.send(JSON.stringify(msg));
    },
    [agent]
  );

  return { messages, sendMessage, isStreaming, error };
}
