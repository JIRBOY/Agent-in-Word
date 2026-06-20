import { useState, useCallback, useEffect } from 'react';
import { useConnector } from './useConnector';
import { useDocument } from './useDocument';
import type { DocCommand } from '../../types';

interface UseChatOptions {
  agent: 'claude' | 'codex';
}

/**
 * 聊天 Hook
 * 整合 WebSocket 连接 + 文档操作
 */
export function useChat({ agent }: UseChatOptions) {
  const [pendingCommands, setPendingCommands] = useState<DocCommand[]>([]);

  const handleCommand = useCallback((cmd: DocCommand) => {
    setPendingCommands((prev) => [...prev, cmd]);
  }, []);

  const { messages, sendMessage: rawSend, isStreaming, error } = useConnector({
    agent,
    onCommand: handleCommand,
  });

  const { getPromptContext, applyCommands } = useDocument();

  const sendMessage = useCallback(
    async (userMsg: string) => {
      try {
        const docContext = await getPromptContext();
        const fullPrompt = docContext
          ? `## 当前文档内容\n\n\`\`\`\n${docContext}\n\`\`\`\n\n## 用户指令\n\n${userMsg}`
          : userMsg;
        rawSend(fullPrompt);
      } catch {
        // Office.js 不可用时（开发环境）直接发送
        rawSend(userMsg);
      }
    },
    [getPromptContext, rawSend]
  );

  const applyPendingCommands = useCallback(async () => {
    if (pendingCommands.length === 0) return false;
    const success = await applyCommands(pendingCommands);
    if (success) {
      setPendingCommands([]);
    }
    return success;
  }, [pendingCommands, applyCommands]);

  const discardCommands = useCallback(() => {
    setPendingCommands([]);
  }, []);

  // 监听 Ribbon "快速排版" 传来的消息（通过 localStorage 传递）
  useEffect(() => {
    const check = () => {
      const pending = localStorage.getItem('claude-in-word-pending-message');
      if (pending) {
        localStorage.removeItem('claude-in-word-pending-message');
        sendMessage(pending);
      }
    };
    const timer = setInterval(check, 1000);
    return () => clearInterval(timer);
  }, [sendMessage]);

  return {
    messages,
    isStreaming,
    error,
    pendingCommands,
    sendMessage,
    applyPendingCommands,
    discardCommands,
  };
}
