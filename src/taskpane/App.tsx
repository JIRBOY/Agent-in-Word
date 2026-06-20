import { useState } from 'react';
import { ChatWindow } from './components/ChatWindow';
import { AgentSelector } from './components/AgentSelector';
import { ActionBar } from './components/ActionBar';
import { useChat } from './hooks/useChat';

export default function App() {
  const [agent, setAgent] = useState<'claude' | 'codex'>('claude');

  const {
    messages,
    isStreaming,
    error,
    pendingCommands,
    sendMessage,
    applyPendingCommands,
    discardCommands,
  } = useChat({ agent });

  return (
    <div className="app">
      <header className="app-header">
        <h1>🤖 Claude-in-Word</h1>
        <AgentSelector value={agent} onChange={setAgent} />
      </header>

      <ChatWindow
        messages={messages}
        isStreaming={isStreaming}
        error={error}
        onSend={sendMessage}
      />

      <ActionBar
        commands={pendingCommands}
        onApply={applyPendingCommands}
        onDiscard={discardCommands}
      />
    </div>
  );
}
