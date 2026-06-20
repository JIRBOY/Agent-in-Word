interface Props {
  value: 'claude' | 'codex';
  onChange: (agent: 'claude' | 'codex') => void;
}

export function AgentSelector({ value, onChange }: Props) {
  return (
    <div className="agent-selector">
      <button
        className={value === 'claude' ? 'active' : ''}
        onClick={() => onChange('claude')}
      >
        Claude
      </button>
      <button
        className={value === 'codex' ? 'active' : ''}
        onClick={() => onChange('codex')}
      >
        Codex
      </button>
    </div>
  );
}
