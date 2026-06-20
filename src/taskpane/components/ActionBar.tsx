import type { DocCommand } from '../../types';

interface ActionBarProps {
  commands: DocCommand[];
  onApply: () => void;
  onDiscard: () => void;
}

/**
 * 操作指令确认栏
 * 当 AI 返回文档操作指令时显示，让用户确认后再执行
 */
export function ActionBar({ commands, onApply, onDiscard }: ActionBarProps) {
  if (commands.length === 0) return null;

  const summary = getCommandSummary(commands);

  return (
    <div className="command-bar">
      <span title={summary}>
        {commands.length} 条操作指令待执行
      </span>
      <button className="btn btn-primary" onClick={onApply}>
        应用
      </button>
      <button className="btn btn-secondary" onClick={onDiscard}>
        放弃
      </button>
    </div>
  );
}

function getCommandSummary(commands: DocCommand[]): string {
  return commands.map((c) => c.action).join(', ');
}
