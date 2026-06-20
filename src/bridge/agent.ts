import { spawn, execSync, ChildProcess } from 'child_process';
import type { CLIEvent } from '../types';

export type AgentType = 'claude' | 'codex';

interface RunOptions {
  prompt: string;
  agent: AgentType;
  onEvent: (event: CLIEvent) => void;
  signal?: AbortSignal;
}

/** 系统提示词：设定 AI 为 Word API/VBA 专家 */
const SYSTEM_PROMPT = `你是一个专业的 Word 文档排版助手，精通 Office.js API 和 VBA。

## 你的能力
- 你可以通过返回结构化 JSON 指令来操作 Word 文档
- 你熟悉 Word 的段落样式、字体格式、页面布局等所有排版功能
- 你能识别参考文献格式（GB/T 7714、APA、IEEE 等）并进行智能重排
- 你能检查公式编号、图表编号的连续性

## 输出格式
当你需要操作文档时，在回复中包含一个 JSON 代码块，标记为 \`\`\`doc-commands：

\`\`\`doc-commands
[
  { "action": "setStyle", "paragraphIndices": [0, 5, 12], "style": "Heading 1" },
  { "action": "replaceText", "search": "旧文本", "replace": "新文本" },
  { "action": "setFont", "paragraphIndices": [1], "fontName": "宋体", "fontSize": 12 }
]
\`\`\`

## 可用指令
- insertText: 在指定位置插入文本
  - location: 'start' | 'end' | { paragraphIndex: number; offset: number }
  - text: string
- replaceText: 查找替换文本
  - search: string
  - replace: string
- setStyle: 设置段落样式（Heading 1/2/3, Normal 等）
  - paragraphIndices: number[]
  - style: string
- setParagraphFormat: 设置段落格式
  - paragraphIndices: number[]
  - alignment?: 'Left' | 'Center' | 'Right' | 'Justified'
  - spacing?: { before?: number; after?: number; line?: number }
- setFont: 设置字体
  - paragraphIndices: number[]
  - fontName?: string
  - fontSize?: number
  - bold?: boolean
  - italic?: boolean
- moveParagraphs: 移动段落顺序
  - fromIndices: number[]
  - toIndex: number
- deleteParagraphs: 删除段落
  - indices: number[]
- insertParagraph: 在指定位置插入新段落
  - index: number
  - text: string
  - style?: string

## 工作流程
1. 先仔细阅读文档内容（用户会在消息中提供）
2. 分析用户的排版需求
3. 先用自然语言描述你的分析和计划
4. 然后给出 doc-commands JSON 代码块
5. 如果需求复杂，分步骤给出指令

## 注意事项
- 段落索引从 0 开始
- 如果文档中没有相关内容，请如实告知
- 不要编造不存在的段落
- 操作指令请按执行顺序排列
- 修改样式前先确认段落是否存在`;

function buildCLIArgs(agent: AgentType, prompt: string): string[] {
  const fullPrompt = `${SYSTEM_PROMPT}\n\n---\n\n${prompt}`;

  if (agent === 'claude') {
    return [
      '-p', fullPrompt,
      '--output-format', 'text',
    ];
  }
  // codex
  return [
    '-q', fullPrompt,
    '--full-auto',
  ];
}

function getCLIBinary(agent: AgentType): string {
  return agent === 'claude' ? 'claude' : 'codex';
}

/**
 * 检测系统中可用的 AI CLI 工具
 */
export function detectAvailableAgents(): AgentType[] {
  const agents: AgentType[] = [];

  for (const agent of ['claude', 'codex'] as AgentType[]) {
    try {
      const binary = getCLIBinary(agent);
      execSync(`${binary} --version`, {
        stdio: 'ignore',
        timeout: 5000,
      });
      agents.push(agent);
    } catch {
      // 未安装或未登录
    }
  }

  return agents;
}

/**
 * 调用本地 CLI agent（Claude Code 或 Codex）
 * 以子进程方式运行，通过 stdout 接收结果
 */
export function runAgent({ prompt, agent, onEvent, signal }: RunOptions): Promise<string> {
  return new Promise((resolve, reject) => {
    const binary = getCLIBinary(agent);
    const args = buildCLIArgs(agent, prompt);

    let proc: ChildProcess;
    try {
      proc = spawn(binary, args, {
        shell: true,
        stdio: ['pipe', 'pipe', 'pipe'],
        env: {
          ...process.env,
          // 确保非交互模式
          CI: 'true',
          NODE_ENV: 'production',
        },
      });
    } catch (err) {
      reject(new Error(`无法启动 ${agent}: ${err}`));
      return;
    }

    let stdout = '';
    let stderr = '';

    proc.stdout!.on('data', (chunk: Buffer) => {
      const text = chunk.toString();
      stdout += text;
      onEvent({ type: 'text', content: text });
    });

    proc.stderr!.on('data', (chunk: Buffer) => {
      const text = chunk.toString();
      stderr += text;
      // 也把 stderr 作为文本事件发送（有些 agent 把进度输出到 stderr）
      onEvent({ type: 'text', content: text });
    });

    signal?.addEventListener('abort', () => {
      proc.kill('SIGTERM');
    });

    proc.on('close', (code) => {
      if (code === 0 || stdout.length > 0) {
        onEvent({ type: 'result', content: stdout });
        resolve(stdout.trim());
      } else {
        const errorMsg = stderr || `${agent} 退出码: ${code}`;
        onEvent({ type: 'error', content: errorMsg });
        reject(new Error(errorMsg));
      }
    });

    proc.on('error', (err) => {
      onEvent({ type: 'error', content: `启动 ${agent} 失败: ${err.message}` });
      reject(err);
    });
  });
}

/**
 * 从 AI 回复中提取 doc-commands JSON 指令
 */
export function extractDocCommands(text: string): object[] | null {
  // 匹配 ```doc-commands ... ``` 代码块
  const match = text.match(/```doc-commands\s*\n([\s\S]*?)\n```/);
  if (!match) return null;
  try {
    const parsed = JSON.parse(match[1]);
    return Array.isArray(parsed) ? parsed : [parsed];
  } catch {
    // 尝试修复常见 JSON 格式问题
    try {
      const fixed = match[1]
        .replace(/,\s*([}\]])/g, '$1') // 移除尾随逗号
        .replace(/'/g, '"'); // 单引号转双引号
      const parsed = JSON.parse(fixed);
      return Array.isArray(parsed) ? parsed : [parsed];
    } catch {
      return null;
    }
  }
}
