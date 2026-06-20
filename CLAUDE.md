# Claude-in-Word

Word 插件 + 本地 AI Agent 桥接方案。插件本身不含 AI 逻辑，仅提供 UI 和文档操作接口，所有智能任务委托给本机安装的 Claude Code / Codex CLI。

## 架构

```
┌─────────────────────────────────┐
│         Word (Office.js)        │
│  ┌───────────┐  ┌────────────┐  │
│  │  Ribbon    │  │ Task Pane  │  │
│  │  菜单按钮   │  │  聊天窗口   │  │
│  └─────┬─────┘  └─────┬──────┘  │
│        │              │         │
└────────┼──────────────┼─────────┘
         │              │
    ┌────▼──────────────▼─────┐
    │  Local Bridge Service   │
    │  (Node.js Express)      │
    │  - 文档读写 (Office.js)  │
    │  - Claude Code CLI 调用  │
    │  - WebSocket 实时通信    │
    └────────┬────────────────┘
             │
    ┌────────▼────────────────┐
    │  Claude Code CLI        │
    │  (本机已安装)             │
    │  claude -p "prompt"     │
    │  --headless / --print   │
    └─────────────────────────┘
```

## 核心设计原则

- **插件零 AI 逻辑**：不硬编码参考文献重排、公式检查等规则
- **AI 决策，插件执行**：Claude Code / Codex 分析文档 → 返回操作指令 → 插件通过 Office.js 执行
- **聊天驱动**：用户在 Task Pane 聊天窗口输入自然语言指令，如"按引用顺序重排参考文献"
- **无需 API Key**：直接调用本机 `claude` CLI，利用用户已有的 Claude Code 登录态
- **提供安装脚本或安装方法说明**

## 技术栈

- **Office Add-in**: TypeScript + Office.js + React
- **构建工具**: Vite
- **包管理**: npm
- **本地服务**: Node.js Express + WebSocket
- **AI Agent**: Claude Code CLI (claude -p --output-format json)
- **目标 Word**: 2019-2026

## 项目结构

```
Claude-in-Word/
├── CLAUDE.md
├── src/
│   ├── taskpane/           # Task Pane 聊天 UI (React)
│   │   ├── App.tsx
│   │   ├── components/     # ChatWindow, MessageBubble, ActionBar
│   │   └── hooks/          # useChat, useDocument
│   ├── commands/           # Ribbon 命令处理
│   ├── bridge/             # 本地桥接服务
│   │   ├── server.ts       # Express + WebSocket
│   │   ├── claude-cli.ts   # Claude Code CLI 封装
│   │   └── doc-ops.ts      # 文档操作指令解析与执行
│   ├── services/           # Office.js 文档操作封装
│   │   ├── document.ts     # 读写文档内容
│   │   └── formatting.ts   # 格式操作
│   └── types/              # TypeScript 类型
├── manifest.xml            # Office Add-in 清单
├── package.json
├── tsconfig.json
└── vite.config.ts
```

## 通信流程

1. 用户在聊天窗口输入指令
2. Task Pane → WebSocket → Bridge Service
3. Bridge Service 读取当前文档内容 (Office.js)
4. 将文档内容 + 用户指令拼成 prompt，调用 `claude -p`
5. Claude Code 分析并返回结构化操作指令 (JSON)
6. Bridge Service 解析指令 → 通过 Office.js 应用到文档
7. 实时流式返回 AI 回复到聊天窗口
