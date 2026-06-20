# Claude-in-Word

> Word 插件 + 本地 AI Agent 桥接方案。插件本身不含 AI 逻辑，仅提供 UI 和文档操作接口，所有智能任务委托给本机安装的 Claude Code / Codex CLI。

## ✨ 特性

- 🤖 **插件零 AI 逻辑**：不硬编码任何排版规则，所有决策由 AI 完成
- 💬 **聊天驱动**：用自然语言描述需求，如"按引用顺序重排参考文献"
- 🔑 **无需 API Key**：直接调用本机 `claude` / `codex` CLI，复用已有登录态
- ⚡ **实时流式响应**：WebSocket 通信，AI 回复逐字显示
- 🛡️ **操作确认**：AI 生成的文档操作指令需用户确认后才执行
- 🔄 **多 Agent 支持**：可切换 Claude Code 和 Codex

## 🏗️ 架构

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
    │  - WebSocket 实时通信    │
    │  - Claude Code CLI 调用  │
    └────────┬────────────────┘
             │
    ┌────────▼────────────────┐
    │  Claude Code / Codex    │
    │  (本机已安装的 CLI)       │
    └─────────────────────────┘
```

### 通信流程

1. 用户在 Task Pane 聊天窗口输入指令
2. Task Pane 读取当前文档内容（Office.js）
3. 文档内容 + 用户指令 → WebSocket → Bridge Service
4. Bridge Service 调用本地 `claude -p` / `codex -q`
5. AI 分析文档并返回结构化操作指令（JSON）
6. 前端显示指令预览，用户确认后通过 Office.js 执行
7. 实时流式返回 AI 回复到聊天窗口

## 📦 技术栈

| 层 | 技术 |
|---|---|
| Office Add-in | TypeScript + Office.js + React 19 |
| 构建工具 | Vite 6 |
| 本地服务 | Node.js Express + ws (WebSocket) |
| AI Agent | Claude Code CLI / Codex CLI |
| 目标 Word | 2019-2026 / Microsoft 365 |

## 📁 项目结构

```
Claude-in-Word/
├── scripts/
│   └── install.js           # Node.js 跨平台安装向导
├── src/
│   ├── taskpane/            # Task Pane 聊天 UI (React)
│   │   ├── App.tsx          # 主应用组件
│   │   ├── index.tsx        # 入口文件
│   │   ├── taskpane.html    # HTML 模板
│   │   ├── taskpane.css     # 样式
│   │   ├── commands.ts      # Ribbon 命令入口（构建输出 commands.js）
│   │   ├── components/      # UI 组件
│   │   │   ├── ChatWindow.tsx
│   │   │   ├── MessageBubble.tsx
│   │   │   ├── ActionBar.tsx
│   │   │   └── AgentSelector.tsx
│   │   ├── hooks/           # 自定义 Hooks
│   │   │   ├── useChat.ts
│   │   │   ├── useConnector.ts
│   │   │   └── useDocument.ts
│   │   ├── services/        # Office.js 封装
│   │   │   ├── document.ts  # 文档读写与指令执行
│   │   │   └── formatting.ts # 高级格式检查与操作
│   │   └── public/assets/   # 静态资源（图标等）
│   ├── commands/
│   │   └── ribbon.ts        # Ribbon 按钮命令处理
│   ├── bridge/              # 本地桥接服务
│   │   ├── server.ts        # Express + WebSocket 服务
│   │   └── agent.ts         # CLI Agent 封装（含可用性检测）
│   └── types/               # TypeScript 类型定义
│       └── index.ts
├── manifest.xml             # Office Add-in 清单
├── package.json
├── tsconfig.json            # Task Pane / 前端 TS 配置
├── tsconfig.bridge.json     # Bridge 服务 TS 配置
├── vite.config.ts           # Vite 配置（含 commands.js 固定输出名）
├── install.ps1              # Windows PowerShell 安装脚本
├── install.sh               # macOS/Linux 安装脚本
├── CLAUDE.md                # 项目规范
└── README.md
```

## 🚀 快速开始

### 前置要求

- **Node.js 20+**
- **Word 2019-2026** 或 **Microsoft 365**（桌面版或网页版）
- **Claude Code CLI** 或 **Codex CLI**（至少一个，已登录）

安装 Claude Code：
```bash
npm install -g @anthropic-ai/claude-code
claude  # 按提示登录
```

### 一键安装

**Windows (PowerShell):**
```powershell
.\install.ps1
```

**macOS / Linux:**
```bash
./install.sh
```

**Node.js 跨平台:**
```bash
node scripts/install.js
```

### 手动安装

```bash
# 1. 安装依赖
npm install

# 2. 构建
npm run build

# 3. 开发模式（同时启动 bridge + task pane 开发服务器）
npm run dev

# 4. 或生产模式
npm start
```

## 📝 在 Word 中加载插件

### Windows 桌面版

1. 启动开发服务：`npm run dev`
2. 打开 Word → **文件** → **选项** → **信任中心** → **信任中心设置**
3. 选择 **受信任的加载项目录**
4. 点击 **添加新目录**，选择本项目文件夹
5. 勾选 **显示在菜单中**，点击确定
6. 重启 Word → **插入** → **我的加载项** → **共享文件夹**
7. 选择 "Claude-in-Word" 并添加
8. Ribbon 上出现 **🤖 Claude** 选项卡

### macOS 桌面版

1. 启动开发服务：`npm run dev`
2. 打开 Word → **插入** → **获取加载项** → **我的加载项**
3. 点击 **上载我的加载项**
4. 选择 `manifest.xml` 文件
5. 点击 **上载**

### Office 网页版

1. 启动开发服务：`npm run dev`
2. 打开 Word 网页版 → **插入** → **Office 加载项**
3. 点击 **上载我的加载项**
4. 选择 `manifest.xml` 文件
5. 点击 **上载**

> 💡 **提示**：首次运行开发模式时，`vite-plugin-mkcert` 会自动生成并安装自签名 HTTPS 证书（可能需要管理员/root 权限）。

## 💬 使用方式

### 聊天指令示例

在聊天窗口中输入自然语言指令，例如：

| 场景 | 指令示例 |
|------|---------|
| 参考文献重排 | "按引用顺序重排参考文献，格式用 GB/T 7714" |
| 编号检查 | "检查全文的公式编号是否连续" |
| 标题格式 | "把所有一级标题改为黑体三号居中" |
| 段落格式 | "统一正文段落行距为1.5倍，首行缩进2字符" |
| 格式建议 | "分析当前文档排版，给出改进建议" |

### 快速排版按钮

选中文本后，点击 Ribbon 上的 **快速排版** 按钮，AI 会自动分析选中内容并给出排版建议。

### Agent 切换

点击右上角的 **Claude / Codex** 按钮切换使用的 AI Agent。

### 操作确认

AI 返回文档操作指令后，底部会出现确认栏：
- **应用**：执行所有指令
- **放弃**：取消所有指令

## 🔧 配置

### 环境变量

| 变量 | 默认值 | 说明 |
|------|--------|------|
| `BRIDGE_PORT` | `3001` | Bridge 服务端口 |
| `VITE_BRIDGE_PORT` | `3001` | 前端连接的 Bridge 端口（开发模式） |
| `CORS_ORIGIN` | `https://localhost:5173` | CORS 允许的源 |

### 修改端口

修改 Bridge 端口：
```bash
BRIDGE_PORT=4000 npm run dev:bridge
```

修改 Task Pane 端口：
编辑 `vite.config.ts` 中的 `server.port`。

## 🤖 AI 指令协议

AI 通过回复中包含的 ` ```doc-commands ` 代码块来操作文档。

### 指令格式

```json
[
  {
    "action": "setStyle",
    "paragraphIndices": [0, 5, 12],
    "style": "Heading 1"
  },
  {
    "action": "replaceText",
    "search": "旧文本",
    "replace": "新文本"
  }
]
```

### 可用指令

| 指令 | 说明 | 参数 |
|------|------|------|
| `insertText` | 在指定位置插入文本 | `location`, `text` |
| `replaceText` | 查找替换文本 | `search`, `replace` |
| `setStyle` | 设置段落样式 | `paragraphIndices`, `style` |
| `setParagraphFormat` | 设置段落格式 | `paragraphIndices`, `alignment`, `spacing` |
| `setFont` | 设置字体 | `paragraphIndices`, `fontName`, `fontSize`, `bold`, `italic` |
| `moveParagraphs` | 移动段落 | `fromIndices`, `toIndex` |
| `deleteParagraphs` | 删除段落 | `indices` |
| `insertParagraph` | 插入新段落 | `index`, `text`, `style` |
| `custom` | 自定义（VBA 暂不支持） | `description`, `vba` |

段落索引从 0 开始计数。

## 🔒 安全说明

- **所有 AI 处理在本地完成**：文档内容不会上传到任何云端（除了 AI CLI 本身的请求）
- **操作二次确认**：AI 生成的指令需用户确认后才会执行
- **无 API Key 存储**：不存储任何 API 密钥，直接使用本机 CLI 的登录态
- **开源可审计**：所有代码可审计，无隐藏逻辑

## 🐛 故障排除

### Word 中找不到加载项

- 确认 manifest.xml 在项目根目录
- 确认已添加受信任目录
- 尝试重启 Word

### 无法连接到 Bridge 服务

- 确认 Bridge 服务已启动：`npm run dev:bridge`
- 检查端口是否被占用
- 检查防火墙设置

### AI 没有返回预期指令

- 尝试更详细地描述需求
- 确保文档内容能被正确读取
- 查看浏览器控制台是否有错误信息

### 证书错误

- 首次运行会自动安装证书，如失败可手动信任
- Windows: certmgr.msc → 受信任的根证书颁发机构
- macOS: 钥匙串访问 → 系统 → 导入证书

## 📜 许可证

MIT License

## 🤝 贡献

欢迎提交 Issue 和 Pull Request！
