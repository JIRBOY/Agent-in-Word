#!/usr/bin/env bash
# Claude-in-Word 安装脚本 (macOS / Linux)
# 使用方法: ./install.sh

set -e

PROJECT_ROOT="$(cd "$(dirname "$0")" && pwd)"

echo "🤖 Claude-in-Word 安装向导"
echo "=========================="
echo ""

# 1. 检查 Node.js
echo "[1/5] 检查 Node.js..."
if ! command -v node &> /dev/null; then
    echo "  ✗ Node.js 未安装"
    echo "    请前往 https://nodejs.org/ 安装 Node.js 20+"
    exit 1
fi
echo "  ✓ Node.js $(node --version)"

# 2. 检查 AI Agent CLI
echo ""
echo "[2/5] 检查 AI Agent CLI..."

agents_found=()

if command -v claude &> /dev/null; then
    echo "  ✓ Claude Code 已安装"
    agents_found+=("claude")
else
    echo "  ⚠ Claude Code 未安装"
    echo "    安装: npm install -g @anthropic-ai/claude-code"
fi

if command -v codex &> /dev/null; then
    echo "  ✓ Codex CLI 已安装"
    agents_found+=("codex")
else
    echo "  ⚠ Codex CLI 未安装"
    echo "    安装: npm install -g codex"
fi

if [ ${#agents_found[@]} -eq 0 ]; then
    echo ""
    echo "  ⚠ 未检测到任何 AI Agent CLI，插件仍可安装但无法使用 AI 功能"
fi

# 3. 安装 npm 依赖
echo ""
echo "[3/5] 安装项目依赖..."
cd "$PROJECT_ROOT"
npm install
echo "  ✓ 依赖安装完成"

# 4. 构建项目
echo ""
echo "[4/5] 构建项目..."
npm run build
echo "  ✓ 构建完成"

# 5. 安装指引
echo ""
echo "[5/5] Word 加载项安装..."

echo ""
echo "【macOS 桌面版】"
echo "1. 将 manifest.xml 复制到 Word 加载项目录:"
echo "   ~/Library/Containers/com.microsoft.Word/Data/Documents/wef/"
echo "2. 打开 Word → 插入 → 我的加载项"
echo "3. 选择 Claude-in-Word 并添加"
echo ""
echo "【Office 网页版】"
echo "1. 打开 Word 网页版 → 插入 → Office 加载项"
echo "2. 点击'上载我的加载项'"
echo "3. 选择 manifest.xml"
echo ""

echo "=========================="
echo "🎉 安装完成!"
echo ""
echo "启动方式:"
echo "  开发模式: npm run dev"
echo "  生产模式: npm start"
echo ""
