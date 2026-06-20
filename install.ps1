# Claude-in-Word 安装脚本 (Windows PowerShell)
# 使用方法: 右键 -> 使用 PowerShell 运行，或在终端执行: .\install.ps1

param(
    [switch]$SkipDeps,
    [switch]$SkipBuild
)

$ErrorActionPreference = "Stop"
$ProjectRoot = Split-Path -Parent $MyInvocation.MyCommand.Path

Write-Host "🤖 Claude-in-Word 安装向导" -ForegroundColor Cyan
Write-Host "==========================" -ForegroundColor Cyan
Write-Host ""

# 1. 检查 Node.js
Write-Host "[1/5] 检查 Node.js..." -ForegroundColor Yellow
try {
    $nodeVersion = node --version
    Write-Host "  ✓ Node.js $nodeVersion" -ForegroundColor Green
} catch {
    Write-Host "  ✗ Node.js 未安装" -ForegroundColor Red
    Write-Host "    请前往 https://nodejs.org/ 安装 Node.js 20+"
    exit 1
}

# 2. 检查 AI Agent CLI
Write-Host ""
Write-Host "[2/5] 检查 AI Agent CLI..." -ForegroundColor Yellow

$agentsFound = @()

try {
    $claudeVersion = claude --version 2>$null
    Write-Host "  ✓ Claude Code 已安装" -ForegroundColor Green
    $agentsFound += "claude"
} catch {
    Write-Host "  ⚠ Claude Code 未安装" -ForegroundColor Yellow
    Write-Host "    安装: npm install -g @anthropic-ai/claude-code"
}

try {
    $codexVersion = codex --version 2>$null
    Write-Host "  ✓ Codex CLI 已安装" -ForegroundColor Green
    $agentsFound += "codex"
} catch {
    Write-Host "  ⚠ Codex CLI 未安装" -ForegroundColor Yellow
    Write-Host "    安装: npm install -g codex"
}

if ($agentsFound.Count -eq 0) {
    Write-Host ""
    Write-Host "  ⚠ 未检测到任何 AI Agent CLI，插件仍可安装但无法使用 AI 功能" -ForegroundColor Yellow
}

# 3. 安装 npm 依赖
if (-not $SkipDeps) {
    Write-Host ""
    Write-Host "[3/5] 安装项目依赖..." -ForegroundColor Yellow
    Set-Location $ProjectRoot
    npm install
    Write-Host "  ✓ 依赖安装完成" -ForegroundColor Green
} else {
    Write-Host ""
    Write-Host "[3/5] 跳过依赖安装" -ForegroundColor Yellow
}

# 4. 构建项目
if (-not $SkipBuild) {
    Write-Host ""
    Write-Host "[4/5] 构建项目..." -ForegroundColor Yellow
    Set-Location $ProjectRoot
    npm run build
    Write-Host "  ✓ 构建完成" -ForegroundColor Green
} else {
    Write-Host ""
    Write-Host "[4/5] 跳过构建" -ForegroundColor Yellow
}

# 5. 注册到 Word 受信任加载项目录
Write-Host ""
Write-Host "[5/5] 注册 Word 加载项..." -ForegroundColor Yellow

# 尝试自动注册（需要管理员权限）
$manifestPath = Join-Path $ProjectRoot "manifest.xml"

try {
    # 尝试通过注册表注册受信任目录
    $regPath = "HKCU:\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs"
    if (-not (Test-Path $regPath)) {
        New-Item -Path $regPath -Force | Out-Null
    }

    $catalogId = [guid]::NewGuid().ToString()
    $catalogPath = $ProjectRoot

    New-Item -Path "$regPath\$catalogId" -Force | Out-Null
    Set-ItemProperty -Path "$regPath\$catalogId" -Name "Url" -Value $catalogPath -Force
    Set-ItemProperty -Path "$regPath\$catalogId" -Name "Id" -Value $catalogId -Force
    Set-ItemProperty -Path "$regPath\$catalogId" -Name "DisplayName" -Value "Claude-in-Word" -Force

    Write-Host "  ✓ 已注册受信任加载项目录" -ForegroundColor Green
} catch {
    Write-Host "  ⚠ 自动注册失败，请手动添加" -ForegroundColor Yellow
}

Write-Host ""
Write-Host "==========================" -ForegroundColor Cyan
Write-Host "🎉 安装完成!" -ForegroundColor Green
Write-Host ""
Write-Host "启动方式:" -ForegroundColor Cyan
Write-Host "  开发模式: npm run dev" -ForegroundColor White
Write-Host "  生产模式: npm start" -ForegroundColor White
Write-Host ""
Write-Host "在 Word 中加载插件:" -ForegroundColor Cyan
Write-Host "  1. 打开 Word" -ForegroundColor White
Write-Host "  2. 插入 -> 我的加载项 -> 共享文件夹" -ForegroundColor White
Write-Host "  3. 选择 Claude-in-Word" -ForegroundColor White
Write-Host "  4. Ribbon 上会出现 '🤖 Claude' 选项卡" -ForegroundColor White
Write-Host ""
Write-Host "如果未显示在共享文件夹中:" -ForegroundColor Yellow
Write-Host "  文件 -> 选项 -> 信任中心 -> 信任中心设置 -> 受信任的加载项目录" -ForegroundColor White
Write-Host "  添加目录: $ProjectRoot" -ForegroundColor White
Write-Host ""
