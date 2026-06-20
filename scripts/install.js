#!/usr/bin/env node
/**
 * Claude-in-Word 安装脚本
 *
 * 功能：
 * 1. 检查环境依赖
 * 2. 安装 npm 依赖
 * 3. 构建项目
 * 4. 提供 Word 加载项安装指引
 */

const { execSync } = require('child_process');
const path = require('path');
const os = require('os');

const rootDir = path.resolve(__dirname, '..');
const isWindows = process.platform === 'win32';
const isMac = process.platform === 'darwin';

const colors = {
  reset: '\x1b[0m',
  green: '\x1b[32m',
  yellow: '\x1b[33m',
  cyan: '\x1b[36m',
  red: '\x1b[31m',
  bold: '\x1b[1m',
};

function log(msg, color) {
  const c = color ? colors[color] : '';
  console.log(c + msg + colors.reset);
}

function step(num, title) {
  log('\n[' + num + '/6] ' + title, 'cyan');
}

function checkCommand(cmd) {
  try {
    execSync(cmd + ' --version', { stdio: 'ignore' });
    return true;
  } catch {
    return false;
  }
}

log('╔══════════════════════════════════════╗', 'cyan');
log('║    Claude-in-Word 安装向导          ║', 'cyan');
log('╚══════════════════════════════════════╝', 'cyan');
log('');

// Step 1: 检查环境
step(1, '检查运行环境');

if (!checkCommand('node')) {
  log('❌ 未找到 Node.js，请先安装 Node.js 20+', 'red');
  log('   下载地址: https://nodejs.org/', 'red');
  process.exit(1);
}
log('✅ Node.js: ' + process.version);
log('✅ npm 已就绪');

// 检查 Claude Code / Codex
let hasClaude = false;
let hasCodex = false;
try {
  execSync('claude --version', { stdio: 'ignore' });
  hasClaude = true;
  log('✅ Claude Code CLI 已安装');
} catch {
  log('⚠️  未检测到 Claude Code CLI', 'yellow');
}
try {
  execSync('codex --version', { stdio: 'ignore' });
  hasCodex = true;
  log('✅ Codex CLI 已安装');
} catch {
  log('⚠️  未检测到 Codex CLI', 'yellow');
}

if (!hasClaude && !hasCodex) {
  log('', 'yellow');
  log('💡 提示: 需要至少安装一个 AI CLI 工具：', 'yellow');
  log('   - Claude Code: npm install -g @anthropic-ai/claude-code', 'yellow');
  log('   - Codex CLI: 参见 OpenAI Codex 文档', 'yellow');
  log('   安装完成后记得登录（如 claude 登录）再运行本脚本', 'yellow');
}

// Step 2: 安装依赖
step(2, '安装项目依赖');
log('正在安装 npm 依赖...');
try {
  execSync('npm install', { cwd: rootDir, stdio: 'inherit' });
  log('✅ 依赖安装完成');
} catch (e) {
  log('❌ 依赖安装失败: ' + e.message, 'red');
  process.exit(1);
}

// Step 3: 构建项目
step(3, '构建项目');
log('正在构建...');
try {
  execSync('npm run build', { cwd: rootDir, stdio: 'inherit' });
  log('✅ 构建完成');
} catch (e) {
  log('❌ 构建失败: ' + e.message, 'red');
  process.exit(1);
}

// Step 4: HTTPS 证书说明
step(4, '配置 HTTPS 证书');
log('Word 加载项要求 HTTPS 连接。');
log('首次运行开发模式时，vite-plugin-mkcert 会自动生成自签名证书');
log('并安装到系统信任存储中（可能需要管理员/root 权限）。');
log('✅ 证书配置: 首次运行 npm run dev 时自动处理');

// Step 5: Office 加载项安装指引
step(5, 'Word 加载项安装');
log('请按以下步骤在 Word 中加载插件：', 'bold');
log('');

if (isWindows) {
  log('【Windows / Office 桌面版】', 'bold');
  log('');
  log('1. 打开 Word → 文件 → 选项 → 信任中心 → 信任中心设置');
  log('2. 选择"受信任的加载项目录"');
  log('3. 点击"添加新目录"');
  log('4. 选择文件夹: ' + rootDir);
  log('5. 勾选"显示在菜单中"，点击确定');
  log('6. 重启 Word → 插入 → 我的加载项 → 共享文件夹');
  log('7. 选择 "Claude-in-Word" 并添加');
} else if (isMac) {
  log('【macOS / Office 桌面版】', 'bold');
  log('');
  log('1. 打开 Word → 插入 → 获取加载项 → 我的加载项');
  log('2. 点击"上载我的加载项"');
  log('3. 选择文件: ' + path.join(rootDir, 'manifest.xml'));
  log('4. 点击"上载"');
} else {
  log('【Office 网页版】', 'bold');
  log('');
  log('1. 打开 Word 网页版 → 插入 → Office 加载项');
  log('2. 点击"上载我的加载项"');
  log('3. 选择文件: manifest.xml');
  log('4. 点击"上载"');
}

log('');
log('⚠️  注意: Word 加载项依赖本地 Bridge 服务，请确保服务已启动', 'yellow');

// Step 6: 启动方式
step(6, '启动方式');
log('');
log('开发模式（支持热重载）:', 'bold');
log('  npm run dev');
log('');
log('生产模式（先构建后启动）:', 'bold');
log('  npm start');
log('');
log('仅启动 Bridge 服务:', 'bold');
log('  npm run start:bridge');
log('');

log('═══════════════════════════════════════', 'green');
log('  安装完成！启动后在 Word 中点击 🤖 Claude 选项卡', 'green');
log('═══════════════════════════════════════', 'green');
