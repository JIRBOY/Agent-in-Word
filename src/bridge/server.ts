import express from 'express';
import { WebSocketServer, WebSocket } from 'ws';
import { createServer } from 'http';
import { resolve } from 'path';
import { existsSync } from 'fs';
import { runAgent, extractDocCommands, AgentType, detectAvailableAgents } from './agent';
import type { UserMessage, StreamMessage } from '../types';

const PORT = Number(process.env.BRIDGE_PORT || 3001);
const CORS_ORIGIN = process.env.CORS_ORIGIN || 'https://localhost:5173';

const app = express();
app.use(express.json());

// CORS - 允许来自 Task Pane 的请求
app.use((req, res, next) => {
  res.setHeader('Access-Control-Allow-Origin', CORS_ORIGIN);
  res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type');
  if (req.method === 'OPTIONS') {
    res.sendStatus(204);
    return;
  }
  next();
});

// 生产模式：serve 构建后的 task pane 静态文件
const distDir = resolve(__dirname, '../../dist/taskpane');
if (existsSync(distDir)) {
  app.use(express.static(distDir));
  console.log(`[bridge] serving static files from ${distDir}`);
}

// Health check
app.get('/health', (_req, res) => {
  res.json({
    status: 'ok',
    agents: detectAvailableAgents(),
  });
});

// POST /api/chat — HTTP 降级接口（非流式）
app.post('/api/chat', async (req, res) => {
  const { content, agent = 'claude' } = req.body as UserMessage;
  if (!content) {
    res.status(400).json({ error: 'content required' });
    return;
  }

  try {
    const result = await runAgent({
      prompt: content,
      agent: agent as AgentType,
      onEvent: () => {},
    });
    const commands = extractDocCommands(result);
    res.json({ text: result, commands });
  } catch (err: any) {
    res.status(500).json({ error: err.message });
  }
});

const server = createServer(app);

// WebSocket — 流式通信
const wss = new WebSocketServer({ server, path: '/ws' });

wss.on('connection', (ws) => {
  console.log('[bridge] client connected');
  let abortCtrl: AbortController | null = null;

  const send = (m: StreamMessage) => {
    if (ws.readyState === WebSocket.OPEN) {
      ws.send(JSON.stringify(m));
    }
  };

  // 连接建立后发送可用 agent 信息
  send({
    type: 'text_delta',
    delta: '',
    agent: JSON.stringify(detectAvailableAgents()),
  });

  ws.on('message', async (raw) => {
    let msg: UserMessage;
    try {
      msg = JSON.parse(raw.toString());
    } catch {
      send({ type: 'error', error: '无效的 JSON 消息' });
      return;
    }

    if (msg.type !== 'chat') return;

    // 取消上一次请求
    abortCtrl?.abort();
    abortCtrl = new AbortController();

    try {
      const agentType = (msg.agent || 'claude') as AgentType;
      const available = detectAvailableAgents();

      if (!available.includes(agentType)) {
        send({
          type: 'error',
          error: `${agentType} CLI 未安装或未登录。可用 agent: ${available.join(', ')}`,
        });
        send({ type: 'done', agent: agentType });
        return;
      }

      const fullText = await runAgent({
        prompt: msg.content,
        agent: agentType,
        signal: abortCtrl.signal,
        onEvent: (event) => {
          if (event.type === 'text') {
            send({ type: 'text_delta', delta: event.content });
          } else if (event.type === 'error') {
            send({ type: 'error', error: event.content });
          }
        },
      });

      // 提取文档操作指令
      const commands = extractDocCommands(fullText);
      if (commands && commands.length > 0) {
        for (const cmd of commands) {
          send({ type: 'command', command: cmd as any });
        }
      }

      send({ type: 'done', agent: agentType });
    } catch (err: any) {
      if (err.name !== 'AbortError') {
        send({ type: 'error', error: err.message || '未知错误' });
        send({ type: 'done', agent: msg.agent || 'claude' });
      }
    }
  });

  ws.on('close', () => {
    abortCtrl?.abort();
    console.log('[bridge] client disconnected');
  });
});

server.listen(PORT, () => {
  console.log(`[bridge] Claude-in-Word bridge running on http://localhost:${PORT}`);
  console.log(`[bridge] WebSocket at ws://localhost:${PORT}/ws`);
  console.log(`[bridge] CORS origin: ${CORS_ORIGIN}`);
  console.log(`[bridge] Available agents: ${detectAvailableAgents().join(', ')}`);
});
