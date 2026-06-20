import { defineConfig, Plugin } from 'vite';
import react from '@vitejs/plugin-react';
import mkcert from 'vite-plugin-mkcert';
import { resolve } from 'path';

/**
 * 开发模式下将 /commands.js 请求重写到 /commands.ts
 * 因为 manifest.xml 中 FunctionFile 引用的是 .js 后缀
 */
function commandsDevPlugin(): Plugin {
  return {
    name: 'commands-dev-middleware',
    configureServer(server) {
      server.middlewares.use('/commands.js', (req, res, next) => {
        req.url = '/commands.ts';
        next();
      });
    },
  };
}

export default defineConfig({
  plugins: [react(), mkcert(), commandsDevPlugin()],
  root: 'src/taskpane',
  base: './',
  build: {
    outDir: '../../dist/taskpane',
    emptyOutDir: true,
    rollupOptions: {
      input: {
        taskpane: resolve(__dirname, 'src/taskpane/taskpane.html'),
        commands: resolve(__dirname, 'src/taskpane/commands.ts'),
      },
      output: {
        // commands.js 必须保持固定文件名，供 manifest.xml 引用
        entryFileNames: (chunkInfo) => {
          if (chunkInfo.name === 'commands') {
            return 'commands.js';
          }
          return 'assets/[name]-[hash].js';
        },
        chunkFileNames: 'assets/[name]-[hash].js',
        assetFileNames: 'assets/[name]-[hash].[ext]',
      },
    },
  },
  server: {
    port: 5173,
    https: true,
    // 允许外部访问（Word Desktop 需要）
    host: '0.0.0.0',
  },
});
