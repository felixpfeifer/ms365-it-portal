import { resolve } from 'node:path';
import { defineConfig, loadEnv, type Plugin } from 'vite';
import react from '@vitejs/plugin-react';
import { allowed, azCliAuth } from './server/azCliAuth.ts';
import { branding } from './server/branding.ts';
import { initializeData, portalFiles } from './server/portalFiles.ts';

function localPortal(): Plugin {
  let dataDir: string;
  let env: Record<string, string>;
  return {
    name: 'local-portal',
    configResolved(config) {
      env = loadEnv(config.mode, config.envDir);
      dataDir = resolve(config.root, process.env.PORTAL_DATA_DIR || 'user_data');
    },
    async configureServer(server) {
      await initializeData(dataDir, resolve(server.config.root, 'defaults'));
      server.middlewares.use((req, res, next) => void branding(env, dataDir, false)(req, res, next));
      const files = portalFiles(dataDir, (req) => (allowed(req) ? 200 : 403));
      server.middlewares.use((req, res, next) => void files(req, res, next));
    },
    async configurePreviewServer(server) {
      await initializeData(dataDir, resolve(server.config.root, 'defaults'));
      server.middlewares.use((req, res, next) => void branding(env, dataDir, false)(req, res, next));
      const files = portalFiles(dataDir, (req) => (allowed(req) ? 200 : 403));
      server.middlewares.use((req, res, next) => void files(req, res, next));
    },
  };
}

export default defineConfig({
  plugins: [react(), azCliAuth(), localPortal()],
  build: {
    rollupOptions: {
      input: { main: 'index.html', redirect: 'redirect.html' },
    },
  },
  // Loopback only: the proxy acts with your az login identity.
  server: {
    host: 'localhost',
    port: 5173,
    strictPort: true,
    fs: { deny: ['.env', '.env.*', '*.{crt,pem}', '**/.git/**', '**/user_data/**'] },
    watch: { ignored: '**/user_data/**' },
  },
  preview: { host: 'localhost', port: 5173, strictPort: true },
});
