/// <reference types="vitest/config" />
import { defineConfig, type Plugin } from 'vite';
import { optionsFromEnv, startProxy, type RunningProxy } from './server/proxy.ts';
import react from '@vitejs/plugin-react';
import { existsSync, readFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { join } from 'node:path';

/**
 * Office desktop requires the taskpane to be served over trusted HTTPS.
 * If `npx office-addin-dev-certs install` has been run, reuse those certs;
 * otherwise fall back to plain HTTP (fine for browser-mock development).
 */
function devHttps() {
  const dir = join(homedir(), '.office-addin-dev-certs');
  const key = join(dir, 'localhost.key');
  const cert = join(dir, 'localhost.crt');
  if (existsSync(key) && existsSync(cert)) {
    return { key: readFileSync(key), cert: readFileSync(cert) };
  }
  return undefined;
}

/** `vite --mode proxy` (npm run dev:proxy) also starts the local CORS proxy alongside the dev server. */
function localProxyPlugin(): Plugin {
  let running: RunningProxy | undefined;
  return {
    name: 'office-ai-local-proxy',
    apply: 'serve',
    async configureServer(server) {
      try {
        running = await startProxy(optionsFromEnv());
        server.config.logger.info(`  ➜  AI proxy: ${running.url}`);
      } catch (e) {
        server.config.logger.warn(`  ➜  AI proxy not started: ${(e as Error).message}`);
      }
      server.httpServer?.once('close', () => void running?.close());
    },
  };
}

export default defineConfig(({ command, isPreview, mode }) => {
  const https = command === 'serve' || isPreview ? devHttps() : undefined;
  return {
  plugins: [react(), ...(mode === 'proxy' ? [localProxyPlugin()] : [])],
  server: { port: 3000, strictPort: true, https },
  preview: { port: 3000, strictPort: true, https },
  build: {
    outDir: 'dist',
    sourcemap: true,
  },
  test: {
    globals: true,
    environment: 'jsdom',
    include: ['tests/**/*.test.{ts,tsx}'],
  },
  };
});
