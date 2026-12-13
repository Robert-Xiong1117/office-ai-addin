/// <reference types="vitest/config" />
import { defineConfig, type Plugin } from 'vite';
import { optionsFromEnv, startProxy, type RunningProxy } from './server/proxy.ts';
import react from '@vitejs/plugin-react';
import { devCertsDir, loadDevCerts } from './server/devCerts.ts';

/**
 * Office desktop requires the taskpane to be served over trusted HTTPS.
 * If `npm run certs` (office-addin-dev-certs) has been run, reuse those certs;
 * otherwise fall back to plain HTTP (fine for browser-mock development, not for Word).
 */
let httpsNoticeShown = false;
function devHttps() {
  if (process.env.OFFICE_ADDIN_HTTP_ONLY === '1') {
    if (!httpsNoticeShown && !process.env.VITEST) {
      httpsNoticeShown = true;
      console.info('[office-ai] OFFICE_ADDIN_HTTP_ONLY=1 -> serving plain HTTP (browser mock only).');
    }
    return undefined;
  }
  const tls = loadDevCerts();
  if (!httpsNoticeShown && !process.env.VITEST) {
    httpsNoticeShown = true;
    console.info(
      tls
        ? `[office-ai] HTTPS dev server using certs from ${devCertsDir()}`
        : `[office-ai] No dev certs in ${devCertsDir()} -> serving plain HTTP (browser mock only). Run \`npm run certs\` for Word.`,
    );
  }
  return tls;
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
