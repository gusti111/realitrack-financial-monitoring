import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

const isGitHubActions = (
  globalThis as unknown as { process?: { env?: { GITHUB_ACTIONS?: string } } }
).process?.env?.GITHUB_ACTIONS === 'true';

export default defineConfig(({ mode }) => ({
  // The desktop build embeds the frontend files; relative paths work with its local asset protocol.
  // Browser development and GitHub Pages keep their existing base paths.
  base: mode === 'desktop' ? './' : isGitHubActions ? '/realitrack-financial-monitoring/' : '/',
  resolve: {
    // ExcelJS Community ships a browser bundle; use it in both Vite builds and Vitest.
    alias: [{ find: 'exceljs-community', replacement: 'exceljs-community/dist/exceljs.min.js' }],
  },
  plugins: [react()],
  server: { host: '0.0.0.0' },
}));
