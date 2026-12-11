import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

const isGitHubActions = (
  globalThis as unknown as { process?: { env?: { GITHUB_ACTIONS?: string } } }
).process?.env?.GITHUB_ACTIONS === 'true';

export default defineConfig({
  base: isGitHubActions ? '/realitrack-financial-monitoring/' : '/',
  plugins: [react()],
  server: { host: '0.0.0.0' },
});
