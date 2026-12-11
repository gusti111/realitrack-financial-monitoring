import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

export default defineConfig({
  base: process.env.GITHUB_ACTIONS === 'true' ? '/realitrack-financial-monitoring/' : '/',
  plugins: [react()],
  server: { host: '0.0.0.0' },
});
