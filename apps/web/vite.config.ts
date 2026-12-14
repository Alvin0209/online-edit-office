import react from '@vitejs/plugin-react';
import { defineConfig } from 'vite';

export default defineConfig({
  base: process.env.VITE_BASE_PATH || '/',
  plugins: [react()],
  worker: {
    format: 'es',
  },
  optimizeDeps: {
    // Pre-bundle heavy ESM sub-graphs once into cached bundles so dev mode opens spreadsheets instantly
    include: [
      '@univerjs/presets',
      '@univerjs/preset-sheets-core',
      '@univerjs/preset-sheets-core/locales/zh-CN',
      '@hocuspocus/provider',
      'yjs',
      'y-indexeddb',
    ],
  },
  server: {
    port: 4120,
    strictPort: true,
    proxy: {
      '/api': {
        target: 'http://127.0.0.1:4000',
        changeOrigin: true,
      },
    },
  },
  preview: {
    port: 4120,
    strictPort: true,
    proxy: {
      '/api': {
        target: 'http://127.0.0.1:4000',
        changeOrigin: true,
      },
    },
  },
});
