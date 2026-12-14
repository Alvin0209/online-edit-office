import react from '@vitejs/plugin-react';
import { defineConfig } from 'vite';

export default defineConfig({
  base: process.env.VITE_BASE_PATH || '/',
  plugins: [react()],
  worker: {
    format: 'es',
  },
  build: {
    rollupOptions: {
      output: {
        manualChunks(id) {
          if (!id.includes('node_modules')) return undefined;
          if (id.includes('/react/') || id.includes('/react-dom/') || id.includes('/scheduler/')) {
            return 'vendor-react';
          }
          if (
            id.includes('/yjs/') ||
            id.includes('/lib0/') ||
            id.includes('/y-protocols/') ||
            id.includes('/y-indexeddb/') ||
            id.includes('/@hocuspocus/')
          ) {
            return 'vendor-yjs';
          }
          if (
            id.includes('/@tiptap/') ||
            id.includes('/prosemirror-') ||
            id.includes('/y-prosemirror/') ||
            id.includes('/linkifyjs/')
          ) {
            return 'vendor-tiptap';
          }
          if (id.includes('/lucide-react/')) {
            return 'vendor-icons';
          }
          return undefined;
        },
      },
    },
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
