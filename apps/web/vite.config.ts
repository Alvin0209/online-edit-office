import react from '@vitejs/plugin-react';
import { defineConfig, type Plugin } from 'vite';

/**
 * `@univerjs/engine-render` ships 71 dynamic TeX hyphenation pattern tables
 * (~4.8 MB across Hungarian, Norwegian, Old Church Slavonic, 1901 German, etc.)
 * imported by both the main bundle and the formula Web Worker.
 * Keep English (`en-us` inlined + `en-gb`) and Chinese Pinyin (`zh-latn-pinyin`),
 * and stub the remaining 69 unused language hyphenation chunks so builds and
 * deployments stay fast and lean without affecting CJK/EN rendering.
 */
const PRUNE_HYPHENATION_LOCALES = new Set([
  'af', 'as', 'be', 'bg', 'bn', 'ca', 'cop', 'cs', 'cu', 'cy', 'da',
  'de-1901', 'de-1996', 'de-ch-1901', 'el-monoton', 'el-polyton', 'es',
  'et', 'eu', 'fi', 'fr', 'fur', 'ga', 'gl', 'grc', 'gu', 'hi', 'hr',
  'hsb', 'hu', 'hy', 'ia', 'id', 'is', 'it', 'ka', 'kmr', 'kn', 'la',
  'la-x-classic', 'la-x-liturgic', 'lt', 'lv', 'ml', 'mn-cyrl',
  'mn-cyrl-x-lmc', 'mr', 'mul-ethi', 'nb', 'nl', 'nn', 'no', 'oc', 'or',
  'pa', 'pi', 'pl', 'pms', 'pt', 'rm', 'ro', 'ru', 'sa', 'sh-cyrl',
  'sh-latn', 'sk', 'sl', 'sr-cyrl', 'sv', 'ta', 'te', 'th', 'tk', 'tr',
  'uk',
]);
const UNIVER_HYPHEN_PATTERN_RE = /^\.\/([a-z0-9-]+)-[A-Za-z0-9_-]{6,10}\.js$/;
const VIRTUAL_EMPTY_HYPHEN = '\0virtual:empty-univer-hyphenation';

function pruneUniverHyphenationPlugin(): Plugin {
  return {
    name: 'prune-univer-hyphenation',
    enforce: 'pre',
    resolveId(source, importer) {
      if (!importer) return null;
      const normImporter = importer.replace(/\\/g, '/');
      if (!normImporter.includes('@univerjs/engine-render') || !normImporter.includes('doc-skeleton')) {
        return null;
      }
      const match = source.match(UNIVER_HYPHEN_PATTERN_RE);
      if (!match) return null;
      const locale = match[1].toLowerCase();
      if (!PRUNE_HYPHENATION_LOCALES.has(locale)) return null;
      return VIRTUAL_EMPTY_HYPHEN;
    },
    load(id) {
      if (id === VIRTUAL_EMPTY_HYPHEN) {
        return 'export default {};';
      }
      return null;
    },
  };
}

export default defineConfig({
  base: process.env.VITE_BASE_PATH || '/',
  plugins: [pruneUniverHyphenationPlugin(), react()],
  worker: {
    format: 'es',
    plugins: () => [pruneUniverHyphenationPlugin()],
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
      '@univerjs/preset-sheets-drawing',
      '@univerjs/preset-sheets-drawing/locales/zh-CN',
      '@univerjs/preset-sheets-hyper-link',
      '@univerjs/preset-sheets-hyper-link/locales/zh-CN',
      '@univerjs/preset-sheets-conditional-formatting',
      '@univerjs/preset-sheets-conditional-formatting/locales/zh-CN',
      '@univerjs/preset-sheets-filter',
      '@univerjs/preset-sheets-filter/locales/zh-CN',
      '@univerjs/preset-sheets-note',
      '@univerjs/preset-sheets-note/locales/zh-CN',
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
      '/mcp': {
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
      '/mcp': {
        target: 'http://127.0.0.1:4000',
        changeOrigin: true,
      },
    },
  },
});
