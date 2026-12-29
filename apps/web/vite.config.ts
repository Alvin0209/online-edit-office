import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';
import react from '@vitejs/plugin-react';
import { defineConfig, type Plugin } from 'vite';

const require = createRequire(import.meta.url);
const PDFJS_ROOT_DIR = path.dirname(require.resolve('pdfjs-dist/package.json'));
const PDFJS_ASSET_SUBDIRS = ['cmaps', 'standard_fonts', 'wasm', 'iccs'] as const;

function guessPdfAssetMime(filePath: string): string {
  const ext = path.extname(filePath).toLowerCase();
  if (ext === '.wasm') return 'application/wasm';
  if (ext === '.js' || ext === '.mjs') return 'application/javascript; charset=utf-8';
  if (ext === '.pfb' || ext === '.ttf' || ext === '.otf') return 'font/opentype';
  if (ext === '.icc') return 'application/vnd.iccprofile';
  if (ext === '.bcmap') return 'application/octet-stream';
  return 'application/octet-stream';
}

function servePdfJsStaticAssetsPlugin(): Plugin {
  let outDir = path.resolve(process.cwd(), 'dist');
  let baseUrl = '/';
  return {
    name: 'serve-pdfjs-static-assets',
    configResolved(config) {
      outDir = path.resolve(config.root, config.build.outDir);
      baseUrl = config.base.endsWith('/') ? config.base : `${config.base}/`;
    },
    configureServer(server) {
      const prefix = `${baseUrl}pdfjs-assets/`;
      server.middlewares.use((req, res, next) => {
        const rawUrl = req.url?.split('?')[0] ?? '';
        if (!rawUrl.startsWith(prefix)) {
          next();
          return;
        }
        const rel = decodeURIComponent(rawUrl.slice(prefix.length));
        const segments = rel.split('/').filter(Boolean);
        const topDir = segments[0];
        if (!topDir || !PDFJS_ASSET_SUBDIRS.includes(topDir as (typeof PDFJS_ASSET_SUBDIRS)[number])) {
          next();
          return;
        }
        const candidate = path.resolve(PDFJS_ROOT_DIR, ...segments);
        const allowedRoot = path.resolve(PDFJS_ROOT_DIR, topDir);
        if (!candidate.startsWith(allowedRoot + path.sep) || !fs.existsSync(candidate) || !fs.statSync(candidate).isFile()) {
          next();
          return;
        }
        res.setHeader('Content-Type', guessPdfAssetMime(candidate));
        res.setHeader('Cache-Control', 'public, max-age=86400');
        fs.createReadStream(candidate).pipe(res);
      });
    },
    configurePreviewServer(server) {
      const prefix = `${baseUrl}pdfjs-assets/`;
      server.middlewares.use((req, res, next) => {
        const rawUrl = req.url?.split('?')[0] ?? '';
        if (!rawUrl.startsWith(prefix)) {
          next();
          return;
        }
        const rel = decodeURIComponent(rawUrl.slice(prefix.length));
        const segments = rel.split('/').filter(Boolean);
        const topDir = segments[0];
        if (!topDir || !PDFJS_ASSET_SUBDIRS.includes(topDir as (typeof PDFJS_ASSET_SUBDIRS)[number])) {
          next();
          return;
        }
        const candidate = path.resolve(PDFJS_ROOT_DIR, ...segments);
        const allowedRoot = path.resolve(PDFJS_ROOT_DIR, topDir);
        if (!candidate.startsWith(allowedRoot + path.sep) || !fs.existsSync(candidate) || !fs.statSync(candidate).isFile()) {
          next();
          return;
        }
        res.setHeader('Content-Type', guessPdfAssetMime(candidate));
        res.setHeader('Cache-Control', 'public, max-age=86400');
        fs.createReadStream(candidate).pipe(res);
      });
    },
    writeBundle() {
      const targetBase = path.join(outDir, 'pdfjs-assets');
      for (const subdir of PDFJS_ASSET_SUBDIRS) {
        const src = path.join(PDFJS_ROOT_DIR, subdir);
        if (!fs.existsSync(src)) continue;
        const dst = path.join(targetBase, subdir);
        fs.mkdirSync(dst, { recursive: true });
        fs.cpSync(src, dst, { recursive: true, force: true });
      }
    },
  };
}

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
  plugins: [pruneUniverHyphenationPlugin(), servePdfJsStaticAssetsPlugin(), react()],
  worker: {
    format: 'es',
    plugins: () => [pruneUniverHyphenationPlugin()],
  },
  build: {
    rollupOptions: {
      output: {
        manualChunks(id) {
          const norm = id.replace(/\\/g, '/');
          if (!norm.includes('/node_modules/')) return undefined;
          if (norm.includes('/node_modules/@univerjs/')) {
            return 'vendor-univer';
          }
          if (
            norm.includes('/node_modules/react/') ||
            norm.includes('/node_modules/react-dom/') ||
            norm.includes('/node_modules/scheduler/')
          ) {
            return 'vendor-react';
          }
          if (
            norm.includes('/node_modules/yjs/') ||
            norm.includes('/node_modules/lib0/') ||
            norm.includes('/node_modules/y-protocols/') ||
            norm.includes('/node_modules/y-indexeddb/') ||
            norm.includes('/node_modules/@hocuspocus/')
          ) {
            return 'vendor-yjs';
          }
          if (
            norm.includes('/node_modules/@tiptap/') ||
            norm.includes('/node_modules/prosemirror-') ||
            norm.includes('/node_modules/y-prosemirror/') ||
            norm.includes('/node_modules/linkifyjs/')
          ) {
            return 'vendor-tiptap';
          }
          if (norm.includes('/node_modules/lucide-react/')) {
            return 'vendor-icons';
          }
          if (norm.includes('/node_modules/exceljs/')) {
            return 'vendor-exceljs';
          }
          if (norm.includes('/node_modules/pdfjs-dist/')) {
            return 'vendor-pdfjs';
          }
          if (norm.includes('/node_modules/pdf-lib/')) {
            return 'vendor-pdf-lib';
          }
          if (norm.includes('/node_modules/pptxgenjs/')) {
            return 'vendor-pptxgen';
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
