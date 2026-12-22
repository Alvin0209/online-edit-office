import path from 'node:path';
import { fileURLToPath } from 'node:url';
import cors from '@fastify/cors';
import dotenv from 'dotenv';
import Fastify from 'fastify';
import { registerHttpCompression } from './http-compression.js';
import { registerPreviewRoutes } from './preview-routes.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
dotenv.config({ path: path.resolve(__dirname, '../../../.env') });

/**
 * Pure stateless standalone File Preview Microservice entrypoint.
 * Requires ZERO database (no PostgreSQL, no SeaweedFS, no Valkey, no Hocuspocus).
 *
 * Start directly: `npm run dev:preview` or `node apps/api/dist/preview-standalone.js`
 */
const port = Number(process.env.PREVIEW_PORT ?? 4050);

const app = Fastify({
  logger: true,
  bodyLimit: 50 * 1024 * 1024,
});

await app.register(cors, {
  origin: true,
  credentials: true,
});
registerHttpCompression(app);

registerPreviewRoutes(app);

app.listen({ port, host: '0.0.0.0' })
  .then(() => {
    console.log(`[preview-api] Stateless URL Preview server listening on http://localhost:${port}`);
  })
  .catch((err) => {
    app.log.error(err);
    process.exit(1);
  });

const shutdown = async (signal: string) => {
  console.log(`[preview-api] received ${signal}, shutting down...`);
  try {
    await app.close();
  } finally {
    process.exit(0);
  }
};
process.on('SIGTERM', () => void shutdown('SIGTERM'));
process.on('SIGINT', () => void shutdown('SIGINT'));
