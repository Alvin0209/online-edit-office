import cors from '@fastify/cors';
import Fastify from 'fastify';
import { registerHttpCompression } from './http-compression.js';
import { registerPreviewRoutes } from './preview-routes.js';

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
