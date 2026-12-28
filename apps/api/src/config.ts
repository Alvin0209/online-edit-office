import path from 'node:path';
import { fileURLToPath } from 'node:url';
import dotenv from 'dotenv';
import { resolveInternalControlSecret } from './security.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
dotenv.config({ path: path.resolve(__dirname, '../../../.env') });

export const config = {
  port: Number(process.env.API_PORT ?? 4000),
  collabWsUrl: process.env.COLLAB_WS_URL ?? 'ws://127.0.0.1:4101',
  collabInternalUrl:
    process.env.COLLAB_INTERNAL_URL ?? 'http://127.0.0.1:4102',
  collabInternalSecret: resolveInternalControlSecret(
    process.env.COLLAB_INTERNAL_SECRET,
    process.env.INTERNAL_CONTROL_SECRET,
  ),
  corsOrigin: process.env.CORS_ORIGIN ?? 'http://localhost:4120',
  // Header-based identity is the current lightweight auth bridge used by the web client.
  // Never silently impersonate the seed user unless a local development environment
  // explicitly opts in.
  allowImplicitUser: process.env.ALLOW_IMPLICIT_USER === 'true',
  databaseUrl:
    process.env.DATABASE_URL ??
    'postgres://office:office_dev_pass@127.0.0.1:5432/online_office',
  valkeyUrl: process.env.VALKEY_URL ?? 'redis://127.0.0.1:6379',
  jwtSecret:
    process.env.JWT_SECRET ??
    'dev-only-replace-in-production-min-32-chars-secret-key',
  snapshotInlineMaxBytes: Number(
    process.env.SNAPSHOT_INLINE_MAX_BYTES ?? 262_144,
  ),
  s3: {
    endpoint: process.env.S3_ENDPOINT ?? 'http://127.0.0.1:8333',
    region: process.env.S3_REGION ?? 'us-east-1',
    bucket: process.env.S3_BUCKET ?? 'online-office',
    accessKeyId: process.env.S3_ACCESS_KEY ?? 'office_s3_access',
    secretAccessKey: process.env.S3_SECRET_KEY ?? 'office_s3_secret_dev_only',
  },
} as const;
