import path from 'node:path';
import { fileURLToPath } from 'node:url';
import dotenv from 'dotenv';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
dotenv.config({ path: path.resolve(__dirname, '../../../.env') });

const DEV_JWT_SECRET = 'dev-only-replace-in-production-min-32-chars-secret-key';
const resolvedJwtSecret = process.env.JWT_SECRET ?? DEV_JWT_SECRET;
if (process.env.NODE_ENV === 'production' && resolvedJwtSecret === DEV_JWT_SECRET) {
  throw new Error('[collab:config] JWT_SECRET must be set to a strong secret in production.');
}

export const config = {
  port: Number(process.env.COLLAB_PORT ?? 4101),
  internalPort: Number(process.env.COLLAB_INTERNAL_PORT ?? 4102),
  internalAuthSecret:
    process.env.COLLAB_INTERNAL_SECRET ?? process.env.INTERNAL_CONTROL_SECRET ?? '',
  databaseUrl:
    process.env.DATABASE_URL ??
    'postgres://office:office_dev_pass@127.0.0.1:5432/online_office',
  valkeyUrl: process.env.VALKEY_URL ?? 'redis://127.0.0.1:6379',
  enableValkeyCluster: process.env.ENABLE_VALKEY_CLUSTER !== 'false',
  jwtSecret: resolvedJwtSecret,
  s3: {
    endpoint: process.env.S3_ENDPOINT ?? 'http://127.0.0.1:8333',
    region: process.env.S3_REGION ?? 'us-east-1',
    bucket: process.env.S3_BUCKET ?? 'online-office',
    accessKeyId: process.env.S3_ACCESS_KEY ?? 'office_s3_access',
    secretAccessKey: process.env.S3_SECRET_KEY ?? 'office_s3_secret_dev_only',
  },
  snapshotInlineMaxBytes: Number(
    process.env.SNAPSHOT_INLINE_MAX_BYTES ?? 262_144,
  ),
  walBatchIntervalMs: Number(process.env.WAL_BATCH_INTERVAL_MS ?? 500),
  walBatchMaxBytes: Number(process.env.WAL_BATCH_MAX_BYTES ?? 32_768),
  walRetryBaseMs: Number(process.env.WAL_RETRY_BASE_MS ?? 1_000),
  walRetryMaxMs: Number(process.env.WAL_RETRY_MAX_MS ?? 15_000),
  compactUpdateThreshold: Number(process.env.COMPACT_UPDATE_THRESHOLD ?? 200),
  compactByteThreshold: Number(process.env.COMPACT_BYTE_THRESHOLD ?? 524_288),
  compactIdleMs: Number(process.env.COMPACT_IDLE_MS ?? 300_000),
  freezeTtlMs: Number(process.env.DOC_FREEZE_TTL_MS ?? 60_000),
  maxFrameBytes: Number(process.env.MAX_WS_FRAME_BYTES ?? 16 * 1024 * 1024),
} as const;
