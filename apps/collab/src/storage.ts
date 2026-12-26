import crypto from 'node:crypto';
import {
  CreateBucketCommand,
  GetObjectCommand,
  HeadBucketCommand,
  PutObjectCommand,
  S3Client,
} from '@aws-sdk/client-s3';
import pg from 'pg';
import * as Y from 'yjs';
import {
  type DocType,
  type SnapshotKind,
  extractAssetManifest,
  extractPlainTextExcerpt,
  initializeUnifiedYDoc,
} from '@online-office/shared-schema';
import {
  decodeYDocSnapshot,
  encodeYDocSnapshotZstd,
} from '@online-office/shared-schema/node';
import { config } from './config.js';

export interface DocumentRecord {
  id: string;
  doc_type: DocType;
  title: string;
  schema_version: string;
  doc_epoch: number;
  latest_version_no: number;
  latest_update_seq: string;
  head_snapshot_id: string | null;
}

export class CollabStorage {
  readonly pool: pg.Pool;
  readonly s3: S3Client;
  private bucketReady = false;

  constructor() {
    this.pool = new pg.Pool({
      connectionString: config.databaseUrl,
      max: 20,
      idleTimeoutMillis: 30_000,
    });
    this.pool.on('error', (err) => {
      console.error('[collab:pg] idle client error:', err.message);
    });
    this.s3 = new S3Client({
      endpoint: config.s3.endpoint,
      region: config.s3.region,
      forcePathStyle: true,
      credentials: {
        accessKeyId: config.s3.accessKeyId,
        secretAccessKey: config.s3.secretAccessKey,
      },
    });
  }

  async ensureBucket(): Promise<void> {
    if (this.bucketReady) return;
    try {
      await this.s3.send(new HeadBucketCommand({ Bucket: config.s3.bucket }));
      this.bucketReady = true;
    } catch {
      try {
        await this.s3.send(new CreateBucketCommand({ Bucket: config.s3.bucket }));
        this.bucketReady = true;
      } catch (err) {
        console.warn('[collab:s3] bucket check/create warning:', (err as Error).message);
      }
    }
  }

  async getDocument(docId: string): Promise<DocumentRecord | null> {
    const res = await this.pool.query<DocumentRecord>(
      `SELECT id, doc_type, title, schema_version, doc_epoch, latest_version_no,
              latest_update_seq::text, head_snapshot_id
         FROM documents
        WHERE id = $1 AND deleted_at IS NULL`,
      [docId],
    );
    return res.rows[0] ?? null;
  }

  async getUserRole(docId: string, userId: string): Promise<string | null> {
    const res = await this.pool.query<{ role: string }>(
      `SELECT role FROM doc_acl WHERE doc_id = $1 AND user_id = $2`,
      [docId, userId],
    );
    if (res.rows[0]?.role) {
      return res.rows[0].role;
    }

    try {
      const folderRes = await this.pool.query<{ role: string }>(
        `WITH RECURSIVE chain AS (
           SELECT n.id, n.parent_id, 0 AS depth, ARRAY[n.id] AS visited
             FROM documents d
             JOIN org_nodes n ON n.id = d.parent_folder_id
            WHERE d.id = $1 AND d.deleted_at IS NULL
           UNION ALL
           SELECT p.id, p.parent_id, c.depth + 1, c.visited || p.id
             FROM chain c
             JOIN org_nodes p ON p.id = c.parent_id
            WHERE NOT (p.id = ANY(c.visited))
         ),
         nearest_scope AS (
           SELECT c.id
             FROM chain c
            WHERE EXISTS (SELECT 1 FROM org_node_acl a WHERE a.org_node_id = c.id)
            ORDER BY c.depth ASC
            LIMIT 1
         )
         SELECT a.role
           FROM nearest_scope s
           JOIN org_node_acl a ON a.org_node_id = s.id AND a.user_id = $2`,
        [docId, userId],
      );
      return folderRes.rows[0]?.role ?? null;
    } catch (err: unknown) {
      if ((err as { code?: string })?.code === '42P01') {
        return null;
      }
      throw err;
    }
  }

  private async downloadS3Buffer(objectKey: string): Promise<Buffer> {
    const out = await this.s3.send(
      new GetObjectCommand({ Bucket: config.s3.bucket, Key: objectKey }),
    );
    const bytes = await out.Body?.transformToByteArray();
    if (!bytes) {
      throw new Error(`Empty S3 payload for key ${objectKey}`);
    }
    return Buffer.from(bytes);
  }

  private async uploadS3Buffer(
    objectKey: string,
    body: Buffer,
    contentType: string,
  ): Promise<void> {
    await this.ensureBucket();
    await this.s3.send(
      new PutObjectCommand({
        Bucket: config.s3.bucket,
        Key: objectKey,
        Body: body,
        ContentType: contentType,
      }),
    );
  }

  /**
   * Loads latest compacted snapshot + uncompacted WAL updates into the target Y.Doc.
   */
  async loadDocumentIntoYDoc(
    docId: string,
    targetDoc: Y.Doc,
  ): Promise<{ docRecord: DocumentRecord; loadedUpdates: number }> {
    const docRecord = await this.getDocument(docId);
    if (!docRecord) {
      throw new Error(`Document ${docId} not found`);
    }

    let compactedSeq = 0n;

    if (docRecord.head_snapshot_id) {
      const snapRes = await this.pool.query<{
        yjs_encoding: string;
        yjs_state_inline: Buffer | null;
        yjs_state_object_key: string | null;
        compacted_up_to_seq: string;
      }>(
        `SELECT yjs_encoding, yjs_state_inline, yjs_state_object_key, compacted_up_to_seq::text
           FROM doc_snapshots
          WHERE id = $1`,
        [docRecord.head_snapshot_id],
      );

      const snap = snapRes.rows[0];
      if (snap) {
        compactedSeq = BigInt(snap.compacted_up_to_seq);
        const rawPayload = snap.yjs_state_inline
          ? snap.yjs_state_inline
          : await this.downloadS3Buffer(snap.yjs_state_object_key!);
        const v2Bytes = decodeYDocSnapshot(rawPayload, snap.yjs_encoding);
        Y.applyUpdateV2(targetDoc, v2Bytes, 'storage-load');
      }
    }

    const updatesRes = await this.pool.query<{
      seq: string;
      encoding: string;
      update_data: Buffer;
    }>(
      `SELECT seq::text, encoding, update_data
         FROM doc_yjs_updates
        WHERE doc_id = $1 AND doc_epoch = $2 AND seq > $3
        ORDER BY seq ASC`,
      [docId, docRecord.doc_epoch, compactedSeq.toString()],
    );

    for (const row of updatesRes.rows) {
      if (row.encoding === 'yjs-v2') {
        Y.applyUpdateV2(targetDoc, new Uint8Array(row.update_data), 'storage-load');
      } else {
        Y.applyUpdate(targetDoc, new Uint8Array(row.update_data), 'storage-load');
      }
    }

    if (!docRecord.head_snapshot_id && updatesRes.rows.length === 0) {
      initializeUnifiedYDoc(targetDoc, {
        docId: docRecord.id,
        docType: docRecord.doc_type,
        title: docRecord.title,
        docEpoch: docRecord.doc_epoch,
      });
    }

    return { docRecord, loadedUpdates: updatesRes.rows.length };
  }

  /**
   * L1 Persistence: Appends a merged micro-batch V2 update to doc_yjs_updates.
   * Guarded by doc_epoch so stale writes after a rollback are safely dropped.
   */
  async appendWalBatch(
    docId: string,
    docEpoch: number,
    mergedV2: Uint8Array,
    actorIds: string[],
  ): Promise<{ seq: bigint; uncompactedCount: number; uncompactedBytes: number } | null> {
    const client = await this.pool.connect();
    try {
      await client.query('BEGIN');
      const lastActor = actorIds[actorIds.length - 1] ?? null;
      const seqRes = await client.query<{ latest_update_seq: string }>(
        `UPDATE documents
            SET latest_update_seq = latest_update_seq + 1,
                updated_at = now(),
                updated_by = COALESCE($3::uuid, updated_by)
          WHERE id = $1 AND doc_epoch = $2 AND deleted_at IS NULL
          RETURNING latest_update_seq::text`,
        [docId, docEpoch, lastActor],
      );

      if (seqRes.rowCount === 0) {
        await client.query('ROLLBACK');
        return null;
      }

      const nextSeq = BigInt(seqRes.rows[0].latest_update_seq);

      await client.query(
        `INSERT INTO doc_yjs_updates
           (doc_id, doc_epoch, seq, encoding, update_data, byte_size, actor_ids)
         VALUES ($1, $2, $3, 'yjs-v2', $4, $5, $6::uuid[])`,
        [
          docId,
          docEpoch,
          nextSeq.toString(),
          Buffer.from(mergedV2),
          mergedV2.byteLength,
          actorIds,
        ],
      );

      const statsRes = await client.query<{ cnt: string; total_bytes: string }>(
        `SELECT COUNT(*)::text AS cnt, COALESCE(SUM(byte_size), 0)::text AS total_bytes
           FROM doc_yjs_updates
          WHERE doc_id = $1 AND doc_epoch = $2 AND compacted_snapshot_id IS NULL`,
        [docId, docEpoch],
      );

      await client.query('COMMIT');
      return {
        seq: nextSeq,
        uncompactedCount: Number(statsRes.rows[0].cnt),
        uncompactedBytes: Number(statsRes.rows[0].total_bytes),
      };
    } catch (err) {
      await client.query('ROLLBACK');
      throw err;
    } finally {
      client.release();
    }
  }

  /**
   * L2 Persistence: Compacts in-memory Y.Doc into an immutable doc_snapshots record
   * (<= 256KB inline in PG, > 256KB offloaded to SeaweedFS/S3) and marks WAL compacted.
   * Acquires row lock BEFORE encoding Y.Doc so compacted_up_to_seq never skips concurrent WAL writes.
   */
  async createCompactedSnapshot(params: {
    docId: string;
    docEpoch: number;
    ydoc: Y.Doc;
    kind: SnapshotKind;
    label?: string;
    description?: string;
    createdBy?: string | null;
    authorIds?: string[];
    forceIfDirty?: boolean;
  }): Promise<{ snapshotId: string; versionNo: number; byteSize: number } | null> {
    const snapshotId = crypto.randomUUID();
    const client = await this.pool.connect();
    try {
      await client.query('BEGIN');
      const docRes = await client.query<{
        doc_type: DocType;
        schema_version: string;
        doc_epoch: number;
        latest_version_no: number;
        latest_update_seq: string;
        head_snapshot_id: string | null;
      }>(
        `SELECT doc_type, schema_version, doc_epoch, latest_version_no,
                latest_update_seq::text, head_snapshot_id
           FROM documents
          WHERE id = $1 AND deleted_at IS NULL
          FOR UPDATE`,
        [params.docId],
      );

      const docRow = docRes.rows[0];
      if (!docRow || docRow.doc_epoch !== params.docEpoch) {
        await client.query('ROLLBACK');
        return null;
      }

      const walStatsRes = await client.query<{
        ops_count: string;
        max_seq: string | null;
        actors: string[] | null;
      }>(
        `SELECT COUNT(*)::text AS ops_count,
                MAX(seq)::text AS max_seq,
                ARRAY(
                  SELECT DISTINCT unnest(actor_ids)
                  FROM doc_yjs_updates
                  WHERE doc_id = $1 AND doc_epoch = $2 AND compacted_snapshot_id IS NULL
                ) AS actors
           FROM doc_yjs_updates
          WHERE doc_id = $1 AND doc_epoch = $2 AND compacted_snapshot_id IS NULL`,
        [params.docId, params.docEpoch],
      );

      const opsCount = Number(walStatsRes.rows[0]?.ops_count ?? 0);
      if (
        params.kind === 'auto_checkpoint' &&
        opsCount === 0 &&
        !params.forceIfDirty &&
        docRow.head_snapshot_id
      ) {
        await client.query('ROLLBACK');
        return null;
      }

      // Encode AFTER acquiring FOR UPDATE lock so no WAL batch can race ahead of this snapshot
      const encoded = encodeYDocSnapshotZstd(params.ydoc);
      const assetManifest = extractAssetManifest(params.ydoc);
      const excerpt = extractPlainTextExcerpt(params.ydoc, 500);
      const compactedSeq = walStatsRes.rows[0]?.max_seq ?? docRow.latest_update_seq;

      const nextVersionNo = docRow.latest_version_no + 1;
      const mergedActors = Array.from(
        new Set([...(walStatsRes.rows[0]?.actors ?? []), ...(params.authorIds ?? [])]),
      );

      let inlinePayload: Buffer | null = null;
      let objectKey: string | null = null;
      if (encoded.compressed.byteLength <= config.snapshotInlineMaxBytes) {
        inlinePayload = encoded.compressed;
      } else {
        objectKey = `snapshots/${params.docId}/e${params.docEpoch}_v${nextVersionNo}_${snapshotId}.yjs.zst`;
        await this.uploadS3Buffer(
          objectKey,
          encoded.compressed,
          'application/octet-stream',
        );
      }

      const isPinned =
        params.kind === 'named_version' || params.kind === 'approval_freeze';
      const retentionUntil = isPinned
        ? null
        : new Date(Date.now() + 30 * 24 * 60 * 60 * 1000);

      await client.query(
        `INSERT INTO doc_snapshots (
           id, doc_id, doc_epoch, version_no, parent_snapshot_id,
           snapshot_kind, label, description, doc_type, schema_version,
           compacted_up_to_seq, yjs_encoding, yjs_state_inline, yjs_state_object_key,
           yjs_state_vector, yjs_byte_size, yjs_sha256, plain_text_excerpt,
           asset_manifest, author_ids, created_by, ops_count, is_pinned, retention_until
         ) VALUES (
           $1, $2, $3, $4, $5,
           $6, $7, $8, $9, $10,
           $11, 'yjs-v2-zstd', $12, $13,
           $14, $15, $16, $17,
           $18::jsonb, $19::uuid[], $20, $21, $22, $23
         )`,
        [
          snapshotId,
          params.docId,
          params.docEpoch,
          nextVersionNo,
          docRow.head_snapshot_id,
          params.kind,
          params.label ?? null,
          params.description ?? null,
          docRow.doc_type,
          docRow.schema_version,
          compactedSeq,
          inlinePayload,
          objectKey,
          encoded.stateVector,
          encoded.compressed.byteLength,
          encoded.sha256,
          excerpt,
          JSON.stringify(assetManifest),
          mergedActors,
          params.createdBy ?? mergedActors[mergedActors.length - 1] ?? null,
          opsCount,
          isPinned,
          retentionUntil,
        ],
      );

      await client.query(
        `UPDATE documents
            SET head_snapshot_id = $2,
                latest_version_no = $3,
                updated_at = now()
          WHERE id = $1`,
        [params.docId, snapshotId, nextVersionNo],
      );

      await client.query(
        `UPDATE doc_yjs_updates
            SET compacted_snapshot_id = $3
          WHERE doc_id = $1 AND doc_epoch = $2
            AND seq <= $4 AND compacted_snapshot_id IS NULL`,
        [params.docId, params.docEpoch, snapshotId, compactedSeq],
      );

      await client.query('COMMIT');
      return {
        snapshotId,
        versionNo: nextVersionNo,
        byteSize: encoded.compressed.byteLength,
      };
    } catch (err) {
      await client.query('ROLLBACK');
      throw err;
    } finally {
      client.release();
    }
  }

  async close(): Promise<void> {
    await this.pool.end();
  }
}
