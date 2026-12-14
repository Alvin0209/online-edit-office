/**
 * Heavy Stress-Test Data Seeder (and Cleaner) for OnlineOffice
 *
 * Usage:
 *   node benchmarks/seed-stress-data.mjs          # Seed 4 heavy docs + 100 directory docs
 *   node benchmarks/seed-stress-data.mjs --clean  # Remove all 【压测】 documents cleanly
 */
import crypto from 'node:crypto';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { performance } from 'node:perf_hooks';
import {
  CreateBucketCommand,
  HeadBucketCommand,
  PutObjectCommand,
  S3Client,
} from '@aws-sdk/client-s3';
import dotenv from 'dotenv';
import { PDFDocument, StandardFonts, rgb } from 'pdf-lib';
import pg from 'pg';
import * as Y from 'yjs';
import {
  PdfYjsModel,
  SlidesYjsModel,
  UniverYjsModel,
  YDOC_ROOTS,
  extractAssetManifest,
  extractPlainTextExcerpt,
  initializeUnifiedYDoc,
} from '@online-office/shared-schema';
import { encodeYDocSnapshotZstd, sha256Hex } from '@online-office/shared-schema/node';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
dotenv.config({ path: path.resolve(__dirname, '../.env') });

const DATABASE_URL =
  process.env.DATABASE_URL ??
  'postgres://office:office_dev_pass@127.0.0.1:5432/online_office';
const SNAPSHOT_INLINE_MAX_BYTES = Number(
  process.env.SNAPSHOT_INLINE_MAX_BYTES ?? 262_144,
);
const S3_BUCKET = process.env.S3_BUCKET ?? 'online-office';

const DEFAULT_WORKSPACE_ID = '00000000-0000-4000-8000-000000000001';
const USERS = {
  OWNER: '11111111-1111-4111-8111-111111111111',
  EDITOR: '22222222-2222-4222-8222-222222222222',
  COMMENTER: '33333333-3333-4333-8333-333333333333',
  VIEWER: '44444444-4444-4444-8444-444444444444',
};

const pool = new pg.Pool({ connectionString: DATABASE_URL });
const s3 = new S3Client({
  endpoint: process.env.S3_ENDPOINT ?? 'http://127.0.0.1:8333',
  region: process.env.S3_REGION ?? 'us-east-1',
  forcePathStyle: true,
  credentials: {
    accessKeyId: process.env.S3_ACCESS_KEY ?? 'office_s3_access',
    secretAccessKey: process.env.S3_SECRET_KEY ?? 'office_s3_secret_dev_only',
  },
});

async function ensureBucket() {
  try {
    await s3.send(new HeadBucketCommand({ Bucket: S3_BUCKET }));
  } catch {
    await s3.send(new CreateBucketCommand({ Bucket: S3_BUCKET }));
  }
}

async function uploadS3(key, body, contentType) {
  await ensureBucket();
  await s3.send(
    new PutObjectCommand({
      Bucket: S3_BUCKET,
      Key: key,
      Body: body,
      ContentType: contentType,
    }),
  );
}

async function cleanStressDocs() {
  const client = await pool.connect();
  try {
    await client.query('BEGIN');
    await client.query(
      `UPDATE documents SET head_snapshot_id = NULL WHERE title LIKE '【压测%'`,
    );
    const res = await client.query(
      `DELETE FROM documents WHERE title LIKE '【压测%' RETURNING id`,
    );
    await client.query('COMMIT');
    console.log(`[clean] Removed ${res.rowCount} stress-test documents.`);
  } catch (err) {
    await client.query('ROLLBACK');
    throw err;
  } finally {
    client.release();
  }
}

async function persistDoc({
  docId,
  title,
  docType,
  ydoc,
  baseAssetId = null,
  isStarred = false,
  deleted = false,
}) {
  const snapshotId = crypto.randomUUID();
  const encoded = encodeYDocSnapshotZstd(ydoc);
  const rawV1Size = Y.encodeStateAsUpdate(ydoc).byteLength;
  const excerpt = extractPlainTextExcerpt(ydoc, 300);
  const manifest = extractAssetManifest(ydoc);

  let inlinePayload = null;
  let objectKey = null;
  let storageMode = 'inline_pg';
  if (encoded.compressed.byteLength <= SNAPSHOT_INLINE_MAX_BYTES) {
    inlinePayload = encoded.compressed;
  } else {
    storageMode = 'seaweedfs_s3';
    objectKey = `snapshots/${docId}/e1_v1_${snapshotId}.yjs.zst`;
    await uploadS3(objectKey, encoded.compressed, 'application/octet-stream');
  }

  const client = await pool.connect();
  try {
    await client.query('BEGIN');
    await client.query(
      `INSERT INTO documents
         (id, workspace_id, doc_type, title, doc_epoch, latest_version_no, latest_update_seq,
          head_snapshot_id, base_asset_id, is_starred, deleted_at, created_by, updated_by)
       VALUES ($1, $2, $3, $4, 1, 1, 0, $5, $6, $7, $8, $9, $9)`,
      [
        docId,
        DEFAULT_WORKSPACE_ID,
        docType,
        title,
        snapshotId,
        baseAssetId,
        isStarred,
        deleted ? new Date() : null,
        USERS.OWNER,
      ],
    );

    await client.query(
      `INSERT INTO doc_snapshots (
         id, doc_id, doc_epoch, version_no, snapshot_kind, label, doc_type,
         compacted_up_to_seq, yjs_encoding, yjs_state_inline, yjs_state_object_key,
         yjs_state_vector, yjs_byte_size, yjs_sha256, plain_text_excerpt,
         asset_manifest, author_ids, created_by, ops_count, is_pinned
       ) VALUES (
         $1, $2, 1, 1, 'initial', '压测初始化基线版本', $3,
         0, 'yjs-v2-zstd', $4, $5,
         $6, $7, $8, $9,
         $10::jsonb, $11::uuid[], $12, 0, TRUE
       )`,
      [
        snapshotId,
        docId,
        docType,
        inlinePayload,
        objectKey,
        encoded.stateVector,
        encoded.compressed.byteLength,
        encoded.sha256,
        excerpt,
        JSON.stringify(manifest),
        [USERS.OWNER],
        USERS.OWNER,
      ],
    );

    const acls = [
      [USERS.OWNER, 'owner'],
      [USERS.EDITOR, 'editor'],
      [USERS.COMMENTER, 'commenter'],
      [USERS.VIEWER, 'viewer'],
    ];
    for (const [uid, role] of acls) {
      await client.query(
        `INSERT INTO doc_acl (doc_id, user_id, role, granted_by) VALUES ($1, $2, $3, $4)`,
        [docId, uid, role, USERS.OWNER],
      );
    }

    await client.query('COMMIT');
    return {
      docId,
      title,
      docType,
      rawV1Bytes: rawV1Size,
      rawV2Bytes: encoded.rawByteSize,
      zstdBytes: encoded.compressed.byteLength,
      storageMode,
    };
  } catch (err) {
    await client.query('ROLLBACK');
    throw err;
  } finally {
    client.release();
  }
}

async function seedHeavyDoc100kChars() {
  const t0 = performance.now();
  const docId = crypto.randomUUID();
  const ydoc = new Y.Doc({ gc: true });
  initializeUnifiedYDoc(ydoc, {
    docId,
    docType: 'doc',
    title: '【压测】十万字超长协同文档',
  });

  const baseParagraph =
    '企业级在线协同办公平台在高并发场景下必须同时兼顾渲染帧率、低延迟增量广播与数据强一致落盘。本段落用于模拟真实大型技术白皮书、招标方案与合同审查文档的正文排版压力测试，包含关键词「性能基线」「零冲突收敛」「安全回滚」以便测试文档内查找定位能力。';

  ydoc.transact(() => {
    const frag = ydoc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
    const nodes = [];
    for (let sec = 1; sec <= 220; sec++) {
      const h2 = new Y.XmlElement('heading');
      h2.setAttribute('level', '2');
      h2.insert(0, [new Y.XmlText(`第 ${sec} 章：超长协同文档渲染与并发压测章节`)]);
      nodes.push(h2);

      for (let p = 1; p <= 4; p++) {
        const para = new Y.XmlElement('paragraph');
        para.insert(0, [
          new Y.XmlText(
            `[${sec}.${p}] ${baseParagraph} 章节校验编号 SEC-${String(sec).padStart(3, '0')}-P${p}，实时协同帧率目标 60FPS。`,
          ),
        ]);
        nodes.push(para);
      }
    }
    frag.insert(frag.length, nodes);

    const comments = ydoc.getMap(YDOC_ROOTS.COMMENTS);
    for (let c = 1; c <= 40; c++) {
      comments.set(`stress_cmt_${c}`, {
        id: `stress_cmt_${c}`,
        authorId: c % 2 === 0 ? USERS.EDITOR : USERS.COMMENTER,
        authorName: c % 2 === 0 ? '李华（编辑者）' : '王芳（评论者）',
        avatarColor: c % 2 === 0 ? '#059669' : '#D97706',
        body: `压测评审评论 #${c}：请核对第 ${c * 5} 章性能基线指标与容灾 SLA 描述。`,
        status: c % 4 === 0 ? 'resolved' : 'open',
        createdAt: Date.now() - c * 60_000,
      });
    }
  }, 'seed');

  const charCount = extractPlainTextExcerpt(ydoc, 500_000).length;
  const stats = await persistDoc({
    docId,
    title: '【压测】十万字超长协同文档',
    docType: 'doc',
    ydoc,
    isStarred: true,
  });
  ydoc.destroy();
  return { ...stats, metric: `${charCount.toLocaleString()} 字 + 40 条评论`, buildMs: Math.round(performance.now() - t0) };
}

async function seedHeavySheet50kCells() {
  const t0 = performance.now();
  const docId = crypto.randomUUID();
  const ydoc = new Y.Doc({ gc: true });
  initializeUnifiedYDoc(ydoc, {
    docId,
    docType: 'sheet',
    title: '【压测】五万单元格多公式电子表格',
  });

  const model = new UniverYjsModel(ydoc);
  const ROWS = 5000;
  const updates = [
    { row: 0, col: 0, cell: { v: '成本中心编号' } },
    { row: 0, col: 1, cell: { v: '部门名称' } },
    { row: 0, col: 2, cell: { v: '一月支出' } },
    { row: 0, col: 3, cell: { v: '二月支出' } },
    { row: 0, col: 4, cell: { v: '三月支出' } },
    { row: 0, col: 5, cell: { v: '四月支出' } },
    { row: 0, col: 6, cell: { v: '五月支出' } },
    { row: 0, col: 7, cell: { v: '六月支出' } },
    { row: 0, col: 8, cell: { v: '半年合计（公式）' } },
    { row: 0, col: 9, cell: { v: '月均均值（公式）' } },
  ];

  const depts = ['研发平台部', '协同引擎组', '云基础设施', '安全合规部', '企业交付部', '产品设计部'];
  for (let r = 1; r < ROWS; r++) {
    const excelRow = r + 1;
    updates.push({ row: r, col: 0, cell: { v: `CC-${String(r).padStart(5, '0')}` } });
    updates.push({ row: r, col: 1, cell: { v: depts[r % depts.length] } });
    for (let c = 2; c <= 7; c++) {
      updates.push({ row: r, col: c, cell: { v: ((r * 37 + c * 113) % 9000) + 1000 } });
    }
    updates.push({ row: r, col: 8, cell: { f: `=SUM(C${excelRow}:H${excelRow})` } });
    updates.push({ row: r, col: 9, cell: { f: `=AVERAGE(C${excelRow}:H${excelRow})` } });
  }

  model.setRangeCells('sheet_01', updates, 'seed');

  const stats = await persistDoc({
    docId,
    title: '【压测】五万单元格多公式电子表格',
    docType: 'sheet',
    ydoc,
    isStarred: true,
  });
  ydoc.destroy();
  return {
    ...stats,
    metric: `${updates.length.toLocaleString()} 个单元格（含 9,998 条实时公式）`,
    buildMs: Math.round(performance.now() - t0),
  };
}

async function seedHeavySlide100Pages() {
  const t0 = performance.now();
  const docId = crypto.randomUUID();
  const ydoc = new Y.Doc({ gc: true });
  initializeUnifiedYDoc(ydoc, {
    docId,
    docType: 'slide',
    title: '【压测】百页超大型演示文稿',
  });

  const model = new SlidesYjsModel(ydoc);
  const themes = ['#FFFFFF', '#0F172A', '#F8FAFC', '#EFF6FF', '#ECFDF5', '#FFFBEB'];

  ydoc.transact(() => {
    for (let p = 3; p <= 100; p++) {
      const bg = themes[p % themes.length];
      const dark = bg === '#0F172A';
      model.addSlide(
        {
          title: `第 ${p} 页：大规模协同演示压测章节`,
          background: bg,
          notes: `第 ${p} 页演讲备注：验证百页演示文稿翻页与 60FPS GPU 拖拽性能。`,
          elements: [
            {
              id: `el_${p}_t`,
              type: 'title',
              x: 56,
              y: 36,
              w: 848,
              h: 64,
              content: `第 ${p} 页 · 企业协同演示压测主题`,
              textColor: dark ? '#F8FAFC' : '#0F172A',
              fontSize: 30,
              bold: true,
              align: 'left',
            },
            {
              id: `el_${p}_c1`,
              type: 'card',
              x: 56,
              y: 126,
              w: 266,
              h: 220,
              content: `核心指标 A-${p}\n\n实时协同延迟 < 5ms\n支持多人分头编辑不同页面`,
              bgColor: '#EFF6FF',
              textColor: '#1E3A8A',
              fontSize: 16,
              align: 'left',
            },
            {
              id: `el_${p}_c2`,
              type: 'card',
              x: 346,
              y: 126,
              w: 266,
              h: 220,
              content: `核心指标 B-${p}\n\nGPU 直出拖拽 60FPS\n松手原子提交单帧增量`,
              bgColor: '#ECFDF5',
              textColor: '#065F46',
              fontSize: 16,
              align: 'left',
            },
            {
              id: `el_${p}_c3`,
              type: 'card',
              x: 636,
              y: 126,
              w: 266,
              h: 220,
              content: `核心指标 C-${p}\n\n按需加载导出引擎\n首包体积仅 15 KB`,
              bgColor: '#FEF3C7',
              textColor: '#92400E',
              fontSize: 16,
              align: 'left',
            },
            {
              id: `el_${p}_f`,
              type: 'text',
              x: 56,
              y: 380,
              w: 848,
              h: 96,
              content: `页脚说明：当前为百页压力测试集第 ${p} / 100 页，可使用 PageUp / PageDown 快速切页或按 F5 全屏放映。`,
              textColor: dark ? '#94A3B8' : '#475569',
              fontSize: 15,
              align: 'left',
            },
          ],
        },
        undefined,
        'seed',
      );
    }
  }, 'seed');

  const stats = await persistDoc({
    docId,
    title: '【压测】百页超大型演示文稿',
    docType: 'slide',
    ydoc,
    isStarred: true,
  });
  ydoc.destroy();
  return { ...stats, metric: '100 页幻灯片（500 个协同元素）', buildMs: Math.round(performance.now() - t0) };
}

async function seedHeavyPdf100Pages() {
  const t0 = performance.now();
  const docId = crypto.randomUUID();

  // Build real 100-page PDF binary stored in SeaweedFS S3
  const pdfDoc = await PDFDocument.create();
  const fontBold = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
  const fontReg = await pdfDoc.embedFont(StandardFonts.Helvetica);

  for (let p = 1; p <= 100; p++) {
    const page = pdfDoc.addPage([595.28, 841.89]);
    page.drawRectangle({ x: 40, y: 740, width: 515, height: 60, color: rgb(0.08, 0.14, 0.28) });
    page.drawText(`STRESS TEST PDF - PAGE ${p} / 100`, {
      x: 58,
      y: 765,
      size: 18,
      font: fontBold,
      color: rgb(1, 1, 1),
    });
    for (let row = 0; row < 12; row++) {
      const y = 695 - row * 50;
      page.drawRectangle({
        x: 42,
        y: y - 18,
        width: 511,
        height: 36,
        color: row % 2 === 0 ? rgb(0.97, 0.98, 1) : rgb(1, 1, 1),
        borderColor: rgb(0.86, 0.9, 0.95),
        borderWidth: 0.7,
      });
      page.drawText(
        `Section ${p}.${row + 1} - High-density vector layout verification line for HTTP 206 Range streaming.`,
        { x: 54, y: y - 4, size: 10, font: fontReg, color: rgb(0.2, 0.27, 0.36) },
      );
    }
  }
  const pdfBuf = Buffer.from(await pdfDoc.save());
  const sha256 = sha256Hex(pdfBuf);
  const assetId = crypto.randomUUID();
  const objectKey = `blobs/${sha256.slice(0, 2)}/${sha256.slice(2, 4)}/${sha256}`;
  await uploadS3(objectKey, pdfBuf, 'application/pdf');

  // Insert or reuse content-addressed asset record
  let finalAssetId = assetId;
  const existingAsset = await pool.query(
    `SELECT id FROM document_assets WHERE workspace_id = $1 AND sha256 = $2`,
    [DEFAULT_WORKSPACE_ID, sha256],
  );
  if (existingAsset.rows[0]) {
    finalAssetId = existingAsset.rows[0].id;
  } else {
    await pool.query(
      `INSERT INTO document_assets
         (id, workspace_id, sha256, object_key, mime_type, byte_size, meta_json, ref_count, created_by)
       VALUES ($1, $2, $3, $4, 'application/pdf', $5, '{"pages":100}'::jsonb, 1, $6)`,
      [finalAssetId, DEFAULT_WORKSPACE_ID, sha256, objectKey, pdfBuf.byteLength, USERS.OWNER],
    );
  }

  const ydoc = new Y.Doc({ gc: true });
  initializeUnifiedYDoc(ydoc, {
    docId,
    docType: 'pdf',
    title: '【压测】百页高清版式与五百批注',
    baseAssetId: finalAssetId,
    baseAssetSha256: sha256,
  });

  const pdfModel = new PdfYjsModel(ydoc);
  ydoc.transact(() => {
    for (let i = 0; i < 500; i++) {
      const pNum = (i % 100) + 1;
      const slot = Math.floor(i / 100);
      if (slot < 3) {
        pdfModel.upsertAnnotation(
          {
            id: `ann_h_${i}`,
            pageNumber: pNum,
            type: 'highlight',
            rects: [{ x: 0.08, y: 0.16 + slot * 0.12, w: 0.78, h: 0.032 }],
            style: { color: '#FACC15', opacity: 0.42 },
            authorId: USERS.EDITOR,
            createdAt: Date.now() - i * 1000,
            updatedAt: Date.now(),
          },
          'seed',
        );
      } else if (slot === 3) {
        pdfModel.upsertAnnotation(
          {
            id: `ann_ink_${i}`,
            pageNumber: pNum,
            type: 'ink',
            rects: [],
            inkPaths: [
              [
                [0.12, 0.56],
                [0.24, 0.54],
                [0.36, 0.58],
                [0.48, 0.55],
              ],
            ],
            style: { color: '#2563EB', opacity: 0.9, strokeWidth: 2.5 },
            authorId: USERS.COMMENTER,
            createdAt: Date.now() - i * 1000,
            updatedAt: Date.now(),
          },
          'seed',
        );
      } else {
        pdfModel.upsertAnnotation(
          {
            id: `ann_note_${i}`,
            pageNumber: pNum,
            type: 'freetext',
            rects: [{ x: 0.62, y: 0.66, w: 0.28, h: 0.06 }],
            style: { color: '#D97706', opacity: 0.95, fontSize: 13 },
            content: `王芳：第 ${pNum} 页压测批注核验通过`,
            authorId: USERS.COMMENTER,
            createdAt: Date.now() - i * 1000,
            updatedAt: Date.now(),
          },
          'seed',
        );
      }
    }
  }, 'seed');

  const stats = await persistDoc({
    docId,
    title: '【压测】百页高清版式与五百批注',
    docType: 'pdf',
    ydoc,
    baseAssetId: finalAssetId,
    isStarred: true,
  });
  ydoc.destroy();
  return {
    ...stats,
    metric: `100 页原件 (${(pdfBuf.byteLength / 1024).toFixed(1)} KB) + 500 条协同批注`,
    buildMs: Math.round(performance.now() - t0),
  };
}

async function seed100DirectoryDocs() {
  const t0 = performance.now();
  const types = ['doc', 'sheet', 'slide', 'pdf'];
  const labels = { doc: '方案文档', sheet: '经营台账', slide: '汇报演示', pdf: '归档合同' };
  const results = [];

  for (let i = 1; i <= 100; i++) {
    const docType = types[(i - 1) % types.length];
    const docId = crypto.randomUUID();
    const title = `【压测-目录】#${String(i).padStart(3, '0')} ${labels[docType]}`;
    const ydoc = new Y.Doc({ gc: true });
    initializeUnifiedYDoc(ydoc, {
      docId,
      docType,
      title,
      initialText: docType === 'doc' ? `批量目录压测样本 #${i}` : undefined,
    });
    await persistDoc({
      docId,
      title,
      docType,
      ydoc,
      isStarred: i <= 8,
      deleted: i > 90, // Last 10 placed in Recycle Bin
    });
    ydoc.destroy();
    results.push(docId);
  }
  return { count: results.length, active: 90, trash: 10, buildMs: Math.round(performance.now() - t0) };
}

async function main() {
  const cleanOnly = process.argv.includes('--clean');
  await cleanStressDocs();
  if (cleanOnly) {
    await pool.end();
    return;
  }

  console.log('=== Seeding Heavy Multi-Engine Stress Dataset into PostgreSQL 16 + SeaweedFS ===');
  const rDoc = await seedHeavyDoc100kChars();
  console.log('[1/5] Heavy Doc   :', rDoc);

  const rSheet = await seedHeavySheet50kCells();
  console.log('[2/5] Heavy Sheet :', rSheet);

  const rSlide = await seedHeavySlide100Pages();
  console.log('[3/5] Heavy Slide :', rSlide);

  const rPdf = await seedHeavyPdf100Pages();
  console.log('[4/5] Heavy PDF   :', rPdf);

  const rDir = await seed100DirectoryDocs();
  console.log('[5/5] 100 Dir Docs:', rDir);

  await pool.end();
  console.log('\nStress dataset seeded cleanly! Run `node benchmarks/seed-stress-data.mjs --clean` anytime to remove.');
}

main().catch((err) => {
  console.error('Seeder failed:', err);
  process.exit(1);
});
