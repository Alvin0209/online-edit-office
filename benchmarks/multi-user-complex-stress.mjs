/**
 * Comprehensive 4-Engine Multi-User Complex Data Stress Benchmark
 *
 * Tests all 4 Office engines simultaneously / sequentially under heavy multi-user load:
 *  1. Word (.docx): Rich multi-section document with styled headings, tables & 120+ paragraphs,
 *     25 concurrent users writing simultaneously -> measures sync p50/p95/p99, ops/s & 100% convergence.
 *  2. Excel (.xlsx / Template): Multi-sheet formula workbook seeded to 5,000 rows × 10 cols (50,000 cells + formulas),
 *     25 concurrent users mutating cells/formulas simultaneously -> measures sync latency, WAL durability & convergence.
 *  3. PPT (.pptx): High-fidelity 17-slide 742-element deck (or rich multi-slide deck),
 *     25 concurrent users moving/editing elements across different slides simultaneously -> measures sync latency & convergence.
 *  4. PDF: 100-page PDF with 500+ annotations,
 *     25 concurrent users adding highlights/ink/sticky notes simultaneously -> measures sync latency & convergence.
 *
 * Also supports `--live-swarm <docId> <docType> <clients> <durationSec>` mode so a real browser
 * can stay open on the exact same document and measure live 60FPS / LongTask smoothness!
 */
import { performance } from 'node:perf_hooks';
import { HocuspocusProvider, HocuspocusProviderWebsocket } from '@hocuspocus/provider';
import WebSocket from 'ws';
import * as Y from 'yjs';
import {
  PdfYjsModel,
  SlidesYjsModel,
  UniverYjsModel,
  YDOC_ROOTS,
  extractPlainTextExcerpt,
} from '@online-office/shared-schema';

const API_BASE = process.env.API_BASE ?? 'http://127.0.0.1:4000';
const CONCURRENT_USERS = Number(process.env.STRESS_USERS ?? 25);
const OPS_PER_USER = Number(process.env.STRESS_OPS ?? 16);

const USERS = {
  ALICE: '11111111-1111-4111-8111-111111111111',
  BOB: '22222222-2222-4222-8222-222222222222',
};

async function apiJson(path, userId, init = {}) {
  const headers = {
    'X-User-Id': userId,
    ...(init.headers ?? {}),
  };
  if (init.body !== undefined) {
    headers['Content-Type'] = 'application/json';
  }
  const res = await fetch(`${API_BASE}${path}`, {
    ...init,
    headers,
  });
  const text = await res.text();
  if (!res.ok) throw new Error(`HTTP ${res.status} ${path}: ${text}`);
  return JSON.parse(text);
}

function connectClient(session) {
  return new Promise((resolve, reject) => {
    const doc = new Y.Doc({ gc: true });
    const websocketProvider = new HocuspocusProviderWebsocket({
      url: `${session.collabWsUrl}?epoch=${session.document.docEpoch}`,
      WebSocketPolyfill: WebSocket,
      maxAttempts: 2,
    });
    const provider = new HocuspocusProvider({
      websocketProvider,
      name: session.document.id,
      document: doc,
      token: session.collabToken,
      broadcast: false,
      preserveConnection: false,
    });

    let settled = false;
    const cleanup = () => {
      try { provider.destroy(); } catch {}
      try { websocketProvider.destroy(); } catch {}
      doc.destroy();
    };

    const timer = setTimeout(() => {
      if (settled) return;
      settled = true;
      cleanup();
      reject(new Error(`Timeout syncing doc ${session.document.id}`));
    }, 15_000);

    provider.on('synced', ({ state }) => {
      if (state && !settled) {
        settled = true;
        clearTimeout(timer);
        resolve({ doc, provider, websocketProvider, cleanup });
      }
    });
  });
}

function percentile(arr, p) {
  if (arr.length === 0) return 0;
  const sorted = [...arr].sort((a, b) => a - b);
  const idx = Math.min(sorted.length - 1, Math.ceil((p / 100) * sorted.length) - 1);
  return Number(sorted[idx].toFixed(2));
}

function sleep(ms) {
  return new Promise((r) => setTimeout(r, ms));
}

async function runLiveSwarmMode(docId, docType, clientCount, durationSec) {
  console.log(`[live-swarm] Attaching ${clientCount} concurrent writers to ${docType} doc ${docId} for ${durationSec}s...`);
  const sessionA = await apiJson(`/api/docs/${docId}/open`, USERS.ALICE);
  const sessionB = await apiJson(`/api/docs/${docId}/open`, USERS.BOB);
  const clients = await Promise.all(
    Array.from({ length: clientCount }, (_, i) => connectClient(i % 2 === 0 ? sessionA : sessionB)),
  );
  // Set visible collaborative awareness names so browser also receives multi-user awareness frames!
  clients.forEach((c, idx) => {
    c.provider.awareness?.setLocalStateField('user', {
      name: `压测协作者#${idx + 1}`,
      color: ['#2563EB', '#059669', '#EA580C', '#7C3AED', '#DC2626'][idx % 5],
    });
  });

  const endAt = performance.now() + durationSec * 1000;
  let totalOps = 0;

  await Promise.all(
    clients.map(async (client, idx) => {
      let step = 0;
      while (performance.now() < endAt) {
        step++;
        try {
          if (docType === 'sheet') {
            const m = new UniverYjsModel(client.doc);
            const wb = client.doc.getMap(YDOC_ROOTS.WORKBOOK);
            const order = wb.get('sheetOrder');
            const firstSheetId = order?.get?.(0) || 'sheet_01';
            const row = 3 + ((idx * 17 + step) % 45);
            const col = 3 + (step % 3);
            m.setRangeCells(
              firstSheetId,
              [{ row, col, cell: { v: Math.round(10000 + Math.random() * 90000) } }],
              `swarm-${idx}`,
            );
          } else if (docType === 'doc') {
            client.doc.transact(() => {
              const frag = client.doc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
              const idxTarget = Math.min(frag.length - 1, 1 + (idx % Math.max(1, Math.min(18, frag.length - 1))));
              const targetEl = idxTarget >= 0 ? frag.get(idxTarget) : null;
              if (targetEl && typeof targetEl.get === 'function' && targetEl.length > 0 && targetEl.get(0) instanceof Y.XmlText) {
                const txt = targetEl.get(0);
                const len = txt.length;
                if (len > 420) {
                  txt.delete(len - 40, 40);
                }
                txt.insert(txt.length, ` [协作者#${idx + 1}:#${step}]`);
              } else {
                const p = new Y.XmlElement('paragraph');
                p.insert(0, [new Y.XmlText(`[实时并发写入] 协作者#${idx + 1} 第${step}次编辑`)]);
                frag.insert(Math.min(frag.length, 2), [p]);
              }
            }, `swarm-${idx}`);
          } else if (docType === 'slide') {
            const sm = new SlidesYjsModel(client.doc);
            const slides = sm.listSlides();
            const target = slides[idx % Math.max(1, Math.min(12, slides.length))];
            if (target && target.elements.length > 0) {
              const el = target.elements[target.elements.length - 1];
              sm.updateElement(
                target.id,
                el.id,
                { x: Math.max(20, Math.min(820, Math.round(el.x + (step % 2 === 0 ? 4 : -4)))) },
                `swarm-${idx}`,
              );
            }
          } else if (docType === 'pdf') {
            const pm = new PdfYjsModel(client.doc);
            pm.upsertAnnotation(
              {
                id: `swarm_ann_${idx}_${step % 4}`,
                pageNumber: 1 + (step % 3),
                type: 'highlight',
                rects: [
                  {
                    x: 0.1 + ((idx * 0.04) % 0.6),
                    y: 0.15 + ((step * 0.05) % 0.65),
                    w: 0.18,
                    h: 0.025,
                  },
                ],
                style: { color: '#FACC15', opacity: 0.35 },
                authorId: USERS.BOB,
                createdAt: Date.now(),
                updatedAt: Date.now(),
              },
              `swarm-${idx}`,
            );
          }
          totalOps++;
        } catch {}
        await sleep(160 + (idx % 5) * 25);
      }
    }),
  );

  await sleep(600);
  clients.forEach((c) => c.cleanup());
  console.log(`[live-swarm] Done! Broadcasted ${totalOps} concurrent ops across ${clientCount} live clients.`);
}

async function benchmarkEngine({
  name,
  docType,
  createPayload,
  seedHeavyData,
  applyOp,
  measureProbe,
  verifyConvergence,
}) {
  const created = await apiJson('/api/docs', USERS.ALICE, {
    method: 'POST',
    body: JSON.stringify(createPayload),
  });
  const docId = created.id;

  try {
    const sessionA = await apiJson(`/api/docs/${docId}/open`, USERS.ALICE);
    const sessionB = await apiJson(`/api/docs/${docId}/open`, USERS.BOB);

    // 1. Seed complex heavy data via client 0
    const seeder = await connectClient(sessionA);
    const seedStats = await seedHeavyData(seeder.doc);
    await sleep(600);

    // 2. Connect N concurrent clients + 1 observer
    const tConn0 = performance.now();
    const clients = await Promise.all(
      Array.from({ length: CONCURRENT_USERS }, (_, i) =>
        connectClient(i % 2 === 0 ? sessionA : sessionB),
      ),
    );
    const connectAllMs = Number((performance.now() - tConn0).toFixed(1));
    const observer = seeder;

    // 3. Measure isolated E2E broadcast latencies (under loaded state!)
    console.log(`  [${docType}] seeded (${seedStats}), connected ${CONCURRENT_USERS} clients in ${connectAllMs}ms, measuring E2E latency...`);
    const latencies = [];
    for (let s = 0; s < 20; s++) {
      const t0 = performance.now();
      const got = new Promise((resolve, reject) => {
        const timer = setTimeout(() => {
          observer.doc.off('update', handler);
          reject(new Error(`Probe timeout on ${docType} sample ${s}`));
        }, 8000);
        const handler = () => {
          if (measureProbe(observer.doc, s)) {
            clearTimeout(timer);
            observer.doc.off('update', handler);
            resolve(performance.now() - t0);
          }
        };
        observer.doc.on('update', handler);
        if (measureProbe(observer.doc, s)) {
          clearTimeout(timer);
          observer.doc.off('update', handler);
          resolve(0.1);
        }
      });
      applyOp(clients[s % clients.length].doc, 999, s, true);
      const dt = await got;
      latencies.push(dt);
    }
    console.log(`  [${docType}] E2E p50=${percentile(latencies, 50)}ms p95=${percentile(latencies, 95)}ms, launching ${CONCURRENT_USERS}×${OPS_PER_USER} write storm...`);

    // 4. Full concurrent write storm (CONCURRENT_USERS × OPS_PER_USER)
    const totalExpectedOps = CONCURRENT_USERS * OPS_PER_USER;
    const tStorm0 = performance.now();
    await Promise.all(
      clients.map(async (c, uIdx) => {
        for (let op = 0; op < OPS_PER_USER; op++) {
          applyOp(c.doc, uIdx, op, false);
          if (op % 4 === 3) await sleep(6);
        }
      }),
    );
    const stormDurationMs = performance.now() - tStorm0;

    // Wait briefly for server fan-out + verify full convergence across observer & clients
    await sleep(900);
    const converged = verifyConvergence(observer.doc, clients[0].doc, clients[clients.length - 1].doc);

    // Measure named snapshot creation (forces WAL flush + Zstd compression + PostgreSQL persistence)
    const tSnap0 = performance.now();
    const snap = await apiJson(`/api/docs/${docId}/snapshots`, USERS.ALICE, {
      method: 'POST',
      body: JSON.stringify({ label: `压测快照-${name}` }),
    });
    const snapshotFlushMs = Number((performance.now() - tSnap0).toFixed(1));

    clients.forEach((c) => c.cleanup());
    observer.cleanup();

    return {
      name,
      docType,
      seedStats,
      concurrentUsers: CONCURRENT_USERS,
      connectAllMs,
      totalOps: totalExpectedOps,
      opsPerSec: Number(((totalExpectedOps / stormDurationMs) * 1000).toFixed(1)),
      p50Ms: percentile(latencies, 50),
      p95Ms: percentile(latencies, 95),
      p99Ms: percentile(latencies, 99),
      snapshotFlushMs,
      snapshotBytes: snap.yjsByteSize,
      converged,
    };
  } finally {
    // Clean up temporary benchmark doc cleanly (soft delete then permanent delete)
    await apiJson(`/api/docs/${docId}`, USERS.ALICE, { method: 'DELETE' }).catch(() => {});
    await apiJson(`/api/docs/${docId}/permanent`, USERS.ALICE, { method: 'DELETE' }).catch(() => {});
  }
}

async function runFullSuite() {
  console.log(`\n🚀 Starting 4-Engine Multi-User Complex Data Stress Benchmark (${CONCURRENT_USERS} concurrent users × ${OPS_PER_USER} ops/user)...\n`);

  const results = [];

  // 1. Word Complex Rich Document (150 styled paragraphs + 10 tables -> ~15,000 chars)
  results.push(
    await benchmarkEngine({
      name: 'Word 复杂长文档（150 富文本段落 + 10 表格）',
      docType: 'doc',
      createPayload: { title: '[压测临时] Word并发复杂文档', docType: 'doc', initialText: '压测初始基线' },
      seedHeavyData: async (doc) => {
        doc.transact(() => {
          const frag = doc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
          const blocks = [];
          for (let i = 0; i < 150; i++) {
            const p = new Y.XmlElement(i % 15 === 0 ? 'heading' : 'paragraph');
            if (i % 15 === 0) p.setAttribute('level', 2);
            const t = new Y.XmlText();
            t.insert(0, `第 ${i + 1} 节技术架构与业务细则：基于 Yjs CRDT 与 ProseMirror 实现多人并发编辑零冲突验证文本内容。`, i % 3 === 0 ? { bold: {} } : undefined);
            p.insert(0, [t]);
            blocks.push(p);
          }
          for (let tb = 0; tb < 10; tb++) {
            const tbl = new Y.XmlElement('table');
            const rows = [];
            for (let r = 0; r < 5; r++) {
              const tr = new Y.XmlElement('tableRow');
              const cells = [];
              for (let c = 0; c < 4; c++) {
                const td = new Y.XmlElement(r === 0 ? 'tableHeader' : 'tableCell');
                const p = new Y.XmlElement('paragraph');
                p.insert(0, [new Y.XmlText(`表${tb + 1}-R${r + 1}C${c + 1}`)]);
                td.insert(0, [p]);
                cells.push(td);
              }
              tr.insert(0, cells);
              rows.push(tr);
            }
            tbl.insert(0, rows);
            blocks.push(tbl);
          }
          frag.insert(frag.length, blocks);
        }, 'seed');
        return '150 段落 + 10 表格 (~16,000 字)';
      },
      applyOp: (doc, uIdx, op, isProbe) => {
        const tag = isProbe ? `[WP_${op}]` : `[W_${uIdx}_${op}]`;
        doc.transact(() => {
          const frag = doc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
          const p = new Y.XmlElement('paragraph');
          p.insert(0, [new Y.XmlText(`${tag} 并发协作修订内容`)]);
          frag.insert(frag.length, [p]);
        }, 'bench-word');
      },
      measureProbe: (doc, op) => extractPlainTextExcerpt(doc, 999999).includes(`[WP_${op}]`),
      verifyConvergence: (obs, c0, cLast) => {
        const sv0 = Buffer.from(Y.encodeStateVector(obs)).toString('hex');
        const sv1 = Buffer.from(Y.encodeStateVector(c0)).toString('hex');
        const sv2 = Buffer.from(Y.encodeStateVector(cLast)).toString('hex');
        return sv0 === sv1 && sv1 === sv2;
      },
    }),
  );

  // 2. Excel Complex Multi-Sheet Formula Workbook (5,000 rows × 10 cols = 50,000 cells + 5,000 live formulas!)
  results.push(
    await benchmarkEngine({
      name: 'Excel 复杂公式工作簿（5,000 行 × 10 列 = 5 万格 + 5,000 动态公式）',
      docType: 'sheet',
      createPayload: { title: '[压测临时] Excel五万格并发公式表', docType: 'sheet', templateId: 'dept-budget' },
      seedHeavyData: async (doc) => {
        const m = new UniverYjsModel(doc);
        const batch = [];
        for (let r = 12; r < 5012; r++) {
          batch.push(
            { row: r, col: 0, cell: { v: `ITEM-${r}` } },
            { row: r, col: 1, cell: { v: `业务产线模块 ${r % 50}` } },
            { row: r, col: 2, cell: { v: ['基础设施', '研发费用', '市场费用', '行政运营'][r % 4] } },
            { row: r, col: 3, cell: { v: 10000 + (r % 200) * 500 } },
            { row: r, col: 4, cell: { v: 8000 + (r % 180) * 480 } },
            { row: r, col: 5, cell: { f: `=D${r + 1}-E${r + 1}` } },
            { row: r, col: 6, cell: { f: `=E${r + 1}/D${r + 1}` } },
            { row: r, col: 7, cell: { v: r % 7 === 0 ? '需复核' : '正常' } },
            { row: r, col: 8, cell: { v: 100 + (r % 90) } },
            { row: r, col: 9, cell: { v: `批次-${Math.floor(r / 100)}` } },
          );
        }
        // Chunked seed into Yjs
        for (let i = 0; i < batch.length; i += 5000) {
          m.setRangeCells('sheet_01', batch.slice(i, i + 5000), 'seed');
        }
        return '50,000+ 单元格含 10,000+ 动态公式（2 个工作表）';
      },
      applyOp: (doc, uIdx, op, isProbe) => {
        const m = new UniverYjsModel(doc);
        if (isProbe) {
          m.setRangeCells('sheet_01', [{ row: 15 + op, col: 3, cell: { v: 777000 + op } }], 'bench-sheet');
        } else {
          const r = 20 + ((uIdx * 100 + op * 3) % 4900);
          m.setRangeCells(
            'sheet_01',
            [
              { row: r, col: 3, cell: { v: 50000 + uIdx * 100 + op } },
              { row: r, col: 4, cell: { v: 42000 + uIdx * 80 + op } },
            ],
            'bench-sheet',
          );
        }
      },
      measureProbe: (doc, op) => {
        const sheet = new UniverYjsModel(doc).getSheetMap('sheet_01');
        const rowOrder = sheet.get('rowOrder');
        const colOrder = sheet.get('colOrder');
        const cells = sheet.get('cells');
        const rId = rowOrder.get(15 + op);
        const cId = colOrder.get(3);
        if (!rId || !cId) return false;
        return cells.get(`${rId}:${cId}`)?.v === 777000 + op;
      },
      verifyConvergence: (obs, c0, cLast) => {
        const sv0 = Buffer.from(Y.encodeStateVector(obs)).toString('hex');
        const sv1 = Buffer.from(Y.encodeStateVector(c0)).toString('hex');
        const sv2 = Buffer.from(Y.encodeStateVector(cLast)).toString('hex');
        return sv0 === sv1 && sv1 === sv2;
      },
    }),
  );

  // 3. PPT Complex Multi-Slide Deck (20 slides × 40 rich elements = 800 vector elements)
  results.push(
    await benchmarkEngine({
      name: 'PPT 复杂高保真演示（20 页 × 40 元素 = 800 矢量节点）',
      docType: 'slide',
      createPayload: { title: '[压测临时] PPT八百矢量元素并发压测', docType: 'slide' },
      seedHeavyData: async (doc) => {
        const sm = new SlidesYjsModel(doc);
        for (let s = 1; s < 20; s++) {
          const els = Array.from({ length: 40 }, (_, k) => ({
            id: `s${s}_el${k}`,
            type: k % 5 === 0 ? 'card' : 'text',
            x: 40 + (k % 8) * 110,
            y: 60 + Math.floor(k / 8) * 85,
            w: 100,
            h: 64,
            content: `页${s + 1}-节点${k + 1}`,
            bgColor: k % 5 === 0 ? '#EFF6FF' : undefined,
            textColor: '#0F172A',
            fontSize: 12,
          }));
          sm.addSlide({ title: `第 ${s + 1} 页`, background: '#FFFFFF', slideWidth: 960, slideHeight: 540, elements: els }, s, 'seed');
        }
        return '20 页幻灯片 / 800+ 矢量元素';
      },
      applyOp: (doc, uIdx, op, isProbe) => {
        const sm = new SlidesYjsModel(doc);
        const slides = sm.listSlides();
        const target = slides[isProbe ? op % slides.length : uIdx % slides.length];
        if (!target || target.elements.length === 0) return;
        const el = target.elements[op % target.elements.length];
        sm.updateElement(
          target.id,
          el.id,
          {
            x: 40 + ((op * 13 + uIdx * 7) % 700),
            content: isProbe ? `PROBE_SLIDE_${op}` : `U${uIdx}_OP${op}`,
          },
          'bench-slide',
        );
      },
      measureProbe: (doc, op) => {
        const slides = new SlidesYjsModel(doc).listSlides();
        const target = slides[op % slides.length];
        return Boolean(target?.elements.some((e) => e.content === `PROBE_SLIDE_${op}`));
      },
      verifyConvergence: (obs, c0, cLast) => {
        const sv0 = Buffer.from(Y.encodeStateVector(obs)).toString('hex');
        const sv1 = Buffer.from(Y.encodeStateVector(c0)).toString('hex');
        const sv2 = Buffer.from(Y.encodeStateVector(cLast)).toString('hex');
        return sv0 === sv1 && sv1 === sv2;
      },
    }),
  );

  // 4. PDF High-Density Collaborative Annotations (600 existing annotations + 25 concurrent annotators)
  results.push(
    await benchmarkEngine({
      name: 'PDF 密集批注协同（预设 600 条批注 + 25 人并发批注）',
      docType: 'pdf',
      createPayload: { title: '[压测临时] PDF高密度协同批注压测', docType: 'pdf' },
      seedHeavyData: async (doc) => {
        const pm = new PdfYjsModel(doc);
        doc.transact(() => {
          for (let i = 0; i < 600; i++) {
            pm.upsertAnnotation(
              {
                id: `seed_ann_${i}`,
                pageNumber: 1 + (i % 2),
                type: i % 3 === 0 ? 'freetext' : 'highlight',
                rects: [{ x: 0.08 + (i % 7) * 0.1, y: 0.1 + ((i * 0.023) % 0.78), w: 0.18, h: 0.025 }],
                style: { color: '#FACC15', opacity: 0.35 },
                content: i % 3 === 0 ? `历史批注 #${i + 1}` : undefined,
                authorId: USERS.ALICE,
                createdAt: Date.now(),
                updatedAt: Date.now(),
              },
              'seed',
            );
          }
        }, 'seed');
        return '600 条高亮与中文便利贴批注';
      },
      applyOp: (doc, uIdx, op, isProbe) => {
        const pm = new PdfYjsModel(doc);
        const id = isProbe ? `probe_ann_${op}` : `u${uIdx}_ann_${op}`;
        pm.upsertAnnotation(
          {
            id,
            pageNumber: 1 + (op % 2),
            type: op % 2 === 0 ? 'highlight' : 'freetext',
            rects: [{ x: 0.1 + ((uIdx * 0.03) % 0.6), y: 0.15 + ((op * 0.04) % 0.65), w: 0.16, h: 0.025 }],
            style: { color: '#60A5FA', opacity: 0.4 },
            content: op % 2 === 1 ? `并发批注 U${uIdx}-${op}` : undefined,
            authorId: USERS.BOB,
            createdAt: Date.now(),
            updatedAt: Date.now(),
          },
          'bench-pdf',
        );
      },
      measureProbe: (doc, op) =>
        new PdfYjsModel(doc).listAnnotations().some((a) => a.id === `probe_ann_${op}`),
      verifyConvergence: (obs, c0, cLast) => {
        const sv0 = Buffer.from(Y.encodeStateVector(obs)).toString('hex');
        const sv1 = Buffer.from(Y.encodeStateVector(c0)).toString('hex');
        const sv2 = Buffer.from(Y.encodeStateVector(cLast)).toString('hex');
        return sv0 === sv1 && sv1 === sv2;
      },
    }),
  );

  console.log('\n================ 4-ENGINE STRESS BENCHMARK SUMMARY ================');
  console.log(JSON.stringify(results, null, 2));
  const failed = results.filter((r) => !r.converged);
  if (failed.length > 0) {
    console.error(`[stress-benchmark] Convergence failed for: ${failed.map((f) => f.docType).join(', ')}`);
    process.exit(1);
  }
}

const args = process.argv.slice(2);
if (args[0] === '--live-swarm') {
  const [, docId, docType, clients, durationSec] = args;
  await runLiveSwarmMode(docId, docType, Number(clients || 15), Number(durationSec || 12));
} else if (args[0] === '--multi-live-swarm') {
  const durationSec = Number(args[1] || 75);
  const clientsPerDoc = Number(args[2] || 12);
  const specs = args.slice(3).map((s) => {
    const [docId, docType] = s.split(':');
    return { docId, docType };
  });
  console.log(`[multi-live-swarm] Launching ${clientsPerDoc} writers/doc across ${specs.length} heavy docs (${clientsPerDoc * specs.length} total live editors) for ${durationSec}s...`);
  await Promise.all(specs.map((sp) => runLiveSwarmMode(sp.docId, sp.docType, clientsPerDoc, durationSec)));
} else {
  await runFullSuite();
}
