/**
 * Heavy-Data Cold-Load & 50-Concurrent-Editor Stress Benchmark
 *
 * Tests against the seeded 【压测】 heavy dataset:
 *  1. API directory listing, search, filter, trash queries over 100+ docs
 *  2. Cold-start WebSocket sync latency for:
 *     - 100,000-char TipTap Doc
 *     - 50,000-cell / 10,000-formula Univer Sheet (SeaweedFS S3 offloaded snapshot!)
 *     - 100-slide / 500-element Slide Deck
 *     - 100-page PDF + 500 annotations + HTTP 206 Range chunk latency
 *  3. 50 simultaneous WebSocket clients concurrently editing the 100k-char heavy doc
 */
import { performance } from 'node:perf_hooks';
import { HocuspocusProvider, HocuspocusProviderWebsocket } from '@hocuspocus/provider';
import WebSocket from 'ws';
import * as Y from 'yjs';
import { YDOC_ROOTS, extractPlainTextExcerpt } from '@online-office/shared-schema';

const API_BASE = process.env.API_BASE ?? 'http://127.0.0.1:4000';
const OWNER = '11111111-1111-4111-8111-111111111111';
const EDITOR = '22222222-2222-4222-8222-222222222222';
const CONCURRENT_EDITORS = Number(process.env.HEAVY_CLIENTS ?? 50);

async function apiJson(path, userId = OWNER) {
  const t0 = performance.now();
  const res = await fetch(`${API_BASE}${path}`, {
    headers: { 'X-User-Id': userId },
  });
  const text = await res.text();
  if (!res.ok) throw new Error(`HTTP ${res.status} ${path}: ${text}`);
  return { data: JSON.parse(text), ms: performance.now() - t0 };
}

function connectClient(session) {
  return new Promise((resolve, reject) => {
    const t0 = performance.now();
    const doc = new Y.Doc({ gc: true });
    const wsProvider = new HocuspocusProviderWebsocket({
      url: `${session.collabWsUrl}?epoch=${session.document.docEpoch}`,
      WebSocketPolyfill: WebSocket,
      maxAttempts: 1,
    });
    const provider = new HocuspocusProvider({
      websocketProvider: wsProvider,
      name: session.document.id,
      document: doc,
      token: session.collabToken,
      broadcast: false,
      preserveConnection: false,
    });

    let settled = false;
    const cleanup = () => {
      try { provider.destroy(); } catch {}
      try { wsProvider.destroy(); } catch {}
      doc.destroy();
    };
    const timer = setTimeout(() => {
      if (settled) return;
      settled = true;
      cleanup();
      reject(new Error(`Sync timeout on ${session.document.title}`));
    }, 20_000);

    provider.on('synced', ({ state }) => {
      if (state && !settled) {
        settled = true;
        clearTimeout(timer);
        resolve({ doc, provider, cleanup, syncMs: performance.now() - t0 });
      }
    });
    provider.on('close', ({ event }) => {
      if (!settled && event.code >= 1006) {
        settled = true;
        clearTimeout(timer);
        setImmediate(cleanup);
        reject(new Error(`WS closed ${event.code}: ${event.reason}`));
      }
    });
  });
}

function percentile(sorted, p) {
  if (!sorted.length) return 0;
  return sorted[Math.min(sorted.length - 1, Math.ceil((p / 100) * sorted.length) - 1)];
}

function appendText(ydoc, text) {
  ydoc.transact(() => {
    const frag = ydoc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
    const para = new Y.XmlElement('paragraph');
    para.insert(0, [new Y.XmlText(text)]);
    frag.insert(frag.length, [para]);
  }, 'heavy-bench');
}

async function run() {
  console.log('=== 1. Directory Query Stress (100+ Documents) ===');
  const qAll = await apiJson('/api/docs?scope=active');
  const qSearch = await apiJson('/api/docs?scope=active&q=%E5%8E%8B%E6%B5%8B');
  const qSheet = await apiJson('/api/docs?scope=active&docType=sheet');
  const qTrash = await apiJson('/api/docs?scope=trash');
  console.log(`Active List (${qAll.data.documents.length} docs): ${qAll.ms.toFixed(1)}ms`);
  console.log(`Search "压测" (${qSearch.data.documents.length} hits): ${qSearch.ms.toFixed(1)}ms`);
  console.log(`Filter Sheet (${qSheet.data.documents.length} hits): ${qSheet.ms.toFixed(1)}ms`);
  console.log(`Trash List (${qTrash.data.documents.length} docs): ${qTrash.ms.toFixed(1)}ms`);

  const findDoc = (title) => qAll.data.documents.find((d) => d.title === title);
  const targets = [
    findDoc('【压测】十万字超长协同文档'),
    findDoc('【压测】五万单元格多公式电子表格'),
    findDoc('【压测】百页超大型演示文稿'),
    findDoc('【压测】百页高清版式与五百批注'),
  ];

  console.log('\n=== 2. Heavy Document Cold-Start & Warm-Sync Latency (PG + SeaweedFS -> WS) ===');
  const openedSessions = {};
  for (const doc of targets) {
    if (!doc) throw new Error('Missing seeded heavy doc! Run seed-stress-data.mjs first.');
    const openRes = await apiJson(`/api/docs/${doc.id}/open`, OWNER);
    openedSessions[doc.docType] = openRes.data;

    // Cold load (first client hydrates room from PG/S3)
    const c1 = await connectClient(openRes.data);
    // Warm load (second client connects to hot in-memory room)
    const openB = await apiJson(`/api/docs/${doc.id}/open`, EDITOR);
    const c2 = await connectClient(openB.data);

    let extra = '';
    if (doc.docType === 'pdf' && openRes.data.document.baseAssetId) {
      const tPdf = performance.now();
      const rangeResp = await fetch(
        `${API_BASE}/api/assets/${openRes.data.document.baseAssetId}`,
        { headers: { Range: 'bytes=0-65535' } },
      );
      await rangeResp.arrayBuffer();
      extra = ` | PDF Range 64KB=${(performance.now() - tPdf).toFixed(1)}ms (HTTP ${rangeResp.status})`;
    }

    const v2Bytes = Y.encodeStateAsUpdateV2(c1.doc).byteLength;
    console.log(
      `[${doc.docType.toUpperCase()}] ${doc.title} | Cold=${c1.syncMs.toFixed(1)}ms | Warm=${c2.syncMs.toFixed(1)}ms | YjsV2=${(v2Bytes / 1024).toFixed(1)}KB${extra}`,
    );
    c1.cleanup();
    c2.cleanup();
  }

  console.log(`\n=== 3. Heavy 100k-Char Doc: ${CONCURRENT_EDITORS} Simultaneous WebSocket Editors ===`);
  const heavyDoc = targets[0];
  const sOwner = (await apiJson(`/api/docs/${heavyDoc.id}/open`, OWNER)).data;
  const sEditor = (await apiJson(`/api/docs/${heavyDoc.id}/open`, EDITOR)).data;

  const tConn0 = performance.now();
  const clients = await Promise.all(
    Array.from({ length: CONCURRENT_EDITORS }, (_, i) =>
      connectClient(i % 2 === 0 ? sOwner : sEditor),
    ),
  );
  console.log(
    `Connected ${CONCURRENT_EDITORS} simultaneous clients on 100k-char doc in ${(performance.now() - tConn0).toFixed(1)}ms`,
  );

  // Measure live E2E propagation latency while all 50 clients are active on the 100k-char doc
  const latencies = [];
  for (let i = 0; i < 20; i++) {
    const marker = `HEAVY_PING_${Date.now()}_${i}`;
    const t0 = performance.now();
    const gotIt = new Promise((resolve) => {
      const targetDoc = clients[CONCURRENT_EDITORS - 1].doc;
      const fn = () => {
        const frag = targetDoc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
        const last = frag.get(frag.length - 1);
        if (last && last.toString().includes(marker)) {
          targetDoc.off('update', fn);
          resolve(performance.now() - t0);
        }
      };
      targetDoc.on('update', fn);
    });
    appendText(clients[0].doc, marker);
    latencies.push(await gotIt);
  }
  latencies.sort((a, b) => a - b);
  console.log(
    `50-Client Fan-Out Latency on 100k-char Doc: P50=${percentile(latencies, 50).toFixed(2)}ms | P95=${percentile(latencies, 95).toFixed(2)}ms | P99=${percentile(latencies, 99).toFixed(2)}ms`,
  );

  // Burst concurrent edits from all 50 editors simultaneously
  const tBurst0 = performance.now();
  const markers = [];
  clients.forEach((c, idx) => {
    const m = `BURST50_U${idx}`;
    markers.push(m);
    appendText(c.doc, m);
  });

  const deadline = Date.now() + 15_000;
  let converged = false;
  while (Date.now() < deadline) {
    const tailText = extractPlainTextExcerpt(clients[0].doc, 500_000);
    if (markers.every((m) => tailText.includes(m))) {
      const sv0 = Buffer.from(Y.encodeStateVector(clients[0].doc)).toString('hex');
      const allSameSv = clients.every(
        (c) => Buffer.from(Y.encodeStateVector(c.doc)).toString('hex') === sv0,
      );
      if (allSameSv) {
        converged = true;
        break;
      }
    }
    await new Promise((r) => setTimeout(r, 40));
  }
  const burstMs = performance.now() - tBurst0;
  if (!converged) throw new Error('50 clients failed to converge!');
  console.log(`50 Simultaneous Edits on 100k-char Doc Converged (identical StateVector): ${burstMs.toFixed(1)}ms`);

  const health = await fetch('http://127.0.0.1:4102/health').then((r) => r.json());
  console.log('Collab Server Health at Peak:', JSON.stringify(health));

  for (const c of clients) c.cleanup();
  console.log('\nHEAVY STRESS BENCHMARK COMPLETED SUCCESSFULLY!');
}

run().catch((err) => {
  console.error('\nHEAVY BENCHMARK FAILED:', err);
  process.exit(1);
});
