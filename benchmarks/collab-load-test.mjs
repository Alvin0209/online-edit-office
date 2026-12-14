/**
 * End-to-End Multi-User Collaboration, Security, Epoch Rollback & Latency Benchmark
 *
 * Verifies:
 *  1. Multi-user real-time CRDT convergence & P50/P95/P99 propagation latency
 *  2. Commenter server-side CRDT namespace isolation (allows `comments`, blocks `prosemirror`)
 *  3. Named snapshot creation + Epoch safe rollback + anti-ghost-edit rejection (4409)
 *  4. Concurrent N-client editing stress test (default 30 concurrent collaborative clients)
 */
import { performance } from 'node:perf_hooks';
import { HocuspocusProvider, HocuspocusProviderWebsocket } from '@hocuspocus/provider';
import WebSocket from 'ws';
import * as Y from 'yjs';
import {
  WS_CLOSE_CODES,
  YDOC_ROOTS,
  extractPlainTextExcerpt,
} from '@online-office/shared-schema';

const API_BASE = process.env.API_BASE ?? 'http://127.0.0.1:4000';
const CONCURRENT_CLIENTS = Number(process.env.BENCH_CLIENTS ?? 30);
const LATENCY_SAMPLES = Number(process.env.BENCH_SAMPLES ?? 40);

const USERS = {
  ALICE: '11111111-1111-4111-8111-111111111111',
  BOB: '22222222-2222-4222-8222-222222222222',
  CAROL: '33333333-3333-4333-8333-333333333333',
  DAVE: '44444444-4444-4444-8444-444444444444',
};

async function apiJson(path, userId, init = {}) {
  const res = await fetch(`${API_BASE}${path}`, {
    ...init,
    headers: {
      'Content-Type': 'application/json',
      'X-User-Id': userId,
      ...(init.headers ?? {}),
    },
  });
  const text = await res.text();
  if (!res.ok) throw new Error(`HTTP ${res.status} ${path}: ${text}`);
  return JSON.parse(text);
}

function connectClient(session, overrideEpoch) {
  return new Promise((resolve, reject) => {
    const doc = new Y.Doc({ gc: true });
    const epoch = overrideEpoch ?? session.document.docEpoch;
    const websocketProvider = new HocuspocusProviderWebsocket({
      url: `${session.collabWsUrl}?epoch=${epoch}`,
      WebSocketPolyfill: WebSocket,
      maxAttempts: 1,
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
      try {
        provider.destroy();
      } catch { /* ignore */ }
      try {
        websocketProvider.destroy();
      } catch { /* ignore */ }
      doc.destroy();
    };

    const timeout = setTimeout(() => {
      if (settled) return;
      settled = true;
      cleanup();
      reject(new Error('Timeout waiting for synced'));
    }, 10_000);

    provider.on('synced', ({ state }) => {
      if (state && !settled) {
        settled = true;
        clearTimeout(timeout);
        resolve({ doc, provider, websocketProvider, cleanup });
      }
    });

    provider.on('authenticationFailed', ({ reason }) => {
      if (settled) return;
      settled = true;
      clearTimeout(timeout);
      setImmediate(cleanup);
      reject(Object.assign(new Error(`Auth failed: ${reason}`), { code: 4401, reason }));
    });

    provider.on('close', ({ event }) => {
      if (!settled && event.code >= 4000) {
        settled = true;
        clearTimeout(timeout);
        setImmediate(cleanup);
        reject(Object.assign(new Error(`WS Closed ${event.code}: ${event.reason}`), { code: event.code, reason: event.reason }));
      }
    });
  });
}

function percentile(sorted, p) {
  if (sorted.length === 0) return 0;
  const idx = Math.min(sorted.length - 1, Math.ceil((p / 100) * sorted.length) - 1);
  return sorted[idx];
}

function appendTextToDoc(ydoc, text) {
  ydoc.transact(() => {
    const frag = ydoc.getXmlFragment(YDOC_ROOTS.PROSEMIRROR);
    let para = frag.get(frag.length - 1);
    if (!(para instanceof Y.XmlElement) || para.nodeName !== 'paragraph') {
      para = new Y.XmlElement('paragraph');
      frag.insert(frag.length, [para]);
    }
    let xmlText = para.get(0);
    if (!(xmlText instanceof Y.XmlText)) {
      xmlText = new Y.XmlText();
      para.insert(0, [xmlText]);
    }
    xmlText.insert(xmlText.length, text);
  }, 'bench-edit');
}

async function sleep(ms) {
  return new Promise((r) => setTimeout(r, ms));
}

async function run() {
  console.log('=== 1. Creating test collaborative document ===');
  const created = await apiJson('/api/docs', USERS.ALICE, {
    method: 'POST',
    body: JSON.stringify({
      title: 'Bench & Verification Doc',
      docType: 'doc',
      initialText: 'INITIAL_CONTENT ',
    }),
  });
  const docId = created.id;
  console.log(`Created docId=${docId} epoch=${created.docEpoch}`);

  const aliceSession = await apiJson(`/api/docs/${docId}/open`, USERS.ALICE);
  const bobSession = await apiJson(`/api/docs/${docId}/open`, USERS.BOB);
  const carolSession = await apiJson(`/api/docs/${docId}/open`, USERS.CAROL);

  console.log('\n=== 2. Measuring real-time E2E propagation latency (Alice -> Server -> Bob) ===');
  const alice = await connectClient(aliceSession);
  const bob = await connectClient(bobSession);

  const latenciesMs = [];
  for (let i = 0; i < LATENCY_SAMPLES; i++) {
    const marker = `[PING_${i}]`;
    const t0 = performance.now();
    const received = new Promise((resolve) => {
      const handler = () => {
        if (extractPlainTextExcerpt(bob.doc, 10_000).includes(marker)) {
          bob.doc.off('update', handler);
          resolve(performance.now() - t0);
        }
      };
      bob.doc.on('update', handler);
    });
    appendTextToDoc(alice.doc, marker);
    const dt = await received;
    latenciesMs.push(dt);
  }
  latenciesMs.sort((a, b) => a - b);
  console.log(
    `Samples=${LATENCY_SAMPLES} | P50=${percentile(latenciesMs, 50).toFixed(2)}ms | P95=${percentile(latenciesMs, 95).toFixed(2)}ms | P99=${percentile(latenciesMs, 99).toFixed(2)}ms | Max=${latenciesMs[latenciesMs.length - 1].toFixed(2)}ms`,
  );

  console.log('\n=== 3. Verifying Commenter namespace isolation (Carol) ===');
  const carol = await connectClient(carolSession);
  // 3a. Valid comment write should propagate to Alice
  const commentReceived = new Promise((resolve, reject) => {
    const t = setTimeout(() => reject(new Error('Comment did not propagate')), 5000);
    const commentsMap = alice.doc.getMap(YDOC_ROOTS.COMMENTS);
    const obs = () => {
      if (commentsMap.has('carol-cmt-1')) {
        clearTimeout(t);
        commentsMap.unobserve(obs);
        resolve(true);
      }
    };
    commentsMap.observe(obs);
  });
  carol.doc.transact(() => {
    carol.doc.getMap(YDOC_ROOTS.COMMENTS).set('carol-cmt-1', {
      id: 'carol-cmt-1',
      body: 'Valid commenter note',
      status: 'open',
      createdAt: Date.now(),
    });
  });
  await commentReceived;
  console.log('PASS: Commenter write to `comments` namespace synced cleanly.');

  // 3b. Malicious prosemirror body tamper must be blocked with close code 4403
  const tamperClosed = new Promise((resolve, reject) => {
    const t = setTimeout(() => reject(new Error('Expected server to reject commenter body tamper')), 5000);
    carol.provider.on('close', ({ event }) => {
      clearTimeout(t);
      resolve(event);
    });
  });
  appendTextToDoc(carol.doc, 'UNAUTHORIZED_TAMPER');
  const closeEvent = await tamperClosed;
  if (closeEvent.code !== WS_CLOSE_CODES.FORBIDDEN_WRITE) {
    throw new Error(`Expected close code 4403, got ${closeEvent.code}`);
  }
  await sleep(200);
  if (extractPlainTextExcerpt(alice.doc, 10_000).includes('UNAUTHORIZED_TAMPER')) {
    throw new Error('Tampered text leaked to Alice!');
  }
  console.log(`PASS: Commenter tamper blocked by server (code=${closeEvent.code}, reason="${closeEvent.reason}").`);
  carol.cleanup();

  console.log('\n=== 4. Verifying Named Snapshot + Epoch Safe Rollback + Anti-Ghost Protection ===');
  const milestone = await apiJson(`/api/docs/${docId}/snapshots`, USERS.ALICE, {
    method: 'POST',
    body: JSON.stringify({ label: 'Clean Milestone v2' }),
  });
  console.log(`Saved named snapshot id=${milestone.id} version=v${milestone.versionNo} size=${milestone.yjsByteSize}B`);

  // Simulate Bob going offline after making an edit
  appendTextToDoc(alice.doc, ' AFTER_MILESTONE_MISTAKE');
  await sleep(600);
  bob.provider.disconnect();
  appendTextToDoc(bob.doc, ' BOB_STALE_OFFLINE_EDIT');

  // Watch Alice receive EPOCH_RESET stateless control event
  const aliceResetPromise = new Promise((resolve, reject) => {
    const t = setTimeout(() => reject(new Error('Alice did not receive EPOCH_RESET')), 5000);
    alice.provider.on('stateless', ({ payload }) => {
      const msg = JSON.parse(payload);
      if (msg.type === 'EPOCH_RESET') {
        clearTimeout(t);
        resolve(msg);
      }
    });
  });

  const restoreRes = await apiJson(`/api/docs/${docId}/restore`, USERS.ALICE, {
    method: 'POST',
    body: JSON.stringify({ targetSnapshotId: milestone.id }),
  });
  const resetCtrl = await aliceResetPromise;
  console.log(`PASS: Restored to v${restoreRes.versionNo}, newEpoch=${restoreRes.newEpoch}, Alice notified (EPOCH_RESET newEpoch=${resetCtrl.newEpoch}).`);

  alice.cleanup();
  bob.cleanup();

  // Stale Bob tries to reconnect with old epoch=1 -> MUST be rejected with 4409 EPOCH_MISMATCH!
  let rejectedWith4409 = false;
  try {
    await connectClient(bobSession, 1);
  } catch (err) {
    if (
      err.code === WS_CLOSE_CODES.EPOCH_MISMATCH ||
      String(err.reason ?? '').includes('EPOCH_MISMATCH')
    ) {
      rejectedWith4409 = true;
    } else {
      throw err;
    }
  }
  if (!rejectedWith4409) {
    throw new Error('Stale epoch client was NOT rejected!');
  }
  console.log('PASS: Stale offline client (epoch=1) rejected with 4409 EPOCH_MISMATCH (zero ghost resurrection).');

  // Fresh client on newEpoch=2 verifies clean rolled-back content
  const freshAliceSession = await apiJson(`/api/docs/${docId}/open`, USERS.ALICE);
  const freshAlice = await connectClient(freshAliceSession);
  const restoredText = extractPlainTextExcerpt(freshAlice.doc, 10_000);
  if (restoredText.includes('AFTER_MILESTONE_MISTAKE') || restoredText.includes('BOB_STALE_OFFLINE_EDIT')) {
    throw new Error(`Rollback text polluted: ${restoredText}`);
  }
  console.log(`PASS: Clean state confirmed on Epoch E${freshAliceSession.document.docEpoch}.`);
  freshAlice.cleanup();

  console.log(`\n=== 5. Concurrent Multi-Client Stress Test (${CONCURRENT_CLIENTS} simultaneous editors) ===`);
  const stressDoc = await apiJson('/api/docs', USERS.ALICE, {
    method: 'POST',
    body: JSON.stringify({ title: 'Stress Test 30-User Doc', docType: 'doc', initialText: '' }),
  });
  const sAlice = await apiJson(`/api/docs/${stressDoc.id}/open`, USERS.ALICE);
  const sBob = await apiJson(`/api/docs/${stressDoc.id}/open`, USERS.BOB);

  const tConnect0 = performance.now();
  const clients = await Promise.all(
    Array.from({ length: CONCURRENT_CLIENTS }, (_, i) =>
      connectClient(i % 2 === 0 ? sAlice : sBob),
    ),
  );
  const connectMs = performance.now() - tConnect0;
  console.log(`Connected ${CONCURRENT_CLIENTS} simultaneous WS clients in ${connectMs.toFixed(1)}ms`);

  const tEdit0 = performance.now();
  // Every client writes 5 unique tokens concurrently
  const expectedTokens = [];
  for (let round = 0; round < 5; round++) {
    clients.forEach((c, idx) => {
      const tok = `U${idx}_R${round} `;
      expectedTokens.push(tok.trim());
      appendTextToDoc(c.doc, tok);
    });
    await sleep(30);
  }

  // Wait for convergence across all clients
  const deadline = Date.now() + 10_000;
  let converged = false;
  while (Date.now() < deadline) {
    const firstText = extractPlainTextExcerpt(clients[0].doc, 100_000);
    const hasAll = expectedTokens.every((t) => firstText.includes(t));
    if (hasAll) {
      const allEqual = clients.every(
        (c) => extractPlainTextExcerpt(c.doc, 100_000) === firstText,
      );
      if (allEqual) {
        converged = true;
        break;
      }
    }
    await sleep(50);
  }
  const convergeMs = performance.now() - tEdit0;
  if (!converged) {
    throw new Error('Clients failed to converge within timeout!');
  }
  console.log(
    `PASS: All ${CONCURRENT_CLIENTS} clients converged identically (${expectedTokens.length} concurrent edits) in ${convergeMs.toFixed(1)}ms!`,
  );

  // Cleanup connections and wait for L1 WAL flush
  for (const c of clients) {
    c.cleanup();
  }
  await sleep(700);

  const health = await fetch('http://127.0.0.1:4102/health').then((r) => r.json());
  console.log('Collab node health after test:', JSON.stringify(health));
  console.log('\nALL E2E VERIFICATIONS & BENCHMARKS PASSED!');
}

run().catch((err) => {
  console.error('\nBENCHMARK FAILED:', err);
  process.exit(1);
});
