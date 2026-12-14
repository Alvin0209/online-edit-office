import { useEffect, useRef, useState } from 'react';
import type * as Y from 'yjs';
import type { DocType } from '@online-office/shared-schema';

interface PerfTelemetryHudProps {
  ydoc: Y.Doc;
  docId: string;
  docTitle: string;
  docType: DocType;
  onlineCount: number;
}

interface TelemetrySnapshot {
  avgFps: number;
  minFps: number;
  p95FrameMs: number;
  maxFrameMs: number;
  longTaskCount: number;
  maxLongTaskMs: number;
  remoteSyncOps: number;
  heapMb: number | null;
  elapsedSec: number;
}

/**
 * Opt-in real-time Chromium rendering & CRDT telemetry overlay.
 * Activated ONLY when `?perf=1` is present in the URL query string.
 */
export function PerfTelemetryHud({
  ydoc,
  docId,
  docTitle,
  docType,
  onlineCount,
}: PerfTelemetryHudProps) {
  const [snap, setSnap] = useState<TelemetrySnapshot>({
    avgFps: 60,
    minFps: 60,
    p95FrameMs: 16.7,
    maxFrameMs: 16.7,
    longTaskCount: 0,
    maxLongTaskMs: 0,
    remoteSyncOps: 0,
    heapMb: null,
    elapsedSec: 0,
  });

  const frameDeltasRef = useRef<number[]>([]);
  const windowFpsRef = useRef<number[]>([]);
  const longTasksRef = useRef<number[]>([]);
  const remoteOpsRef = useRef(0);
  const startTimeRef = useRef(performance.now());
  const [resetTick, setResetTick] = useState(0);

  // Reset telemetry cleanly whenever active document changes or user clicks reset
  useEffect(() => {
    frameDeltasRef.current = [];
    windowFpsRef.current = [];
    longTasksRef.current = [];
    remoteOpsRef.current = 0;
    startTimeRef.current = performance.now();
  }, [docId, resetTick]);

  // Count incoming remote Yjs updates
  useEffect(() => {
    const onUpdate = (_update: Uint8Array, origin: unknown) => {
      if (origin && typeof origin === 'object') {
        remoteOpsRef.current += 1;
      } else if (typeof origin === 'string' && !origin.startsWith('local-')) {
        remoteOpsRef.current += 1;
      }
    };
    ydoc.on('update', onUpdate);
    return () => {
      ydoc.off('update', onUpdate);
    };
  }, [ydoc]);

  // Real Chromium rAF frame timing + native Long Tasks (>50ms) observer
  useEffect(() => {
    let rafId = 0;
    let lastTs = performance.now();
    let secFrames = 0;
    let secStart = lastTs;

    const tick = (now: number) => {
      const dt = now - lastTs;
      lastTs = now;
      if (dt > 0 && dt < 2000) {
        frameDeltasRef.current.push(dt);
        if (frameDeltasRef.current.length > 600) {
          frameDeltasRef.current.shift();
        }
      }
      secFrames += 1;
      if (now - secStart >= 1000) {
        const curFps = (secFrames * 1000) / (now - secStart);
        windowFpsRef.current.push(curFps);
        if (windowFpsRef.current.length > 30) {
          windowFpsRef.current.shift();
        }
        secFrames = 0;
        secStart = now;
      }
      rafId = requestAnimationFrame(tick);
    };
    rafId = requestAnimationFrame(tick);

    let po: PerformanceObserver | null = null;
    try {
      if (typeof PerformanceObserver !== 'undefined') {
        po = new PerformanceObserver((list) => {
          for (const entry of list.getEntries()) {
            longTasksRef.current.push(entry.duration);
          }
        });
        po.observe({ type: 'longtask', buffered: false });
      }
    } catch {
      // Browser without longtask support
    }

    const timer = window.setInterval(() => {
      const deltas = frameDeltasRef.current;
      const avgDt = deltas.length > 0 ? deltas.reduce((a, b) => a + b, 0) / deltas.length : 16.67;
      const avgFps = Math.min(120, Number((1000 / Math.max(1, avgDt)).toFixed(1)));
      const minFps =
        windowFpsRef.current.length > 0
          ? Number(Math.min(...windowFpsRef.current).toFixed(1))
          : avgFps;
      const sorted = [...deltas].sort((a, b) => a - b);
      const p95FrameMs =
        sorted.length > 0
          ? Number(sorted[Math.min(sorted.length - 1, Math.floor(sorted.length * 0.95))].toFixed(1))
          : 16.7;
      const maxFrameMs = sorted.length > 0 ? Number(sorted[sorted.length - 1].toFixed(1)) : 16.7;
      const lts = longTasksRef.current;
      const maxLongTaskMs = lts.length > 0 ? Number(Math.max(...lts).toFixed(1)) : 0;
      const perfMem = (performance as unknown as { memory?: { usedJSHeapSize: number } }).memory;
      const heapMb = perfMem ? Number((perfMem.usedJSHeapSize / (1024 * 1024)).toFixed(1)) : null;

      setSnap({
        avgFps,
        minFps,
        p95FrameMs,
        maxFrameMs,
        longTaskCount: lts.length,
        maxLongTaskMs,
        remoteSyncOps: remoteOpsRef.current,
        heapMb,
        elapsedSec: Number(((performance.now() - startTimeRef.current) / 1000).toFixed(1)),
      });
    }, 450);

    return () => {
      cancelAnimationFrame(rafId);
      window.clearInterval(timer);
      po?.disconnect();
    };
  }, [docId, resetTick]);

  return (
    <div
      id="perf-telemetry-hud"
      data-doc-type={docType}
      style={{
        position: 'fixed',
        right: 14,
        bottom: 14,
        zIndex: 99999,
        background: 'rgba(15, 23, 42, 0.92)',
        color: '#E2E8F0',
        border: '1px solid rgba(56, 189, 248, 0.45)',
        borderRadius: 10,
        padding: '10px 12px',
        fontFamily: 'ui-monospace, Consolas, monospace',
        fontSize: 12,
        lineHeight: 1.5,
        minWidth: 270,
        boxShadow: '0 10px 28px rgba(0,0,0,0.32)',
        backdropFilter: 'blur(6px)',
      }}
    >
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 4 }}>
        <strong style={{ color: '#38BDF8' }}>实时性能探针 ({docType.toUpperCase()})</strong>
        <button
          type="button"
          id="perf-hud-reset"
          onClick={() => setResetTick((t) => t + 1)}
          style={{
            background: '#1E293B',
            color: '#93C5FD',
            border: '1px solid #334155',
            borderRadius: 4,
            padding: '1px 6px',
            fontSize: 11,
            cursor: 'pointer',
          }}
        >
          重置采样
        </button>
      </div>
      <div style={{ color: '#94A3B8', fontSize: 11, marginBottom: 4, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', maxWidth: 260 }}>
        {docTitle} · {snap.elapsedSec}s
      </div>
      <div>
        FPS: <strong style={{ color: snap.avgFps >= 55 ? '#4ADE80' : snap.avgFps >= 40 ? '#FACC15' : '#F87171' }}>{snap.avgFps}</strong>
        {' '} (Min {snap.minFps}) | 在线: <strong style={{ color: '#38BDF8' }}>{onlineCount}人</strong>
      </div>
      <div>
        帧耗时 P95: <strong>{snap.p95FrameMs}ms</strong> | Max: <strong>{snap.maxFrameMs}ms</strong>
      </div>
      <div>
        长任务(&gt;50ms): <strong style={{ color: snap.longTaskCount === 0 ? '#4ADE80' : '#FACC15' }}>{snap.longTaskCount}次</strong>
        {snap.longTaskCount > 0 ? ` (Max ${snap.maxLongTaskMs}ms)` : ''}
      </div>
      <div>
        远端并发帧: <strong style={{ color: '#A78BFA' }}>{snap.remoteSyncOps}</strong>
        {snap.heapMb !== null ? ` | JS堆: ${snap.heapMb}MB` : ''}
      </div>
    </div>
  );
}
