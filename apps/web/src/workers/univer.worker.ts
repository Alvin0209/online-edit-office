import { createUniver, LocaleType, mergeLocales } from '@univerjs/presets';
import { UniverSheetsCoreWorkerPreset } from '@univerjs/preset-sheets-core/worker';
import UniverPresetSheetsCoreZhCN from '@univerjs/preset-sheets-core/locales/zh-CN';
import { UniverSheetsFilterWorkerPreset } from '@univerjs/preset-sheets-filter/worker';
import UniverPresetSheetsFilterZhCN from '@univerjs/preset-sheets-filter/locales/zh-CN';

/**
 * Dedicated Web Worker running Univer's Formula & Filter engines off the UI main thread,
 * keeping cell input, drag-fill, and 60FPS scrolling completely non-blocking.
 */
self.addEventListener('error', (event) => {
  try {
    self.postMessage({
      type: 'ONLINE_OFFICE_WORKER_ERROR',
      message: event.message || '公式计算引擎出现未捕获异常',
    });
  } catch {
    // ignore postMessage failure during teardown
  }
});

self.addEventListener('unhandledrejection', (event) => {
  try {
    const reason = event.reason;
    const msg =
      reason instanceof Error
        ? reason.message
        : typeof reason === 'string'
          ? reason
          : '公式计算异步任务异常';
    self.postMessage({
      type: 'ONLINE_OFFICE_WORKER_ERROR',
      message: msg,
    });
  } catch {
    // ignore
  }
});

createUniver({
  locale: LocaleType.ZH_CN,
  locales: {
    [LocaleType.ZH_CN]: mergeLocales(UniverPresetSheetsCoreZhCN, UniverPresetSheetsFilterZhCN),
  },
  presets: [UniverSheetsCoreWorkerPreset(), UniverSheetsFilterWorkerPreset()],
});
