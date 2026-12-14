import { createUniver, LocaleType, mergeLocales } from '@univerjs/presets';
import { UniverSheetsCoreWorkerPreset } from '@univerjs/preset-sheets-core/worker';
import UniverPresetSheetsCoreZhCN from '@univerjs/preset-sheets-core/locales/zh-CN';

/**
 * Dedicated Web Worker running Univer's Formula Engine off the UI main thread,
 * keeping cell input, drag-fill, and 60FPS scrolling completely non-blocking.
 */
createUniver({
  locale: LocaleType.ZH_CN,
  locales: {
    [LocaleType.ZH_CN]: mergeLocales(UniverPresetSheetsCoreZhCN),
  },
  presets: [UniverSheetsCoreWorkerPreset()],
});
