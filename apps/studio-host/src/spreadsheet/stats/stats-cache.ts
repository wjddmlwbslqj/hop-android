import type { RangeCoord } from '../engine/cell-ref';
import type { Workbook, Worksheet } from '../engine/workbook-model';
import { aggregateSelection, emptyAggregate, normalizedSelection, type SelectionAggregate } from './selection-aggregate';
import { buildSheetStatsIndex, type SheetStatsIndex } from './sheet-stats-index';
import { computeWorkbookStats, type WorkbookStats } from './workbook-stats';

/**
 * Revision-keyed stats for the live UI. `version` is `ctx.state.version`, which every mutation bumps
 * (`commitHistory` / `touch` / load / undo / redo), so moving the cursor re-uses the flat index of the
 * sheet and the workbook counters instead of rescanning every cell on each sync. Undo/redo/open replace
 * the workbook (new sheet objects), which also drops the entries.
 */
export interface SheetStatsCache {
  index(sheet: Worksheet, version: number): SheetStatsIndex;
  selection(workbook: Workbook, range: RangeCoord, sheetIndex: number, version: number): SelectionAggregate;
  workbook(workbook: Workbook, version: number): WorkbookStats;
}

interface IndexEntry {
  version: number;
  cells: Worksheet['cells'];
  index: SheetStatsIndex;
}

interface LastSelection {
  sheet: Worksheet;
  version: number;
  key: string;
  result: SelectionAggregate;
}

export function createStatsCache(): SheetStatsCache {
  const indexes = new WeakMap<Worksheet, IndexEntry>();
  let lastWorkbook: { workbook: Workbook; version: number; active: number; stats: WorkbookStats } | null = null;
  let lastSelection: LastSelection | null = null;

  const index = (sheet: Worksheet, version: number): SheetStatsIndex => {
    const hit = indexes.get(sheet);
    if (hit && hit.version === version && hit.cells === sheet.cells) return hit.index;
    const built = buildSheetStatsIndex(sheet);
    indexes.set(sheet, { version, cells: sheet.cells, index: built });
    return built;
  };

  return {
    index,
    selection(workbook, range, sheetIndex, version) {
      const sheet = workbook.sheets[sheetIndex];
      const norm = normalizedSelection(range);
      if (!sheet) return emptyAggregate(norm);
      const key = `${norm.startRow}:${norm.startCol}:${norm.endRow}:${norm.endCol}`;
      if (lastSelection && lastSelection.sheet === sheet && lastSelection.version === version && lastSelection.key === key) {
        return lastSelection.result;
      }
      const result = aggregateSelection(sheet, index(sheet, version), norm);
      lastSelection = { sheet, version, key, result };
      return result;
    },
    workbook(workbook, version) {
      // The active tab changes without a revision bump, and the counters name the active sheet.
      const active = workbook.activeSheetIndex;
      if (lastWorkbook && lastWorkbook.workbook === workbook && lastWorkbook.version === version && lastWorkbook.active === active) {
        return lastWorkbook.stats;
      }
      const stats = computeWorkbookStats(workbook);
      lastWorkbook = { workbook, version, active, stats };
      return stats;
    },
  };
}

const caches = new WeakMap<object, SheetStatsCache>();

/** One cache per host state object, so the status bar and the statistics popup share the same index. */
export function statsCacheFor(owner: object): SheetStatsCache {
  let cache = caches.get(owner);
  if (!cache) {
    cache = createStatsCache();
    caches.set(owner, cache);
  }
  return cache;
}
