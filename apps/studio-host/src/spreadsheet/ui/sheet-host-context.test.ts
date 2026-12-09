import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createSampleWorkbook } from '../engine/sample-workbooks';
import { createSheetHostContext, selectionInfo, type SheetHostContext } from './sheet-host-context';
import type { SheetChangeEvent, SheetHostOptions } from './sheet-host-types';

const OPTIONS: SheetHostOptions = {
  studioRoot: null,
  onInsertTableIntoDocument: () => undefined,
  onExitToDocuments: () => undefined,
  onOpenFilePicker: () => undefined,
};

function createContext(): SheetHostContext {
  return createSheetHostContext(OPTIONS, {} as HTMLElement);
}

describe('sheet host context', () => {
  beforeEach(() => {
    // The context only reads `document.getElementById` when no studio root is passed.
    vi.stubGlobal('document', { getElementById: () => null });
  });
  afterEach(() => {
    vi.unstubAllGlobals();
  });

  it('tracks dirtiness: edits dirty the workbook, markSaved cleans it', () => {
    const ctx = createContext();
    expect(ctx.isDirty()).toBe(false);
    ctx.commitHistory();
    expect(ctx.isDirty()).toBe(true);
    ctx.markSaved();
    expect(ctx.isDirty()).toBe(false);
    ctx.touch();
    expect(ctx.isDirty()).toBe(true);
  });

  it('commitHistory pushes an undo point; touch does not', () => {
    const ctx = createContext();
    ctx.touch();
    expect(ctx.history.canUndo()).toBe(false);
    ctx.commitHistory();
    expect(ctx.history.canUndo()).toBe(true);
  });

  it('notifies listeners, supports unsubscribe and survives a throwing listener', () => {
    const ctx = createContext();
    const seen: SheetChangeEvent[] = [];
    ctx.addListener(() => {
      throw new Error('observer bug');
    });
    const off = ctx.addListener((event) => seen.push(event));
    ctx.commitHistory();
    ctx.emitChange('edit');
    expect(seen).toEqual([{ kind: 'edit', dirty: true }]);
    ctx.markSaved();
    expect(seen[1]).toEqual({ kind: 'save', dirty: false });
    off();
    ctx.emitChange('selection');
    expect(seen).toHaveLength(2);
  });

  it('loadWorkbook replaces the workbook as a clean document and resets the selection', () => {
    const ctx = createContext();
    ctx.state.active = { row: 4, col: 3 };
    ctx.state.anchor = { row: 6, col: 5 };
    ctx.state.selectedChartId = 'chart-1';
    ctx.commitHistory();
    const next = createSampleWorkbook('blank', 'en');
    ctx.loadWorkbook(next);
    expect(ctx.state.workbook).toBe(next);
    expect(ctx.isDirty()).toBe(false);
    expect(ctx.history.canUndo()).toBe(false);
    expect(ctx.state.active).toEqual({ row: 0, col: 0 });
    expect(ctx.state.anchor).toEqual({ row: 0, col: 0 });
    expect(ctx.state.selectedChartId).toBeNull();
    expect(ctx.state.pendingChange).toBe('load');
  });

  it('loadWorkbook closes a find bar that still shows the previous workbook', () => {
    const ctx = createContext();
    const close = vi.fn();
    ctx.parts = { find: { close } as never };
    ctx.loadWorkbook(createSampleWorkbook('blank', 'en'));
    expect(close).toHaveBeenCalledTimes(1);
  });

  it('selectionInfo reports a normalized range and the cursor cell', () => {
    const ctx = createContext();
    ctx.state.active = { row: 5, col: 4 };
    ctx.state.anchor = { row: 2, col: 1 };
    expect(selectionInfo(ctx)).toEqual({
      sheetIndex: 0,
      range: { startRow: 2, startCol: 1, endRow: 5, endCol: 4 },
      active: { row: 5, col: 4 },
    });
  });

  it('selectionInfo follows a replaced workbook (undo/redo rebinding)', () => {
    const ctx = createContext();
    const replaced = createSampleWorkbook('budget', 'en');
    replaced.activeSheetIndex = Math.min(1, replaced.sheets.length - 1);
    ctx.state.workbook = replaced;
    expect(selectionInfo(ctx).sheetIndex).toBe(replaced.activeSheetIndex);
    expect(ctx.sheet()).toBe(replaced.sheets[replaced.activeSheetIndex]);
  });
});
