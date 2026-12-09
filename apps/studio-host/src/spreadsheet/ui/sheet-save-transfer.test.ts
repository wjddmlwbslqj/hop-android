import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createSheetHostContext } from './sheet-host-context';
import type { SheetHostOptions } from './sheet-host-types';
import { reportFailure } from './sheet-transfer';

const OPTIONS: SheetHostOptions = {
  studioRoot: null,
  onInsertTableIntoDocument: () => undefined,
  onExitToDocuments: () => undefined,
  onOpenFilePicker: () => undefined,
};

describe('markSaved(version)', () => {
  beforeEach(() => vi.stubGlobal('document', { getElementById: () => null }));
  afterEach(() => vi.unstubAllGlobals());

  it('an edit made while the save was pending keeps the workbook dirty', () => {
    const ctx = createSheetHostContext(OPTIONS, {} as HTMLElement);
    ctx.commitHistory();
    const snapshot = ctx.state.version;
    ctx.commitHistory(); // typed during the save dialog / write
    ctx.markSaved(snapshot);
    expect(ctx.isDirty()).toBe(true);
    ctx.markSaved();
    expect(ctx.isDirty()).toBe(false);
  });
});

describe('reportFailure', () => {
  it('shows exactly one toast per failed hand-over', () => {
    const toast = vi.fn();
    expect(reportFailure({ toast }, { ok: false, reason: 'rejected' }, 'doc')).toBe(false);
    // the receiver already explained (no open document, empty chart ...)
    expect(toast).not.toHaveBeenCalled();
    reportFailure({ toast }, { ok: false, reason: 'no-receiver' }, 'doc');
    reportFailure({ toast }, { ok: false, reason: 'receiver-error' }, 'slide');
    expect(toast).toHaveBeenCalledTimes(2);
    expect(reportFailure({ toast }, { ok: true }, 'slide')).toBe(true);
    expect(toast).toHaveBeenCalledTimes(2);
  });
});
