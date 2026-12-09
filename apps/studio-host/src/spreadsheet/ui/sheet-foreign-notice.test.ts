import { beforeEach, describe, expect, it, vi } from 'vitest';
import { createWorkbook, createEmptySheet, type Workbook } from '../engine/workbook-model';

const showConfirm = vi.fn<(title: string, message: string) => Promise<boolean>>();
const showToast = vi.fn<(options: { message: string; durationMs?: number; confirmLabel?: string }) => void>();
vi.mock('@/upstream/ui', () => ({ showConfirm, showToast }));

const { createForeignNotices } = await import('./sheet-foreign-notice');

function foreign(dropped: Array<{ kind: string; count: number }>, title = 'report.xlsx'): Workbook {
  const wb = createWorkbook(title, [createEmptySheet('S')]);
  wb.source = { fileName: 'report.xlsx', dropped };
  return wb;
}

beforeEach(() => {
  showConfirm.mockReset();
  showToast.mockReset();
});

describe('foreign xlsx notices (sh-12 / xlsx-02)', () => {
  it('shows ONE sticky notice when the file loses content, none otherwise', () => {
    const notices = createForeignNotices();
    notices.afterOpen(foreign([{ kind: 'picture', count: 1 }, { kind: 'pivotTable', count: 2 }]));
    expect(showToast).toHaveBeenCalledTimes(1);
    expect(showToast.mock.calls[0][0].durationMs).toBe(0);
    expect(showToast.mock.calls[0][0].confirmLabel).toBeTruthy();
    notices.afterOpen(foreign([]));
    notices.afterOpen(createWorkbook('csv', [createEmptySheet('S')]));
    expect(showToast).toHaveBeenCalledTimes(1);
  });

  it('asks once, saves a copy, and reuses the answer for later saves of the same file', async () => {
    showConfirm.mockResolvedValue(true);
    const notices = createForeignNotices();
    const wb = foreign([{ kind: 'picture', count: 1 }]);
    const first = await notices.resolveSaveName(wb, 'report.xlsx');
    expect(first).not.toBe('report.xlsx');
    expect(first).toMatch(/^report .*\.xlsx$/);
    expect(await notices.resolveSaveName(wb, 'report.xlsx')).toBe(first);
    expect(showConfirm).toHaveBeenCalledTimes(1);
    expect(showConfirm.mock.calls[0][1]).toContain(first as string);
  });

  it('saves nothing when the user declines, and asks again next time', async () => {
    showConfirm.mockResolvedValueOnce(false).mockResolvedValueOnce(true);
    const notices = createForeignNotices();
    const wb = foreign([{ kind: 'table', count: 1 }]);
    expect(await notices.resolveSaveName(wb, 'report.xlsx')).toBeNull();
    expect(await notices.resolveSaveName(wb, 'report.xlsx')).not.toBeNull();
    expect(showConfirm).toHaveBeenCalledTimes(2);
  });

  it('never asks for a lossless file or a workbook that was renamed or never opened from a file', async () => {
    const notices = createForeignNotices();
    expect(await notices.resolveSaveName(foreign([]), 'report.xlsx')).toBe('report.xlsx');
    expect(await notices.resolveSaveName(foreign([{ kind: 'picture', count: 1 }], 'other.xlsx'), 'other.xlsx')).toBe('other.xlsx');
    expect(await notices.resolveSaveName(createWorkbook('new.xlsx', [createEmptySheet('S')]), 'new.xlsx')).toBe('new.xlsx');
    expect(showConfirm).not.toHaveBeenCalled();
  });

  it('forgets the answer when another file is opened', async () => {
    showConfirm.mockResolvedValue(true);
    const notices = createForeignNotices();
    const wb = foreign([{ kind: 'picture', count: 1 }]);
    await notices.resolveSaveName(wb, 'report.xlsx');
    notices.reset();
    await notices.resolveSaveName(wb, 'report.xlsx');
    expect(showConfirm).toHaveBeenCalledTimes(2);
  });

  it('reports what the writer changed, and nothing when it changed nothing', () => {
    const notices = createForeignNotices();
    expect(notices.afterWrite({ truncatedTexts: 0, invalidFormulas: 0, valueOnlyFormulas: 0, circularReferences: 0 })).toBe(false);
    expect(showToast).not.toHaveBeenCalled();
    expect(notices.afterWrite({ truncatedTexts: 1, invalidFormulas: 0, valueOnlyFormulas: 0, circularReferences: 0 })).toBe(true);
    expect(showToast).toHaveBeenCalledTimes(1);
  });
});
