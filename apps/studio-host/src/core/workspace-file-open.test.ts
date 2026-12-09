import { describe, expect, it, vi } from 'vitest';
import { classifyOpenFailure, openWorkspaceFile, type WorkspaceOpenDeps } from './workspace-file-open';

function deps(confirm: boolean) {
  return {
    confirmDiscard: vi.fn(async () => confirm),
    notifyFailure: vi.fn(),
    translate: (key: string, params: Record<string, string>) => `${key}|${params.name}`,
    logError: vi.fn(),
  } satisfies WorkspaceOpenDeps;
}

describe('openWorkspaceFile (jr-01, jr-04)', () => {
  const bytes = new Uint8Array([80, 75, 3, 4]);

  it('asks before replacing a dirty workspace and keeps it when cancelled', async () => {
    const target = { isDirty: () => true, openFileBytes: vi.fn(async () => {}) };
    const d = deps(false);
    expect(await openWorkspaceFile(target, bytes, 'a.xlsx', d)).toBe('cancelled');
    expect(d.confirmDiscard).toHaveBeenCalledTimes(1);
    expect(target.openFileBytes).not.toHaveBeenCalled();
  });

  it('opens after the user agrees to discard, and does not ask for a clean workspace', async () => {
    const dirty = { isDirty: () => true, openFileBytes: vi.fn(async () => {}) };
    expect(await openWorkspaceFile(dirty, bytes, 'a.pptx', deps(true))).toBe('opened');
    expect(dirty.openFileBytes).toHaveBeenCalledWith(bytes, 'a.pptx');
    const clean = { isDirty: () => false, openFileBytes: vi.fn(async () => {}) };
    const d = deps(false);
    expect(await openWorkspaceFile(clean, bytes, 'b.pptx', d)).toBe('opened');
    expect(d.confirmDiscard).not.toHaveBeenCalled();
  });

  it('reports failures with a localized key and never the raw exception text', async () => {
    const target = {
      isDirty: () => false,
      openFileBytes: vi.fn(async () => { throw new Error('Invalid ZIP archive: end of central directory not found'); }),
    };
    const d = deps(true);
    expect(await openWorkspaceFile(target, bytes, 'trunc.xlsx', d)).toBe('failed');
    expect(d.notifyFailure).toHaveBeenCalledWith('hop.shellJourneys.openFailed.corrupt|trunc.xlsx');
    expect(d.logError).toHaveBeenCalled();
  });

  it('reports a zero-byte file the reader rejects as empty (a zero-byte CSV still opens)', async () => {
    const reject = { isDirty: () => false, openFileBytes: vi.fn(async () => { throw new Error('Invalid ZIP archive'); }) };
    const d = deps(true);
    expect(await openWorkspaceFile(reject, new Uint8Array(), 'e.pptx', d)).toBe('failed');
    expect(d.notifyFailure).toHaveBeenCalledWith('hop.shellJourneys.openFailed.empty|e.pptx');
    const csv = { isDirty: () => false, openFileBytes: vi.fn(async () => {}) };
    expect(await openWorkspaceFile(csv, new Uint8Array(), 'e.csv', deps(true))).toBe('opened');
  });

  it('classifies known reader errors', () => {
    expect(classifyOpenFailure(new Error('Invalid XLSX: missing xl/workbook.xml'))).toBe('wrongType');
    expect(classifyOpenFailure(new Error('ppt/presentation.xml을 찾을 수 없는 PPTX 파일입니다.'))).toBe('wrongType');
    expect(classifyOpenFailure(new Error('boom'))).toBe('generic');
  });
});
