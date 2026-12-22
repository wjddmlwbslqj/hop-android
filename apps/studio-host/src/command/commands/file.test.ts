import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { hydrateDesktopPlatform, resetDesktopPlatformOverride } from '@/core/platform';
import { fileCommands } from './file';

const upstreamOpen = vi.hoisted(() => vi.fn());
const upstreamOpenRecent = vi.hoisted(() => vi.fn());
const upstreamSave = vi.hoisted(() => vi.fn());
const upstreamSaveAs = vi.hoisted(() => vi.fn());
const upstreamSaveAsCanExecute = vi.hoisted(() => vi.fn(() => true));
const openPrintDialog = vi.hoisted(() => vi.fn());
const openRecentDocumentsDialog = vi.hoisted(() => vi.fn());

vi.mock('@/upstream/commands', () => ({
  fileCommands: [
    { id: 'file:open', label: 'Open', execute: upstreamOpen },
    { id: 'file:open-recent', label: 'Open recent', execute: upstreamOpenRecent },
    { id: 'file:clear-recent', label: 'Clear recent', execute: vi.fn() },
    { id: 'file:save', label: 'Save', execute: upstreamSave },
    {
      id: 'file:save-as',
      label: 'Save as',
      shortcutLabel: 'Ctrl+Shift+S',
      canExecute: upstreamSaveAsCanExecute,
      execute: upstreamSaveAs,
    },
    { id: 'file:print', label: 'Print', execute: vi.fn() },
    { id: 'file:save-as-hwp', label: 'Save as HWP', execute: vi.fn() },
    { id: 'file:save-as-hwpx', label: 'Save as HWPX', execute: vi.fn() },
    { id: 'file:print-to-pdf', label: 'Print to PDF', execute: vi.fn() },
    { id: 'file:export-html', label: 'Export HTML', execute: vi.fn() },
    { id: 'file:export-doc', label: 'Export Word', execute: vi.fn() },
  ],
}));

vi.mock('@/ui/print-dialog', () => ({
  openPrintDialog,
}));

vi.mock('@/ui/recent-documents-dialog', () => ({
  openRecentDocumentsDialog,
}));

describe('file command desktop overrides', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    resetDesktopPlatformOverride();
    openPrintDialog.mockReset();
    openRecentDocumentsDialog.mockReset();
    (globalThis as { alert?: unknown }).alert = vi.fn();
    (globalThis as { window?: unknown }).window = { location: { href: 'http://localhost/' }, open: vi.fn() };
    (globalThis as { document?: unknown }).document = {
      getElementById: vi.fn(() => ({ textContent: 'ready' })),
    };
  });

  afterEach(() => {
    resetDesktopPlatformOverride();
  });

  it('falls back to upstream open when no desktop bridge is available', async () => {
    await command('file:open').execute(services({ wasm: {} }) as never);

    expect(upstreamOpen).toHaveBeenCalled();
  });

  it('falls back to upstream save when no desktop bridge is available', async () => {
    await command('file:save').execute(services({ wasm: {} }) as never);

    expect(upstreamSave).toHaveBeenCalled();
  });

  it('preserves upstream recent and save-as behavior outside the desktop bridge', async () => {
    await command('file:open-recent').execute(services({ wasm: {} }) as never);
    await command('file:save-as').execute(services({ wasm: {} }) as never);

    expect(upstreamOpenRecent).toHaveBeenCalled();
    expect(upstreamSaveAs).toHaveBeenCalled();
  });

  it('preserves upstream command metadata when replacing desktop behavior', () => {
    const saveAs = command('file:save-as');

    expect(saveAs).toMatchObject({
      label: 'Save as',
      shortcutLabel: 'Ctrl+Shift+S',
      canExecute: upstreamSaveAsCanExecute,
    });
  });

  it('reports desktop open failures instead of leaking an unhandled rejection', async () => {
    const eventBus = { emit: vi.fn() };
    const wasm = desktopBridge({
      openDocumentFromDialog: vi.fn().mockRejectedValue(new Error('open failed')),
    });

    await command('file:open').execute(services({ wasm, eventBus }) as never);

    expect(eventBus.emit).toHaveBeenCalledWith('desktop-status', '파일 열기 실패: open failed');
    expect(globalThis.alert).toHaveBeenCalledWith('파일 열기에 실패했습니다:\nopen failed');
  });

  it('emits saved events and status when desktop save succeeds', async () => {
    const result = {
      docId: 'doc-1',
      sourcePath: '/tmp/doc.hwp',
      format: 'hwp',
      revision: 2,
      dirty: false,
      warnings: [],
    };
    const eventBus = { emit: vi.fn() };
    const wasm = desktopBridge({
      saveDocumentFromCommand: vi.fn().mockResolvedValue(result),
    });

    await command('file:save').execute(services({ wasm, eventBus }) as never);

    expect(eventBus.emit).toHaveBeenCalledWith('desktop-status', '저장 중...');
    expect(eventBus.emit).toHaveBeenCalledWith('desktop-document-saved', result);
    expect(eventBus.emit).toHaveBeenCalledWith('desktop-status', '저장 완료');
  });

  it('reports desktop save failures through status and alert', async () => {
    const eventBus = { emit: vi.fn() };
    const wasm = desktopBridge({
      saveDocumentFromCommand: vi.fn().mockRejectedValue(new Error('disk full')),
    });

    await command('file:save').execute(services({ wasm, eventBus }) as never);

    expect(eventBus.emit).toHaveBeenCalledWith('desktop-status', '저장 실패: disk full');
    expect(globalThis.alert).toHaveBeenCalledWith('저장에 실패했습니다:\ndisk full');
  });

  it('routes save-as through the dedicated desktop operation', async () => {
    const result = {
      docId: 'doc-1',
      sourcePath: '/tmp/copy.hwp',
      format: 'hwp',
      revision: 3,
      dirty: false,
      warnings: [],
    };
    const eventBus = { emit: vi.fn() };
    const saveDocumentFromCommand = vi.fn();
    const saveDocumentAsFromCommand = vi.fn().mockResolvedValue(result);
    const wasm = desktopBridge({ saveDocumentFromCommand, saveDocumentAsFromCommand });

    await command('file:save-as').execute(services({ wasm, eventBus }) as never);

    expect(saveDocumentFromCommand).not.toHaveBeenCalled();
    expect(saveDocumentAsFromCommand).toHaveBeenCalledOnce();
    expect(eventBus.emit).toHaveBeenCalledWith('desktop-document-saved', result);
    expect(eventBus.emit).toHaveBeenCalledWith('desktop-status', '저장 완료');
  });

  it('uses desktop print integration when available', async () => {
    const wasm = desktopBridge({
      printCurrentWebview: vi.fn().mockResolvedValue(undefined),
    });
    openPrintDialog.mockResolvedValue(undefined);

    await command('file:print').execute(services({ wasm }) as never);

    expect(openPrintDialog).toHaveBeenCalledWith(
      wasm,
      expect.objectContaining({ print: expect.any(Function) }),
    );
  });

  it('keeps PDF export desktop-only', async () => {
    await command('file:export-pdf').execute(services({ wasm: {} }) as never);

    expect(globalThis.alert).toHaveBeenCalledWith('PDF 내보내기는 HOP 데스크톱 앱에서 지원합니다.');
  });

  it('reports desktop PDF export failures', async () => {
    const eventBus = { emit: vi.fn() };
    const wasm = desktopBridge({
      exportPdfFromCommand: vi.fn().mockRejectedValue(new Error('render failed')),
    });

    await command('file:export-pdf').execute(services({ wasm, eventBus }) as never);

    expect(eventBus.emit).toHaveBeenCalledWith('desktop-status', 'PDF 내보내기 실패: render failed');
    expect(globalThis.alert).toHaveBeenCalledWith('PDF 내보내기에 실패했습니다:\nrender failed');
  });

  it('does not expose a PDF export shortcut label', () => {
    expect(command('file:export-pdf').shortcutLabel).toBeUndefined();
  });

  it('does not auto-adopt browser-only save and PDF commands while providing HOP format conversions', () => {
    for (const id of [
      'file:print-to-pdf',
      'file:export-html',
      'file:export-doc',
    ]) expect(fileCommands.map((command) => command.id)).not.toContain(id);
    expect(command('file:save-as-hwp').label).toBe('HWP로 저장...');
    expect(command('file:save-as-hwpx').label).toBe('HWPX로 저장...');
    expect(command('file:save-as-docx').label).toBe('DOCX로 저장...');
    expect(command('file:new-docx').label).toBe('새 DOCX 문서');
  });

  it('opens a selected recent document through the desktop bridge', async () => {
    const loaded = { docInfo: { pageCount: 1 }, message: 'loaded' };
    const recent = { path: '/tmp/recent.hwp', fileName: 'recent.hwp' };
    const eventBus = { emit: vi.fn() };
    const wasm = {
      openDocumentByPath: vi.fn().mockResolvedValue(loaded),
      listRecentDocuments: vi.fn().mockResolvedValue([recent]),
      clearRecentDocuments: vi.fn(),
    };
    openRecentDocumentsDialog.mockResolvedValue(recent);

    await command('file:open-recent').execute(services({ wasm, eventBus }) as never);

    expect(openRecentDocumentsDialog).toHaveBeenCalledWith(
      [recent],
      expect.objectContaining({ clearRecentDocuments: expect.any(Function) }),
    );
    expect(wasm.openDocumentByPath).toHaveBeenCalledWith('/tmp/recent.hwp');
    expect(eventBus.emit).toHaveBeenCalledWith('desktop-document-loaded', loaded);
  });

  it('reports an empty recent document list without opening the dialog', async () => {
    const eventBus = { emit: vi.fn() };
    const wasm = {
      openDocumentByPath: vi.fn(),
      listRecentDocuments: vi.fn().mockResolvedValue([]),
      clearRecentDocuments: vi.fn(),
    };

    await command('file:open-recent').execute(services({ wasm, eventBus }) as never);

    expect(openRecentDocumentsDialog).not.toHaveBeenCalled();
    expect(wasm.openDocumentByPath).not.toHaveBeenCalled();
    expect(eventBus.emit).toHaveBeenCalledWith('desktop-status', '최근 문서가 없습니다');
  });

  it('clears the native recent-document store on desktop', async () => {
    const eventBus = { emit: vi.fn() };
    const wasm = {
      openDocumentByPath: vi.fn(),
      listRecentDocuments: vi.fn(),
      clearRecentDocuments: vi.fn().mockResolvedValue(undefined),
    };

    await command('file:clear-recent').execute(services({ wasm, eventBus }) as never);

    expect(wasm.clearRecentDocuments).toHaveBeenCalledOnce();
    expect(eventBus.emit).toHaveBeenCalledWith('desktop-status', '최근 문서를 지웠습니다');
  });

  it('emits before-document-replace before opening from desktop dialog', async () => {
    const loaded = { docInfo: { pageCount: 1 }, message: 'loaded' };
    const eventBus = { emit: vi.fn() };
    const openDocumentFromDialog = vi.fn().mockResolvedValue(loaded);
    const wasm = desktopBridge({ openDocumentFromDialog });

    await command('file:open').execute(services({ wasm, eventBus }) as never);

    expect(eventBus.emit).toHaveBeenCalledWith('before-document-replace');
    expect(eventBus.emit.mock.invocationCallOrder[0]).toBeLessThan(
      openDocumentFromDialog.mock.invocationCallOrder[0],
    );
    expect(eventBus.emit).toHaveBeenCalledWith('desktop-document-loaded', loaded);
  });

  it('emits create-new-tab for file:new-window on android without creating a desktop window', async () => {
    await hydrateDesktopPlatform(async () => 'android');
    const eventBus = { emit: vi.fn() };
    const createNewWindow = vi.fn();
    const wasm = desktopBridge({ createNewWindow });

    await command('file:new-window').execute(services({ wasm, eventBus }) as never);

    expect(eventBus.emit).toHaveBeenCalledWith('create-new-tab');
    expect(createNewWindow).not.toHaveBeenCalled();
    expect((globalThis.window as unknown as { open: ReturnType<typeof vi.fn> }).open).not.toHaveBeenCalled();
  });

  it('calls desktop.createNewWindow for file:new-window on non-android platforms', async () => {
    await hydrateDesktopPlatform(async () => 'linux');
    const eventBus = { emit: vi.fn() };
    const createNewWindow = vi.fn().mockResolvedValue('win-2');
    const wasm = desktopBridge({ createNewWindow });

    await command('file:new-window').execute(services({ wasm, eventBus }) as never);

    expect(createNewWindow).toHaveBeenCalledOnce();
    expect(eventBus.emit).not.toHaveBeenCalledWith('create-new-tab');
  });

  it('routes file:export-pdf on android through openPrintDialog and desktop.printCurrentWebview', async () => {
    await hydrateDesktopPlatform(async () => 'android');
    const eventBus = { emit: vi.fn() };
    const printCurrentWebview = vi.fn().mockResolvedValue(undefined);
    const exportPdfFromCommand = vi.fn();
    const wasm = desktopBridge({ printCurrentWebview, exportPdfFromCommand });
    openPrintDialog.mockImplementation(async (_wasm, options: { print?: () => Promise<void> }) => {
      await options.print?.();
    });

    await command('file:export-pdf').execute(services({ wasm, eventBus }) as never);

    expect(openPrintDialog).toHaveBeenCalledWith(
      wasm,
      expect.objectContaining({
        onStatus: expect.any(Function),
        print: expect.any(Function),
      }),
    );
    expect(printCurrentWebview).toHaveBeenCalledOnce();
    expect(exportPdfFromCommand).not.toHaveBeenCalled();
  });

  it('sets .hwp,.hwpx,.docx,.doc,.md,.txt,.xlsx,.xls,.csv,.tsv,.pptx,.ppt accept and clicks #file-input for browser file:open', async () => {
    const click = vi.fn();
    const input = { accept: '.hwp,.hwpx', click };
    (globalThis as { document?: unknown }).document = {
      getElementById: vi.fn((id: string) => (id === 'file-input' ? input : { textContent: 'ready' })),
    };

    await command('file:open').execute(services({ wasm: {} }) as never);

    expect(input.accept).toBe('.hwp,.hwpx,.docx,.doc,.md,.txt,.xlsx,.xls,.csv,.tsv,.pptx,.ppt');
    expect(click).toHaveBeenCalledOnce();
    expect(upstreamOpen).not.toHaveBeenCalled();
  });

  it('emits create-new-docx-document on file:new-docx', async () => {
    const eventBus = { emit: vi.fn() };
    await command('file:new-docx').execute(services({ wasm: {}, eventBus }) as never);
    expect(eventBus.emit).toHaveBeenCalledWith('create-new-docx-document');
  });

  it('routes file:save-as-docx, file:save-as-hwp, and file:save-as-hwpx through desktop bridge format conversion', async () => {
    const eventBus = { emit: vi.fn() };
    const savedDocx = { docId: 'd1', sourcePath: '/tmp/a.docx', format: 'docx', revision: 2, dirty: false, warnings: [] };
    const savedHwp = { docId: 'd1', sourcePath: '/tmp/a.hwp', format: 'hwp', revision: 3, dirty: false, warnings: [] };
    const savedHwpx = { docId: 'd1', sourcePath: '/tmp/a.hwpx', format: 'hwpx', revision: 4, dirty: false, warnings: [] };
    const saveDocumentAsFormatFromCommand = vi.fn()
      .mockResolvedValueOnce(savedDocx)
      .mockResolvedValueOnce(savedHwp)
      .mockResolvedValueOnce(savedHwpx);
    const wasm = desktopBridge({ saveDocumentAsFormatFromCommand });

    await command('file:save-as-docx').execute(services({ wasm, eventBus }) as never);
    expect(saveDocumentAsFormatFromCommand).toHaveBeenNthCalledWith(1, 'docx');
    expect(eventBus.emit).toHaveBeenCalledWith('desktop-document-saved', savedDocx);
    expect(eventBus.emit).toHaveBeenCalledWith('desktop-status', '저장 완료');

    await command('file:save-as-hwp').execute(services({ wasm, eventBus }) as never);
    expect(saveDocumentAsFormatFromCommand).toHaveBeenNthCalledWith(2, 'hwp');
    expect(eventBus.emit).toHaveBeenCalledWith('desktop-document-saved', savedHwp);

    await command('file:save-as-hwpx').execute(services({ wasm, eventBus }) as never);
    expect(saveDocumentAsFormatFromCommand).toHaveBeenNthCalledWith(3, 'hwpx');
    expect(eventBus.emit).toHaveBeenCalledWith('desktop-document-saved', savedHwpx);
  });

  it('exports HWPX bytes in browser mode for file:save-as-hwpx', async () => {
    const click = vi.fn();
    const link = { href: '', download: '', click };
    vi.stubGlobal('document', { createElement: vi.fn(() => link) });
    vi.stubGlobal('URL', { createObjectURL: vi.fn(() => 'blob:hwpx'), revokeObjectURL: vi.fn() });
    vi.stubGlobal('window', { setTimeout: vi.fn() });
    const eventBus = { emit: vi.fn() };
    const exportHwpxBytes = vi.fn(() => new Uint8Array([0x50, 0x4b, 0x03, 0x04]));

    await command('file:save-as-hwpx').execute(
      services({ wasm: { fileName: 'report.hwp', exportHwpxBytes }, eventBus }) as never,
    );

    expect(exportHwpxBytes).toHaveBeenCalledOnce();
    expect(link.download).toBe('report.hwpx');
    expect(click).toHaveBeenCalledOnce();
    expect(eventBus.emit).toHaveBeenCalledWith('desktop-status', '저장 완료');
  });
});

function command(id: string) {
  const found = fileCommands.find((item) => item.id === id);
  if (!found) throw new Error(`missing command ${id}`);
  return found;
}

function services({
  wasm,
  eventBus = { emit: vi.fn() },
}: {
  wasm: unknown;
  eventBus?: { emit: ReturnType<typeof vi.fn> };
}) {
  return { wasm, eventBus };
}

function desktopBridge(overrides: Record<string, unknown>) {
  return {
    openDocumentFromDialog: vi.fn(),
    createNewWindow: vi.fn(),
    saveDocumentFromCommand: vi.fn(),
    saveDocumentAsFromCommand: vi.fn(),
    exportPdfFromCommand: vi.fn(),
    printCurrentWebview: vi.fn(),
    ...overrides,
  };
}
