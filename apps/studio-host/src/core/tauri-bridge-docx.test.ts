import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { hydrateDesktopPlatform, resetDesktopPlatformOverride } from './platform';
import { TauriBridge } from './tauri-bridge';

const invokeMock = vi.hoisted(() => vi.fn());
const saveMock = vi.hoisted(() => vi.fn());
const fsOpenMock = vi.hoisted(() => vi.fn());
const readFileMock = vi.hoisted(() => vi.fn());
const writeFileMock = vi.hoisted(() => vi.fn());
const statMock = vi.hoisted(() => vi.fn());
const removeMock = vi.hoisted(() => vi.fn());
const docx = vi.hoisted(() => ({
  convertDocxToHwpx: vi.fn(),
  convertHwpxToDocx: vi.fn(),
}));

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
// Test DOCX marker: ZIP signature followed by 'D'. Converted HWPX starts with 'PK' only.
const DOCX_BYTES = new Uint8Array([0x50, 0x4b, 0x44, 0x01]);
const HWPX_BYTES = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0x05]);

vi.mock('@/upstream/ui', () => ({ showHwpPasswordDialog: vi.fn() }));
vi.mock('@tauri-apps/api/window', () => ({
  getCurrentWindow: () => ({ setTitle: vi.fn().mockResolvedValue(undefined) }),
}));
vi.mock('@tauri-apps/api/core', () => ({ invoke: invokeMock }));
vi.mock('@tauri-apps/plugin-dialog', () => ({ open: vi.fn(), save: saveMock, message: vi.fn() }));
vi.mock('@tauri-apps/plugin-fs', () => ({
  open: fsOpenMock,
  readFile: readFileMock,
  writeFile: writeFileMock,
  stat: statMock,
  remove: removeMock,
}));
vi.mock('./docx', () => ({
  DOCX_MIME: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  isDocxFileName: (name: string) => /\.docx$/i.test(name.split(/[?#]/, 1)[0] ?? ''),
  isDocxBytes: (bytes: Uint8Array) => bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 0x44,
  convertDocxToHwpx: docx.convertDocxToHwpx,
  convertHwpxToDocx: docx.convertHwpxToDocx,
}));
vi.mock('@/core/wasm-bridge', () => ({
  WasmBridge: class {
    fileName = 'document.hwp';
    sourceFormat = 'hwp';
    requiresPasswordForSave = false;
    loadDocumentMock = vi.fn((_bytes: Uint8Array, _fileName: string) => ({ pageCount: 2, fontsUsed: [] }));
    exportHwpxMock = vi.fn(() => HWPX_BYTES);

    loadDocument(bytes: Uint8Array, fileName: string) {
      this.sourceFormat = bytes[0] === 0x50 ? 'hwpx' : 'hwp';
      this.fileName = fileName;
      return this.loadDocumentMock(bytes, fileName);
    }

    exportHwp() {
      return new Uint8Array([1, 2, 3]);
    }

    exportHwpx() {
      return this.exportHwpxMock();
    }

    getSourceFormat() {
      return this.sourceFormat;
    }
  },
}));

describe('TauriBridge DOCX pipeline', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    resetDesktopPlatformOverride();
    delete (globalThis as { window?: unknown }).window;
    (globalThis as { document?: { title: string } }).document = { title: '' };
    removeMock.mockResolvedValue(undefined);
    docx.convertDocxToHwpx.mockReturnValue({ bytes: HWPX_BYTES, warnings: ['DOCX_TRACKED_CHANGES'] });
    docx.convertHwpxToDocx.mockReturnValue({ bytes: DOCX_BYTES, warnings: ['DOCX_FIELD_FLATTENED'] });
  });

  afterEach(() => {
    resetDesktopPlatformOverride();
    delete (globalThis as { window?: unknown }).window;
  });

  it('converts a DOCX path before loading and tracks docx as the source format', async () => {
    const bridge = new TauriBridge();
    statMock.mockResolvedValue({ size: DOCX_BYTES.length, mtime: new Date('2026-12-01T00:00:00Z') });
    fsOpenMock.mockResolvedValue(readHandle(DOCX_BYTES));
    invokeMock.mockImplementation(async (command: string) => (
      command === 'open_document_tracking'
        ? nativeOpenResult({ fileName: 'report.docx', sourcePath: '/tmp/report.docx', format: 'docx' })
        : undefined
    ));

    const loaded = await bridge.openDocumentByPath('/tmp/report.docx');

    expect(docx.convertDocxToHwpx).toHaveBeenCalledWith(DOCX_BYTES);
    expect(wasmMock(bridge, 'loadDocumentMock')).toHaveBeenCalledWith(HWPX_BYTES, 'report.docx');
    expect(bridge.getSourceFormat()).toBe('docx');
    expect(bridge.getActiveDocumentMeta().format).toBe('docx');
    expect(loaded?.message).toContain('DOCX_TRACKED_CHANGES');
    expect(loaded?.sourceBytes).toEqual(DOCX_BYTES);
  });

  it('saves a DOCX document in place through the docx staging commands', async () => {
    const bridge = new TauriBridge();
    const handle = writeHandle();
    fsOpenMock.mockResolvedValue(handle);
    statMock.mockResolvedValue({ size: DOCX_BYTES.length });
    applyOpenResult(bridge, nativeOpenResult({ fileName: 'report.docx', sourcePath: '/tmp/report.docx', format: 'docx' }));
    invokeMock.mockImplementation(stagedSaveCommands('docx', '/tmp/report.docx'));

    const saved = await bridge.saveDocumentFromCommand();

    expect(saveMock).not.toHaveBeenCalled();
    expect(wasmMock(bridge, 'exportHwpxMock')).toHaveBeenCalled();
    expect(docx.convertHwpxToDocx).toHaveBeenCalledWith(HWPX_BYTES);
    expect(handle.write).toHaveBeenCalledWith(DOCX_BYTES);
    expect(invokedCommands()).toContain('commit_staged_docx_save');
    expect(invokedCommands()).not.toContain('prepare_staged_hwp_save');
    expect(saved).toMatchObject({ format: 'docx', sourcePath: '/tmp/report.docx' });
    expect(saved?.warnings).toEqual(['DOCX_FIELD_FLATTENED']);
    expect(removeMock).toHaveBeenCalledWith('/tmp/report.docx.hop-save.tmp');
  });

  it('offers Word first in Save As for DOCX documents and appends .docx', async () => {
    const bridge = new TauriBridge();
    fsOpenMock.mockResolvedValue(writeHandle());
    statMock.mockResolvedValue({ size: DOCX_BYTES.length });
    applyOpenResult(bridge, nativeOpenResult({ fileName: 'report.docx', sourcePath: '/tmp/report.docx', format: 'docx' }));
    saveMock.mockResolvedValue('/tmp/copy');
    invokeMock.mockImplementation(stagedSaveCommands('docx', '/tmp/copy.docx'));

    await bridge.saveDocumentAsFromCommand();

    expect(saveMock).toHaveBeenCalledWith({
      defaultPath: 'report.docx',
      filters: [
        { name: 'Word 문서', extensions: ['docx'] },
        { name: 'HWP 문서', extensions: ['hwp'] },
      ],
    });
    expect(invokeMock).toHaveBeenCalledWith('prepare_staged_docx_save', { targetPath: '/tmp/copy.docx' });
  });

  it('writes HWP when a DOCX document is saved under a .hwp name', async () => {
    const bridge = new TauriBridge();
    const handle = writeHandle();
    fsOpenMock.mockResolvedValue(handle);
    statMock.mockResolvedValue({ size: 3 });
    applyOpenResult(bridge, nativeOpenResult({ fileName: 'report.docx', sourcePath: '/tmp/report.docx', format: 'docx' }));
    saveMock.mockResolvedValue('/tmp/report.hwp');
    invokeMock.mockImplementation(stagedSaveCommands('hwp', '/tmp/report.hwp'));

    const saved = await bridge.saveDocumentAsFromCommand();

    expect(docx.convertHwpxToDocx).not.toHaveBeenCalled();
    expect(handle.write).toHaveBeenCalledWith(new Uint8Array([1, 2, 3]));
    expect(saved).toMatchObject({ format: 'hwp', warnings: [] });
    expect(bridge.getSourceFormat()).toBe('hwp');
  });

  it('reports converter failures without committing a DOCX save', async () => {
    const bridge = new TauriBridge();
    applyOpenResult(bridge, nativeOpenResult({ fileName: 'report.docx', sourcePath: '/tmp/report.docx', format: 'docx' }));
    docx.convertHwpxToDocx.mockImplementation(() => { throw new Error('DOCX_CONVERTER_STUB'); });
    invokeMock.mockImplementation(stagedSaveCommands('docx', '/tmp/report.docx'));

    await expect(bridge.saveDocumentFromCommand()).rejects.toThrow('DOCX_CONVERTER_STUB');
    expect(invokedCommands()).not.toContain('commit_staged_docx_save');
    expect(removeMock).toHaveBeenCalledWith('/tmp/report.docx.hop-save.tmp');
  });

  it('saves Android content:// DOCX documents as DOCX bytes and uses the DOCX MIME in Save As', async () => {
    await hydrateDesktopPlatform(async () => 'android');
    (globalThis as { window?: unknown }).window = {
      __HOP_ANDROID__: { getDisplayName: vi.fn(() => '보고서.docx') },
    };
    readFileMock.mockResolvedValueOnce(DOCX_BYTES);
    invokeMock.mockResolvedValue(undefined);
    const bridge = new TauriBridge();
    const uri = 'content://com.android.providers.downloads/document/7';

    await bridge.openDocumentByPath(uri);
    expect(bridge.getActiveDocumentMeta()).toMatchObject({ format: 'docx', fileName: '보고서.docx' });

    const saved = await bridge.saveDocumentFromCommand();
    expect(writeFileMock).toHaveBeenCalledWith(uri, DOCX_BYTES);
    expect(saved).toMatchObject({ format: 'docx', warnings: ['DOCX_FIELD_FLATTENED'] });

    saveMock.mockResolvedValueOnce(null);
    await bridge.saveDocumentAsFromCommand();
    expect(saveMock).toHaveBeenCalledWith({
      defaultPath: '보고서.docx',
      filters: [{ name: 'Word 문서', extensions: [DOCX_MIME] }],
    });
  });

  it('keeps .docx names derived from Android content URIs', async () => {
    await hydrateDesktopPlatform(async () => 'android');
    readFileMock.mockResolvedValueOnce(DOCX_BYTES);
    invokeMock.mockResolvedValue(undefined);
    const bridge = new TauriBridge();

    await bridge.openDocumentByPath('content://provider/document/raw%3A%2Fstorage%2Fplan.docx?x=1');

    expect(wasmMock(bridge, 'loadDocumentMock')).toHaveBeenCalledWith(HWPX_BYTES, 'plan.docx');
    expect(bridge.getActiveDocumentMeta().format).toBe('docx');
  });
});

function stagedSaveCommands(format: 'hwp' | 'docx', targetPath: string) {
  return async (command: string) => {
    if (command === 'check_external_modification') return { changed: false };
    if (command === `prepare_staged_${format}_save`) return `${targetPath}.hop-save.tmp`;
    if (command === `commit_staged_${format}_save`) {
      return { docId: 'doc-1', sourcePath: targetPath, format, revision: 2, dirty: false, warnings: [] };
    }
    if (command === 'note_finder_recent_document') return undefined;
    throw new Error(`unexpected command ${command}`);
  };
}

function invokedCommands(): string[] {
  return invokeMock.mock.calls.map(([command]) => command as string);
}

function readHandle(data: Uint8Array) {
  let offset = 0;
  return {
    read: vi.fn(async (buffer: Uint8Array) => {
      if (offset >= data.length) return null;
      const count = Math.min(buffer.byteLength, data.length - offset);
      buffer.set(data.subarray(offset, offset + count));
      offset += count;
      return count;
    }),
    close: vi.fn(async () => undefined),
  };
}

function writeHandle() {
  return {
    write: vi.fn(async (bytes: Uint8Array) => bytes.byteLength),
    close: vi.fn(async () => undefined),
  };
}

function applyOpenResult(bridge: TauriBridge, result: Record<string, unknown>) {
  (bridge as unknown as { applyNativeOpenResult(result: Record<string, unknown>): void })
    .applyNativeOpenResult(result);
}

function nativeOpenResult(overrides: Record<string, unknown> = {}) {
  return {
    docId: 'doc-1',
    fileName: 'source.hwp',
    sourcePath: '/tmp/source.hwp',
    format: 'hwp',
    pageCount: 1,
    revision: 1,
    dirty: false,
    warnings: [],
    ...overrides,
  };
}

function wasmMock(bridge: TauriBridge, name: 'loadDocumentMock' | 'exportHwpxMock') {
  return (bridge as unknown as Record<typeof name, ReturnType<typeof vi.fn>>)[name];
}
