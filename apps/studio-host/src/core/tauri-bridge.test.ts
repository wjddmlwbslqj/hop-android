import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { hashBytes } from './chunked-fs';
import { readZipEntries, writeZipEntries } from './docx/zip';
import { hydrateDesktopPlatform, resetDesktopPlatformOverride } from './platform';
import { TauriBridge } from './tauri-bridge';
import { writeDoc } from './doc/doc-write';
import { counterpartFormat, formatOfFileName } from './format-conversion';

const convertTargetFor = (name: string) => { const f = formatOfFileName(name); return f ? counterpartFormat(f) : null; };

const passwordPrompt = vi.hoisted(() => vi.fn());
vi.mock('@/upstream/ui', () => ({ showHwpPasswordDialog: passwordPrompt }));

const invokeMock = vi.hoisted(() => vi.fn());
const saveMock = vi.hoisted(() => vi.fn());
const openMock = vi.hoisted(() => vi.fn());
const messageMock = vi.hoisted(() => vi.fn());
const fsOpenMock = vi.hoisted(() => vi.fn());
const readFileMock = vi.hoisted(() => vi.fn());
const writeFileMock = vi.hoisted(() => vi.fn());
const statMock = vi.hoisted(() => vi.fn());
const removeMock = vi.hoisted(() => vi.fn());
const setTitleMock = vi.hoisted(() => vi.fn());

vi.mock('../ui/conversion-notices', () => ({ showConversionNotices: vi.fn() }));

vi.mock('@tauri-apps/api/window', () => ({
  getCurrentWindow: () => ({ setTitle: setTitleMock }),
}));

vi.mock('@tauri-apps/api/core', () => ({
  invoke: invokeMock,
}));

vi.mock('@tauri-apps/plugin-dialog', () => ({
  open: openMock,
  save: saveMock,
  message: messageMock,
}));

vi.mock('@tauri-apps/plugin-fs', () => ({
  open: fsOpenMock,
  readFile: readFileMock,
  writeFile: writeFileMock,
  stat: statMock,
  remove: removeMock,
}));

vi.mock('@/core/wasm-bridge', () => ({
  WasmBridge: class {
    fileName = 'document.hwp';
    loadDocumentMock = vi.fn((_bytes: Uint8Array, fileName: string) => ({
      pageCount: fileName.endsWith('.hwpx') ? 3 : 2,
      fontsUsed: [],
    }));
    createNewDocumentMock = vi.fn(() => ({ pageCount: 1, fontsUsed: [] }));
    exportHwpMock = vi.fn(() => new Uint8Array([1, 2, 3]));
    exportHwpxMock = vi.fn(() => new Uint8Array([0x50, 0x4b, 0x03, 0x04]));
    sourceFormat = 'hwp';
    requiresPasswordForSave = false;
    paragraphs = [''];
    doc = {
      setFileName: (name: string) => {
        this.fileName = name;
      },
      setPageDef: vi.fn(() => '{"ok":true}'),
      getPageDef: vi.fn(() => ({
        width: 59528,
        height: 84188,
        marginLeft: 7200,
        marginRight: 7200,
        marginTop: 7200,
        marginBottom: 7200,
        marginHeader: 4252,
        marginFooter: 4252,
        landscape: false,
      })),
      getSectionCount: () => 1,
      getParagraphCount: () => this.paragraphs.length,
      getParagraphLength: (_sec: number, para: number) => (this.paragraphs[para] ?? '').length,
      insertParagraph: (_sec: number, para: number) => {
        this.paragraphs.splice(para, 0, '');
        return '{"ok":true}';
      },
      insertPageBreak: vi.fn(() => '{"ok":true}'),
      insertText: (_sec: number, para: number, offset: number, text: string) => {
        const cur = this.paragraphs[para] ?? '';
        this.paragraphs[para] = cur.slice(0, offset) + text + cur.slice(offset);
        return '{"ok":true}';
      },
      getTextRange: (_sec: number, para: number, start: number, count: number) =>
        (this.paragraphs[para] ?? '').slice(start, start + count),
      getCharShapeRuns: (_sec: number, _para: number, start: number, end: number) =>
        end > start ? [{ startOffset: start, endOffset: end }] : [],
      getCharPropertiesAt: () => ({ fontFamily: '맑은 고딕', fontSize: 1100 }),
      getParaPropertiesAt: () => ({ alignment: 'left', lineSpacing: 115 }),
      getPageControlLayout: () => [],
      getPictureProperties: () => ({}),
      getControlImageData: () => new Uint8Array(),
      getControlImageMime: () => '',
      getTableCellBboxes: () => [],
      getCellParagraphCount: () => 0,
      getCellParagraphLength: () => 0,
      getTextInCell: () => '',
      applyParaFormat: vi.fn(() => '{"ok":true}'),
      applyCharFormat: vi.fn(() => '{"ok":true}'),
      findOrCreateFontIdForLang: vi.fn(() => 0),
      insertPicture: vi.fn(() => '{"ok":true}'),
      createTable: vi.fn(() => '{"ok":true,"paraIdx":0,"controlIdx":0}'),
      mergeTableCells: vi.fn(() => '{"ok":true}'),
      insertTextInCell: vi.fn(() => '{"ok":true}'),
      splitParagraphInCell: vi.fn(() => '{"ok":true}'),
      applyParaFormatInCell: vi.fn(() => '{"ok":true}'),
      applyCharFormatInCell: vi.fn(() => '{"ok":true}'),
    };
    pageCount = 1;

    loadDocument(bytes: Uint8Array, fileName: string) {
      this.sourceFormat = fileName.endsWith('.hwpx') || bytes[0] === 0x50 ? 'hwpx' : 'hwp';
      return this.loadDocumentMock(bytes, fileName);
    }

    createNewDocument() {
      this.paragraphs = [''];
      return this.createNewDocumentMock();
    }

    getDocumentInfo() {
      return {
        title: this.fileName,
        pageCount: 1,
        sectionCount: 1,
        paragraphsPerSection: [this.paragraphs.length],
        fontsUsed: ['맑은 고딕'],
      };
    }

    exportHwp() {
      return this.exportHwpMock();
    }

    exportHwpx() {
      return this.exportHwpxMock();
    }

    getSourceFormat() {
      return this.sourceFormat;
    }
  },
}));

describe('TauriBridge', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    resetDesktopPlatformOverride();
    setTitleMock.mockReset().mockResolvedValue(undefined);
    delete (globalThis as { window?: unknown }).window;
    (globalThis as { document?: { title: string } }).document = { title: '' };
    statMock.mockResolvedValue({ size: 3, isFile: true, mtime: new Date('2026-04-23T00:00:00.000Z') });
    removeMock.mockResolvedValue(undefined);
  });

  afterEach(() => {
    resetDesktopPlatformOverride();
    delete (globalThis as { window?: unknown }).window;
  });

  it('opens a native document by path, mirrors bytes into wasm, and updates title state', async () => {
    const bridge = new TauriBridge();
    fsOpenMock.mockResolvedValue(readHandle([10, 20, 30]));
    invokeMock.mockResolvedValue(nativeOpenResult({
      docId: 'doc-opened',
      fileName: 'opened.hwp',
      sourcePath: '/tmp/opened.hwp',
      revision: 7,
    }));

    const loaded = await bridge.openDocumentByPath('/tmp/opened.hwp');

    expect(invokeMock).toHaveBeenNthCalledWith(1, 'prepare_document_open', {
      path: '/tmp/opened.hwp',
    });
    expect(fsOpenMock).toHaveBeenCalledWith('/tmp/opened.hwp', { read: true });
    expect(invokeMock).toHaveBeenCalledWith('open_document_tracking', {
      path: '/tmp/opened.hwp',
      sourceFingerprint: {
        len: 3,
        modifiedMillis: new Date('2026-04-23T00:00:00.000Z').getTime(),
        contentHash: hashBytes(new Uint8Array([10, 20, 30])),
      },
    });
    expect(invokeMock).toHaveBeenCalledWith('note_finder_recent_document', {
      path: '/tmp/opened.hwp',
    });
    expect(invokeMock).toHaveBeenCalledWith('record_recent_document', {
      path: '/tmp/opened.hwp',
    });
    expect(getWasmMock(bridge, 'loadDocumentMock')).toHaveBeenCalledWith(
      new Uint8Array([10, 20, 30]),
      'opened.hwp',
    );
    expect(loaded).toEqual({
      docInfo: { pageCount: 2, fontsUsed: [] },
      message: 'opened.hwp — 2페이지',
      sourceBytes: new Uint8Array([10, 20, 30]),
    });
    expect(document.title).toBe('opened.hwp - HOP');
    expect(setTitleMock).toHaveBeenLastCalledWith(document.title);
    expect(bridge.hasUnsavedChanges()).toBe(false);
  });

  it('closes only the candidate native session when password opening is cancelled', async () => {
    const bridge = new TauriBridge();
    applyOpenResult(bridge, nativeOpenResult({ docId: 'previous' }));
    const previousTitle = document.title;
    fsOpenMock.mockResolvedValue(readHandle([1, 2, 3]));
    invokeMock.mockResolvedValue(nativeOpenResult({ docId: 'candidate' }));
    getWasmMock(bridge, 'loadDocumentMock').mockImplementationOnce(() => {
      throw new Error('비밀번호가 필요한 암호 문서');
    });
    passwordPrompt.mockResolvedValue(null);

    expect(await bridge.openDocumentByPath('/tmp/locked.hwp')).toBeNull();
    expect(invokeMock).toHaveBeenCalledWith('close_document', { docId: 'candidate' });
    expect(invokeMock).not.toHaveBeenCalledWith('close_document', { docId: 'previous' });
    expect(invokeMock).not.toHaveBeenCalledWith('record_recent_document', expect.anything());
    expect(document.title).toBe(previousTitle);
  });

  it('rejects overlapping document operations while a password prompt is pending', async () => {
    const bridge = new TauriBridge();
    applyOpenResult(bridge, nativeOpenResult({ docId: 'previous' }));
    fsOpenMock.mockResolvedValue(readHandle([1, 2, 3]));
    invokeMock.mockResolvedValue(nativeOpenResult({ docId: 'candidate' }));
    getWasmMock(bridge, 'loadDocumentMock').mockImplementationOnce(() => {
      throw new Error('비밀번호가 필요한 암호 문서');
    });
    let cancel!: (value: null) => void;
    passwordPrompt.mockReturnValue(new Promise((resolve) => { cancel = resolve; }));
    const opening = bridge.openDocumentByPath('/tmp/locked.hwp');
    await vi.waitFor(() => expect(passwordPrompt).toHaveBeenCalled());

    for (const attempt of [
      () => bridge.openDocumentByPath('/tmp/other.hwp'),
      () => bridge.openDocumentFromDialog(),
      () => bridge.createNewDocumentAsync(),
      () => bridge.saveDocumentFromCommand(),
      () => bridge.saveDocumentAsFromCommand(),
      () => bridge.exportPdfFromCommand(),
      () => bridge.printCurrentWebview(),
    ]) {
      await expect(attempt()).rejects.toThrow('다른 문서 작업이 진행 중');
    }
    expect(await bridge.confirmWindowClose()).toBe(false);
    expect(invokeMock).not.toHaveBeenCalledWith('close_document', expect.anything());
    expect(openMock).not.toHaveBeenCalled();
    expect(saveMock).not.toHaveBeenCalled();

    cancel(null);
    expect(await opening).toBeNull();
    expect(invokeMock).toHaveBeenCalledWith('close_document', { docId: 'candidate' });
    expect(await bridge.createNewDocumentAsync()).not.toBeNull();
  });

  it('keeps a pending Save As bound to its document', async () => {
    const bridge = new TauriBridge();
    applyOpenResult(bridge, nativeOpenResult());
    let cancel!: (value: null) => void;
    saveMock.mockReturnValue(new Promise((resolve) => { cancel = resolve; }));
    const saving = bridge.saveDocumentAsFromCommand();
    await vi.waitFor(() => expect(saveMock).toHaveBeenCalled());
    await expect(bridge.openDocumentByPath('/tmp/other.hwp')).rejects.toThrow('다른 문서 작업이 진행 중');
    expect(invokeMock).not.toHaveBeenCalled();
    cancel(null);
    expect(await saving).toBeNull();
  });

  it.each([true, false])('routes encrypted close safety through confirmed Save As (accept: %s)', async (accept) => {
    const bridge = new TauriBridge();
    applyOpenResult(bridge, nativeOpenResult({ dirty: true }));
    bridge.requiresPasswordForSave = true;
    saveMock.mockResolvedValue('/tmp/plain.hwp');
    messageMock.mockResolvedValueOnce('저장').mockResolvedValueOnce(accept ? '암호 없이 저장' : '취소');
    fsOpenMock.mockResolvedValue(writeHandle());
    invokeMock.mockImplementation(async (command: string) => {
      if (command === 'check_external_modification') return { changed: false };
      if (command === 'prepare_staged_hwp_save') return '/tmp/plain.hwp.tmp';
      if (command === 'commit_staged_hwp_save') return {
        docId: 'doc-1', sourcePath: '/tmp/plain.hwp', format: 'hwp', revision: 2, dirty: false, warnings: [],
      };
      if (command === 'note_finder_recent_document' || command === 'close_document') return undefined;
      throw new Error(`unexpected command ${command}`);
    });

    expect(await bridge.confirmWindowClose()).toBe(accept);
    expect(saveMock).toHaveBeenCalled();
    expect(bridge.requiresPasswordForSave).toBe(!accept);
    if (accept) expect(invokeMock).toHaveBeenCalledWith('close_document', { docId: 'doc-1' });
    else {
      expect(invokeMock).not.toHaveBeenCalled();
      expect(bridge.hasUnsavedChanges()).toBe(true);
    }
  });

  it('prevents implicit password removal and allows cancelling plaintext Save As', async () => {
    const bridge = new TauriBridge();
    applyOpenResult(bridge, nativeOpenResult());
    bridge.requiresPasswordForSave = true;
    await expect(bridge.saveDocumentFromCommand()).rejects.toThrow('암호 문서의 원본 저장');
    saveMock.mockResolvedValue('/tmp/plain.hwp');
    messageMock.mockResolvedValue('취소');
    expect(await bridge.saveDocumentAsFromCommand()).toBeNull();
    expect(messageMock).toHaveBeenCalledWith(expect.stringContaining('암호가 적용되지 않습니다'), expect.anything());
    expect(invokeMock).not.toHaveBeenCalled();
    expect(fsOpenMock).not.toHaveBeenCalled();
    expect(bridge.requiresPasswordForSave).toBe(true);
  });

  it('reads large documents in multiple fs chunks before handing them to wasm', async () => {
    const bridge = new TauriBridge();
    const bytes = new Uint8Array(4 * 1024 * 1024 + 3);
    bytes[0] = 1;
    bytes[bytes.length - 1] = 9;
    statMock.mockResolvedValue({ size: bytes.length, isFile: true });
    fsOpenMock.mockResolvedValue(readHandle(bytes));
    invokeMock.mockResolvedValue(nativeOpenResult({
      docId: 'doc-large',
      fileName: 'large.hwp',
      sourcePath: '/tmp/large.hwp',
    }));

    await bridge.openDocumentByPath('/tmp/large.hwp');

    const [loadedBytes, loadedName] = getWasmMock(bridge, 'loadDocumentMock').mock.calls[0]!;
    expect(loadedName).toBe('large.hwp');
    expect(loadedBytes.byteLength).toBe(bytes.byteLength);
    expect(loadedBytes[0]).toBe(1);
    expect(loadedBytes[loadedBytes.byteLength - 1]).toBe(9);
  });

  it('rejects open when the file changes while being read', async () => {
    const bridge = new TauriBridge();
    statMock
      .mockResolvedValueOnce({ size: 3, isFile: true, mtime: new Date('2026-04-23T00:00:00.000Z') })
      .mockResolvedValueOnce({ size: 4, isFile: true, mtime: new Date('2026-04-23T00:00:01.000Z') });
    fsOpenMock.mockResolvedValue(readHandle([1, 2, 3]));

    await expect(bridge.openDocumentByPath('/tmp/changing.hwp')).rejects.toThrow(
      '파일을 읽는 중 변경되었습니다. 다시 시도하세요.',
    );

    expect(invokeMock).toHaveBeenCalledTimes(1);
    expect(invokeMock).toHaveBeenCalledWith('prepare_document_open', { path: '/tmp/changing.hwp' });
    expect(invokeMock).not.toHaveBeenCalledWith('open_document_tracking', expect.anything());
  });

  it('cleans up a newly opened native document when wasm loading fails', async () => {
    const bridge = new TauriBridge();
    getWasmMock(bridge, 'loadDocumentMock').mockImplementationOnce(() => {
      throw new Error('bad wasm load');
    });
    fsOpenMock.mockResolvedValue(readHandle([1]));
    invokeMock.mockImplementation(async (command: string) => {
      if (command === 'prepare_document_open') return undefined;
      if (command === 'open_document_tracking') return nativeOpenResult({ docId: 'doc-bad', fileName: 'bad.hwp' });
      if (command === 'close_document') return undefined;
      throw new Error(`unexpected command ${command}`);
    });

    await expect(bridge.openDocumentByPath('/tmp/bad.hwp')).rejects.toThrow('bad wasm load');

    expect(invokeMock).toHaveBeenCalledWith('close_document', { docId: 'doc-bad' });
  });

  it('closes the replaced native document after opening a new one', async () => {
    const bridge = new TauriBridge();
    fsOpenMock
      .mockResolvedValueOnce(readHandle([1]))
      .mockResolvedValueOnce(readHandle([2]));
    invokeMock.mockImplementation(async (command: string, args: Record<string, unknown>) => {
      if (command === 'prepare_document_open') return undefined;
      if (command === 'note_finder_recent_document') return undefined;
      if (command === 'record_recent_document') return undefined;
      if (command === 'close_document') return undefined;
      if (command === 'open_document_tracking') {
        return args.path === '/tmp/old.hwp'
          ? nativeOpenResult({ docId: 'old-doc', fileName: 'old.hwp' })
          : nativeOpenResult({ docId: 'new-doc', fileName: 'new.hwp' });
      }
      throw new Error(`unexpected command ${command}`);
    });

    await bridge.openDocumentByPath('/tmp/old.hwp');
    await bridge.openDocumentByPath('/tmp/new.hwp');

    expect(invokeMock).toHaveBeenLastCalledWith('close_document', { docId: 'old-doc' });
    expect(document.title).toBe('new.hwp - HOP');
    expect(setTitleMock).toHaveBeenLastCalledWith(document.title);
  });

  it('opens a document selected from the Tauri dialog', async () => {
    const bridge = new TauriBridge();
    openMock.mockResolvedValue('/tmp/dialog.hwpx');
    fsOpenMock.mockResolvedValue(readHandle([4, 5, 6]));
    invokeMock.mockResolvedValue(nativeOpenResult({
      docId: 'dialog-doc',
      fileName: 'dialog.hwpx',
      sourcePath: '/tmp/dialog.hwpx',
      format: 'hwpx',
    }));

    const loaded = await bridge.openDocumentFromDialog();

    expect(openMock).toHaveBeenCalledWith({
      multiple: false,
      filters: [{ name: '지원 문서 (HWP/HWPX/DOCX)', extensions: ['hwp', 'hwpx', 'docx', 'doc', 'xlsx', 'xls', 'csv', 'tsv', 'pptx', 'ppt'] }],
    });
    expect(loaded?.message).toBe('dialog.hwpx — 3페이지');
  });

  it('creates a new native document and releases it if wasm creation fails', async () => {
    const bridge = new TauriBridge();
    getWasmMock(bridge, 'createNewDocumentMock').mockImplementationOnce(() => {
      throw new Error('new doc failed');
    });
    invokeMock.mockImplementation(async (command: string) => {
      if (command === 'create_document') return nativeOpenResult({ docId: 'new-native' });
      if (command === 'close_document') return undefined;
      throw new Error(`unexpected command ${command}`);
    });

    await expect(bridge.createNewDocumentAsync()).rejects.toThrow('new doc failed');

    expect(invokeMock).toHaveBeenCalledWith('close_document', { docId: 'new-native' });
  });

  it('resets source format to hwp after creating a native blank document', async () => {
    const bridge = new TauriBridge();
    fsOpenMock.mockResolvedValue(readHandle([4, 5, 6]));
    invokeMock.mockImplementation(async (command: string) => {
      if (command === 'prepare_document_open') return undefined;
      if (command === 'open_document_tracking') {
        return nativeOpenResult({
          docId: 'opened-hwpx',
          fileName: 'opened.hwpx',
          sourcePath: '/tmp/opened.hwpx',
          format: 'hwpx',
        });
      }
      if (command === 'create_document') {
        return nativeOpenResult({
          docId: 'new-hwp',
          fileName: '새 문서.hwp',
          sourcePath: null,
          format: 'hwp',
        });
      }
      if (command === 'note_finder_recent_document') return undefined;
      if (command === 'record_recent_document') return undefined;
      if (command === 'close_document') return undefined;
      throw new Error(`unexpected command ${command}`);
    });

    await bridge.openDocumentByPath('/tmp/opened.hwpx');

    expect(bridge.getSourceFormat()).toBe('hwpx');

    await bridge.createNewDocumentAsync();

    expect(bridge.getSourceFormat()).toBe('hwp');
  });

  it('uses wasm-detected source format for opened bytes when the native extension is misleading', async () => {
    const bridge = new TauriBridge();
    fsOpenMock.mockResolvedValue(readHandle([0x50, 0x4b, 0x03, 0x04]));
    invokeMock.mockImplementation(async (command: string) => {
      if (command === 'prepare_document_open') return undefined;
      if (command === 'open_document_tracking') {
        return nativeOpenResult({
          docId: 'misnamed-hwpx',
          fileName: 'misnamed.hwp',
          sourcePath: '/tmp/misnamed.hwp',
          format: 'hwp',
        });
      }
      if (command === 'note_finder_recent_document') return undefined;
      if (command === 'record_recent_document') return undefined;
      throw new Error(`unexpected command ${command}`);
    });

    await bridge.openDocumentByPath('/tmp/misnamed.hwp');

    expect(bridge.getSourceFormat()).toBe('hwpx');
  });

  it('tracks dirty state in the document title and mirrors it natively', async () => {
    const bridge = new TauriBridge();
    invokeMock.mockResolvedValue(undefined);

    applyOpenResult(bridge, {
      docId: 'doc-1',
      fileName: 'source.hwp',
      sourcePath: '/tmp/source.hwp',
      format: 'hwp',
      pageCount: 1,
      revision: 3,
      dirty: false,
      warnings: [],
    });

    expect(document.title).toBe('source.hwp - HOP');
    expect(bridge.hasUnsavedChanges()).toBe(false);

    bridge.markDocumentDirty();
    await vi.waitFor(() => {
      expect(invokeMock).toHaveBeenCalledWith('mark_document_dirty', { docId: 'doc-1' });
    });

    expect(bridge.hasUnsavedChanges()).toBe(true);
    expect(document.title).toBe('• source.hwp - HOP');
    expect(setTitleMock).toHaveBeenLastCalledWith(document.title);
  });

  it('proxies updater commands through the Tauri bridge', async () => {
    const bridge = new TauriBridge();
    invokeMock
      .mockResolvedValueOnce({ status: 'available', version: '0.1.3' })
      .mockResolvedValueOnce(undefined)
      .mockResolvedValueOnce(undefined)
      .mockResolvedValueOnce(undefined);

    await expect(bridge.getUpdateState()).resolves.toEqual({
      status: 'available',
      version: '0.1.3',
    });
    await expect(bridge.startUpdateInstall()).resolves.toBeUndefined();
    await expect(bridge.restartToApplyUpdate()).resolves.toBeUndefined();
    await expect(bridge.cancelAppQuit()).resolves.toBeUndefined();

    expect(invokeMock).toHaveBeenNthCalledWith(1, 'get_update_state', {});
    expect(invokeMock).toHaveBeenNthCalledWith(2, 'start_update_install', {});
    expect(invokeMock).toHaveBeenNthCalledWith(3, 'restart_to_apply_update', {});
    expect(invokeMock).toHaveBeenNthCalledWith(4, 'cancel_app_quit', {});
  });

  it('proxies recent document commands through the Tauri bridge', async () => {
    const bridge = new TauriBridge();
    const documents = [{ path: '/tmp/recent.hwp', fileName: 'recent.hwp' }];
    invokeMock
      .mockResolvedValueOnce(documents)
      .mockResolvedValueOnce(undefined);

    await expect(bridge.listRecentDocuments()).resolves.toEqual(documents);
    await expect(bridge.clearRecentDocuments()).resolves.toBeUndefined();

    expect(invokeMock).toHaveBeenNthCalledWith(1, 'list_recent_documents', {});
    expect(invokeMock).toHaveBeenNthCalledWith(2, 'clear_recent_documents', {});
  });

  it('routes direct save for HWPX sources through native staged HWPX save', async () => {
    const bridge = new TauriBridge();
    const handle = writeHandle();
    fsOpenMock.mockResolvedValueOnce(handle);
    statMock.mockResolvedValue({ size: 4, isFile: true, mtime: new Date('2026-04-23T00:00:00.000Z') });
    applyOpenResult(bridge, {
      docId: 'doc-1',
      fileName: 'source.hwpx',
      sourcePath: '/tmp/source.hwpx',
      format: 'hwpx',
      pageCount: 1,
      revision: 1,
      dirty: false,
      warnings: [],
    });
    invokeMock.mockImplementation(async (command: string) => {
      if (command === 'check_external_modification') {
        return { changed: false };
      }
      if (command === 'prepare_staged_hwpx_save') {
        return '/tmp/source.hwpx.hop-hwpx-save-1.tmp';
      }
      if (command === 'commit_staged_hwpx_save') {
        return {
          docId: 'doc-1',
          sourcePath: '/tmp/source.hwpx',
          format: 'hwpx',
          revision: 2,
          dirty: false,
          warnings: [],
        };
      }
      if (command === 'note_finder_recent_document') {
        return undefined;
      }
      throw new Error(`unexpected command ${command}`);
    });

    const saved = await bridge.saveDocumentFromCommand();

    expect(saveMock).not.toHaveBeenCalled();
    expect(saved).toMatchObject({
      docId: 'doc-1',
      sourcePath: '/tmp/source.hwpx',
      format: 'hwpx',
      dirty: false,
    });
    expect(handle.write).toHaveBeenCalledWith(new Uint8Array([0x50, 0x4b, 0x03, 0x04]));
    expect(removeMock).toHaveBeenCalledWith('/tmp/source.hwpx.hop-hwpx-save-1.tmp');
  });

  it.each([false, true])('saves HWP bytes through native state with encryption guard %s', async (encrypted) => {
    const bridge = new TauriBridge();
    bridge.requiresPasswordForSave = encrypted;
    messageMock.mockResolvedValue('암호 없이 저장');
    const handle = writeHandle();
    fsOpenMock.mockResolvedValue(handle);
    applyOpenResult(bridge, {
      docId: 'doc-1',
      fileName: 'source.hwp',
      sourcePath: '/tmp/source.hwp',
      format: 'hwp',
      pageCount: 1,
      revision: 5,
      dirty: true,
      warnings: [],
    });
    saveMock.mockResolvedValue('/tmp/report');
    invokeMock.mockImplementation(async (command: string, args: Record<string, unknown>) => {
      if (command === 'prepare_staged_hwp_save') {
        expect(args).toEqual({ targetPath: '/tmp/report.hwp' });
        return '/tmp/report.hwp.hop-save-1234abcd.tmp';
      }
      if (command === 'check_external_modification') {
        expect(args).toEqual({ docId: 'doc-1', targetPath: '/tmp/report.hwp' });
        return { changed: false };
      }
      if (command === 'commit_staged_hwp_save') {
        expect(args).toEqual({
          docId: 'doc-1',
          stagedPath: '/tmp/report.hwp.hop-save-1234abcd.tmp',
          targetPath: '/tmp/report.hwp',
          expectedRevision: 5,
          allowExternalOverwrite: false,
        });
        return {
          docId: 'doc-1',
          sourcePath: '/tmp/report.hwp',
          format: 'hwp',
          revision: 6,
          dirty: false,
          warnings: [],
        };
      }
      if (command === 'note_finder_recent_document') return undefined;
      throw new Error(`unexpected command ${command}`);
    });

    const result = await bridge.saveDocumentAsFromCommand();

    expect(fsOpenMock).toHaveBeenCalledWith('/tmp/report.hwp.hop-save-1234abcd.tmp', {
      write: true,
      create: true,
      truncate: true,
    });
    expect(handle.write).toHaveBeenCalledWith(new Uint8Array([1, 2, 3]));
    expect(handle.close).toHaveBeenCalled();
    const commitCallIndex = invokeMock.mock.calls.findIndex(([command]) => command === 'commit_staged_hwp_save');
    expect(commitCallIndex).toBeGreaterThan(-1);
    expect(handle.close.mock.invocationCallOrder[0]).toBeLessThan(
      invokeMock.mock.invocationCallOrder[commitCallIndex]!,
    );
    expect(statMock).toHaveBeenCalledWith('/tmp/report.hwp.hop-save-1234abcd.tmp');
    expect(removeMock).toHaveBeenCalledWith('/tmp/report.hwp.hop-save-1234abcd.tmp');
    expect(invokeMock).toHaveBeenCalledWith('note_finder_recent_document', {
      path: '/tmp/report.hwp',
    });
    expect(result?.sourcePath).toBe('/tmp/report.hwp');
    expect(bridge.requiresPasswordForSave).toBe(false);
    expect(result?.revision).toBe(6);
    expect(bridge.hasUnsavedChanges()).toBe(false);
    expect(document.title).toBe('report.hwp - HOP');
    expect(setTitleMock).toHaveBeenLastCalledWith(document.title);
  });

  it('writes large staged saves in multiple fs chunks', async () => {
    const bridge = new TauriBridge();
    const handle = writeHandle();
    const bytes = new Uint8Array(4 * 1024 * 1024 + 5);
    bytes[0] = 1;
    bytes[bytes.length - 1] = 9;
    fsOpenMock.mockResolvedValue(handle);
    statMock.mockResolvedValue({ size: bytes.length, isFile: true });
    getWasmMock(bridge, 'exportHwpMock').mockReturnValue(bytes);
    applyOpenResult(bridge, {
      docId: 'doc-1',
      fileName: 'source.hwp',
      sourcePath: '/tmp/source.hwp',
      format: 'hwp',
      pageCount: 1,
      revision: 5,
      dirty: true,
      warnings: [],
    });
    invokeMock.mockImplementation(async (command: string) => {
      if (command === 'check_external_modification') return { changed: false };
      if (command === 'prepare_staged_hwp_save') return '/tmp/source.hwp.hop-save-large.tmp';
      if (command === 'commit_staged_hwp_save') {
        return {
          docId: 'doc-1',
          sourcePath: '/tmp/source.hwp',
          format: 'hwp',
          revision: 6,
          dirty: false,
          warnings: [],
        };
      }
      if (command === 'note_finder_recent_document') return undefined;
      throw new Error(`unexpected command ${command}`);
    });

    await bridge.saveDocumentFromCommand();

    expect(handle.write).toHaveBeenCalledTimes(2);
    const writes = handle.write.mock.calls as unknown as Array<[Uint8Array]>;
    expect(writes[0]?.[0].byteLength).toBe(4 * 1024 * 1024);
    expect(writes[0]?.[0][0]).toBe(1);
    expect(writes[1]?.[0].byteLength).toBe(5);
    expect(writes[1]?.[0][4]).toBe(9);
  });

  it('rejects staged saves before native commit when the written file size is incomplete', async () => {
    const bridge = new TauriBridge();
    const handle = writeHandle();
    fsOpenMock.mockResolvedValue(handle);
    statMock.mockResolvedValue({ size: 2, isFile: true });
    applyOpenResult(bridge, {
      docId: 'doc-1',
      fileName: 'source.hwp',
      sourcePath: '/tmp/source.hwp',
      format: 'hwp',
      pageCount: 1,
      revision: 5,
      dirty: true,
      warnings: [],
    });
    invokeMock.mockImplementation(async (command: string) => {
      if (command === 'check_external_modification') return { changed: false };
      if (command === 'prepare_staged_hwp_save') return '/tmp/source.hwp.hop-save-short.tmp';
      if (command === 'commit_staged_hwp_save') throw new Error('commit should not run');
      throw new Error(`unexpected command ${command}`);
    });

    await expect(bridge.saveDocumentFromCommand()).rejects.toThrow('staging 파일 크기 검증 실패');

    expect(handle.close).toHaveBeenCalled();
    expect(invokeMock.mock.calls.some(([command]) => command === 'commit_staged_hwp_save')).toBe(false);
    expect(removeMock).toHaveBeenCalledWith('/tmp/source.hwp.hop-save-short.tmp');
  });

  it('exports PDF through a staged hwp file instead of byte IPC', async () => {
    const bridge = new TauriBridge();
    const handle = writeHandle();
    fsOpenMock.mockResolvedValue(handle);
    saveMock.mockResolvedValue('/tmp/report');
    applyOpenResult(bridge, {
      docId: 'doc-1',
      fileName: 'source.hwp',
      sourcePath: '/tmp/source.hwp',
      format: 'hwp',
      pageCount: 1,
      revision: 5,
      dirty: false,
      warnings: [],
    });
    invokeMock.mockImplementation(async (command: string, args: Record<string, unknown>) => {
      if (command === 'prepare_staged_hwp_pdf_export') {
        expect(args).toEqual({ targetPath: '/tmp/report.pdf' });
        return '/tmp/report.pdf.hop-export-abcd1234.hwp';
      }
      if (command === 'export_pdf_from_hwp_path') {
        expect(args).toEqual({
          stagedPath: '/tmp/report.pdf.hop-export-abcd1234.hwp',
          targetPath: '/tmp/report.pdf',
          pageRange: null,
          openAfter: true,
        });
        return 'job-1';
      }
      throw new Error(`unexpected command ${command}`);
    });

    const result = await bridge.exportPdfFromCommand();

    expect(result).toBe('job-1');
    expect(fsOpenMock).toHaveBeenCalledWith('/tmp/report.pdf.hop-export-abcd1234.hwp', {
      write: true,
      create: true,
      truncate: true,
    });
    expect(handle.write).toHaveBeenCalledWith(new Uint8Array([1, 2, 3]));
    expect(removeMock).toHaveBeenCalledWith('/tmp/report.pdf.hop-export-abcd1234.hwp');
  });

  it('removes the staged export file when PDF export fails', async () => {
    const bridge = new TauriBridge();
    const handle = writeHandle();
    fsOpenMock.mockResolvedValue(handle);
    saveMock.mockResolvedValue('/tmp/report');
    applyOpenResult(bridge, {
      docId: 'doc-1',
      fileName: 'source.hwp',
      sourcePath: '/tmp/source.hwp',
      format: 'hwp',
      pageCount: 1,
      revision: 5,
      dirty: false,
      warnings: [],
    });
    invokeMock.mockImplementation(async (command: string) => {
      if (command === 'prepare_staged_hwp_pdf_export') {
        return '/tmp/report.pdf.hop-export-abcd1234.hwp';
      }
      if (command === 'export_pdf_from_hwp_path') {
        throw new Error('pdf export failed');
      }
      throw new Error(`unexpected command ${command}`);
    });

    await expect(bridge.exportPdfFromCommand()).rejects.toThrow('pdf export failed');

    expect(removeMock).toHaveBeenCalledWith('/tmp/report.pdf.hop-export-abcd1234.hwp');
  });

  it('returns null when the user cancels an external overwrite warning', async () => {
    const bridge = new TauriBridge();
    applyOpenResult(bridge, {
      docId: 'doc-1',
      fileName: 'source.hwp',
      sourcePath: '/tmp/source.hwp',
      format: 'hwp',
      pageCount: 1,
      revision: 5,
      dirty: true,
      warnings: [],
    });
    invokeMock.mockResolvedValue({
      changed: true,
      sourcePath: '/tmp/source.hwp',
      reason: 'changed',
    });
    messageMock.mockResolvedValue('저장 취소');

    const result = await bridge.saveDocumentFromCommand();

    expect(result).toBeNull();
    expect(invokeMock).toHaveBeenCalledTimes(1);
    expect(messageMock).toHaveBeenCalled();
  });

  it.each([false, true])('retains state and removes staging when native save fails (encrypted: %s)', async (encrypted) => {
    const bridge = new TauriBridge();
    bridge.requiresPasswordForSave = encrypted;
    saveMock.mockResolvedValue('/tmp/source.hwp');
    messageMock.mockResolvedValue('암호 없이 저장');
    const handle = writeHandle();
    fsOpenMock.mockResolvedValue(handle);
    applyOpenResult(bridge, {
      docId: 'doc-1',
      fileName: 'source.hwp',
      sourcePath: '/tmp/source.hwp',
      format: 'hwp',
      pageCount: 1,
      revision: 5,
      dirty: true,
      warnings: [],
    });
    invokeMock.mockImplementation(async (command: string) => {
      if (command === 'check_external_modification') {
        return { changed: false };
      }
      if (command === 'prepare_staged_hwp_save') {
        return '/tmp/source.hwp.hop-save-deadbeef.tmp';
      }
      if (command === 'commit_staged_hwp_save') {
        throw new Error('native commit failed');
      }
      throw new Error(`unexpected command ${command}`);
    });

    await expect(encrypted ? bridge.saveDocumentAsFromCommand() : bridge.saveDocumentFromCommand()).rejects.toThrow('native commit failed');
    expect(bridge.requiresPasswordForSave).toBe(encrypted);

    expect(handle.write).toHaveBeenCalledWith(new Uint8Array([1, 2, 3]));
    expect(handle.close).toHaveBeenCalled();
    expect(removeMock).toHaveBeenCalledWith('/tmp/source.hwp.hop-save-deadbeef.tmp');
  });

  it('proxies Android listRecentDocuments and clearRecentDocuments through native IPC', async () => {
    await hydrateDesktopPlatform(async () => 'android');
    const bridge = new TauriBridge();
    const recent = [{ path: 'content://docs/1', fileName: 'report.hwp' }];
    invokeMock.mockResolvedValueOnce(recent).mockResolvedValueOnce(undefined);

    await expect(bridge.listRecentDocuments()).resolves.toEqual(recent);
    await expect(bridge.clearRecentDocuments()).resolves.toBeUndefined();

    expect(invokeMock).toHaveBeenNthCalledWith(1, 'list_recent_documents', {});
    expect(invokeMock).toHaveBeenNthCalledWith(2, 'clear_recent_documents', {});
  });

  it('opens Android content URIs with resolved display names and records recent documents', async () => {
    await hydrateDesktopPlatform(async () => 'android');
    const getDisplayName = vi.fn(() => '회의록.hwp');
    (globalThis as { window?: unknown }).window = { __HOP_ANDROID__: { getDisplayName } };
    readFileMock.mockResolvedValueOnce(new Uint8Array([1, 2, 3, 4]));
    invokeMock.mockResolvedValueOnce(undefined);

    const bridge = new TauriBridge();
    const uri = 'content://com.android.providers.downloads/document/42';
    const loaded = await bridge.openDocumentByPath(uri);

    expect(getDisplayName).toHaveBeenCalledWith(uri);
    expect(readFileMock).toHaveBeenCalledWith(uri);
    expect(getWasmMock(bridge, 'loadDocumentMock')).toHaveBeenCalledWith(new Uint8Array([1, 2, 3, 4]), '회의록.hwp');
    expect(invokeMock).toHaveBeenCalledWith('record_recent_document', {
      path: uri,
      fileName: '회의록.hwp',
    });
    expect(bridge.getActiveDocumentMeta()).toEqual({
      docId: expect.stringMatching(/^android-/),
      sourcePath: uri,
      format: 'hwp',
      fileName: '회의록.hwp',
    });
    expect(loaded?.docInfo.pageCount).toBe(2);
  });

  it('syncs and clears active tab metadata on the desktop bridge', () => {
    const bridge = new TauriBridge();

    bridge.syncActiveTabDocument({
      docId: 'doc-tab-2',
      sourcePath: '/tmp/tab2.hwpx',
      format: 'hwpx',
      fileName: 'tab2.hwpx',
      dirty: true,
    });

    expect(bridge.getActiveDocumentMeta()).toEqual({
      docId: 'doc-tab-2',
      sourcePath: '/tmp/tab2.hwpx',
      format: 'hwpx',
      fileName: 'tab2.hwpx',
    });
    expect(bridge.hasUnsavedChanges()).toBe(true);
    expect(document.title).toBe('• tab2.hwpx - HOP');

    bridge.clearActiveTabDocument();

    expect(bridge.getActiveDocumentMeta()).toEqual({
      docId: null,
      sourcePath: null,
      format: 'hwp',
      fileName: '',
    });
    expect(bridge.hasUnsavedChanges()).toBe(false);
    expect(document.title).toBe('HOP');
  });

  it('routes Android printCurrentWebview through __HOP_ANDROID__.printWebView with window.print fallback', async () => {
    await hydrateDesktopPlatform(async () => 'android');
    const printWebView = vi.fn(() => true);
    const windowPrint = vi.fn();
    (globalThis as { window?: unknown }).window = {
      __HOP_ANDROID__: { printWebView },
      print: windowPrint,
    };

    const bridge = new TauriBridge();
    bridge.syncActiveTabDocument({
      docId: 'android-1',
      sourcePath: 'content://docs/1',
      format: 'hwp',
      fileName: '보고서.hwp',
      dirty: false,
    });

    await bridge.printCurrentWebview();
    expect(printWebView).toHaveBeenCalledWith('보고서.hwp');
    expect(windowPrint).not.toHaveBeenCalled();

    printWebView.mockReturnValueOnce(false);
    await bridge.printCurrentWebview();
    expect(windowPrint).toHaveBeenCalledOnce();
  });

  it('passes the page orientation to __HOP_ANDROID__.printWebViewWithOrientation when the app provides it', async () => {
    await hydrateDesktopPlatform(async () => 'android');
    const printWebView = vi.fn(() => true);
    const printWebViewWithOrientation = vi.fn(() => true);
    (globalThis as { window?: unknown }).window = {
      __HOP_ANDROID__: { printWebView, printWebViewWithOrientation },
      print: vi.fn(),
    };

    const bridge = new TauriBridge();
    await bridge.printCurrentWebview('wide.xlsx', { landscape: true });
    await bridge.printCurrentWebview('tall.hwp');

    expect(printWebViewWithOrientation).toHaveBeenNthCalledWith(1, 'wide.xlsx', true);
    expect(printWebViewWithOrientation).toHaveBeenNthCalledWith(2, 'tall.hwp', false);
    expect(printWebView).not.toHaveBeenCalled();
  });

  it('strips query and fragment suffixes when deriving filenames from Android content URIs', async () => {
    await hydrateDesktopPlatform(async () => 'android');
    const bridge = new TauriBridge();
    readFileMock.mockResolvedValue(new Uint8Array([0xd0, 0xcf, 0x11, 0xe0]));
    invokeMock.mockResolvedValue(true);

    const queryResult = await bridge.openDocumentByPath('content://provider/docs/report.hwp?version=2');
    expect(getWasmMock(bridge, 'loadDocumentMock')).toHaveBeenLastCalledWith(
      expect.any(Uint8Array),
      'report.hwp',
    );
    expect(queryResult?.docInfo.pageCount).toBe(2);
    expect(invokeMock).toHaveBeenCalledWith('record_recent_document', {
      path: 'content://provider/docs/report.hwp?version=2',
      fileName: 'report.hwp',
    });

    const fragmentResult = await bridge.openDocumentByPath(
      'content://provider/docs/%EA%B3%84%EC%95%BD%EC%84%9C.hwpx#page=1',
    );
    expect(getWasmMock(bridge, 'loadDocumentMock')).toHaveBeenLastCalledWith(
      expect.any(Uint8Array),
      '계약서.hwpx',
    );
    expect(fragmentResult?.docInfo.pageCount).toBe(3);
    expect(invokeMock).toHaveBeenCalledWith('record_recent_document', {
      path: 'content://provider/docs/%EA%B3%84%EC%95%BD%EC%84%9C.hwpx#page=1',
      fileName: '계약서.hwpx',
    });
  });

  it('uses native Android picker when available and passes picked fileName and cachePath', async () => {
    await hydrateDesktopPlatform(async () => 'android');
    const listeners = new Map<string, Set<(event: Event) => void>>();
    const dispatch = (name: string, detail: unknown) => {
      for (const listener of listeners.get(name) ?? []) {
        listener({ detail } as unknown as Event);
      }
    };
    const cacheRecentDocumentAsync = vi.fn(() => '/data/data/pkg/recent-cache/picked.hwp');
    const openDocumentPicker = vi.fn(() => {
      queueMicrotask(() => {
        dispatch('hop-android-picker-result', {
          cancelled: false,
          uri: 'content://docs/picked-99',
          fileName: '회의안.hwp',
        });
      });
      return true;
    });
    (globalThis as { window?: unknown }).window = {
      addEventListener: (name: string, fn: (event: Event) => void) => {
        const set = listeners.get(name) ?? new Set();
        set.add(fn);
        listeners.set(name, set);
      },
      removeEventListener: (name: string, fn: (event: Event) => void) => {
        listeners.get(name)?.delete(fn);
      },
      __HOP_ANDROID__: { openDocumentPicker, cacheRecentDocumentAsync },
    };
    readFileMock.mockResolvedValueOnce(new Uint8Array([5, 6, 7, 8]));
    invokeMock.mockResolvedValueOnce(undefined);

    const bridge = new TauriBridge();
    const loaded = await bridge.openDocumentFromDialog();

    expect(openMock).not.toHaveBeenCalled();
    expect(cacheRecentDocumentAsync).toHaveBeenCalledWith('content://docs/picked-99', '회의안.hwp');
    expect(invokeMock).toHaveBeenCalledWith('record_recent_document', {
      path: 'content://docs/picked-99',
      fileName: '회의안.hwp',
      cachePath: '/data/data/pkg/recent-cache/picked.hwp',
    });
    expect(loaded?.docInfo.pageCount).toBe(2);

    openDocumentPicker.mockImplementationOnce(() => {
      queueMicrotask(() => {
        dispatch('hop-android-picker-result', { cancelled: true });
      });
      return true;
    });
    await expect(bridge.openDocumentFromDialog()).resolves.toBeNull();
    expect(openMock).not.toHaveBeenCalled();
  });

  it('opens a desktop .doc in a pathless DOCX session that offers DOCX conversion and saves only as .docx', async () => {
    const bytes = writeDoc([{ runs: [{ text: '본문' }] }]);
    statMock.mockResolvedValue({ size: bytes.length, isFile: true });
    fsOpenMock.mockResolvedValue(readHandle(bytes));
    invokeMock.mockResolvedValue(nativeOpenResult({ docId: 'doc-legacy', fileName: 'Untitled', sourcePath: null }));
    saveMock.mockResolvedValueOnce(null);

    const bridge = new TauriBridge();
    await bridge.openDocumentByPath('/tmp/report.doc');

    const meta = bridge.getActiveDocumentMeta();
    expect(meta).toMatchObject({ docId: 'doc-legacy', sourcePath: null, format: 'docx', fileName: 'report.doc' });
    expect(convertTargetFor(meta.fileName)).toBe('docx');
    expect(invokeMock).not.toHaveBeenCalledWith('open_document_tracking', expect.anything());

    await expect(bridge.saveDocumentFromCommand()).resolves.toBeNull();
    expect(saveMock).toHaveBeenCalledWith(expect.objectContaining({ defaultPath: expect.stringMatching(/report\.docx$/) }));
    expect(writeFileMock).not.toHaveBeenCalled();
  });

  it('opens an Android content .doc without keeping the URI as the save target', async () => {
    await hydrateDesktopPlatform(async () => 'android');
    (globalThis as { window?: unknown }).window = { __HOP_ANDROID__: { getDisplayName: vi.fn(() => '보고서.doc') } };
    readFileMock.mockResolvedValueOnce(writeDoc([{ runs: [{ text: '본문' }] }]));
    invokeMock.mockResolvedValue(undefined);
    saveMock.mockResolvedValueOnce(null);

    const bridge = new TauriBridge();
    await bridge.openDocumentByPath('content://docs/legacy-7');

    const meta = bridge.getActiveDocumentMeta();
    expect(meta).toMatchObject({ sourcePath: null, format: 'docx', fileName: '보고서.doc' });
    expect(convertTargetFor(meta.fileName)).toBe('docx');

    await expect(bridge.saveDocumentFromCommand()).resolves.toBeNull();
    expect(saveMock).toHaveBeenCalledWith(expect.objectContaining({ defaultPath: '보고서.docx' }));
    expect(writeFileMock).not.toHaveBeenCalled();
  });

  it('falls back to sync cache and stored recent cache when Android content URI readFile fails', async () => {
    await hydrateDesktopPlatform(async () => 'android');
    const cacheContentUriSync = vi.fn(() => '/data/data/pkg/recent-cache/stream.hwp');
    (globalThis as { window?: unknown }).window = {
      __HOP_ANDROID__: { cacheContentUriSync },
    };
    const uri = 'content://stream-only/docs/1';
    readFileMock.mockRejectedValueOnce(new Error('No asset fd'));
    invokeMock
      .mockResolvedValueOnce(undefined)
      .mockResolvedValueOnce(new Uint8Array([11, 12, 13, 14]));

    const bridge = new TauriBridge();
    const streamResult = await bridge.openDocumentByPath(uri, { fileName: '스트림.hwp' });

    expect(cacheContentUriSync).toHaveBeenCalledWith(uri, '스트림.hwp');
    expect(invokeMock).toHaveBeenNthCalledWith(1, 'record_recent_document', {
      path: uri,
      fileName: '스트림.hwp',
      cachePath: '/data/data/pkg/recent-cache/stream.hwp',
    });
    expect(invokeMock).toHaveBeenNthCalledWith(2, 'read_recent_document_cache', { path: uri });
    expect(streamResult?.docInfo.pageCount).toBe(2);

    cacheContentUriSync.mockReturnValueOnce('');
    readFileMock.mockRejectedValueOnce(new Error('SecurityException'));
    invokeMock.mockReset();
    invokeMock
      .mockResolvedValueOnce(new Uint8Array([21, 22, 23]))
      .mockResolvedValueOnce(undefined);

    const cachedResult = await bridge.openDocumentByPath(uri, {
      fileName: '만료문서.hwp',
      cachePath: '/data/data/pkg/recent-cache/expired.hwp',
    });
    expect(invokeMock).toHaveBeenNthCalledWith(1, 'read_recent_document_cache', { path: uri });
    expect(invokeMock).toHaveBeenNthCalledWith(2, 'record_recent_document', {
      path: uri,
      fileName: '만료문서.hwp',
      cachePath: '/data/data/pkg/recent-cache/expired.hwp',
    });
    expect(cachedResult?.docInfo.pageCount).toBe(2);
  });

  it('normalizes file:// URIs before preparing local document open', async () => {
    const bridge = new TauriBridge();
    fsOpenMock.mockResolvedValue(readHandle([10, 20, 30]));
    invokeMock.mockResolvedValue(
      nativeOpenResult({
        docId: 'doc-file-uri',
        fileName: '내문서.hwp',
        sourcePath: '/storage/emulated/0/Download/내문서.hwp',
      }),
    );

    const loaded = await bridge.openDocumentByPath(
      'file:///storage/emulated/0/Download/%EB%82%B4%EB%AC%B8%EC%84%9C.hwp',
    );

    expect(invokeMock).toHaveBeenCalledWith('prepare_document_open', {
      path: '/storage/emulated/0/Download/내문서.hwp',
    });
    expect(loaded?.sourceBytes).toEqual(new Uint8Array([10, 20, 30]));
  });

  it('opens a real .docx file by path, sets sourceFormat to docx, and hydrates wasm', async () => {
    const docxXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:body><w:p><w:r><w:t>Hello from DOCX</w:t></w:r></w:p></w:body>' +
      '</w:document>';
    const docxBytes = await writeZipEntries([
      { name: 'word/document.xml', data: new TextEncoder().encode(docxXml) },
    ]);
    statMock.mockResolvedValueOnce({
      size: docxBytes.byteLength,
      isFile: true,
      mtime: new Date('2026-04-23T00:00:00.000Z'),
    }).mockResolvedValueOnce({
      size: docxBytes.byteLength,
      isFile: true,
      mtime: new Date('2026-04-23T00:00:00.000Z'),
    });
    fsOpenMock.mockResolvedValue(readHandle(docxBytes));
    invokeMock.mockResolvedValue(
      nativeOpenResult({
        docId: 'doc-docx',
        fileName: 'report.docx',
        sourcePath: '/tmp/report.docx',
        format: 'docx',
      }),
    );

    const bridge = new TauriBridge();
    const loaded = await bridge.openDocumentByPath('/tmp/report.docx');

    expect(loaded?.message).toBe('report.docx — 1페이지');
    expect(bridge.getSourceFormat()).toBe('docx');
    expect(bridge.getActiveDocumentMeta()).toMatchObject({
      docId: 'doc-docx',
      sourcePath: '/tmp/report.docx',
      format: 'docx',
      fileName: 'report.docx',
    });
    expect(
      (bridge as unknown as { doc: { getTextRange(s: number, p: number, a: number, b: number): string } }).doc.getTextRange(
        0,
        0,
        0,
        15,
      ),
    ).toBe('Hello from DOCX');
    await expect(bridge.renderDocumentPreview('/tmp/report.docx')).resolves.toBe('');
  });

  it('saves an open .docx document in-place via staged docx commands with valid OOXML zip bytes', async () => {
    const docxXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:body><w:p><w:r><w:t>Editable DOCX</w:t></w:r></w:p></w:body>' +
      '</w:document>';
    const docxBytes = await writeZipEntries([
      { name: 'word/document.xml', data: new TextEncoder().encode(docxXml) },
    ]);
    let writtenLen = docxBytes.byteLength;
    statMock.mockImplementation(async (path: string) => ({
      size: path.includes('.hop-docx-save-') ? writtenLen : docxBytes.byteLength,
      isFile: true,
      mtime: new Date('2026-04-23T00:00:00.000Z'),
    }));
    const write = {
      write: vi.fn(async (bytes: Uint8Array) => {
        writtenLen = bytes.byteLength;
        return bytes.byteLength;
      }),
      close: vi.fn(async () => undefined),
    };
    fsOpenMock.mockResolvedValueOnce(readHandle(docxBytes)).mockResolvedValueOnce(write);
    invokeMock.mockImplementation(async (command: string) => {
      if (command === 'prepare_document_open' || command === 'note_finder_recent_document' || command === 'record_recent_document') {
        return undefined;
      }
      if (command === 'open_document_tracking') {
        return nativeOpenResult({
          docId: 'doc-docx',
          fileName: 'report.docx',
          sourcePath: '/tmp/report.docx',
          format: 'docx',
        });
      }
      if (command === 'check_external_modification') return { changed: false };
      if (command === 'prepare_staged_docx_save') {
        writtenLen = 0;
        return '/tmp/report.docx.hop-docx-save-1.tmp';
      }
      if (command === 'commit_staged_docx_save') {
        return {
          docId: 'doc-docx',
          sourcePath: '/tmp/report.docx',
          format: 'docx',
          revision: 2,
          dirty: false,
          warnings: [],
        };
      }
      throw new Error(`unexpected command ${command}`);
    });

    const bridge = new TauriBridge();
    await bridge.openDocumentByPath('/tmp/report.docx');
    const saved = await bridge.saveDocumentFromCommand();

    expect(saved).toMatchObject({
      docId: 'doc-docx',
      sourcePath: '/tmp/report.docx',
      format: 'docx',
      revision: 2,
      dirty: false,
    });
    expect(invokeMock).toHaveBeenCalledWith('prepare_staged_docx_save', { targetPath: '/tmp/report.docx' });
    expect(invokeMock).toHaveBeenCalledWith('commit_staged_docx_save', expect.objectContaining({
      docId: 'doc-docx',
      stagedPath: '/tmp/report.docx.hop-docx-save-1.tmp',
      targetPath: '/tmp/report.docx',
    }));
    const written = write.write.mock.calls[0]?.[0] as Uint8Array;
    const entries = await readZipEntries(written);
    expect(entries.has('word/document.xml')).toBe(true);
    expect(new TextDecoder().decode(entries.get('word/document.xml'))).toContain('Editable DOCX');
  });

  it('converts between docx, hwp, and hwpx formats using saveDocumentAsFormatFromCommand', async () => {
    const bridge = new TauriBridge();
    applyOpenResult(bridge, nativeOpenResult({
      docId: 'doc-1',
      fileName: 'draft.hwp',
      sourcePath: '/tmp/draft.hwp',
      format: 'hwp',
    }));
    saveMock
      .mockResolvedValueOnce('/tmp/draft-out')
      .mockResolvedValueOnce('/tmp/draft-back')
      .mockResolvedValueOnce('/tmp/draft-back');
    let stagedSize = 0;
    statMock.mockImplementation(async () => ({
      size: stagedSize,
      isFile: true,
      mtime: new Date('2026-04-23T00:00:00.000Z'),
    }));
    const docxWrite = {
      write: vi.fn(async (bytes: Uint8Array) => {
        stagedSize = bytes.byteLength;
        return bytes.byteLength;
      }),
      close: vi.fn(async () => undefined),
    };
    const hwpWrite = {
      write: vi.fn(async (bytes: Uint8Array) => {
        stagedSize = bytes.byteLength;
        return bytes.byteLength;
      }),
      close: vi.fn(async () => undefined),
    };
    const hwpxWrite = {
      write: vi.fn(async (bytes: Uint8Array) => {
        stagedSize = bytes.byteLength;
        return bytes.byteLength;
      }),
      close: vi.fn(async () => undefined),
    };
    fsOpenMock
      .mockResolvedValueOnce(docxWrite)
      .mockResolvedValueOnce(hwpWrite)
      .mockResolvedValueOnce(hwpxWrite);
    invokeMock.mockImplementation(async (command: string, args: Record<string, unknown>) => {
      if (command === 'check_external_modification') return { changed: false };
      if (command === 'prepare_staged_docx_save') {
        stagedSize = 0;
        return '/tmp/draft-out.docx.tmp';
      }
      if (command === 'commit_staged_docx_save') {
        return { docId: 'doc-1', sourcePath: args.targetPath, format: 'docx', revision: 2, dirty: false, warnings: [] };
      }
      if (command === 'prepare_staged_hwp_save') {
        stagedSize = 0;
        return '/tmp/draft-back.hwp.tmp';
      }
      if (command === 'commit_staged_hwp_save') {
        return { docId: 'doc-1', sourcePath: args.targetPath, format: 'hwp', revision: 3, dirty: false, warnings: [] };
      }
      if (command === 'prepare_staged_hwpx_save') {
        stagedSize = 0;
        return '/tmp/draft-back.hwpx.tmp';
      }
      if (command === 'commit_staged_hwpx_save') {
        return { docId: 'doc-1', sourcePath: args.targetPath, format: 'hwpx', revision: 4, dirty: false, warnings: [] };
      }
      if (command === 'note_finder_recent_document') return undefined;
      throw new Error(`unexpected command ${command}`);
    });

    const savedDocx = await bridge.saveDocumentAsFormatFromCommand('docx');
    expect(saveMock).toHaveBeenNthCalledWith(1, {
      defaultPath: 'draft.docx',
      filters: [{ name: 'DOCX 문서', extensions: ['docx'] }],
    });
    expect(savedDocx?.format).toBe('docx');
    expect(bridge.getSourceFormat()).toBe('docx');

    const savedHwp = await bridge.saveDocumentAsFormatFromCommand('hwp');
    expect(saveMock).toHaveBeenNthCalledWith(2, {
      defaultPath: 'draft-out.hwp',
      filters: [{ name: 'HWP 문서', extensions: ['hwp'] }],
    });
    expect(savedHwp?.format).toBe('hwp');
    expect(bridge.getSourceFormat()).toBe('hwp');

    const savedHwpx = await bridge.saveDocumentAsFormatFromCommand('hwpx');
    expect(saveMock).toHaveBeenNthCalledWith(3, {
      defaultPath: 'draft-back.hwpx',
      filters: [{ name: 'HWPX 문서', extensions: ['hwpx'] }],
    });
    expect(savedHwpx?.format).toBe('hwpx');
    expect(bridge.getSourceFormat()).toBe('hwpx');
  });

  it('creates a blank docx document with createNewDocxDocumentAsync', async () => {
    const bridge = new TauriBridge();
    invokeMock.mockImplementation(async (command: string) => {
      if (command === 'create_document') {
        return nativeOpenResult({
          docId: 'new-docx-1',
          fileName: '새 문서.hwp',
          sourcePath: null,
          format: 'hwp',
        });
      }
      throw new Error(`unexpected command ${command}`);
    });

    const created = await bridge.createNewDocxDocumentAsync();

    expect(created?.message).toBe('새 문서.docx — 1페이지');
    expect(bridge.getSourceFormat()).toBe('docx');
    expect(bridge.getActiveDocumentMeta()).toMatchObject({
      docId: 'new-docx-1',
      sourcePath: null,
      format: 'docx',
      fileName: '새 문서.docx',
    });
  });

  it('opens and saves Android content:// docx URIs while preserving docx format', async () => {
    await hydrateDesktopPlatform(async () => 'android');
    const getDisplayName = vi.fn(() => '계약서.docx');
    (globalThis as { window?: unknown }).window = { __HOP_ANDROID__: { getDisplayName } };
    const docxXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:body><w:p><w:r><w:t>Android DOCX</w:t></w:r></w:p></w:body>' +
      '</w:document>';
    const docxBytes = await writeZipEntries([
      { name: 'word/document.xml', data: new TextEncoder().encode(docxXml) },
    ]);
    readFileMock.mockResolvedValueOnce(docxBytes);
    writeFileMock.mockResolvedValueOnce(undefined);
    invokeMock.mockResolvedValue(undefined);

    const bridge = new TauriBridge();
    const uri = 'content://com.android.providers.downloads/document/99';
    const loaded = await bridge.openDocumentByPath(uri);

    expect(loaded?.message).toBe('계약서.docx — 1페이지');
    expect(bridge.getSourceFormat()).toBe('docx');

    const saved = await bridge.saveDocumentFromCommand();
    expect(saved).toMatchObject({
      sourcePath: uri,
      format: 'docx',
      revision: 1,
      dirty: false,
    });
    const written = writeFileMock.mock.calls[0]?.[1] as Uint8Array;
    const entries = await readZipEntries(written);
    expect(entries.has('word/document.xml')).toBe(true);
    expect(new TextDecoder().decode(entries.get('word/document.xml'))).toContain('Android DOCX');
  });

  it('routes .pptx files opened via openDocumentByPath to the presentation workspace event', async () => {
    const bridge = new TauriBridge();
    const dispatched: Array<{ type: string; detail: { bytes: Uint8Array; fileName: string } }> = [];
    (globalThis as { window?: unknown }).window = {
      dispatchEvent: (ev: CustomEvent<{ bytes: Uint8Array; fileName: string }>) => {
        dispatched.push({ type: ev.type, detail: ev.detail });
        return true;
      },
    };
    const fakePptx = new Uint8Array([0x50, 0x4b, 0x03, 0x04]);
    statMock.mockResolvedValue({ size: fakePptx.byteLength, isFile: true, mtime: new Date('2026-04-23T00:00:00.000Z') });
    fsOpenMock.mockResolvedValueOnce(readHandle(fakePptx));

    const result = await bridge.openDocumentByPath('/tmp/deck.pptx');

    expect(result).toBeNull();
    expect(dispatched).toHaveLength(1);
    expect(dispatched[0]?.type).toBe('hop-open-presentation-bytes');
    expect(dispatched[0]?.detail.fileName).toBe('deck.pptx');
    expect(dispatched[0]?.detail.bytes).toEqual(fakePptx);
  });
});

function readHandle(bytes: ArrayLike<number>) {
  const data = bytes instanceof Uint8Array ? bytes : Uint8Array.from(bytes);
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

function getWasmMock(bridge: TauriBridge, name: 'loadDocumentMock' | 'createNewDocumentMock' | 'exportHwpMock') {
  return (bridge as unknown as Record<typeof name, ReturnType<typeof vi.fn>>)[name];
}
