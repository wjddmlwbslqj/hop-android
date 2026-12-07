import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { hydrateDesktopPlatform, resetDesktopPlatformOverride } from '@/core/platform';
import { insertCommands } from './insert';

const upstreamImageExecute = vi.hoisted(() => vi.fn());
const upstreamSymbolsExecute = vi.hoisted(() => vi.fn());
const showToastMock = vi.hoisted(() => vi.fn());
const optimizeImageMock = vi.hoisted(() => vi.fn());

vi.mock('@/upstream/commands', () => ({
  insertCommands: [
    { id: 'insert:image', label: '사진', shortcutLabel: 'Ctrl+K, I', execute: upstreamImageExecute },
    { id: 'insert:symbols', label: '문자표', shortcutLabel: 'Alt+F10', execute: upstreamSymbolsExecute },
    { id: 'insert:arrange-front', label: '맨 앞으로', execute: vi.fn() },
    { id: 'insert:arrange-forward', label: '앞으로', execute: vi.fn() },
    { id: 'insert:arrange-backward', label: '뒤로', execute: vi.fn() },
    { id: 'insert:arrange-back', label: '맨 뒤로', execute: vi.fn() },
  ],
}));

vi.mock('@/upstream/ui', () => ({
  showToast: showToastMock,
}));

vi.mock('../../core/image-optimizer', () => ({
  optimizeImageForDocument: optimizeImageMock,
}));

interface FakeFileInput {
  type: string;
  accept: string;
  files: File[];
  onchange: (() => Promise<void> | void) | null;
  click: ReturnType<typeof vi.fn>;
}

describe('insert command overrides', () => {
  let fakeInput: FakeFileInput;
  let caretRect: { left: number; top: number; width: number; height: number } | null;
  let scrollRect: { left: number; top: number; width: number; height: number } | null;

  beforeEach(() => {
    vi.clearAllMocks();
    resetDesktopPlatformOverride();
    caretRect = { left: 100, top: 200, width: 4, height: 16 };
    scrollRect = { left: 10, top: 20, width: 300, height: 400 };
    fakeInput = {
      type: '',
      accept: '',
      files: [],
      onchange: null,
      click: vi.fn(),
    };
    (globalThis as { document?: unknown }).document = {
      createElement: vi.fn(() => fakeInput),
      querySelector: vi.fn((selector: string) => {
        if (selector === '.caret' && caretRect) {
          return { getBoundingClientRect: () => caretRect };
        }
        return null;
      }),
      getElementById: vi.fn((id: string) => {
        if (id === 'scroll-container' && scrollRect) {
          return { getBoundingClientRect: () => scrollRect };
        }
        return null;
      }),
    };
  });

  afterEach(() => {
    vi.restoreAllMocks();
    resetDesktopPlatformOverride();
    delete (globalThis as { document?: unknown }).document;
  });

  it('preserves unrelated upstream insert commands and insert:image metadata', () => {
    expect(findCommand('insert:symbols').execute).toBe(upstreamSymbolsExecute);
    expect(findCommand('insert:image')).toMatchObject({
      label: '사진',
      shortcutLabel: 'Ctrl+K, I',
    });
  });

  it('optimizes and inserts images directly at the caret position on Android', async () => {
    await hydrateDesktopPlatform(async () => 'android');
    const prepared = {
      data: new Uint8Array([9, 8, 7]),
      ext: 'jpg',
      width: 1200,
      height: 800,
      fileName: 'photo.jpg',
      wasOptimized: true,
    };
    optimizeImageMock.mockResolvedValue(prepared);

    const inputHandler = {
      enterImagePlacementMode: vi.fn(),
      insertDroppedImageAtClientPoint: vi.fn(() => ({ ok: true })),
    };
    const services = createServices(inputHandler);

    await findCommand('insert:image').execute(services as never);

    expect(fakeInput.type).toBe('file');
    expect(fakeInput.accept).toBe('image/*');
    expect(fakeInput.click).toHaveBeenCalledOnce();

    const file = new File([new Uint8Array([1, 2, 3])], 'IMG_001.heic', { type: 'image/heic' });
    fakeInput.files = [file];
    await fakeInput.onchange?.();

    expect(optimizeImageMock).toHaveBeenCalledWith(file, { maxEdgePx: 1600 });
    expect(inputHandler.insertDroppedImageAtClientPoint).toHaveBeenCalledWith(
      prepared.data,
      'jpg',
      1200,
      800,
      'photo.jpg',
      102,
      208,
    );
    expect(inputHandler.enterImagePlacementMode).not.toHaveBeenCalled();
    expect(services.refreshDocumentStatus).toHaveBeenCalledOnce();
    expect(services.eventBus.emit).toHaveBeenCalledWith('desktop-status', '이미지 최적화 중...');
  });

  it('falls back to scroll container center on Android when the caret rect is empty', async () => {
    await hydrateDesktopPlatform(async () => 'android');
    caretRect = { left: 0, top: 0, width: 0, height: 0 };
    optimizeImageMock.mockResolvedValue({
      data: new Uint8Array([1, 2]),
      ext: 'png',
      width: 640,
      height: 480,
      fileName: 'clip.png',
      wasOptimized: false,
    });

    const inputHandler = {
      enterImagePlacementMode: vi.fn(),
      insertDroppedImageAtClientPoint: vi.fn(() => ({ ok: true })),
    };
    const services = createServices(inputHandler);

    await findCommand('insert:image').execute(services as never);
    fakeInput.files = [new File([new Uint8Array([1])], 'clip.png', { type: 'image/png' })];
    await fakeInput.onchange?.();

    expect(inputHandler.insertDroppedImageAtClientPoint).toHaveBeenCalledWith(
      new Uint8Array([1, 2]),
      'png',
      640,
      480,
      'clip.png',
      160,
      220,
    );
  });

  it('falls back to placement mode on Android when direct image insertion fails', async () => {
    await hydrateDesktopPlatform(async () => 'android');
    const prepared = {
      data: new Uint8Array([4, 5]),
      ext: 'jpg',
      width: 800,
      height: 600,
      fileName: 'fallback.jpg',
      wasOptimized: true,
    };
    optimizeImageMock.mockResolvedValue(prepared);

    const inputHandler = {
      enterImagePlacementMode: vi.fn(),
      insertDroppedImageAtClientPoint: vi.fn(() => ({ ok: false, error: 'no-hit' })),
    };
    const services = createServices(inputHandler);

    await findCommand('insert:image').execute(services as never);
    fakeInput.files = [new File([new Uint8Array([4])], 'fallback.jpg', { type: 'image/jpeg' })];
    await fakeInput.onchange?.();

    expect(inputHandler.enterImagePlacementMode).toHaveBeenCalledWith(
      prepared.data,
      'jpg',
      800,
      600,
      'fallback.jpg',
    );
    expect(showToastMock).toHaveBeenCalledOnce();
  });

  it('uses desktop 1920px cap and enters placement mode on desktop platforms', async () => {
    await hydrateDesktopPlatform(async () => 'linux');
    const prepared = {
      data: new Uint8Array([6, 7]),
      ext: 'png',
      width: 1920,
      height: 1080,
      fileName: 'desktop.png',
      wasOptimized: true,
    };
    optimizeImageMock.mockResolvedValue(prepared);

    const inputHandler = {
      enterImagePlacementMode: vi.fn(),
      insertDroppedImageAtClientPoint: vi.fn(() => ({ ok: true })),
    };
    const services = createServices(inputHandler);

    await findCommand('insert:image').execute(services as never);
    expect(fakeInput.accept).toBe('image/png,image/jpeg,image/gif,image/bmp,image/webp,image/heic,image/heif');

    const file = new File([new Uint8Array([6])], 'desktop.png', { type: 'image/png' });
    fakeInput.files = [file];
    await fakeInput.onchange?.();

    expect(optimizeImageMock).toHaveBeenCalledWith(file, { maxEdgePx: 1920 });
    expect(inputHandler.insertDroppedImageAtClientPoint).not.toHaveBeenCalled();
    expect(inputHandler.enterImagePlacementMode).toHaveBeenCalledWith(
      prepared.data,
      'png',
      1920,
      1080,
      'desktop.png',
    );
    expect(showToastMock).toHaveBeenCalledOnce();
  });

  it('reports optimization errors with a toast instead of throwing', async () => {
    await hydrateDesktopPlatform(async () => 'android');
    vi.spyOn(console, 'warn').mockImplementation(() => undefined);
    optimizeImageMock.mockRejectedValue(new Error('decode failed'));

    const inputHandler = {
      enterImagePlacementMode: vi.fn(),
      insertDroppedImageAtClientPoint: vi.fn(),
    };
    const services = createServices(inputHandler);

    await findCommand('insert:image').execute(services as never);
    fakeInput.files = [new File([new Uint8Array([0])], 'broken.jpg', { type: 'image/jpeg' })];
    await fakeInput.onchange?.();

    expect(services.refreshDocumentStatus).toHaveBeenCalledOnce();
    expect(showToastMock).toHaveBeenCalledWith({
      message: expect.stringContaining('decode failed'),
      durationMs: 6000,
    });
  });

  it('inserts staggered floating images on Android via WASM snapshot and selects the inserted image', async () => {
    await hydrateDesktopPlatform(async () => 'android');
    const prepared = {
      data: new Uint8Array([1, 2, 3]),
      ext: 'png',
      width: 400,
      height: 200,
      fileName: 'float.png',
      wasOptimized: false,
    };
    optimizeImageMock.mockResolvedValue(prepared);

    const existingImages: Array<{ type: string }> = [];
    const docSentinel = { id: 'wasm-doc' };
    const insertPictureSpy = vi.fn();
    const setPicturePropertiesSpy = vi.fn();
    const wasm = {
      doc: docSentinel,
      insertPicture(...args: unknown[]) {
        expect((this as { doc?: unknown }).doc).toBe(docSentinel);
        insertPictureSpy(...args);
        const idx = existingImages.length;
        existingImages.push({ type: 'image' });
        return { ok: true, paraIdx: 0, controlIdx: idx, logicalOffset: idx + 1 };
      },
      setPictureProperties(...args: unknown[]) {
        expect((this as { doc?: unknown }).doc).toBe(docSentinel);
        setPicturePropertiesSpy(...args);
      },
      getPageDef: () => ({ width: 59528, height: 84188, marginLeft: 8504, marginRight: 8504, marginTop: 8504, marginBottom: 8504 }),
      getPageControlLayout: () => ({ controls: existingImages }),
    };
    const insertPicture = insertPictureSpy;
    const setPictureProperties = setPicturePropertiesSpy;

    const enterPictureObjectSelectionDirect = vi.fn();
    const renderPictureObjectSelection = vi.fn();
    const inputHandler = {
      enterImagePlacementMode: vi.fn(),
      renderPictureObjectSelection,
      cursor: {
        getPosition: () => ({ sectionIndex: 0, paragraphIndex: 0, charOffset: 0 }),
        getRect: () => ({ pageIndex: 0 }),
        enterPictureObjectSelectionDirect,
      },
      executeOperation: vi.fn((desc: { operation: (w: unknown) => void }) => desc.operation(wasm)),
    };
    const services = { ...createServices(inputHandler), wasm };

    await findCommand('insert:image').execute(services as never);
    fakeInput.files = [new File([new Uint8Array([1])], 'first.png', { type: 'image/png' })];
    await fakeInput.onchange?.();

    await findCommand('insert:image').execute(services as never);
    fakeInput.files = [new File([new Uint8Array([2])], 'second.png', { type: 'image/png' })];
    await fakeInput.onchange?.();

    expect(insertPicture).toHaveBeenCalledTimes(2);
    expect(setPictureProperties).toHaveBeenNthCalledWith(
      1,
      0,
      0,
      0,
      expect.objectContaining({
        treatAsChar: false,
        vertRelTo: 'Paper',
        horzRelTo: 'Paper',
        vertAlign: 'Top',
        horzAlign: 'Left',
        textWrap: 'Square',
        allowOverlap: true,
        horzOffset: 8504 + 1500,
        vertOffset: 8504 + 1500,
      }),
    );
    expect(setPictureProperties).toHaveBeenNthCalledWith(
      2,
      0,
      0,
      1,
      expect.objectContaining({
        horzOffset: 8504 + 1500 + 2100,
        vertOffset: 8504 + 1500 + 2100,
      }),
    );
    expect(enterPictureObjectSelectionDirect).toHaveBeenLastCalledWith(
      0, 0, 1, 'image', undefined, undefined, undefined, undefined, undefined, undefined, false, 0,
    );
    expect(renderPictureObjectSelection).toHaveBeenCalledTimes(2);
  });

  it('executes insert:arrange-* across both picture/shape and table selections', () => {
    const arrangeFront = findCommand('insert:arrange-front');
    const arrangeBack = findCommand('insert:arrange-back');
    expect(arrangeFront.canExecute?.({ hasDocument: true, isFormMode: false, inPictureObjectSelection: false, inTableObjectSelection: true } as never)).toBe(true);
    expect(arrangeFront.canExecute?.({ hasDocument: true, isFormMode: true, inPictureObjectSelection: true, inTableObjectSelection: false } as never)).toBe(false);

    const setControlZOrderAt = vi.fn((..._args: unknown[]) => JSON.stringify({ ok: true, moved: true }));
    const setPictureProperties = vi.fn();
    const paperProps = { treatAsChar: false, vertRelTo: 'Paper', horzRelTo: 'Paper', textWrap: 'Square' };
    let order = 1;
    const wasm = {
      pageCount: 1,
      getParagraphCount: () => 1,
      getControlTextPositions: () => [0, 1],
      getPictureProperties: () => paperProps,
      getPageControlLayout: () => ({
        controls: [
          { type: 'image', secIdx: 0, paraIdx: 0, controlIdx: 0, plane: 2, zOrder: order, stableIndex: [0, 0, 0] },
          { type: 'image', secIdx: 0, paraIdx: 0, controlIdx: 1, plane: 2, zOrder: 2, stableIndex: [0, 0, 1] },
        ],
      }),
      setPictureProperties,
      doc: {
        setControlZOrderAt: vi.fn((...args: unknown[]) => {
          order = 5;
          return setControlZOrderAt(...args);
        }),
      },
    };
    const renderPictureObjectSelection = vi.fn();
    const executeOperation = vi.fn((desc: { operation: (w: unknown) => void }) => desc.operation(wasm));
    const ih = {
      getSelectedPictureRef: () => ({ sec: 0, ppi: 0, ci: 0, type: 'image', pageIndex: 0 }),
      renderPictureObjectSelection,
      cursor: {
        getPosition: () => ({ sectionIndex: 0, paragraphIndex: 0, charOffset: 0 }),
        enterPictureObjectSelectionDirect: vi.fn(),
      },
      executeOperation,
    };

    arrangeFront.execute({ ...createServices(ih), wasm } as never);
    expect(setControlZOrderAt).toHaveBeenCalledWith(0, 0, 'front');
    expect(executeOperation).toHaveBeenCalledOnce();
    expect(renderPictureObjectSelection).toHaveBeenCalledOnce();
    expect(showToastMock).not.toHaveBeenCalled();

    // Already on top: no undo step, no message.
    arrangeFront.execute({ ...createServices(ih), wasm } as never);
    expect(executeOperation).toHaveBeenCalledOnce();
    expect(showToastMock).not.toHaveBeenCalled();

    const renderTableObjectSelection = vi.fn();
    const tableIh = {
      renderTableObjectSelection,
      cursor: {
        getPosition: () => ({ sectionIndex: 0, paragraphIndex: 0, charOffset: 0 }),
        isInTableObjectSelection: () => true,
        getSelectedTableRef: () => ({ sec: 0, ppi: 0, ci: 2 }),
      },
      executeOperation: vi.fn((desc: { operation: (w: unknown) => void }) => desc.operation(wasm)),
    };
    arrangeBack.execute({ ...createServices(tableIh), wasm } as never);
    expect(renderTableObjectSelection).toHaveBeenCalledOnce();
    // The table is not stacked at page level here, so the user is told instead of nothing happening.
    expect(showToastMock).toHaveBeenCalledOnce();
  });

  it('moves a floating object across text-wrap planes and explains when an inline object cannot reorder', () => {
    const paperProps = { treatAsChar: false, vertRelTo: 'Paper', horzRelTo: 'Paper', textWrap: 'Square' };
    let targetPlane = 2;
    let targetZ = 0;
    const setPictureProperties = vi.fn((_sec: number, _ppi: number, _ci: number, props: Record<string, unknown>) => {
      if (props.textWrap === 'InFrontOfText') targetPlane = 3;
      return { ok: true };
    });
    const setControlZOrderAt = vi.fn((_paraInList: number, _ci: number, mode: string) => {
      if (mode === 'front') targetZ = 2;
      return '{"ok":true}';
    });
    const wasm = {
      pageCount: 1,
      getParagraphCount: () => 1,
      getControlTextPositions: () => [0, 1],
      getPictureProperties: () => ({ ...paperProps, textWrap: targetPlane === 3 ? 'InFrontOfText' : 'Square' }),
      setPictureProperties,
      getPageControlLayout: () => ({
        controls: [
          { type: 'image', secIdx: 0, paraIdx: 0, controlIdx: 0, plane: targetPlane, zOrder: targetZ },
          { type: 'image', secIdx: 0, paraIdx: 0, controlIdx: 1, plane: 3, zOrder: 1 },
        ],
      }),
      doc: { setControlZOrderAt },
    };
    const executeOperation = vi.fn(({ operation }) => operation(wasm));
    const ih = {
      getSelectedPictureRef: () => ({ sec: 0, ppi: 0, ci: 0, type: 'image', pageIndex: 0 }),
      renderPictureObjectSelection: vi.fn(),
      cursor: { enterPictureObjectSelectionDirect: vi.fn() },
      executeOperation,
    };

    findCommand('insert:arrange-front').execute({ ...createServices(ih), wasm } as never);
    expect(executeOperation).toHaveBeenCalledOnce();
    expect(setPictureProperties).toHaveBeenCalledWith(0, 0, 0, expect.objectContaining({ textWrap: 'InFrontOfText' }));
    expect(showToastMock).not.toHaveBeenCalled();

    const inlineWasm = {
      ...wasm,
      getPictureProperties: () => ({ treatAsChar: true }),
      doc: { setControlZOrderAt: vi.fn() },
    };
    const inlineExec = vi.fn();
    findCommand('insert:arrange-front').execute({
      ...createServices({ ...ih, executeOperation: inlineExec }),
      wasm: inlineWasm,
    } as never);
    expect(inlineExec).not.toHaveBeenCalled();
    expect(showToastMock).toHaveBeenCalledOnce();
  });
});

function findCommand(id: string) {
  const found = insertCommands.find((cmd) => cmd.id === id);
  if (!found) throw new Error(`missing command ${id}`);
  return found;
}

function createServices(inputHandler: unknown) {
  return {
    getInputHandler: () => inputHandler,
    refreshDocumentStatus: vi.fn(),
    eventBus: { emit: vi.fn() },
  };
}
