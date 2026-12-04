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
