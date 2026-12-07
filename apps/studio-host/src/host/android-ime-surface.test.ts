import { afterEach, describe, expect, it, vi } from 'vitest';
import { hydrateDesktopPlatform, resetDesktopPlatformOverride } from '../core/platform';
import type { ImeInputHandler } from './android-ime-document';
import { mountAndroidImeSurface } from './android-ime-surface';

function fakeDom() {
  const createEl = (tag: string) => {
    const listeners = new Map<string, Set<(ev: Record<string, unknown>) => void>>();
    const el: {
      tagName: string;
      style: Record<string, string>;
      value: string;
      rows: number;
      wrap: string;
      spellcheck: boolean;
      tabIndex: number;
      inert: boolean;
      selectionStart: number;
      selectionEnd: number;
      parentElement: unknown;
      clientWidth: number;
      scrollTop: number;
      children: unknown[];
      defaultView?: unknown;
      activeElement?: unknown;
      documentElement?: unknown;
      ownerDocument?: unknown;
      createElement?: (childTag: string) => unknown;
      setAttribute: ReturnType<typeof vi.fn>;
      removeAttribute: ReturnType<typeof vi.fn>;
      setSelectionRange(start: number, end: number): void;
      focus: ReturnType<typeof vi.fn>;
      appendChild(child: { parentElement: unknown }): unknown;
      remove(): void;
      addEventListener(type: string, fn: (ev: Record<string, unknown>) => void): void;
      removeEventListener(type: string, fn: (ev: Record<string, unknown>) => void): void;
      dispatchEvent(ev: Record<string, unknown>): boolean;
      querySelector: (sel: string) => unknown;
    } = {
      tagName: tag.toUpperCase(),
      style: {} as Record<string, string>,
      value: '',
      rows: 1,
      wrap: 'off',
      spellcheck: true,
      tabIndex: 0,
      inert: false,
      selectionStart: 0,
      selectionEnd: 0,
      parentElement: null as unknown,
      clientWidth: 800,
      scrollTop: 0,
      children: [] as unknown[],
      setAttribute: vi.fn(),
      removeAttribute: vi.fn(),
      setSelectionRange(start: number, end: number) {
        this.selectionStart = start;
        this.selectionEnd = end;
      },
      focus: vi.fn(),
      appendChild(child) {
        child.parentElement = el;
        el.children.push(child);
        return child;
      },
      remove() {
        el.parentElement = null;
      },
      addEventListener(type: string, fn: (ev: Record<string, unknown>) => void) {
        let set = listeners.get(type);
        if (!set) {
          set = new Set();
          listeners.set(type, set);
        }
        set.add(fn);
      },
      removeEventListener(type: string, fn: (ev: Record<string, unknown>) => void) {
        listeners.get(type)?.delete(fn);
      },
      dispatchEvent(ev: Record<string, unknown>) {
        listeners.get(String(ev.type))?.forEach((fn) => fn(ev));
        return true;
      },
      querySelector: () => null,
    };
    return el;
  };

  const scrollContent = createEl('div');
  const container = createEl('div');
  container.appendChild(scrollContent);
  container.querySelector = (sel: string) => (sel === '#scroll-content' ? scrollContent : null);

  const doc = createEl('document');
  const win = {
    requestAnimationFrame: vi.fn(() => 1),
    cancelAnimationFrame: vi.fn(),
    visualViewport: null,
  };
  doc.defaultView = win;
  doc.activeElement = null;
  doc.documentElement = {
    classList: {
      add: vi.fn(),
      remove: vi.fn(),
    },
  };
  doc.createElement = (tag: string) => createEl(tag);
  container.ownerDocument = doc;
  return { doc, container, scrollContent };
}

function fakeHandler(): { ih: ImeInputHandler; onCompositionEnd: ReturnType<typeof vi.fn>; onInputBlurBound: ReturnType<typeof vi.fn>; setDocText: (t: string) => void } {
  let text = '안녕';
  const onCompositionEnd = vi.fn(function (this: ImeInputHandler) {
    text = `${text}${this.textarea.value}`;
    this.isComposing = false;
    this.textarea.value = '';
  });
  const onInputBlurBound = vi.fn();
  const ih = {
    textarea: {
      value: '',
      setAttribute: vi.fn(),
      removeAttribute: vi.fn(),
      focus: vi.fn(),
    } as unknown as HTMLTextAreaElement,
    isComposing: false,
    _pendingNavAfterIME: null,
    cursor: {
      getPosition: () => ({ sectionIndex: 0, paragraphIndex: 0, charOffset: text.length }),
      getRect: () => ({ pageIndex: 0, x: 20, y: 30, height: 16 }),
      hasSelection: () => false,
      getSelectionOrdered: () => null,
      clearSelection: () => {},
      setAnchor: () => {},
      moveTo: () => {},
    },
    wasm: {
      getParagraphLength: () => text.length,
      getTextRange: (_s: number, _p: number, off: number, count: number) => text.slice(off, off + count),
      getCellParagraphLength: () => 0,
      getCellParagraphLengthByPath: () => 0,
      getTextInCell: () => '',
      getTextInCellByPath: () => '',
    },
    viewportManager: { getZoom: () => 1 },
    virtualScroll: { getPageLeftResolved: () => 0, getPageOffset: () => 0 },
    isActive: () => true,
    onCompositionStart() {
      this.isComposing = true;
    },
    onInput() {},
    onCompositionEnd,
    handleDocumentNavigationKey: vi.fn(),
    updateCaret: vi.fn(),
    onKeyDownBound: vi.fn(),
    onCopyBound: vi.fn(() => false),
    onCutBound: vi.fn(),
    onPasteBound: vi.fn(),
    onInputBlurBound,
  };
  return {
    ih: ih as unknown as ImeInputHandler,
    onCompositionEnd,
    onInputBlurBound,
    setDocText: (next: string) => { text = next; },
  };
}

describe('mountAndroidImeSurface blur recovery', () => {
  afterEach(() => {
    resetDesktopPlatformOverride();
  });

  it('commits active composition on surface blur so syncFromDocument never gets stuck', async () => {
    await hydrateDesktopPlatform(async () => 'android');
    const { container } = fakeDom();
    const { ih, onCompositionEnd, onInputBlurBound, setDocText } = fakeHandler();
    const eventBus = { on: () => () => {} };

    const controller = mountAndroidImeSurface(
      container as unknown as HTMLElement,
      ih,
      eventBus,
    );
    expect(controller).not.toBeNull();
    controller!.refresh();

    const surface = controller!.surface as unknown as Record<string, unknown> & {
      value: string;
      selectionStart: number;
      selectionEnd: number;
      dispatchEvent(ev: Record<string, unknown>): boolean;
    };
    surface.dispatchEvent({ type: 'compositionstart' });
    surface.value = '안녕하';
    surface.selectionStart = 3;
    surface.selectionEnd = 3;
    surface.dispatchEvent({ type: 'input' });
    expect(controller!.isComposing()).toBe(true);

    surface.dispatchEvent({ type: 'blur' });
    expect(onCompositionEnd).toHaveBeenCalledTimes(1);
    expect(onInputBlurBound).toHaveBeenCalledTimes(1);
    expect(controller!.isComposing()).toBe(false);

    setDocText('안녕하!');
    controller!.refresh();
    expect(surface.value).toBe('안녕하!');

    controller!.dispose();
  });
});
