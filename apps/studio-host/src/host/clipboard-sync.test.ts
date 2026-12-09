import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { hydrateDesktopPlatform, resetDesktopPlatformOverride } from '@/core/platform';
import { mountClipboardSync } from './clipboard-sync';

type KeyHandler = (event: KeyboardEvent) => void;

function fakeElement(tagName: string, className = ''): HTMLElement {
  return {
    tagName,
    isContentEditable: false,
    classList: { contains: (name: string) => className.split(' ').includes(name) },
  } as unknown as HTMLElement;
}

function keyEvent(key: string, target: HTMLElement) {
  return {
    key,
    ctrlKey: true,
    metaKey: false,
    altKey: false,
    target,
    preventDefault: vi.fn(),
    stopImmediatePropagation: vi.fn(),
  };
}

describe('mountClipboardSync', () => {
  let handler: KeyHandler | null;

  beforeEach(async () => {
    handler = null;
    vi.stubGlobal('document', {
      addEventListener: (_type: string, fn: KeyHandler) => { handler = fn; },
      removeEventListener: vi.fn(),
    });
    await hydrateDesktopPlatform(async () => 'android');
  });

  afterEach(() => {
    vi.unstubAllGlobals();
    resetDesktopPlatformOverride();
  });

  it('handles Ctrl+C/X/V typed into the upstream editor textarea', () => {
    const textarea = fakeElement('TEXTAREA');
    const dispatch = vi.fn();
    mountClipboardSync({} as HTMLElement, { textarea }, { dispatch } as never);

    for (const [key, command] of [['c', 'edit:copy'], ['x', 'edit:cut'], ['v', 'edit:paste']]) {
      const event = keyEvent(key, textarea);
      handler!(event as unknown as KeyboardEvent);
      expect(event.preventDefault).toHaveBeenCalled();
      expect(dispatch).toHaveBeenLastCalledWith(command);
    }
  });

  it('handles the HOP hidden-textarea input surface and leaves other inputs alone', () => {
    const dispatch = vi.fn();
    mountClipboardSync({} as HTMLElement, {}, { dispatch } as never);

    handler!(keyEvent('c', fakeElement('DIV', 'hidden-textarea')) as unknown as KeyboardEvent);
    expect(dispatch).toHaveBeenCalledWith('edit:copy');

    const dialogInput = keyEvent('v', fakeElement('INPUT'));
    handler!(dialogInput as unknown as KeyboardEvent);
    expect(dialogInput.preventDefault).not.toHaveBeenCalled();
    expect(dispatch).toHaveBeenCalledTimes(1);
  });

  it('leaves Ctrl+C/X/V inside the diagram canvas pane to the pane (also on Android)', () => {
    const dispatch = vi.fn();
    mountClipboardSync({} as HTMLElement, {}, { dispatch } as never);
    const pane = { ...fakeElement('DIV'), closest: (selector: string) => (selector === '.hop-dc-pane' ? {} : null) } as unknown as HTMLElement;
    for (const key of ['c', 'x', 'v']) {
      const event = keyEvent(key, pane);
      handler!(event as unknown as KeyboardEvent);
      expect(event.preventDefault).not.toHaveBeenCalled();
    }
    expect(dispatch).not.toHaveBeenCalled();
  });

  it('leaves Ctrl+C/X/V alone while the sheet or slide workspace is on screen (Android too)', () => {
    for (const mode of ['spreadsheet', 'presentation'] as const) {
      const dispatch = vi.fn();
      const textarea = fakeElement('TEXTAREA');
      mountClipboardSync({} as HTMLElement, { textarea }, { dispatch } as never, () => mode);
      for (const key of ['c', 'x', 'v']) {
        // the focus can still sit on the hidden document input when the workspace switched
        for (const target of [textarea, fakeElement('DIV')]) {
          const event = keyEvent(key, target);
          handler!(event as unknown as KeyboardEvent);
          expect(event.preventDefault).not.toHaveBeenCalled();
          expect(event.stopImmediatePropagation).not.toHaveBeenCalled();
        }
      }
      expect(dispatch).not.toHaveBeenCalled();
    }
  });

  it('still routes the keys in the document workspace', () => {
    const dispatch = vi.fn();
    const textarea = fakeElement('TEXTAREA');
    mountClipboardSync({} as HTMLElement, { textarea }, { dispatch } as never, () => 'document');
    handler!(keyEvent('v', textarea) as unknown as KeyboardEvent);
    expect(dispatch).toHaveBeenCalledWith('edit:paste');
  });
});
