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
});
