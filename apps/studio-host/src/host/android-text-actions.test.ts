import { afterEach, describe, expect, it } from 'vitest';
import { resetDesktopPlatformOverride } from '../core/platform';
import { mountAndroidTextActions, textActionCommand, toWebViewRect, unionRects } from './android-text-actions';

describe('android text actions helpers', () => {
  afterEach(() => {
    resetDesktopPlatformOverride();
    delete (globalThis as { window?: unknown }).window;
  });

  it('maps native menu actions to edit commands', () => {
    expect(textActionCommand('cut')).toBe('edit:cut');
    expect(textActionCommand('copy')).toBe('edit:copy');
    expect(textActionCommand('paste')).toBe('edit:paste');
    expect(textActionCommand('select-all')).toBe('edit:select-all');
  });

  it('unions visible selection rectangles', () => {
    expect(unionRects([])).toBeNull();
    expect(unionRects([
      { left: 10, top: 20, right: 50, bottom: 30 },
      { left: 0, top: 30, right: 40, bottom: 40 },
      { left: 5, top: 5, right: 5, bottom: 5 },
    ])).toEqual({ left: 0, top: 20, right: 50, bottom: 40 });
  });

  it('converts client rects to WebView CSS pixels under pinch zoom', () => {
    const rect = { left: 110, top: 220, right: 130, bottom: 240 };
    expect(toWebViewRect(rect, null)).toEqual(rect);
    expect(toWebViewRect(rect, { offsetLeft: 100, offsetTop: 200, scale: 2 })).toEqual({
      left: 20,
      top: 40,
      right: 60,
      bottom: 80,
    });
  });

  it('does not mount without the native bridge method', () => {
    const container = {} as HTMLElement;
    expect(mountAndroidTextActions(container, {} as never, { on: () => () => {} }, { dispatch: () => {} })).toBeNull();
  });
});
