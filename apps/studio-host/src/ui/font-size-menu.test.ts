import { afterEach, describe, expect, it, vi } from 'vitest';
import { FONT_SIZE_PRESETS, fontSizeMenuValues } from './font-size-menu';
import { mountStyleBarPin, STYLE_BAR_PINNED_CLASS } from './style-bar-pin';

vi.mock('../styles/style-bar-pin.css', () => ({}));

describe('font size menu values', () => {
  it('lists presets from 8 to 72 pt', () => {
    expect(FONT_SIZE_PRESETS[0]).toBe(8);
    expect(FONT_SIZE_PRESETS[FONT_SIZE_PRESETS.length - 1]).toBe(72);
    expect(fontSizeMenuValues(10)).toEqual(FONT_SIZE_PRESETS);
  });

  it('adds the current size in order when it is not a preset', () => {
    const values = fontSizeMenuValues(10.5);
    expect(values).toContain(10.5);
    expect(values.indexOf(10.5)).toBe(values.indexOf(10) + 1);
    expect(fontSizeMenuValues(Number.NaN)).toEqual(FONT_SIZE_PRESETS);
    expect(fontSizeMenuValues(100)).toEqual([...FONT_SIZE_PRESETS, 100]);
  });
});

describe('style bar pin', () => {
  afterEach(() => {
    vi.unstubAllGlobals();
    vi.useRealTimers();
  });

  function fakeStyleBar() {
    const classes = new Set<string>();
    const listeners = new Map<string, () => void>();
    const doc = { body: {}, activeElement: null as unknown };
    const inside = { id: 'font-size' };
    let openHost: unknown = null;
    const bar = {
      ownerDocument: doc,
      classList: {
        contains: (c: string) => classes.has(c),
        toggle: (c: string, force: boolean) => (force ? classes.add(c) : classes.delete(c)),
        remove: (c: string) => classes.delete(c),
      },
      contains: (node: unknown) => node === inside,
      querySelector: (sel: string) => (sel === '.open' ? openHost : null),
      addEventListener: (type: string, fn: () => void) => listeners.set(type, fn),
      removeEventListener: (type: string) => listeners.delete(type),
    };
    return { bar, doc, inside, listeners, classes, setOpen: (v: unknown) => { openHost = v; } };
  }

  it('pins while the size box has focus or a style bar menu is open', () => {
    vi.useFakeTimers();
    const { bar, doc, inside, listeners, classes, setOpen } = fakeStyleBar();
    const unpin = mountStyleBarPin(bar as unknown as HTMLElement);
    expect(classes.has(STYLE_BAR_PINNED_CLASS)).toBe(false);

    doc.activeElement = inside;
    listeners.get('focusin')!();
    expect(classes.has(STYLE_BAR_PINNED_CLASS)).toBe(true);

    doc.activeElement = doc.body;
    setOpen({});
    listeners.get('focusout')!();
    vi.runAllTimers();
    expect(classes.has(STYLE_BAR_PINNED_CLASS)).toBe(true);

    setOpen(null);
    listeners.get('focusout')!();
    vi.runAllTimers();
    expect(classes.has(STYLE_BAR_PINNED_CLASS)).toBe(false);
    unpin();
  });
});
