import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { setLocale } from '@/upstream/i18n';
import { runSlideCommand, slideCommandSpec, SLIDE_COMMAND_IDS } from '../slide-command-ids';
import { createSlideCommandRunner } from './slide-host-commands';
import { createSlideViewButtons } from './slide-ribbon-view';
import { createSlideViewModes, focusEscapeAction, type EscapeKeyLike, type SlideViewModeState } from './slide-view-modes';
import type { KeyTargetLike } from './slide-key-guard';

class FakeElement {
  className = '';
  textContent = '';
  title = '';
  type = '';
  hidden = false;
  dataset: Record<string, string> = {};
  children: FakeElement[] = [];
  attrs = new Map<string, string>();
  classes = new Set<string>();
  removed = false;
  private listeners = new Map<string, Array<() => void>>();

  readonly classList = {
    toggle: (name: string, force?: boolean) => {
      const on = force ?? !this.classes.has(name);
      if (on) this.classes.add(name);
      else this.classes.delete(name);
    },
    contains: (name: string) => this.classes.has(name),
  };

  append(...children: FakeElement[]): void {
    this.children.push(...children);
  }
  setAttribute(name: string, value: string): void {
    this.attrs.set(name, value);
  }
  getAttribute(name: string): string | null {
    return this.attrs.get(name) ?? null;
  }
  remove(): void {
    this.removed = true;
  }
  addEventListener(type: string, listener: () => void): void {
    this.listeners.set(type, [...(this.listeners.get(type) ?? []), listener]);
  }
  click(): void {
    this.listeners.get('click')?.forEach((l) => l());
  }
}

type KeyListener = (e: unknown) => void;

class FakeDocument {
  keydown = new Set<KeyListener>();
  createElement(): FakeElement {
    return new FakeElement();
  }
  addEventListener(type: string, listener: KeyListener): void {
    if (type === 'keydown') this.keydown.add(listener);
  }
  removeEventListener(type: string, listener: KeyListener): void {
    if (type === 'keydown') this.keydown.delete(listener);
  }
}

interface FakeKey extends EscapeKeyLike {
  preventDefault: ReturnType<typeof vi.fn>;
  stopPropagation: ReturnType<typeof vi.fn>;
}

function esc(over: Partial<EscapeKeyLike> = {}): FakeKey {
  return { key: 'Escape', target: { tagName: 'DIV' }, preventDefault: vi.fn(), stopPropagation: vi.fn(), ...over };
}

/** Element double whose `closest` answers truthy for the (trimmed) selectors listed in `inside`. */
function inside(...selectors: string[]): KeyTargetLike {
  return { tagName: 'DIV', closest: (sel: string) => (sel.split(',').some((s) => selectors.includes(s.trim())) ? {} : null) };
}

describe('focusEscapeAction', () => {
  const free = { presenterOpen: false, findOpen: false };

  it('exits focus mode on a plain Esc', () => {
    expect(focusEscapeAction(esc(), free)).toBe('exit-focus');
    expect(focusEscapeAction({ key: 'Escape' }, free)).toBe('exit-focus');
  });

  it('ignores other keys, handled events and IME composition', () => {
    expect(focusEscapeAction(esc({ key: 'Enter' }), free)).toBe('none');
    expect(focusEscapeAction(esc({ defaultPrevented: true }), free)).toBe('none');
    expect(focusEscapeAction(esc({ isComposing: true }), free)).toBe('none');
    expect(focusEscapeAction(esc({ keyCode: 229 }), free)).toBe('none');
  });

  it('leaves the key to the presenter', () => {
    expect(focusEscapeAction(esc(), { presenterOpen: true, findOpen: false })).toBe('none');
    expect(focusEscapeAction(esc({ target: inside('#hop-slide-presenter') }), free)).toBe('none');
  });

  it('closes an open find bar first, and leaves it alone when Esc is typed in it', () => {
    expect(focusEscapeAction(esc(), { presenterOpen: false, findOpen: true })).toBe('close-find');
    expect(focusEscapeAction(esc({ target: inside('.hop-sf-bar') }), { presenterOpen: false, findOpen: true })).toBe('none');
  });

  it.each(['INPUT', 'TEXTAREA', 'SELECT'])('leaves Esc to a focused <%s> (inline editing, cell editing, notes, find fields)', (tagName) => {
    expect(focusEscapeAction(esc({ target: { tagName } }), free)).toBe('none');
  });

  it('leaves Esc to contenteditable hosts, the side sheet and dialogs', () => {
    expect(focusEscapeAction(esc({ target: { tagName: 'DIV', isContentEditable: true } }), free)).toBe('none');
    expect(focusEscapeAction(esc({ target: inside('.hop-ts-pane') }), free)).toBe('none');
    expect(focusEscapeAction(esc({ target: inside('[role="dialog"]') }), free)).toBe('none');
    expect(focusEscapeAction(esc({ target: inside('.hop-sl-modal-backdrop') }), free)).toBe('none');
  });
});

describe('slide view modes controller', () => {
  let doc: FakeDocument;
  let root: FakeElement;
  let studio: FakeElement;
  let visible: boolean;
  let presenterOpen: boolean;
  let findOpen: boolean;
  const closeFind = vi.fn();
  const focusCanvas = vi.fn();

  const make = () =>
    createSlideViewModes({
      root: root as unknown as HTMLElement,
      studioRoot: () => studio as unknown as HTMLElement,
      isVisible: () => visible,
      isPresenterOpen: () => presenterOpen,
      isFindOpen: () => findOpen,
      closeFind: () => {
        findOpen = false;
        closeFind();
      },
      focusCanvas,
    });

  /** Delivers a key to every document-level keydown listener, like the capture-phase dispatch would. */
  const press = (key: FakeKey) => [...doc.keydown].forEach((l) => l(key));

  beforeEach(() => {
    doc = new FakeDocument();
    (globalThis as { document?: Document }).document = doc as unknown as Document;
    setLocale('en');
    root = new FakeElement();
    studio = new FakeElement();
    visible = true;
    presenterOpen = false;
    findOpen = false;
  });
  afterEach(() => {
    delete (globalThis as { document?: Document }).document;
  });

  it('keeps the state only in attributes of the workspace root', () => {
    const modes = make();
    expect(modes.isDark()).toBe(false);
    expect(modes.isFocus()).toBe(false);
    modes.setDark(true);
    expect(root.dataset.viewDark).toBe('true');
    expect(modes.isDark()).toBe(true);
    modes.setDark(false);
    expect(root.dataset).not.toHaveProperty('viewDark');
    expect(modes.isDark()).toBe(false);
    // somebody else flips the attribute: the controller reads it back, no cached copy
    root.dataset.viewDark = 'true';
    expect(modes.isDark()).toBe(true);
  });

  it('notifies once per real change and survives a faulty listener', () => {
    const modes = make();
    const seen: SlideViewModeState[] = [];
    modes.onChange(() => {
      throw new Error('observer bug');
    });
    const off = modes.onChange((s) => seen.push(s));
    modes.setDark(true);
    modes.setDark(true);
    modes.setFocus(true);
    modes.setFocus(true);
    expect(seen).toEqual([
      { dark: true, focus: false },
      { dark: true, focus: true },
    ]);
    off();
    modes.setDark(false);
    expect(seen).toHaveLength(2);
  });

  it('focus mode tags the workspace and the app root, shows the exit bar and listens for Esc', () => {
    const modes = make();
    expect(modes.exitBar.hidden).toBe(true);
    modes.setFocus(true);
    expect(root.dataset.viewFocus).toBe('true');
    expect(studio.dataset.slideFocus).toBe('true');
    expect(modes.exitBar.hidden).toBe(false);
    expect(doc.keydown.size).toBe(1);
    modes.setFocus(false);
    expect(root.dataset).not.toHaveProperty('viewFocus');
    expect(studio.dataset).not.toHaveProperty('slideFocus');
    expect(modes.exitBar.hidden).toBe(true);
    expect(doc.keydown.size).toBe(0);
    expect(focusCanvas).toHaveBeenCalledTimes(1);
  });

  it('ignores entering focus mode while the workspace is hidden (the flag would leak into the next show)', () => {
    visible = false;
    const modes = make();
    modes.setFocus(true);
    expect(modes.isFocus()).toBe(false);
    expect(studio.dataset).not.toHaveProperty('slideFocus');
    expect(doc.keydown.size).toBe(0);
    expect(modes.toggleFocus()).toBe(false);
  });

  it('toggles flip the state', () => {
    const modes = make();
    expect(modes.toggleDark()).toBe(true);
    expect(modes.isDark()).toBe(true);
    expect(modes.toggleFocus()).toBe(true);
    expect(modes.isFocus()).toBe(true);
    expect(modes.toggleFocus()).toBe(true);
    expect(modes.isFocus()).toBe(false);
  });

  it('Esc leaves focus mode and is consumed', () => {
    const modes = make();
    modes.setFocus(true);
    const key = esc();
    press(key);
    expect(modes.isFocus()).toBe(false);
    expect(key.preventDefault).toHaveBeenCalled();
    expect(key.stopPropagation).toHaveBeenCalled();
  });

  it('Esc is left alone while the presenter, a text field, the side sheet or an IME composition owns it', () => {
    const modes = make();
    modes.setFocus(true);
    presenterOpen = true;
    for (const key of [esc(), esc({ target: { tagName: 'TEXTAREA' } }), esc({ target: inside('.hop-ts-pane') }), esc({ isComposing: true })]) {
      press(key);
      expect(key.preventDefault).not.toHaveBeenCalled();
    }
    presenterOpen = false;
    for (const key of [esc({ target: { tagName: 'TEXTAREA' } }), esc({ target: inside('.hop-ts-pane') }), esc({ isComposing: true })]) {
      press(key);
      expect(key.preventDefault).not.toHaveBeenCalled();
    }
    expect(modes.isFocus()).toBe(true);
  });

  it('with the find bar open Esc closes the bar first, the next Esc leaves focus mode', () => {
    const modes = make();
    modes.setFocus(true);
    findOpen = true;
    press(esc());
    expect(closeFind).toHaveBeenCalledTimes(1);
    expect(modes.isFocus()).toBe(true);
    press(esc());
    expect(modes.isFocus()).toBe(false);
  });

  it('the exit button leaves focus mode and gives the canvas the keyboard back', () => {
    const modes = make();
    modes.setFocus(true);
    (modes.exitButton as unknown as FakeElement).click();
    expect(modes.isFocus()).toBe(false);
    expect(focusCanvas).toHaveBeenCalled();
    expect(modes.exitButton.textContent).toContain('Exit focus mode');
  });

  it('onHide ends focus mode (the app menu bar must not stay hidden) but keeps dark mode', () => {
    const modes = make();
    modes.setDark(true);
    modes.setFocus(true);
    modes.onHide();
    expect(modes.isFocus()).toBe(false);
    expect(studio.dataset).not.toHaveProperty('slideFocus');
    expect(modes.isDark()).toBe(true);
  });

  it('destroy removes every trace and the Esc listener', () => {
    const modes = make();
    modes.setFocus(true);
    modes.destroy();
    expect(root.dataset).not.toHaveProperty('viewFocus');
    expect(studio.dataset).not.toHaveProperty('slideFocus');
    expect(doc.keydown.size).toBe(0);
    expect((modes.exitBar as unknown as FakeElement).removed).toBe(true);
  });
});

describe('slide view buttons', () => {
  beforeEach(() => {
    (globalThis as { document?: Document }).document = new FakeDocument() as unknown as Document;
    setLocale('en');
  });
  afterEach(() => {
    delete (globalThis as { document?: Document }).document;
  });

  it('only exist when the host provides the callbacks', () => {
    expect(createSlideViewButtons({}).elements).toHaveLength(0);
    expect(createSlideViewButtons({ onToggleDarkMode: () => undefined }).elements).toHaveLength(1);
    expect(createSlideViewButtons({ onToggleDarkMode: () => undefined, onToggleFocusMode: () => undefined }).elements).toHaveLength(2);
  });

  it('mirror the mode state as is-active and aria-pressed', () => {
    const onDark = vi.fn();
    const onFocus = vi.fn();
    const buttons = createSlideViewButtons({ onToggleDarkMode: onDark, onToggleFocusMode: onFocus });
    const [dark, focus] = buttons.elements as unknown as FakeElement[];
    expect(dark?.getAttribute('aria-pressed')).toBe('false');
    expect(dark?.dataset.slAction).toBe('dark-mode');
    expect(focus?.dataset.slAction).toBe('focus-mode');
    buttons.sync({ dark: true, focus: false });
    expect(dark?.getAttribute('aria-pressed')).toBe('true');
    expect(dark?.classList.contains('is-active')).toBe(true);
    expect(focus?.getAttribute('aria-pressed')).toBe('false');
    expect(focus?.classList.contains('is-active')).toBe(false);
    dark?.click();
    focus?.click();
    expect(onDark).toHaveBeenCalledTimes(1);
    expect(onFocus).toHaveBeenCalledTimes(1);
  });
});

describe('slide:dark-mode / slide:focus-mode commands', () => {
  it('are in the command vocabulary and map to the view.dark / view.focus host commands', () => {
    expect(SLIDE_COMMAND_IDS).toContain('slide:dark-mode');
    expect(SLIDE_COMMAND_IDS).toContain('slide:focus-mode');
    expect(slideCommandSpec('slide:dark-mode').host).toBe('view.dark');
    expect(slideCommandSpec('slide:focus-mode').host).toBe('view.focus');
    const runCommand = vi.fn((_id: string) => true);
    expect(runSlideCommand({ runCommand }, 'slide:dark-mode')).toBe(true);
    expect(runSlideCommand({ runCommand }, 'slide:focus-mode')).toBe(true);
    expect(runCommand.mock.calls.map((c) => c[0])).toEqual(['view.dark', 'view.focus']);
  });

  it('runCommand toggles the modes and reports false when there is no view-mode controller or it cannot enter', () => {
    const base = {} as Parameters<typeof createSlideCommandRunner>[0];
    const toggleDark = vi.fn(() => true);
    const toggleFocus = vi.fn(() => false);
    const run = createSlideCommandRunner({ ...base, viewModes: { toggleDark, toggleFocus } });
    expect(run('view.dark')).toBe(true);
    expect(run('view.focus')).toBe(false);
    expect(toggleDark).toHaveBeenCalledTimes(1);
    expect(toggleFocus).toHaveBeenCalledTimes(1);
    const bare = createSlideCommandRunner(base);
    expect(bare('view.dark')).toBe(false);
    expect(bare('view.focus')).toBe(false);
  });
});
