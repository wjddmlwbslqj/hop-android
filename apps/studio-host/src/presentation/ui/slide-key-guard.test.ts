import { describe, expect, it } from 'vitest';
import { isComposingKeyEvent, isSlideModalOpen, KEY_OWNER_SELECTOR, shouldIgnoreKeyTarget, type KeyTargetLike } from './slide-key-guard';

/** Minimal element double: `closest` answers truthy for the selectors listed in `inside`. */
function target(over: Partial<KeyTargetLike> & { inside?: string[] } = {}): KeyTargetLike {
  const { inside = [], ...rest } = over;
  return {
    tagName: 'DIV',
    closest: (selector: string) => (inside.some((s) => selector.split(',').includes(s)) ? {} : null),
    ...rest,
  };
}

describe('shouldIgnoreKeyTarget', () => {
  it('lets the host handle keys when nothing is focused or a plain element is', () => {
    expect(shouldIgnoreKeyTarget(null)).toBe(false);
    expect(shouldIgnoreKeyTarget(undefined)).toBe(false);
    expect(shouldIgnoreKeyTarget(target())).toBe(false);
    expect(shouldIgnoreKeyTarget({ tagName: 'BODY' })).toBe(false);
  });

  it.each(['INPUT', 'TEXTAREA', 'SELECT', 'input', 'textarea'])('ignores native editable <%s>', (tagName) => {
    expect(shouldIgnoreKeyTarget(target({ tagName }))).toBe(true);
  });

  it('ignores contenteditable hosts and ARIA text boxes', () => {
    expect(shouldIgnoreKeyTarget(target({ isContentEditable: true }))).toBe(true);
    expect(shouldIgnoreKeyTarget(target({ getAttribute: (n) => (n === 'role' ? 'textbox' : null) }))).toBe(true);
    expect(shouldIgnoreKeyTarget(target({ inside: ['[contenteditable="true"]'] }))).toBe(true);
    expect(shouldIgnoreKeyTarget(target({ inside: ['[role="textbox"]'] }))).toBe(true);
  });

  it('ignores anything inside the side sheet pane (the embedded grid is a focusable div)', () => {
    expect(shouldIgnoreKeyTarget(target({ inside: ['.hop-ts-pane'] }))).toBe(true);
    expect(KEY_OWNER_SELECTOR.split(',')).toContain('.hop-ts-pane');
  });

  it('does not ignore a role other than textbox', () => {
    expect(shouldIgnoreKeyTarget(target({ getAttribute: () => 'button' }))).toBe(false);
  });
});

describe('isComposingKeyEvent', () => {
  it('detects IME composition by the flag or by the legacy 229 key code', () => {
    expect(isComposingKeyEvent({ isComposing: true })).toBe(true);
    expect(isComposingKeyEvent({ keyCode: 229 })).toBe(true);
    expect(isComposingKeyEvent({ isComposing: false, keyCode: 90 })).toBe(false);
    expect(isComposingKeyEvent({})).toBe(false);
  });
});

describe('isSlideModalOpen (slide-02)', () => {
  const rootWith = (present: string[]) => ({
    querySelector: (sel: string) => (sel.split(',').some((s) => present.includes(s.trim())) ? {} : null),
  });
  it('is true for any aria-modal dialog or slide modal backdrop', () => {
    expect(isSlideModalOpen(rootWith(['[aria-modal="true"]']))).toBe(true);
    expect(isSlideModalOpen(rootWith(['.hop-sl-modal-backdrop']))).toBe(true);
    expect(isSlideModalOpen(rootWith(['.hop-sl-dialog-backdrop']))).toBe(true);
  });
  it('is false without a modal (a non-modal popover does not count)', () => {
    expect(isSlideModalOpen(rootWith(['[role="dialog"]']))).toBe(false);
    expect(isSlideModalOpen(null)).toBe(false);
  });
});
