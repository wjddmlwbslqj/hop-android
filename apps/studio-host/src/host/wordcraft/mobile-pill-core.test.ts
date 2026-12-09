import { describe, expect, it, vi } from 'vitest';
import type { SlideFormatState } from '../../presentation/model/slide-format-state';
import type { SlideHostCommandId } from '../../presentation/ui/slide-host-types';
import type { AppMode } from '../bridges/app-mode';
import {
  buildSlidePillActions,
  PILL_MAX_WIDTH,
  shouldShowPill,
  SLIDE_PILL_ACTIONS,
  slidePillReserved,
  slidePillSuppressed,
  type PillVisibilityInput,
  type SlidePillHost,
} from './mobile-pill-core';

const base: PillVisibilityInput = { mode: 'document', docOpen: false, slideVisible: false, platform: 'linux', innerWidth: 1280, coarsePointer: false };

describe('shouldShowPill matrix', () => {
  const modes: AppMode[] = ['document', 'spreadsheet', 'presentation'];
  const platforms = ['android', 'ios', 'windows', 'macos', 'linux'];
  const widths = [390, PILL_MAX_WIDTH, PILL_MAX_WIDTH + 1, 1280];

  it('document workspace keeps its rules: a document is open and (touch platform or narrow window)', () => {
    for (const platform of platforms) {
      for (const innerWidth of widths) {
        for (const docOpen of [true, false]) {
          for (const coarsePointer of [true, false]) {
            const touch = platform === 'android' || platform === 'ios';
            const expected = docOpen && (touch || innerWidth <= PILL_MAX_WIDTH);
            expect(shouldShowPill({ ...base, mode: 'document', platform, innerWidth, docOpen, coarsePointer }), `${platform} ${innerWidth} open=${docOpen} coarse=${coarsePointer}`).toBe(expected);
          }
        }
      }
    }
  });

  // mob-07: a mouse on a narrow desktop window keeps the ribbon and the full canvas (no pill, no reserve)
  it('slide workspace: visible workspace and (android/ios or coarse pointer); width alone never shows it', () => {
    for (const platform of platforms) {
      for (const innerWidth of widths) {
        for (const slideVisible of [true, false]) {
          for (const coarsePointer of [true, false]) {
            const touch = platform === 'android' || platform === 'ios';
            const expected = slideVisible && (touch || coarsePointer);
            expect(shouldShowPill({ ...base, mode: 'presentation', platform, innerWidth, slideVisible, coarsePointer }), `${platform} ${innerWidth} vis=${slideVisible} coarse=${coarsePointer}`).toBe(expected);
          }
        }
      }
    }
  });

  it('the slide workspace ignores docOpen, the document ignores slideVisible', () => {
    expect(shouldShowPill({ ...base, mode: 'presentation', slideVisible: true, docOpen: false, platform: 'android' })).toBe(true);
    expect(shouldShowPill({ ...base, mode: 'document', slideVisible: true, docOpen: false, platform: 'android' })).toBe(false);
    expect(shouldShowPill({ ...base, mode: 'document', docOpen: true, slideVisible: false, platform: 'android' })).toBe(true);
  });

  it('is never shown in the sheet workspace', () => {
    for (const platform of platforms) {
      for (const innerWidth of widths) {
        expect(shouldShowPill({ ...base, mode: 'spreadsheet', docOpen: true, slideVisible: true, platform, innerWidth, coarsePointer: true })).toBe(false);
      }
    }
  });

  it('a suppressed typing context hides the slide bar only', () => {
    const slide = { ...base, mode: 'presentation' as const, slideVisible: true, platform: 'android', suppressed: true };
    expect(shouldShowPill(slide)).toBe(false);
    expect(shouldShowPill({ ...slide, suppressed: false })).toBe(true);
    expect(shouldShowPill({ ...base, mode: 'document', docOpen: true, platform: 'android', suppressed: true })).toBe(true);
  });

  it('survives NaN / missing widths', () => {
    expect(shouldShowPill({ ...base, mode: 'presentation', slideVisible: true, innerWidth: Number.NaN })).toBe(false);
    expect(shouldShowPill({ ...base, mode: 'presentation', slideVisible: true, innerWidth: Number.NaN, coarsePointer: true })).toBe(true);
  });

  it('mob-07: narrow desktop window with a fine pointer shows neither the slide pill nor its reserve', () => {
    const narrowMouse = { ...base, mode: 'presentation' as const, slideVisible: true, platform: 'linux', innerWidth: 700, coarsePointer: false };
    expect(shouldShowPill(narrowMouse)).toBe(false);
    expect(slidePillReserved(narrowMouse)).toBe(false);
    expect(PILL_MAX_WIDTH).toBe(820);
  });

  it('mob-10: a suppressed bar keeps its reserved row (no reflow on notes focus)', () => {
    const slide = { ...base, mode: 'presentation' as const, slideVisible: true, platform: 'android', suppressed: true };
    expect(shouldShowPill(slide)).toBe(false);
    expect(slidePillReserved(slide)).toBe(true);
  });
});

describe('slidePillSuppressed', () => {
  const none = { focusInSidePane: false, focusInFindBar: false, focusInOutline: false, focusInNotes: false, presenterOpen: false };
  it('is false without a typing context and true for each one', () => {
    expect(slidePillSuppressed(none)).toBe(false);
    for (const key of Object.keys(none) as Array<keyof typeof none>) expect(slidePillSuppressed({ ...none, [key]: true }), key).toBe(true);
  });
  it('slide-03: an open modal dialog suppresses the bar', () => {
    expect(slidePillSuppressed({ ...none, modalOpen: true })).toBe(true);
  });
});

function format(over: Partial<SlideFormatState> = {}): SlideFormatState {
  return {
    hasSelection: false, kind: null, text: null, bullet: false, numbered: false, canBullet: false,
    canUndo: false, canRedo: false, canDeleteSlide: false, slideIndex: 0, slideCount: 1, painterArmed: false,
    ...over,
  };
}
const style = (over: Record<string, unknown> = {}) => ({
  family: '맑은 고딕', familyMixed: false, size: 18, sizeMixed: false, bold: false, italic: false, underline: false, strikethrough: false, ...over,
});

function fakeHost(initial: SlideFormatState) {
  let current = initial;
  const listeners = new Set<() => void>();
  const runCommand = vi.fn((_id: SlideHostCommandId, _arg?: string | number) => true);
  const host: SlidePillHost = {
    isVisible: () => true,
    runCommand,
    getFormatState: () => current,
    onChange: (l) => { listeners.add(l); return () => { listeners.delete(l); }; },
  };
  return { host, runCommand, set: (next: SlideFormatState) => { current = next; listeners.forEach((l) => l()); }, listeners };
}

describe('buildSlidePillActions', () => {
  it('offers the documented actions in order', () => {
    const { host } = fakeHost(format());
    const ids = buildSlidePillActions(host, { openTellMe: () => true }).map((a) => a.id);
    expect(ids).toEqual(['undo', 'bold', 'italic', 'underline', 'strikethrough', 'font-down', 'font-up', 'bullet', 'slide-new', 'slide-duplicate', 'slide-delete', 'present', 'tell-me']);
    expect(new Set(ids).size).toBe(SLIDE_PILL_ACTIONS.length);
  });

  it('runs each action through the host command it names', () => {
    const { host, runCommand } = fakeHost(format({ text: style() }));
    const openTellMe = vi.fn(() => true);
    const actions = buildSlidePillActions(host, { openTellMe });
    for (const action of actions) action.run();
    expect(runCommand.mock.calls.map((c) => c[0])).toEqual([
      'undo', 'format.bold', 'format.italic', 'format.underline', 'format.strikethrough', 'format.fontDown', 'format.fontUp',
      'format.bullet', 'slide.new', 'slide.duplicate', 'slide.delete', 'present.current',
    ]);
    expect(openTellMe).toHaveBeenCalledTimes(1);
  });

  it('reports false when the host command does not apply', () => {
    const { host, runCommand } = fakeHost(format());
    runCommand.mockReturnValue(false);
    const bold = buildSlidePillActions(host, { openTellMe: () => true }).find((a) => a.id === 'bold')!;
    expect(bold.run()).toBe(false);
    const tellMe = buildSlidePillActions(host, { openTellMe: () => false }).find((a) => a.id === 'tell-me')!;
    expect(tellMe.run()).toBe(false);
  });

  it('reflects the selection: pressed toggles and enablement', () => {
    const f = fakeHost(format());
    const byId = () => Object.fromEntries(buildSlidePillActions(f.host, { openTellMe: () => true }).map((a) => [a.id, a.state()]));

    let s = byId();
    for (const id of ['bold', 'italic', 'underline', 'strikethrough', 'font-down', 'font-up', 'bullet']) expect(s[id], id).toEqual({ pressed: false, enabled: false });
    expect(s.undo.enabled).toBe(false);
    expect(s['slide-delete'].enabled).toBe(false);
    expect(s['slide-new']).toEqual({ pressed: false, enabled: true });
    expect(s.present.enabled).toBe(true);
    expect(s['tell-me'].enabled).toBe(true);

    f.set(format({ hasSelection: true, kind: 'text', text: style({ bold: true, strikethrough: true }), canBullet: true, bullet: true, canUndo: true, canDeleteSlide: true, slideCount: 3 }));
    s = byId();
    expect(s.bold).toEqual({ pressed: true, enabled: true });
    expect(s.italic).toEqual({ pressed: false, enabled: true });
    expect(s.strikethrough).toEqual({ pressed: true, enabled: true });
    expect(s.bullet).toEqual({ pressed: true, enabled: true });
    expect(s.undo.enabled).toBe(true);
    expect(s['slide-delete'].enabled).toBe(true);

    f.set(format({ hasSelection: true, kind: 'shape', text: style({ italic: true }), canBullet: false }));
    s = byId();
    expect(s.italic).toEqual({ pressed: true, enabled: true });
    expect(s.bullet.enabled).toBe(false);

    f.set(format({ hasSelection: true, kind: 'chart', text: null }));
    s = byId();
    expect(s.bold.enabled).toBe(false);
    expect(s['font-up'].enabled).toBe(false);
  });
});
