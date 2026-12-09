/**
 * Text polish of the slide host: font family / size of the selected text objects and the object format painter.
 *
 * Contract (same as slide-host-edit.ts): `state.beforeMutate()` first = ONE undo step, mutate, `sync()` last. The deck
 * is REPLACED on undo / redo / open, so nothing here keeps a deck, slide or element: only ids.
 *
 * Painter: `toggleFormatPainter` arms it with the selected element's style (`pickElementStyle`); while armed the canvas
 * hands every element press to `onToolPointer`, which applies the style (`applyElementStyle`) as one history step. The
 * state machine is `model/format-painter.ts`; Esc cancels (window listener, text fields keep their own Esc).
 */
import { showToast } from '@/upstream/ui';
import { REGISTERED_FONTS } from '../../core/font-catalog';
import { getDetectedOSFonts } from '../../core/font-loader';
import { t } from '../../hop-i18n';
import { createFormatPainter } from '../model/format-painter';
import { buildFontGroups, collectDeckFontFamilies, resolveFontValue, type FontGroup } from '../model/slide-fonts';
import { describeFormatState, type SlideFormatState } from '../model/slide-format-state';
import type { SlideElement } from '../model/slide-model';
import { applyFontFamily, applyFontSize, clampFontSize, isTextStyled, parseFontSizeInput } from '../model/slide-text-style';
import { getSlideTheme } from '../model/themes';
import type { SlideHostState } from './slide-host-state';
import { shouldIgnoreKeyTarget, type KeyTargetLike } from './slide-key-guard';
import type { RibbonTextControls } from './slide-ribbon-polish';
import type { TextControlsHost } from './slide-text-controls';

export interface SlidePolishDeps {
  state: SlideHostState;
  /** full re-render (`syncAll`) */
  sync: () => void;
  /** chrome-only refresh (`syncChrome`): ribbon pressed states, inspector */
  syncChrome: () => void;
  isActive: () => boolean;
  /**
   * Commit the inline text editor (when one is open) BEFORE a mutation re-renders the stage; the returned function
   * re-opens it afterwards, caret at the end. Null when no editor is open.
   */
  suspendEditor: () => (() => void) | null;
}

export interface SlidePolish {
  mount(parts: { root: HTMLElement; statusBar: HTMLElement }): void;
  ribbon: { textControls: RibbonTextControls };
  inspector: { textControls: TextControlsHost };
  /** canvas hook: true when the press was consumed by the armed painter */
  onToolPointer(elementId: string, ev: Pick<PointerEvent, 'button' | 'pointerType'>): boolean;
  painterState(): { armed: boolean; sticky: boolean };
  cancelPainter(): boolean;
  /** `runCommand` handlers of the polish ids */
  commands: {
    fontFamily(arg?: string | number): boolean;
    fontSize(arg?: string | number): boolean;
    formatPainter(arg?: string | number): boolean;
  };
  /** runs `fn` with the inline editor committed first and (for format commands) re-opened after */
  withEditor<T>(reopen: boolean, fn: () => T): T;
  formatState(): SlideFormatState;
  destroy(): void;
}

const toast = (message: string) => showToast({ message });

/** A phone has no Esc key: touch devices get the hint that names the button instead. */
const isTouchPrimary = (): boolean => typeof matchMedia === 'function' && matchMedia('(pointer: coarse)').matches;
const painterHintKey = (sticky: boolean): string => {
  if (isTouchPrimary()) return sticky ? 'hop.slidePolish.painterHintStickyTouch' : 'hop.slidePolish.painterHintTouch';
  return sticky ? 'hop.slidePolish.painterHintSticky' : 'hop.slidePolish.painterHint';
};

export function createSlidePolish(deps: SlidePolishDeps): SlidePolish {
  const { state } = deps;
  const painter = createFormatPainter();
  let rootEl: HTMLElement | null = null;
  let hint: HTMLElement | null = null;

  /** ids of the selected text / shape elements that live on the active slide */
  const selectedTextIds = (): string[] => {
    const slide = state.getSlide();
    return state.getSelection().elementIds.filter((id) => isTextStyled(slide.elements.find((el) => el.id === id)));
  };

  const withEditor = <T,>(reopen: boolean, fn: () => T): T => {
    const restore = deps.suspendEditor();
    const out = fn();
    if (reopen) restore?.();
    return out;
  };

  /** Applies `change` to the selected text elements as ONE history step; no step when nothing would change. */
  const mutateText = (change: (el: SlideElement) => boolean): boolean => {
    const ids = selectedTextIds();
    if (ids.length === 0) return false;
    const probe = (id: string) => {
      const el = state.getSlide().elements.find((item) => item.id === id);
      return Boolean(el) && change(JSON.parse(JSON.stringify(el)) as SlideElement);
    };
    withEditor(true, () => {
      if (!ids.some(probe)) return;
      state.beforeMutate();
      for (const id of ids) {
        const el = state.getSlide().elements.find((item) => item.id === id);
        if (el) change(el);
      }
      deps.sync();
    });
    return true;
  };

  const setFontFamily = (value: string): boolean => {
    const family = resolveFontValue(value, getSlideTheme(state.getDeck().themeId));
    return family !== '' && mutateText((el) => applyFontFamily(el, family));
  };
  const setFontSize = (size: number): boolean => {
    if (!Number.isFinite(size)) return false;
    const next = clampFontSize(size);
    return mutateText((el) => applyFontSize(el, next));
  };
  const getFontGroups = (): FontGroup[] => {
    const deck = state.getDeck();
    return buildFontGroups({
      theme: getSlideTheme(deck.themeId),
      deckFamilies: collectDeckFontFamilies(deck),
      registered: REGISTERED_FONTS,
      detected: getDetectedOSFonts(),
    });
  };

  const painterState = () => ({ armed: painter.isArmed(), sticky: painter.isSticky() });

  const refreshPainterUi = () => {
    const { armed, sticky } = painterState();
    rootEl?.classList.toggle('is-painter-armed', armed);
    rootEl?.classList.toggle('is-painter-sticky', sticky);
    if (hint) {
      hint.hidden = !armed;
      hint.textContent = armed ? t(painterHintKey(sticky)) : '';
    }
    deps.syncChrome();
  };

  const cancelPainter = (): boolean => {
    const was = painter.cancel();
    if (was) refreshPainterUi();
    return was;
  };

  const toggleFormatPainter = (sticky = false): boolean => {
    const source = state.getSelectedElement();
    if (!painter.isArmed() && !source) {
      toast(t('hop.slidePolish.painterNeedsObject'));
      return false;
    }
    if (sticky) {
      if (!source || !painter.pick(source, { sticky: true })) return false;
    } else if (painter.toggle(source) === 'refused') {
      return false;
    }
    refreshPainterUi();
    return true;
  };

  const applyPainted = (id: string, next: SlideElement) => {
    state.beforeMutate();
    const slide = state.getSlide();
    const at = slide.elements.findIndex((el) => el.id === id);
    if (at >= 0) slide.elements[at] = next;
    state.setSelectedId(id);
    deps.sync();
  };

  const onToolPointer: SlidePolish['onToolPointer'] = (elementId, ev) => {
    if (!painter.isArmed()) return false;
    if (ev.pointerType === 'mouse' && ev.button !== 0) return false;
    const target = state.getSlide().elements.find((el) => el.id === elementId);
    if (!target) return false;
    const result = painter.apply(target);
    if (result.status === 'applied') applyPainted(elementId, result.next);
    else if (result.status === 'incompatible') toast(t('hop.slidePolish.painterIncompatible'));
    else if (result.status === 'locked') toast(t('hop.slidePolish.painterLocked'));
    else if (result.status === 'same') {
      state.setSelectedId(elementId);
      deps.syncChrome();
    }
    refreshPainterUi();
    return true;
  };

  const onKeyDown = (e: KeyboardEvent) => {
    if (e.key !== 'Escape' || !painter.isArmed() || !deps.isActive()) return;
    if (document.querySelector('.hop-sl-popover') || shouldIgnoreKeyTarget(e.target as KeyTargetLike | null)) return;
    e.preventDefault();
    cancelPainter();
  };
  window.addEventListener('keydown', onKeyDown);

  const visibleControl = (action: string): HTMLElement | null => {
    const nodes = Array.from(document.querySelectorAll<HTMLElement>(`[data-sl-action="${action}"]`));
    return nodes.find((n) => !(n as HTMLButtonElement).disabled && n.getClientRects().length > 0) ?? null;
  };

  const textControls: TextControlsHost = { setFontFamily: (v) => { setFontFamily(v); }, setFontSize: (s) => { setFontSize(s); }, getFontGroups };
  return {
    mount(parts) {
      rootEl = parts.root;
      hint = document.createElement('span');
      hint.className = 'hop-sl-painter-hint';
      hint.setAttribute('role', 'status');
      hint.hidden = true;
      parts.statusBar.insertBefore(hint, parts.statusBar.children[1] ?? null);
    },
    ribbon: { textControls: { ...textControls, toggleFormatPainter: () => { toggleFormatPainter(); } } },
    inspector: { textControls },
    onToolPointer,
    painterState,
    cancelPainter,
    commands: {
      fontFamily(arg) {
        if (typeof arg === 'string' && arg.trim() !== '') return setFontFamily(arg);
        if (selectedTextIds().length === 0) return false;
        const control = visibleControl('font-family');
        control?.click();
        return Boolean(control);
      },
      fontSize(arg) {
        const size = typeof arg === 'number' ? arg : typeof arg === 'string' ? parseFontSizeInput(arg) : null;
        if (size !== null && size !== undefined) return setFontSize(size);
        if (selectedTextIds().length === 0) return false;
        const control = visibleControl('font-size');
        control?.focus();
        return Boolean(control);
      },
      formatPainter(arg) {
        if (arg === 'cancel') return cancelPainter();
        return toggleFormatPainter(arg === 'sticky');
      },
    },
    withEditor,
    formatState: () => describeFormatState(state.getDeck(), state.getSelectedId(), {
      canUndo: state.canUndo(),
      canRedo: state.canRedo(),
      painterArmed: painter.isArmed(),
    }),
    destroy() {
      window.removeEventListener('keydown', onKeyDown);
      hint?.remove();
      painter.cancel();
    },
  };
}
