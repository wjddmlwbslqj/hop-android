/**
 * State machine of the object format painter (pure). The host owns the DOM and the history, this owns the rules:
 *
 *   idle --pick(style)--> armed (one shot) --apply--> idle
 *                         armed (sticky)   --apply--> armed   (until cancel)
 *   armed --cancel--> idle
 *
 *   pick(style, { sticky })   arm with the copied style (replaces a style that was already armed)
 *   apply(target)             what clicking `target` does: 'applied' (with the new element), 'same' (nothing to change),
 *                             'incompatible' (a table onto a text box ...: stays armed), 'locked' (stays armed),
 *                             'idle' (not armed)
 *   toggle(pickSource)        the ribbon button: armed -> cancel; a quick second press (<= `doubleMs`) makes it sticky;
 *                             idle -> pick the source (false when there is none)
 */
import { applyElementStyle, canApplyElementStyle, pickElementStyle, type ElementStyle } from './format-copy';
import type { SlideElement } from './slide-model';

export type PainterApply =
  | { status: 'applied'; next: SlideElement }
  | { status: 'same' | 'incompatible' | 'locked' | 'idle' };

export interface FormatPainter {
  isArmed(): boolean;
  isSticky(): boolean;
  /** the copied style (a private deep copy) or null */
  style(): ElementStyle | null;
  pick(source: SlideElement, opts?: { sticky?: boolean }): boolean;
  setSticky(sticky: boolean): void;
  cancel(): boolean;
  apply(target: SlideElement): PainterApply;
  /** Ribbon / command semantics, see the header. Returns the state after the call. */
  toggle(source: SlideElement | null, now?: number): 'armed' | 'sticky' | 'idle' | 'refused';
  /** number of successful applications since the painter was armed */
  applied(): number;
}

export const PAINTER_DOUBLE_MS = 420;

export function createFormatPainter(doubleMs = PAINTER_DOUBLE_MS): FormatPainter {
  let style: ElementStyle | null = null;
  let sticky = false;
  let armedAt = 0;
  let applied = 0;

  const reset = () => {
    style = null;
    sticky = false;
    armedAt = 0;
    applied = 0;
  };

  const self: FormatPainter = {
    isArmed: () => style !== null,
    isSticky: () => style !== null && sticky,
    style: () => (style ? (JSON.parse(JSON.stringify(style)) as ElementStyle) : null),
    applied: () => applied,
    pick(source, opts) {
      if (!source) return false;
      style = pickElementStyle(source);
      sticky = Boolean(opts?.sticky);
      armedAt = Date.now();
      applied = 0;
      return true;
    },
    setSticky(value) {
      if (style) sticky = value;
    },
    cancel() {
      const was = style !== null;
      reset();
      return was;
    },
    apply(target) {
      if (!style) return { status: 'idle' };
      if (target.locked) return { status: 'locked' };
      if (!canApplyElementStyle(target, style)) return { status: 'incompatible' };
      const next = applyElementStyle(target, style);
      if (!sticky) reset();
      else applied += 1;
      if (next === target) return { status: 'same' };
      return { status: 'applied', next };
    },
    toggle(source, now = Date.now()) {
      if (style) {
        if (!sticky && now - armedAt <= doubleMs) {
          sticky = true;
          return 'sticky';
        }
        reset();
        return 'idle';
      }
      if (!source || !self.pick(source)) return 'refused';
      armedAt = now;
      return 'armed';
    },
  };
  return self;
}
