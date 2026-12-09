/**
 * Mobile action bar ("pill"): when it is shown and what the slide workspace puts on it (pure, no DOM).
 *
 *   shouldShowPill        one decision for both workspaces: the document keeps its rules (a document is open and a
 *                         phone/tablet or a narrow window); the slide workspace shows it on touch devices only (a mouse
 *                         user on a narrow desktop window keeps the ribbon and the full canvas)
 *   slidePillSuppressed   typing contexts that own the keyboard (side sheet cell editor, find bar, outline editor, notes)
 *                         and open modal dialogs (the bar must not edit the deck behind a dialog)
 *   slidePillReserved     the bar's row stays reserved while it is only suppressed, so the canvas does not reflow
 *   buildSlidePillActions the slide actions with their live state (pressed / enabled) read from the host
 */
import type { SlideFormatState } from '../../presentation/model/slide-format-state';
import type { SlideHostCommandId } from '../../presentation/ui/slide-host-types';
import type { AppMode } from '../bridges/app-mode';

/** Same breakpoint the document pill always used. */
export const PILL_MAX_WIDTH = 820;

export interface PillVisibilityInput {
  mode: AppMode;
  /** a document is open (document workspace) */
  docOpen: boolean;
  /** the slide workspace is on screen */
  slideVisible: boolean;
  /** `detectDesktopPlatform()` */
  platform: string;
  innerWidth: number;
  /** `(pointer: coarse)` */
  coarsePointer?: boolean;
  /** a typing context of the slide workspace owns the keyboard (see `slidePillSuppressed`) */
  suppressed?: boolean;
}

export function shouldShowPill(input: PillVisibilityInput): boolean {
  const touchPlatform = input.platform === 'android' || input.platform === 'ios';
  const narrow = Number.isFinite(input.innerWidth) && input.innerWidth <= PILL_MAX_WIDTH;
  if (input.mode === 'document') return input.docOpen && (touchPlatform || narrow);
  if (input.mode === 'presentation') {
    return slidePillReserved(input) && !input.suppressed;
  }
  return false;
}

/** Slide workspace: the pill's row is reserved (touch device, workspace on screen), whether or not it is suppressed. */
export function slidePillReserved(input: PillVisibilityInput): boolean {
  const touchPlatform = input.platform === 'android' || input.platform === 'ios';
  return input.mode === 'presentation' && input.slideVisible && (touchPlatform || Boolean(input.coarsePointer));
}

export interface PillFocusContext {
  focusInSidePane: boolean;
  focusInFindBar: boolean;
  focusInOutline: boolean;
  focusInNotes: boolean;
  presenterOpen: boolean;
  /** a modal dialog (print, export, stats, insights …) is open */
  modalOpen?: boolean;
}

export function slidePillSuppressed(ctx: PillFocusContext): boolean {
  return ctx.focusInSidePane || ctx.focusInFindBar || ctx.focusInOutline || ctx.focusInNotes || ctx.presenterOpen || Boolean(ctx.modalOpen);
}

/** The slice of the slide host controller the bar needs (the real controller satisfies it). */
export interface SlidePillHost {
  isVisible(): boolean;
  runCommand(id: SlideHostCommandId, arg?: string | number): boolean;
  getFormatState(): SlideFormatState;
  onChange(listener: () => void): () => void;
}

export interface SlidePillActionDef {
  id: string;
  icon: string;
  labelKey: string;
  /** host command; `tell-me` has none (the pill opens Tell Me itself) */
  command: SlideHostCommandId | null;
  pressed?(state: SlideFormatState): boolean;
  enabled?(state: SlideFormatState): boolean;
}

const hasText = (s: SlideFormatState) => s.text !== null;

export const SLIDE_PILL_ACTIONS: readonly SlidePillActionDef[] = [
  { id: 'undo', icon: '↶', labelKey: 'hop.mobilePillSlide.undo', command: 'undo', enabled: (s) => s.canUndo },
  { id: 'bold', icon: 'B', labelKey: 'hop.mobilePillSlide.bold', command: 'format.bold', pressed: (s) => Boolean(s.text?.bold), enabled: hasText },
  { id: 'italic', icon: 'I', labelKey: 'hop.mobilePillSlide.italic', command: 'format.italic', pressed: (s) => Boolean(s.text?.italic), enabled: hasText },
  { id: 'underline', icon: 'U', labelKey: 'hop.mobilePillSlide.underline', command: 'format.underline', pressed: (s) => Boolean(s.text?.underline), enabled: hasText },
  { id: 'strikethrough', icon: 'S', labelKey: 'hop.mobilePillSlide.strikethrough', command: 'format.strikethrough', pressed: (s) => Boolean(s.text?.strikethrough), enabled: hasText },
  { id: 'font-down', icon: 'A−', labelKey: 'hop.mobilePillSlide.fontDown', command: 'format.fontDown', enabled: hasText },
  { id: 'font-up', icon: 'A+', labelKey: 'hop.mobilePillSlide.fontUp', command: 'format.fontUp', enabled: hasText },
  { id: 'bullet', icon: '•≡', labelKey: 'hop.mobilePillSlide.bullet', command: 'format.bullet', pressed: (s) => s.bullet, enabled: (s) => s.canBullet },
  { id: 'slide-new', icon: '＋▭', labelKey: 'hop.mobilePillSlide.slideNew', command: 'slide.new' },
  { id: 'slide-duplicate', icon: '⧉', labelKey: 'hop.mobilePillSlide.slideDuplicate', command: 'slide.duplicate' },
  { id: 'slide-delete', icon: '🗑', labelKey: 'hop.mobilePillSlide.slideDelete', command: 'slide.delete', enabled: (s) => s.canDeleteSlide },
  { id: 'present', icon: '▶', labelKey: 'hop.mobilePillSlide.present', command: 'present.current' },
  { id: 'tell-me', icon: '🔍', labelKey: 'hop.mobilePillSlide.tellMe', command: null },
];

export interface SlidePillAction extends SlidePillActionDef {
  /** runs the action; false when it did not apply */
  run(): boolean;
  state(): { pressed: boolean; enabled: boolean };
}

export interface SlidePillActionDeps {
  /** Tell Me is a workspace-level command, not a slide host command */
  openTellMe(): boolean | void;
}

/** The actions bound to `host`; `state()` is read lazily so one list serves every refresh. */
export function buildSlidePillActions(host: SlidePillHost, deps: SlidePillActionDeps): SlidePillAction[] {
  return SLIDE_PILL_ACTIONS.map((def) => ({
    ...def,
    run: () => {
      if (def.command === null) return deps.openTellMe() !== false;
      return host.runCommand(def.command);
    },
    state: () => {
      const s = host.getFormatState();
      return { pressed: def.pressed ? def.pressed(s) : false, enabled: def.enabled ? def.enabled(s) : true };
    },
  }));
}
