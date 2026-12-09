/**
 * Marks what the read-aloud session is reading right now: `is-speaking` on the canvas element that carries the
 * spoken `SpeechSegment.elementId` (and on the notes bar while the notes are read).
 * The stage is rebuilt on every host render, so a MutationObserver repaints after each one.
 * Pure DOM decoration: never changes the deck, never takes the focus.
 */
export interface SpeechHighlightTarget {
  elementId: string | null;
  part: string | null;
}

export interface SpeechHighlighter {
  set(target: SpeechHighlightTarget | null): void;
  destroy(): void;
}

export interface SpeechHighlighterDeps {
  /** the canvas viewport (contains the main `.hop-sl-stage`) */
  viewport: HTMLElement;
  notesBar?: HTMLElement | null;
}

export const SPEAKING_CLASS = 'is-speaking';

const cssEscape = (value: string): string => (typeof CSS !== 'undefined' && typeof CSS.escape === 'function' ? CSS.escape(value) : value.replace(/["\\]/g, '\\$&'));

export function createSpeechHighlighter(deps: SpeechHighlighterDeps): SpeechHighlighter {
  let target: SpeechHighlightTarget | null = null;
  let scheduled = false;
  const stage = deps.viewport.querySelector<HTMLElement>('.hop-sl-stage');

  const clear = () => {
    deps.viewport.querySelectorAll(`.${SPEAKING_CLASS}`).forEach((n) => n.classList.remove(SPEAKING_CLASS));
    deps.notesBar?.classList.remove(SPEAKING_CLASS);
  };

  const paint = () => {
    scheduled = false;
    clear();
    if (!target) return;
    if (target.part === 'notes') {
      deps.notesBar?.classList.add(SPEAKING_CLASS);
      return;
    }
    if (!stage || !target.elementId) return;
    stage.querySelector<HTMLElement>(`[data-sl-el-id="${cssEscape(target.elementId)}"]`)?.classList.add(SPEAKING_CLASS);
  };

  const schedule = () => {
    if (scheduled) return;
    scheduled = true;
    queueMicrotask(paint);
  };

  const observer = stage ? new MutationObserver(() => { if (target) schedule(); }) : null;
  if (stage && observer) observer.observe(stage, { childList: true });

  return {
    set(next) {
      target = next;
      if (next) schedule();
      else {
        scheduled = false;
        clear();
      }
    },
    destroy() {
      observer?.disconnect();
      target = null;
      clear();
    },
  };
}
