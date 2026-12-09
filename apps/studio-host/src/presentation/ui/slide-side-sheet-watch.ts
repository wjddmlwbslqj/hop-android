/**
 * Two small observers of an open side sheet pane, split out of the session manager so it stays readable:
 *  - `watchUserEdits`: has the user changed anything in the pane? (decides whether another editor may replace it)
 *  - `watchLayout`: the canvas viewport changed size (pane opened / closed / resized) so the slide must refit.
 */

export interface EditWatch {
  hasEdits(): boolean;
  stop(): void;
}

const EDIT_EVENTS = ['input', 'change', 'paste', 'cut', 'drop'] as const;

/** Apply and close do not count as editing: they end the session anyway. */
function isEditingButton(target: EventTarget | null): boolean {
  if (!(target instanceof Element)) return false;
  const button = target.closest('button');
  if (!button) return false;
  return !button.classList.contains('hop-ts-close') && !button.id.endsWith('-insert-btn');
}

/** Capture phase on the pane root: the pane stops key / clipboard events from bubbling out, never into capture. */
export function watchUserEdits(pane: HTMLElement): EditWatch {
  let touched = false;
  const mark = () => { touched = true; };
  const onKey = (event: KeyboardEvent) => {
    if (event.isComposing || event.key === 'Process') return mark();
    if (event.key === 'Delete' || event.key === 'Backspace') return mark();
    if (event.key.length === 1 && !event.ctrlKey && !event.metaKey && !event.altKey) mark();
  };
  const onClick = (event: Event) => { if (isEditingButton(event.target)) mark(); };

  for (const type of EDIT_EVENTS) pane.addEventListener(type, mark, true);
  pane.addEventListener('compositionstart', mark, true);
  pane.addEventListener('keydown', onKey, true);
  pane.addEventListener('click', onClick, true);
  return {
    hasEdits: () => touched,
    stop() {
      for (const type of EDIT_EVENTS) pane.removeEventListener(type, mark, true);
      pane.removeEventListener('compositionstart', mark, true);
      pane.removeEventListener('keydown', onKey, true);
      pane.removeEventListener('click', onClick, true);
    },
  };
}

export interface LayoutWatch {
  stop(): void;
}

/** Calls `onResize` when the observed element's size really changes (the initial observation is ignored). */
export function watchLayout(target: HTMLElement, onResize: () => void): LayoutWatch {
  if (typeof ResizeObserver === 'undefined') return { stop() {} };
  let width = Math.round(target.clientWidth);
  let height = Math.round(target.clientHeight);
  const observer = new ResizeObserver(() => {
    const nextWidth = Math.round(target.clientWidth);
    const nextHeight = Math.round(target.clientHeight);
    if (nextWidth === width && nextHeight === height) return;
    width = nextWidth;
    height = nextHeight;
    onResize();
  });
  observer.observe(target);
  return { stop: () => observer.disconnect() };
}
