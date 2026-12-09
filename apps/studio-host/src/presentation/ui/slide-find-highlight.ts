/**
 * Paints find matches on the rendered slide.
 *  - text matches: CSS Custom Highlight API ranges (`::highlight(hop-slide-find[-active])`), only where the engine has it;
 *  - every element / table cell that holds a match gets a soft outline (`has-find-hit`), the active one a strong outline
 *    (`is-find-active`) and a short flash after a jump;
 *  - the stage is rebuilt on every host sync, so a MutationObserver repaints after each render.
 * Pure DOM decoration: it never changes the deck and never takes the focus.
 */
import { runRangeFor } from '../model/find-highlight-map';
import { elementIdToSelect } from '../model/find-session';
import type { PresentationDeck, SlideElement } from '../model/slide-model';
import type { SlideFindMatch } from '../pure';

export interface FindHighlighterDeps {
  /** the canvas viewport (contains the main `.hop-sl-stage`) */
  viewport: HTMLElement;
  /** the speaker notes bar, flashed for notes matches */
  notesBar?: HTMLElement | null;
  getDeck(): PresentationDeck;
}

export interface FindHighlighter {
  /** replace the matches to paint (all slides; the painter only draws the active slide's) */
  set(matches: readonly SlideFindMatch[], active: SlideFindMatch | null): void;
  /** play the jump flash on the active match once the next render is painted */
  flash(): void;
  clear(): void;
  destroy(): void;
}

const NAME_ALL = 'hop-slide-find';
const NAME_ACTIVE = 'hop-slide-find-active';
const FLASH_MS = 900;

interface HighlightRegistry {
  set(name: string, value: unknown): void;
  delete(name: string): void;
}
const registry = (): HighlightRegistry | null => {
  const reg = (globalThis.CSS as unknown as { highlights?: HighlightRegistry } | undefined)?.highlights;
  return reg && typeof (globalThis as { Highlight?: unknown }).Highlight === 'function' ? reg : null;
};

const cssEscape = (value: string): string => (typeof CSS !== 'undefined' && typeof CSS.escape === 'function' ? CSS.escape(value) : value.replace(/["\\]/g, '\\$&'));

function textRange(node: Node | null, start: number, end: number): Range | null {
  if (!node || node.nodeType !== Node.TEXT_NODE) return null;
  const length = (node as Text).data.length;
  if (start < 0 || end > length || end <= start) return null;
  const range = new Range();
  range.setStart(node, start);
  range.setEnd(node, end);
  return range;
}

function paragraphRange(host: HTMLElement, el: SlideElement, m: SlideFindMatch, paragraph: number): Range | null {
  if (el.kind !== 'text' && el.kind !== 'shape') return null;
  const container = host.querySelector<HTMLElement>(el.kind === 'text' ? '.hop-sl-txt-body' : '.hop-sl-shape-txt');
  const pEl = container?.children[paragraph];
  const runs = el.paragraphs[paragraph]?.runs;
  if (!pEl || !runs) return null;
  const span = runRangeFor(runs.map((r) => r.text), m.start, m.end);
  if (!span) return null;
  const spans = [...pEl.children].filter((c) => !c.classList.contains('hop-sl-bullet'));
  const a = spans[span.startRun]?.firstChild ?? null;
  const b = spans[span.endRun]?.firstChild ?? null;
  if (!a || !b || a.nodeType !== Node.TEXT_NODE || b.nodeType !== Node.TEXT_NODE) return null;
  const range = new Range();
  try {
    range.setStart(a, Math.min(span.startOffset, (a as Text).data.length));
    range.setEnd(b, Math.min(span.endOffset, (b as Text).data.length));
  } catch {
    return null;
  }
  return range;
}

export function createFindHighlighter(deps: FindHighlighterDeps): FindHighlighter {
  let matches: readonly SlideFindMatch[] = [];
  let active: SlideFindMatch | null = null;
  let pendingFlash = false;
  let flashTimer: ReturnType<typeof setTimeout> | undefined;
  let scheduled = false;
  const stage = deps.viewport.querySelector<HTMLElement>('.hop-sl-stage');

  const unpaint = () => {
    deps.viewport.querySelectorAll('.has-find-hit, .is-find-active, .is-find-flash, .has-find-hit-cell, .is-find-active-cell')
      .forEach((n) => n.classList.remove('has-find-hit', 'is-find-active', 'is-find-flash', 'has-find-hit-cell', 'is-find-active-cell'));
    const reg = registry();
    reg?.delete(NAME_ALL);
    reg?.delete(NAME_ACTIVE);
  };

  const paint = () => {
    scheduled = false;
    unpaint();
    if (!stage || matches.length === 0) return;
    const deck = deps.getDeck();
    const slideIndex = deck.activeSlideIndex;
    const slide = deck.slides[slideIndex];
    if (!slide) return;
    const all: Range[] = [];
    const current: Range[] = [];
    let flashNode: HTMLElement | null = null;
    for (const m of matches) {
      if (m.slideIndex !== slideIndex) continue;
      const id = elementIdToSelect(m);
      const el = id ? slide.elements.find((e) => e.id === id) : undefined;
      const node = id ? stage.querySelector<HTMLElement>(`[data-sl-el-id="${cssEscape(id)}"]`) : null;
      if (!el || !node) continue;
      const isActive = active !== null && m.fieldIndex === active.fieldIndex && m.start === active.start && m.slideIndex === active.slideIndex;
      node.classList.add('has-find-hit');
      let target: HTMLElement = node;
      let range: Range | null = null;
      if (m.target.kind === 'paragraph') range = paragraphRange(node, el, m, m.target.paragraph);
      else if (m.target.kind === 'cell') {
        const cell = node.querySelectorAll('tr')[m.target.row]?.children[m.target.col] as HTMLElement | undefined;
        if (cell) {
          cell.classList.add('has-find-hit-cell');
          target = cell;
          range = textRange(cell.firstChild, m.start, m.end);
        }
      }
      if (range) (isActive ? current : all).push(range);
      if (isActive) {
        node.classList.add('is-find-active');
        if (target !== node) target.classList.add('is-find-active-cell');
        flashNode = target;
      }
    }
    const reg = registry();
    if (reg) {
      const Ctor = (globalThis as unknown as { Highlight: new (...r: Range[]) => unknown }).Highlight;
      if (all.length > 0) reg.set(NAME_ALL, new Ctor(...all));
      if (current.length > 0) reg.set(NAME_ACTIVE, new Ctor(...current));
    }
    if (pendingFlash) {
      pendingFlash = false;
      flashElement(flashNode ?? (active?.target.kind === 'notes' ? deps.notesBar ?? null : null));
    }
  };

  const flashElement = (node: HTMLElement | null) => {
    if (!node) return;
    node.classList.remove('is-find-flash');
    void node.offsetWidth; // restart the animation
    node.classList.add('is-find-flash');
    if (flashTimer !== undefined) clearTimeout(flashTimer);
    flashTimer = setTimeout(() => node.classList.remove('is-find-flash'), FLASH_MS);
  };

  const schedule = () => {
    if (scheduled) return;
    scheduled = true;
    queueMicrotask(paint);
  };
  const observer = stage ? new MutationObserver(() => { if (matches.length > 0) schedule(); }) : null;
  if (stage && observer) observer.observe(stage, { childList: true });

  return {
    set(next, current) {
      matches = next;
      active = current;
      schedule();
    },
    flash() {
      pendingFlash = true;
      schedule();
    },
    clear() {
      matches = [];
      active = null;
      pendingFlash = false;
      unpaint();
    },
    destroy() {
      observer?.disconnect();
      if (flashTimer !== undefined) clearTimeout(flashTimer);
      matches = [];
      unpaint();
    },
  };
}
