/**
 * Find / replace bar of the slide workspace (over the canvas, top of the centre column).
 * The state machine is `model/find-session.ts`; this file owns the DOM, the debounce and the host wiring.
 *  - positions, not object references: a replace / undo swaps the deck object and the search simply re-runs;
 *  - replace all = ONE history step + a toast whose Undo only fires while nothing else changed the deck;
 *  - IME composition is never intercepted (no search per composed character, Enter while composing is ignored).
 */
import { t } from '../../hop-i18n';
import {
  DEFAULT_SLIDE_FIND_SETTINGS, counterFor, describeMatchWhere, effectiveActive, elementIdToSelect, matchPosition, pickMatch,
  planReplaceCurrent, planReplaceEverything, positionAfterReplace, samePosition, searchDeck,
  type FindContext, type SlideFindSettings,
} from '../model/find-session';
import type { PresentationDeck } from '../model/slide-model';
import type { FindResult, FindScope, MatchPosition, SlideFindMatch } from '../pure';
import { buildSlideFindBarDom, type FindToggleKey } from './slide-find-bar-dom';
import { whereLabels } from './slide-find-labels';
import type { FindHighlighter } from './slide-find-highlight';
import type { SlideHostChangeReason } from './slide-host-state';
import { pluralKey } from '../../hop-i18n/plural';

export interface SlideFindBarDeps {
  getDeck(): PresentationDeck;
  /** ids of the selected elements on the active slide */
  getSelectionIds(): string[];
  /** replace the deck as ONE history step and re-render the host */
  applyDeck(next: PresentationDeck): void;
  /** show a slide and select an element on it (null: clear the selection); renders the host */
  reveal(slideId: string, elementId: string | null): void;
  undo(): void;
  toast(message: string, action?: { label: string; onClick: () => void }): void;
  focusCanvas(): void;
  /** put the caret on a notes match (Esc after a notes jump) */
  revealNotesMatch(start: number, end: number): void;
  highlighter: FindHighlighter;
}

export interface SlideFindBar {
  element: HTMLElement;
  open(opts?: { replace?: boolean }): void;
  close(opts?: { restoreFocus?: boolean }): void;
  isOpen(): boolean;
  step(dir: 1 | -1): void;
  onHostChange(reason: SlideHostChangeReason): void;
  destroy(): void;
}

export const FIND_DEBOUNCE_MS = 150;
const EMPTY: FindResult = { matches: [], truncated: false };
const isImeKey = (e: KeyboardEvent): boolean => e.isComposing || e.keyCode === 229;

export function createSlideFindBar(deps: SlideFindBarDeps): SlideFindBar {
  const dom = buildSlideFindBarDom();
  const settings: SlideFindSettings = { ...DEFAULT_SLIDE_FIND_SETTINGS };
  let frozenIds: string[] = [];
  let result: FindResult = EMPTY;
  let active: MatchPosition | null = null;
  let timer: ReturnType<typeof setTimeout> | undefined;
  let changeSeq = 0;
  let ownApply = false;

  const isOpen = () => !dom.element.hidden;
  const query = () => dom.findInput.value;
  const ctx = (): FindContext => ({ activeSlideIndex: deps.getDeck().activeSlideIndex, selectionIds: frozenIds });
  const currentMatch = (): SlideFindMatch | null =>
    (active ? result.matches.find((m) => samePosition(matchPosition(m), active as MatchPosition)) ?? null : null);

  const syncChips = () => {
    for (const [key, chip] of Object.entries(dom.toggles) as Array<[FindToggleKey, HTMLButtonElement]>) {
      chip.classList.toggle('is-on', settings[key]);
      chip.setAttribute('aria-pressed', String(settings[key]));
    }
    for (const [key, chip] of Object.entries(dom.scopes) as Array<[FindScope, HTMLButtonElement]>) {
      chip.classList.toggle('is-on', settings.scope === key);
      chip.setAttribute('aria-checked', String(settings.scope === key));
    }
  };

  const renderStatus = () => {
    const q = query();
    dom.element.classList.toggle('is-empty', q !== '' && result.matches.length === 0);
    const c = counterFor(result, active);
    if (q === '') dom.counter.textContent = '';
    else if (c.total === 0) dom.counter.textContent = t('hop.slideFind.noMatches');
    else if (c.current > 0) dom.counter.textContent = t(c.more ? 'hop.slideFind.counterMore' : 'hop.slideFind.counter', { current: c.current, total: c.total });
    else dom.counter.textContent = t(c.more ? 'hop.slideFind.counterIdleMore' : pluralKey('hop.slideFind.counterIdle', c.total), { total: c.total });
    const m = currentMatch();
    const parts: string[] = [];
    if (m) {
      parts.push(describeMatchWhere(deps.getDeck(), m, whereLabels()));
      if (m.target.kind === 'notes') parts.push(m.context);
    }
    if (result.truncated) parts.push(t('hop.slideFind.truncated', { count: result.matches.length }));
    dom.where.textContent = parts.join(' — ');
    dom.where.hidden = parts.length === 0;
  };

  const refresh = () => {
    if (!isOpen() || query() === '') {
      result = EMPTY;
      deps.highlighter.clear();
    } else {
      result = searchDeck(deps.getDeck(), query(), settings, ctx());
      deps.highlighter.set(result.matches, currentMatch());
    }
    renderStatus();
  };

  const goTo = (m: SlideFindMatch) => {
    active = matchPosition(m);
    deps.highlighter.set(result.matches, m);
    deps.highlighter.flash();
    deps.reveal(m.slideId, elementIdToSelect(m));
    renderStatus();
  };

  const move = (dir: 1 | -1, inclusive: boolean, announceMiss: boolean) => {
    refresh();
    const from = effectiveActive(active, deps.getDeck().activeSlideIndex);
    const m = pickMatch(result.matches, from, dir, inclusive);
    if (!m) {
      active = null;
      if (announceMiss && query() !== '') deps.toast(t('hop.slideFind.notFound'));
      renderStatus();
      return;
    }
    goTo(m);
  };

  const flushQuery = () => {
    if (timer !== undefined) clearTimeout(timer);
    timer = undefined;
    move(1, true, false);
  };
  const scheduleQuery = () => {
    if (timer !== undefined) clearTimeout(timer);
    timer = setTimeout(flushQuery, FIND_DEBOUNCE_MS);
  };

  const applyPlanDeck = (next: PresentationDeck) => {
    ownApply = true;
    try {
      deps.applyDeck(next);
    } finally {
      ownApply = false;
    }
  };

  const replaceCurrent = () => {
    if (query() === '') return;
    refresh();
    const replacement = dom.replaceInput.value;
    const hit = planReplaceCurrent(deps.getDeck(), result.matches, active, replacement);
    if (!hit) {
      move(1, true, true);
      return;
    }
    if (hit.plan.count === 0) {
      deps.toast(t(pluralKey('hop.slideFind.replacedSkipped', 1), { count: 1 }));
      move(1, false, false);
      return;
    }
    applyPlanDeck(hit.plan.deck);
    active = positionAfterReplace(hit.match, replacement.length);
    // deleting the match (empty replacement) lets the next one slide into the same position: accept it
    move(1, replacement === '', false);
  };

  const replaceAll = () => {
    if (query() === '') return;
    const plan = planReplaceEverything(deps.getDeck(), query(), settings, ctx(), dom.replaceInput.value);
    if (plan.count === 0) {
      deps.toast(t(plan.skipped > 0 ? pluralKey('hop.slideFind.replacedSkipped', plan.skipped) : 'hop.slideFind.replacedNone', { count: plan.skipped }));
      return;
    }
    applyPlanDeck(plan.deck);
    const seq = changeSeq;
    active = null;
    refresh();
    const parts = [t(pluralKey('hop.slideFind.replacedSummary', plan.count), { count: plan.count })];
    if (plan.skipped > 0) parts.push(t(pluralKey('hop.slideFind.replacedSkipped', plan.skipped), { count: plan.skipped }));
    if (plan.truncated) parts.push(t('hop.slideFind.replacedLimit'));
    // Undo only while nothing else changed the deck, otherwise it would revert something else
    deps.toast(parts.join(' '), { label: t('command.edit.undo.label'), onClick: () => { if (changeSeq === seq) deps.undo(); } });
  };

  const setReplaceVisible = (visible: boolean) => {
    dom.replaceRow.hidden = !visible;
    dom.element.classList.toggle('has-replace', visible);
    dom.toggleReplace.textContent = visible ? '▾' : '▸';
    dom.toggleReplace.setAttribute('aria-expanded', String(visible));
  };

  const freezeSelection = (): boolean => {
    frozenIds = deps.getSelectionIds();
    return frozenIds.length > 0;
  };

  const close = (opts: { restoreFocus?: boolean } = {}) => {
    if (!isOpen()) return;
    if (timer !== undefined) clearTimeout(timer);
    timer = undefined;
    const m = currentMatch();
    dom.element.hidden = true;
    result = EMPTY;
    deps.highlighter.clear();
    if (opts.restoreFocus === false) return;
    if (m?.target.kind === 'notes') deps.revealNotesMatch(m.start, m.end);
    else deps.focusCanvas();
  };

  const open = (opts?: { replace?: boolean }) => {
    if (!isOpen()) {
      if (settings.scope === 'selection' && !freezeSelection()) settings.scope = 'all';
      dom.element.hidden = false;
    }
    if (opts?.replace !== undefined) setReplaceVisible(opts.replace);
    syncChips();
    refresh();
    dom.findInput.focus();
    dom.findInput.select();
  };

  const setScope = (scope: FindScope) => {
    if (scope === 'selection' && !freezeSelection()) {
      deps.toast(t('hop.slideFind.noSelection'));
      return;
    }
    settings.scope = scope;
    syncChips();
    flushQuery();
  };

  const onKey = (e: KeyboardEvent, onEnter: () => void) => {
    if (isImeKey(e)) return;
    if (e.key === 'Enter') {
      e.preventDefault();
      e.stopPropagation();
      onEnter();
    } else if (e.key === 'Escape') {
      e.preventDefault();
      e.stopPropagation();
      close();
    }
  };

  dom.findInput.addEventListener('input', (e) => { if (!(e as InputEvent).isComposing) scheduleQuery(); });
  dom.findInput.addEventListener('compositionend', scheduleQuery);
  dom.findInput.addEventListener('keydown', (e) => onKey(e, () => (timer !== undefined ? flushQuery() : move(e.shiftKey ? -1 : 1, false, true))));
  dom.replaceInput.addEventListener('keydown', (e) => onKey(e, replaceCurrent));
  dom.element.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && e.target !== dom.findInput && e.target !== dom.replaceInput && !isImeKey(e)) close();
  });
  dom.prev.addEventListener('click', () => move(-1, false, true));
  dom.next.addEventListener('click', () => move(1, false, true));
  dom.close.addEventListener('click', () => close());
  dom.replace.addEventListener('click', replaceCurrent);
  dom.replaceAll.addEventListener('click', replaceAll);
  dom.toggleReplace.addEventListener('click', () => setReplaceVisible(dom.replaceRow.hidden === true));
  for (const [key, chip] of Object.entries(dom.toggles) as Array<[FindToggleKey, HTMLButtonElement]>) {
    chip.addEventListener('click', () => {
      settings[key] = !settings[key];
      syncChips();
      flushQuery();
    });
  }
  for (const [key, chip] of Object.entries(dom.scopes) as Array<[FindScope, HTMLButtonElement]>) chip.addEventListener('click', () => setScope(key));
  syncChips();

  return {
    element: dom.element,
    open,
    close,
    isOpen,
    step: (dir) => move(dir, false, true),
    onHostChange(reason) {
      if (reason !== 'edit' && reason !== 'deck') return;
      changeSeq += 1;
      if (!ownApply && isOpen()) refresh();
    },
    destroy() {
      if (timer !== undefined) clearTimeout(timer);
      deps.highlighter.clear();
      dom.element.remove();
    },
  };
}
