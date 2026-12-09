/**
 * Script tab of the outline panel: the speaker notes of the ACTIVE slide in a roomy textarea (same coalescing as the
 * notes bar: one undo step per focus session / 800 ms idle gap, never touched during an IME composition) and a list of
 * every slide's notes with its estimated talk time. Clicking a list item goes to that slide.
 */
import { t } from '../../hop-i18n';
import { createEditCoalescer } from '../model/edit-coalescer';
import { describeSlideTitle } from '../model/slide-text';
import { computeSlideStats, formatMmSs } from '../pure';
import type { SlideHostChangeReason, SlideHostState } from './slide-host-state';

export interface ScriptTabDeps {
  state: Pick<SlideHostState, 'getDeck' | 'getSlide' | 'beforeMutate' | 'notifyEdit'>;
  /** mirror the active slide's notes into the notes bar */
  syncNotes(): void;
  goToSlide(slideId: string): boolean;
}

export interface ScriptTab {
  element: HTMLElement;
  /** re-read the deck (tab shown / panel opened) */
  refresh(): void;
  onHostChange(reason: SlideHostChangeReason): void;
  destroy(): void;
}

const LIST_DEBOUNCE_MS = 150;
const SNIPPET_CHARS = 140;

const snippet = (text: string): string => {
  const flat = text.replace(/\s+/g, ' ').trim();
  return flat.length > SNIPPET_CHARS ? `${flat.slice(0, SNIPPET_CHARS)}…` : flat;
};

export function createScriptTab(deps: ScriptTabDeps): ScriptTab {
  const { state } = deps;
  const coalescer = createEditCoalescer();
  let composing = false;
  let ownEdit = false;
  let listTimer: ReturnType<typeof setTimeout> | undefined;

  const root = document.createElement('div');
  root.className = 'hop-so-script';
  const heading = document.createElement('h3');
  heading.className = 'hop-so-script-heading';
  const total = document.createElement('p');
  total.className = 'hop-so-script-total';
  const input = document.createElement('textarea');
  input.className = 'hop-so-script-input';
  input.id = 'hop-so-script-input';
  input.rows = 6;
  input.placeholder = t('hop.slideOutline.scriptPlaceholder');
  input.setAttribute('aria-labelledby', 'hop-so-script-heading');
  heading.id = 'hop-so-script-heading';
  const allHeading = document.createElement('h4');
  allHeading.className = 'hop-so-script-all';
  allHeading.textContent = t('hop.slideOutline.scriptAll');
  const list = document.createElement('ul');
  list.className = 'hop-so-script-list';
  root.append(heading, input, total, allHeading, list);

  const renderHeading = () => {
    const deck = state.getDeck();
    heading.textContent = t('hop.slideOutline.scriptHeading', { n: deck.activeSlideIndex + 1 });
  };

  const renderList = () => {
    listTimer = undefined;
    const deck = state.getDeck();
    let seconds = 0;
    const items = deck.slides.map((slide, i) => {
      const stats = computeSlideStats(slide);
      seconds += stats.estimatedTalkSeconds;
      const li = document.createElement('li');
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'hop-so-script-item';
      btn.classList.toggle('is-active', i === deck.activeSlideIndex);
      btn.title = t('hop.slideOutline.scriptGoTo', { n: i + 1 });
      btn.setAttribute('aria-label', `${t('hop.slideOutline.scriptGoTo', { n: i + 1 })}: ${describeSlideTitle(slide).text}`);
      const num = document.createElement('span');
      num.className = 'hop-so-script-num';
      num.textContent = String(i + 1);
      const body = document.createElement('span');
      body.className = 'hop-so-script-body';
      const title = document.createElement('span');
      title.className = 'hop-so-script-title';
      title.textContent = describeSlideTitle(slide).text;
      const notes = document.createElement('span');
      const text = snippet(slide.notes ?? '');
      notes.className = `hop-so-script-notes${text ? '' : ' is-empty'}`;
      notes.textContent = text || t('hop.slideOutline.scriptNoNotes');
      body.append(title, notes);
      const time = document.createElement('span');
      time.className = 'hop-so-script-time';
      time.textContent = t('hop.slideOutline.scriptItemTime', { time: formatMmSs(stats.estimatedTalkSeconds) });
      btn.append(num, body, time);
      btn.addEventListener('click', () => { deps.goToSlide(slide.id); });
      li.appendChild(btn);
      return li;
    });
    list.replaceChildren(...items);
    total.textContent = t('hop.slideOutline.scriptTime', { time: formatMmSs(seconds) });
  };
  const scheduleList = () => {
    if (listTimer !== undefined) clearTimeout(listTimer);
    listTimer = setTimeout(renderList, LIST_DEBOUNCE_MS);
  };

  const syncInput = () => {
    if (composing) return;
    const notes = state.getSlide().notes ?? '';
    if (input.value !== notes) input.value = notes;
  };

  input.addEventListener('compositionstart', () => {
    composing = true;
    coalescer.hold(true);
  });
  input.addEventListener('compositionend', () => {
    composing = false;
    coalescer.hold(false, performance.now());
  });
  input.addEventListener('input', () => {
    const slide = state.getSlide();
    if (coalescer.shouldPush(performance.now(), slide.id)) state.beforeMutate();
    slide.notes = input.value;
    ownEdit = true;
    try {
      state.notifyEdit();
    } finally {
      ownEdit = false;
    }
    deps.syncNotes();
    scheduleList();
  });
  input.addEventListener('blur', () => {
    composing = false;
    coalescer.end();
  });

  return {
    element: root,
    refresh() {
      renderHeading();
      syncInput();
      renderList();
    },
    onHostChange(reason) {
      if (ownEdit) return;
      if (!composing) coalescer.end();
      if (reason === 'selection' || reason === 'dirty') return;
      renderHeading();
      syncInput();
      scheduleList();
    },
    destroy() {
      if (listTimer !== undefined) clearTimeout(listTimer);
      root.remove();
    },
  };
}
