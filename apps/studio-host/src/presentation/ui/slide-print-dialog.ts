/**
 * The small "Print slides" dialog: slides per page (1 / 2 / 4 / 6), speaker notes, which slides, and a live summary
 * (orientation chosen automatically, page count). Resolves with the choice, or null when it is cancelled.
 * Everything it decides lives in `model/slide-print-model.ts`; this file is DOM only.
 */
import { t } from '../../hop-i18n';
import {
  SLIDES_PER_PAGE_CHOICES,
  normalizeSlidesPerPage,
  planSlidePrint,
  resolvePrintChoice,
  type SlidePrintChoice,
  type SlidesPerPage,
} from '../model/slide-print-model';
import { isComposingKeyEvent } from './slide-key-guard';
import { pluralKey } from '../../hop-i18n/plural';

export interface SlidePrintDialogInput {
  slideCount: number;
  activeIndex: number;
  slideWidth: number;
  slideHeight: number;
  /** speaker notes per slide (same order as the deck) */
  notes: readonly string[];
  initial: SlidePrintChoice;
}

const FOCUSABLE = 'input:not(:disabled), button:not(:disabled), [tabindex]:not([tabindex="-1"])';

function el<K extends keyof HTMLElementTagNameMap>(tag: K, className?: string, text?: string): HTMLElementTagNameMap[K] {
  const node = document.createElement(tag);
  if (className) node.className = className;
  if (text !== undefined) node.textContent = text;
  return node;
}

function radio(name: string, value: string, checked: boolean): HTMLInputElement {
  const input = el('input');
  input.type = 'radio';
  input.name = name;
  input.value = value;
  input.checked = checked;
  return input;
}

function glyph(perPage: SlidesPerPage): HTMLElement {
  const g = el('span', `hop-sp-glyph hop-sp-glyph-${perPage}`);
  g.setAttribute('aria-hidden', 'true');
  for (let i = 0; i < perPage; i += 1) g.appendChild(el('i'));
  return g;
}

export function openSlidePrintDialog(input: SlidePrintDialogInput): Promise<SlidePrintChoice | null> {
  const choice: SlidePrintChoice = { ...input.initial, perPage: normalizeSlidesPerPage(input.initial.perPage) };
  const anyNotes = input.notes.some((n) => n.trim() !== '');
  const previouslyFocused = document.activeElement instanceof HTMLElement ? document.activeElement : null;

  const backdrop = el('div', 'hop-sl-modal-backdrop hop-sp-backdrop');
  const dialog = el('div', 'hop-sl-modal hop-sp-dialog');
  dialog.id = 'hop-slide-print-dialog';
  dialog.setAttribute('role', 'dialog');
  dialog.setAttribute('aria-modal', 'true');
  const title = el('h3', 'hop-sp-title', t('hop.slidePrint.title'));
  title.id = 'hop-slide-print-title';
  dialog.setAttribute('aria-labelledby', title.id);

  // --- slides per page
  const layoutSet = el('fieldset', 'hop-sp-set');
  layoutSet.append(el('legend', undefined, t('hop.slidePrint.perPage')));
  const layoutRow = el('div', 'hop-sp-layouts');
  const layoutInputs = SLIDES_PER_PAGE_CHOICES.map((count) => {
    const label = el('label', 'hop-sp-layout');
    const input = radio('hop-sp-per-page', String(count), choice.perPage === count);
    input.setAttribute('aria-label', t(pluralKey('hop.slidePrint.perPageOption', count), { count }));
    input.dataset.spPerPage = String(count);
    label.append(input, glyph(count), el('span', 'hop-sp-layout-n', String(count)));
    layoutRow.appendChild(label);
    return input;
  });
  layoutSet.appendChild(layoutRow);

  // --- notes
  const notesLabel = el('label', 'hop-sp-check');
  const notesInput = el('input');
  notesInput.type = 'checkbox';
  notesInput.dataset.spNotes = 'true';
  notesInput.checked = choice.includeNotes && anyNotes;
  notesInput.disabled = !anyNotes;
  notesLabel.append(notesInput, el('span', undefined, t('hop.slidePrint.notes')));
  if (!anyNotes) notesLabel.appendChild(el('span', 'hop-sp-muted', ` (${t('hop.slidePrint.notesNone')})`));

  // --- range
  const rangeSet = el('fieldset', 'hop-sp-set');
  rangeSet.append(el('legend', undefined, t('hop.slidePrint.range')));
  const rangeAll = radio('hop-sp-range', 'all', choice.range === 'all');
  const rangeCurrent = radio('hop-sp-range', 'current', choice.range === 'current');
  const rangeCustom = radio('hop-sp-range', 'custom', choice.range === 'custom');
  const rowOf = (input: HTMLInputElement, text: string) => {
    const label = el('label', 'hop-sp-radio');
    label.append(input, el('span', undefined, text));
    return label;
  };
  const customInput = el('input', 'hop-sl-modal-input hop-sp-range-input');
  customInput.type = 'text';
  customInput.value = choice.customText;
  customInput.placeholder = t('hop.slidePrint.rangePlaceholder');
  customInput.setAttribute('aria-label', t('hop.slidePrint.rangeInputLabel'));
  customInput.autocomplete = 'off';
  customInput.spellcheck = false;
  customInput.inputMode = 'text';
  customInput.enterKeyHint = 'done';
  customInput.dataset.spRangeText = 'true';
  const customRow = el('div', 'hop-sp-radio hop-sp-radio-custom');
  const customLabel = el('label', 'hop-sp-custom-label');
  customLabel.append(rangeCustom, el('span', undefined, t('hop.slidePrint.rangeCustom')));
  customRow.append(customLabel, customInput);
  rangeSet.append(
    rowOf(rangeAll, t('hop.slidePrint.rangeAll', { count: input.slideCount })),
    rowOf(rangeCurrent, t('hop.slidePrint.rangeCurrent', { number: input.activeIndex + 1 })),
    customRow,
  );
  rangeAll.dataset.spRange = 'all';
  rangeCurrent.dataset.spRange = 'current';
  rangeCustom.dataset.spRange = 'custom';

  const error = el('p', 'hop-sp-error');
  error.setAttribute('role', 'alert');
  const summary = el('p', 'hop-sp-summary');
  summary.setAttribute('aria-live', 'polite');
  const warn = el('p', 'hop-sp-warn');
  const hint = el('p', 'hop-sp-muted', t('hop.slidePrint.pdfHint'));

  const actions = el('div', 'hop-sl-modal-actions');
  const cancelBtn = el('button', 'hop-sp-btn', t('hop.common.cancel'));
  cancelBtn.type = 'button';
  cancelBtn.dataset.spAction = 'cancel';
  const printBtn = el('button', 'hop-sp-btn is-primary', t('hop.slidePrint.print'));
  printBtn.type = 'button';
  printBtn.dataset.spAction = 'print';
  actions.append(cancelBtn, printBtn);

  dialog.append(title, layoutSet, notesLabel, rangeSet, error, summary, warn, hint, actions);
  backdrop.appendChild(dialog);

  const errorText = (reason: string): string => {
    if (reason === 'empty') return t('hop.slidePrint.rangeEmpty');
    if (reason === 'outOfRange') return t('hop.slidePrint.rangeOut', { count: input.slideCount });
    if (reason === 'noSlides') return t('hop.slidePrint.nothing');
    return t('hop.slidePrint.rangeInvalid');
  };

  const refresh = () => {
    customInput.classList.toggle('is-inactive', choice.range !== 'custom');
    const resolved = resolvePrintChoice(choice, input.slideCount, input.activeIndex);
    error.textContent = !resolved.ok && (choice.range === 'custom' ? true : resolved.reason === 'noSlides') ? errorText(resolved.reason) : '';
    error.hidden = error.textContent === '';
    customInput.setAttribute('aria-invalid', String(!resolved.ok));
    printBtn.disabled = !resolved.ok;
    if (!resolved.ok) {
      summary.textContent = '';
      warn.textContent = '';
      warn.hidden = true;
      return;
    }
    const plan = planSlidePrint({
      slideWidth: input.slideWidth,
      slideHeight: input.slideHeight,
      slides: resolved.indices.map((index) => ({ index, notes: input.notes[index] ?? '' })),
      perPage: choice.perPage,
      includeNotes: choice.includeNotes && anyNotes,
    });
    const orientation = t(plan.orientation === 'landscape' ? 'hop.slidePrint.orientationLandscape' : 'hop.slidePrint.orientationPortrait');
    summary.textContent = t('hop.slidePrint.summary', { orientation, pages: plan.pageCount });
    summary.dataset.pages = String(plan.pageCount);
    summary.dataset.orientation = plan.orientation;
    warn.textContent = plan.notesTruncated > 0 ? t(pluralKey('hop.slidePrint.notesCut', plan.notesTruncated), { count: plan.notesTruncated }) : '';
    warn.hidden = plan.notesTruncated === 0;
  };

  return new Promise((resolve) => {
    let settled = false;
    const finish = (result: SlidePrintChoice | null) => {
      if (settled) return;
      settled = true;
      document.removeEventListener('keydown', onKey, true);
      backdrop.remove();
      if (previouslyFocused?.isConnected) previouslyFocused.focus({ preventScroll: true });
      resolve(result);
    };
    const submit = () => {
      if (!resolvePrintChoice(choice, input.slideCount, input.activeIndex).ok) {
        (choice.range === 'custom' ? customInput : printBtn).focus();
        return;
      }
      finish({ ...choice });
    };

    layoutInputs.forEach((radioInput) => radioInput.addEventListener('change', () => {
      if (radioInput.checked) choice.perPage = normalizeSlidesPerPage(radioInput.value);
      refresh();
    }));
    notesInput.addEventListener('change', () => { choice.includeNotes = notesInput.checked; refresh(); });
    for (const [radioInput, value] of [[rangeAll, 'all'], [rangeCurrent, 'current'], [rangeCustom, 'custom']] as const) {
      radioInput.addEventListener('change', () => {
        if (!radioInput.checked) return;
        choice.range = value;
        refresh();
        if (value === 'custom') customInput.focus();
      });
    }
    // typing in (or tapping) the field means "these slides": no need to tick the radio first
    const chooseCustom = () => {
      if (choice.range === 'custom') return;
      rangeCustom.checked = true;
      choice.range = 'custom';
      refresh();
    };
    customInput.addEventListener('input', () => { chooseCustom(); choice.customText = customInput.value; refresh(); });
    customInput.addEventListener('pointerdown', chooseCustom);
    cancelBtn.addEventListener('click', () => finish(null));
    printBtn.addEventListener('click', submit);
    backdrop.addEventListener('pointerdown', (e) => { if (e.target === backdrop) finish(null); });

    // Capture phase on the document: nothing behind the dialog (slide shortcuts, the shell) sees its keys.
    // Every key stops here (slide-02): Delete / Ctrl+V / F2 / F5 must never reach the deck behind the dialog.
    function onKey(e: KeyboardEvent): void {
      e.stopPropagation();
      if (isComposingKeyEvent(e)) return;
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        finish(null);
      } else if (e.key === 'Enter' && !(e.target instanceof HTMLButtonElement) && !e.shiftKey) {
        e.preventDefault();
        e.stopPropagation();
        submit();
      } else if (e.key === 'Tab') {
        const items = Array.from(dialog.querySelectorAll<HTMLElement>(FOCUSABLE)).filter((n) => n.offsetParent !== null || n === document.activeElement);
        if (items.length === 0) return;
        const first = items[0];
        const last = items[items.length - 1];
        const active = document.activeElement;
        if (!dialog.contains(active)) {
          e.preventDefault();
          first.focus();
        } else if (e.shiftKey && active === first) {
          e.preventDefault();
          last.focus();
        } else if (!e.shiftKey && active === last) {
          e.preventDefault();
          first.focus();
        }
      }
    }
    document.addEventListener('keydown', onKey, true);

    document.body.appendChild(backdrop);
    refresh();
    (printBtn.disabled ? (choice.range === 'custom' ? customInput : cancelBtn) : printBtn).focus({ preventScroll: true });
  });
}
