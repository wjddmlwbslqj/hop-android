/**
 * DOM construction and rendering for the "Create slides from document" dialog. No state lives here: the
 * controller (`doc-to-deck-dialog.ts`) owns it and calls `render*` with fresh view-models.
 */
import { t } from '../../hop-i18n';
import { SLIDE_THEMES } from '../../presentation/model/themes';
import { MAX_BULLETS_PER_SLIDE, MIN_BULLETS_PER_SLIDE, MAX_TITLE_CHARS, type DocToDeckOptions } from './doc-to-deck-options';
import type { DeckPlan } from './doc-to-deck-model';
import { headingStatsText, noticeText, slideKindText, themeName } from './doc-to-deck-labels';

export type CheckOptionKey = 'coverSlide' | 'sectionSlides' | 'includeAutoHeadings' | 'notesFromBody';

export interface DialogRefs {
  backdrop: HTMLElement;
  dialog: HTMLElement;
  closeButton: HTMLButtonElement;
  status: HTMLElement;
  notices: HTMLElement;
  body: HTMLElement;
  titleInput: HTMLInputElement;
  checks: Record<CheckOptionKey, HTMLInputElement>;
  bullets: HTMLSelectElement;
  themes: HTMLInputElement[];
  stats: HTMLElement;
  previewHeading: HTMLElement;
  previewList: HTMLElement;
  cancelButton: HTMLButtonElement;
  createButton: HTMLButtonElement;
}

type Attrs = Record<string, string>;

function el<K extends keyof HTMLElementTagNameMap>(
  doc: Document, tag: K, className?: string, attrs: Attrs = {}, text?: string,
): HTMLElementTagNameMap[K] {
  const node = doc.createElement(tag);
  if (className) node.className = className;
  for (const [name, value] of Object.entries(attrs)) node.setAttribute(name, value);
  if (text !== undefined) node.textContent = text;
  return node;
}

function checkbox(doc: Document, key: CheckOptionKey, label: string): { row: HTMLElement; input: HTMLInputElement } {
  const row = el(doc, 'label', 'hop-d2d-check');
  const input = el(doc, 'input', undefined, { type: 'checkbox', 'data-d2d': key });
  row.append(input, el(doc, 'span', undefined, {}, label));
  return { row, input };
}

function buildForm(doc: Document, refs: Partial<DialogRefs> & { checks: DialogRefs['checks'] }): HTMLElement {
  const form = el(doc, 'section', 'hop-d2d-form');

  const titleField = el(doc, 'label', 'hop-d2d-field');
  titleField.append(el(doc, 'span', 'hop-d2d-label', {}, t('hop.docToDeck.fieldTitle')));
  const titleInput = el(doc, 'input', 'hop-d2d-input', {
    type: 'text', 'data-d2d': 'title', maxlength: String(MAX_TITLE_CHARS), autocomplete: 'off', enterkeyhint: 'done',
  });
  titleField.append(titleInput);
  refs.titleInput = titleInput;

  const options = el(doc, 'fieldset', 'hop-d2d-group');
  options.append(el(doc, 'legend', 'hop-d2d-legend', {}, t('hop.docToDeck.optionsLegend')));
  const checks: Array<[CheckOptionKey, string]> = [
    ['coverSlide', t('hop.docToDeck.optCover')],
    ['sectionSlides', t('hop.docToDeck.optSections')],
    ['notesFromBody', t('hop.docToDeck.optNotes')],
    ['includeAutoHeadings', t('hop.docToDeck.optAutoHeadings')],
  ];
  for (const [key, label] of checks) {
    const made = checkbox(doc, key, label);
    refs.checks[key] = made.input;
    options.append(made.row);
  }
  const bulletsRow = el(doc, 'label', 'hop-d2d-field hop-d2d-field-inline');
  bulletsRow.append(el(doc, 'span', 'hop-d2d-label', {}, t('hop.docToDeck.maxBullets')));
  const select = el(doc, 'select', 'hop-d2d-select', { 'data-d2d': 'bullets' });
  for (let n = MIN_BULLETS_PER_SLIDE; n <= MAX_BULLETS_PER_SLIDE; n += 1) {
    select.append(el(doc, 'option', undefined, { value: String(n) }, String(n)));
  }
  refs.bullets = select;
  bulletsRow.append(select);
  options.append(bulletsRow);

  const themes = el(doc, 'fieldset', 'hop-d2d-group hop-d2d-themes', { role: 'radiogroup' });
  themes.append(el(doc, 'legend', 'hop-d2d-legend', {}, t('hop.docToDeck.themeLegend')));
  refs.themes = [];
  for (const theme of SLIDE_THEMES) {
    const chip = el(doc, 'label', 'hop-d2d-theme');
    const radio = el(doc, 'input', undefined, { type: 'radio', name: 'hop-d2d-theme', value: theme.id, 'data-d2d': 'theme' });
    const swatch = el(doc, 'span', 'hop-d2d-swatch', { 'aria-hidden': 'true' });
    swatch.style.setProperty('--d2d-sw-bg', theme.bg);
    swatch.style.setProperty('--d2d-sw-surface', theme.surface);
    swatch.style.setProperty('--d2d-sw-accent', theme.accent1);
    swatch.style.setProperty('--d2d-sw-title', theme.titleColor);
    chip.append(radio, swatch, el(doc, 'span', 'hop-d2d-theme-name', {}, themeName(theme)));
    refs.themes.push(radio);
    themes.append(chip);
  }

  const rules = el(doc, 'section', 'hop-d2d-rules');
  rules.append(el(doc, 'h4', 'hop-d2d-subtitle', {}, t('hop.docToDeck.rulesTitle')));
  const list = el(doc, 'ul', 'hop-d2d-rule-list');
  for (const key of ['hop.docToDeck.rulesLevel1', 'hop.docToDeck.rulesLevel2', 'hop.docToDeck.rulesLevel3']) {
    list.append(el(doc, 'li', undefined, {}, t(key)));
  }
  const stats = el(doc, 'p', 'hop-d2d-stats', { 'data-d2d': 'stats' });
  refs.stats = stats;
  rules.append(list, stats);

  form.append(titleField, options, themes, rules);
  return form;
}

/** Builds the (hidden-until-mounted) dialog tree. */
export function buildDialog(doc: Document): DialogRefs {
  const refs: Partial<DialogRefs> & { checks: DialogRefs['checks'] } = { checks: {} as DialogRefs['checks'] };
  const backdrop = el(doc, 'div', 'hop-d2d-backdrop', { id: 'hop-doc-to-deck-backdrop' });
  const dialog = el(doc, 'div', 'hop-d2d-dialog', {
    id: 'hop-doc-to-deck-dialog', role: 'dialog', 'aria-modal': 'true', 'aria-labelledby': 'hop-d2d-heading', tabindex: '-1',
  });

  const header = el(doc, 'header', 'hop-d2d-header');
  header.append(el(doc, 'h3', 'hop-d2d-heading', { id: 'hop-d2d-heading' }, t('hop.docToDeck.command')));
  const closeButton = el(doc, 'button', 'hop-d2d-close', { type: 'button', 'aria-label': t('hop.common.close'), 'data-d2d': 'close' }, '✕');
  header.append(closeButton);

  const status = el(doc, 'p', 'hop-d2d-status', { role: 'status', 'aria-live': 'polite', 'data-d2d': 'status' });
  const notices = el(doc, 'div', 'hop-d2d-notices', { 'data-d2d': 'notices' });

  const preview = el(doc, 'section', 'hop-d2d-preview', { 'aria-labelledby': 'hop-d2d-preview-heading' });
  const previewHeading = el(doc, 'h4', 'hop-d2d-subtitle', { id: 'hop-d2d-preview-heading', 'data-d2d': 'preview-heading' }, t('hop.docToDeck.previewTitle'));
  const previewList = el(doc, 'ol', 'hop-d2d-preview-list', { 'data-d2d': 'preview-list' });
  preview.append(previewHeading, previewList);

  const body = el(doc, 'div', 'hop-d2d-body');
  body.append(buildForm(doc, refs), preview);

  const footer = el(doc, 'footer', 'hop-d2d-footer');
  const cancelButton = el(doc, 'button', 'hop-d2d-btn', { type: 'button', 'data-d2d': 'cancel' }, t('hop.common.cancel'));
  const createButton = el(doc, 'button', 'hop-d2d-btn hop-d2d-primary', { type: 'button', 'data-d2d': 'create' }, t('hop.docToDeck.create'));
  footer.append(cancelButton, createButton);

  dialog.append(header, status, notices, body, footer);
  backdrop.append(dialog);
  return {
    backdrop, dialog, closeButton, status, notices, body, cancelButton, createButton, previewHeading, previewList,
    titleInput: refs.titleInput as HTMLInputElement,
    checks: refs.checks,
    bullets: refs.bullets as HTMLSelectElement,
    themes: refs.themes as HTMLInputElement[],
    stats: refs.stats as HTMLElement,
  };
}

/** Writes the options into the controls (does not touch the title field: the user may be typing). */
export function syncControls(refs: DialogRefs, options: DocToDeckOptions): void {
  for (const key of Object.keys(refs.checks) as CheckOptionKey[]) refs.checks[key].checked = options[key];
  refs.bullets.value = String(options.maxBullets);
  for (const radio of refs.themes) radio.checked = radio.value === options.themeId;
}

export function renderNotices(refs: DialogRefs, plan: DeckPlan | null): void {
  const doc = refs.notices.ownerDocument;
  refs.notices.replaceChildren(
    ...(plan?.preview.notices ?? []).map((notice) =>
      el(doc, 'p', `hop-d2d-notice is-${notice.severity}`, { 'data-notice': notice.code }, noticeText(notice))),
  );
}

export function renderPreview(refs: DialogRefs, plan: DeckPlan | null): void {
  const doc = refs.previewList.ownerDocument;
  const rows: HTMLElement[] = [];
  if (plan) {
    plan.preview.slides.forEach((slide, index) => {
      const row = el(doc, 'li', 'hop-d2d-row', { 'data-kind': slide.kind, 'data-index': String(index) });
      row.append(
        el(doc, 'span', 'hop-d2d-kind', {}, slideKindText(slide.kind)),
        el(doc, 'span', 'hop-d2d-row-title', { title: slide.title }, slide.title),
      );
      const meta = slide.bullets > 0
        ? el(doc, 'span', 'hop-d2d-row-meta', { 'aria-label': t('hop.docToDeck.bulletsAria', { count: slide.bullets }) }, `• ${slide.bullets}`)
        : slide.kind === 'content'
          ? el(doc, 'span', 'hop-d2d-row-meta is-empty', {}, t('hop.docToDeck.titleOnly'))
          : null;
      if (meta) row.append(meta);
      rows.push(row);
    });
    if (plan.preview.hiddenSlides > 0) {
      rows.push(el(doc, 'li', 'hop-d2d-more', {}, t('hop.docToDeck.previewMore', { count: plan.preview.hiddenSlides })));
    }
  }
  refs.previewList.replaceChildren(...rows);
  refs.previewHeading.textContent = plan && plan.preview.slideCount > 0
    ? `${t('hop.docToDeck.previewTitle')} · ${t('hop.docToDeck.previewCount', { count: plan.preview.slideCount })}`
    : t('hop.docToDeck.previewTitle');
  refs.stats.textContent = plan ? headingStatsText(plan.preview.counts) : '';
}
