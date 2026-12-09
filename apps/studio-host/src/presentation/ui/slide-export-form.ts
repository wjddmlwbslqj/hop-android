/**
 * The form of the export dialog: format radios (each with a one-line description) and the options of the chosen
 * format. It owns no behaviour besides reading / writing its own controls; the dialog decides what to do with them.
 */
import { t } from '../../hop-i18n';
import type { HandoutSlidesPerPage } from '../io/deck-handout';
import { defaultContentFor, EXPORT_FORMATS, normalizeExportOptions, type ExportFormat, type SlideExportOptions } from '../model/export-options';

export interface ExportForm {
  element: HTMLElement;
  getOptions(): SlideExportOptions;
  setFormat(format: ExportFormat): void;
  /** lock every control while an export runs */
  setDisabled(disabled: boolean): void;
  focusFirst(): void;
}

const FORMAT_KEYS: Record<ExportFormat, { label: string; desc: string }> = {
  markdown: { label: 'hop.slideExport.formatMarkdown', desc: 'hop.slideExport.descMarkdown' },
  handout: { label: 'hop.slideExport.formatHandout', desc: 'hop.slideExport.descHandout' },
  'png-zip': { label: 'hop.slideExport.formatPngZip', desc: 'hop.slideExport.descPngZip' },
};
const PER_PAGE: readonly HandoutSlidesPerPage[] = [1, 2, 3, 6];

function checkbox(label: string, checked: boolean, onChange: () => void): { row: HTMLLabelElement; input: HTMLInputElement } {
  const row = document.createElement('label');
  row.className = 'hop-sex-check';
  const input = document.createElement('input');
  input.type = 'checkbox';
  input.checked = checked;
  input.addEventListener('change', onChange);
  const text = document.createElement('span');
  text.textContent = label;
  row.append(input, text);
  return { row, input };
}

function hint(text: string): HTMLParagraphElement {
  const p = document.createElement('p');
  p.className = 'hop-sex-hint';
  p.textContent = text;
  return p;
}

function panel(format: ExportFormat, ...children: HTMLElement[]): HTMLElement {
  const div = document.createElement('div');
  div.className = 'hop-sex-panel';
  div.dataset.format = format;
  div.append(...children);
  return div;
}

function formatRow(id: ExportFormat, checked: boolean, onPick: (id: ExportFormat) => void): { row: HTMLLabelElement; radio: HTMLInputElement } {
  const row = document.createElement('label');
  row.className = 'hop-sex-format';
  const radio = document.createElement('input');
  radio.type = 'radio';
  radio.name = 'hop-sex-format';
  radio.value = id;
  radio.checked = checked;
  radio.addEventListener('change', () => { if (radio.checked) onPick(id); });
  const text = document.createElement('span');
  text.className = 'hop-sex-format-text';
  const title = document.createElement('strong');
  title.textContent = t(FORMAT_KEYS[id].label);
  const desc = document.createElement('small');
  desc.textContent = t(FORMAT_KEYS[id].desc);
  text.append(title, desc);
  row.append(radio, text);
  return { row, radio };
}

function perPageSelect(selected: number): { row: HTMLLabelElement; select: HTMLSelectElement } {
  const select = document.createElement('select');
  select.className = 'hop-sex-select';
  select.id = 'hop-sex-per-page';
  for (const n of PER_PAGE) {
    const option = document.createElement('option');
    option.value = String(n);
    option.textContent = t('hop.slideExport.perPageOption', { n });
    option.selected = n === selected;
    select.append(option);
  }
  const row = document.createElement('label');
  row.className = 'hop-sex-field';
  const text = document.createElement('span');
  text.textContent = t('hop.slideExport.optPerPage');
  row.append(text, select);
  return { row, select };
}

export function createExportForm(initial: SlideExportOptions, onChange: () => void): ExportForm {
  let format: ExportFormat = initial.format;
  const element = document.createElement('div');
  element.className = 'hop-sex-form';

  const fieldset = document.createElement('fieldset');
  fieldset.className = 'hop-sex-formats';
  const legend = document.createElement('legend');
  legend.textContent = t('hop.slideExport.formatLabel');
  fieldset.append(legend);
  const radios = new Map<ExportFormat, HTMLInputElement>();
  for (const id of EXPORT_FORMATS) {
    const { row, radio } = formatRow(id, id === format, (picked) => setFormat(picked));
    radios.set(id, radio);
    fieldset.append(row);
  }

  const mdNotes = checkbox(t('hop.slideExport.optNotes'), initial.markdown.includeNotes, onChange);
  const mdImages = checkbox(t('hop.slideExport.optImages'), initial.markdown.withImages, onChange);
  const markdownPanel = panel('markdown', mdNotes.row, mdImages.row, hint(t('hop.slideExport.hintImages')));

  const perPage = perPageSelect(initial.handout.slidesPerPage);
  const hoNotes = checkbox(t('hop.slideExport.optNotes'), initial.handout.includeNotes, onChange);
  const hoContent = checkbox(t('hop.slideExport.optContent'), initial.handout.includeContent, onChange);
  // 3 and 6 per page are thumbnail sheets: the body text is off by default there (still the user's choice)
  perPage.select.addEventListener('change', () => {
    hoContent.input.checked = defaultContentFor(Number(perPage.select.value) as HandoutSlidesPerPage);
    onChange();
  });
  const handoutPanel = panel('handout', perPage.row, hoNotes.row, hoContent.row, hint(t('hop.slideExport.hintHandout')));

  const showPanels = () => [markdownPanel, handoutPanel].forEach((p) => { p.hidden = p.dataset.format !== format; });
  function setFormat(next: ExportFormat): void {
    format = next;
    const radio = radios.get(next);
    if (radio) radio.checked = true;
    showPanels();
    onChange();
  }
  showPanels();
  element.append(fieldset, markdownPanel, handoutPanel);

  return {
    element,
    getOptions: () => normalizeExportOptions({
      format,
      markdown: { includeNotes: mdNotes.input.checked, withImages: mdImages.input.checked },
      handout: { slidesPerPage: Number(perPage.select.value), includeNotes: hoNotes.input.checked, includeContent: hoContent.input.checked },
    }),
    setFormat,
    setDisabled(disabled) {
      element.querySelectorAll<HTMLInputElement | HTMLSelectElement>('input, select').forEach((c) => { c.disabled = disabled; });
    },
    focusFirst() {
      radios.get(format)?.focus({ preventScroll: true });
    },
  };
}
