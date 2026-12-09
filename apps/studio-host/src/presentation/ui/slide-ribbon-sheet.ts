/** The "From sheet" group of the slide ribbon's Insert tab: bring the sheet's table / chart onto the current slide. */
import { t } from '../../hop-i18n';

export interface FromSheetCallbacks {
  onImportSheetTable(): void;
  onImportSheetChart(): void;
}

function groupButton(label: string, tip: string, action: string, onClick: () => void): HTMLButtonElement {
  const button = document.createElement('button');
  button.type = 'button';
  button.className = 'hop-sl-btn';
  button.dataset.slAction = action;
  button.textContent = label;
  button.title = tip;
  button.addEventListener('click', onClick);
  return button;
}

export function createFromSheetGroup(cb: FromSheetCallbacks): HTMLElement {
  const group = document.createElement('div');
  group.className = 'hop-sl-group';
  group.dataset.slGroup = 'from-sheet';
  group.setAttribute('role', 'group');
  const caption = document.createElement('span');
  caption.className = 'hop-sl-group-label';
  caption.textContent = t('hop.slideSheetLink.groupFromSheet');
  group.setAttribute('aria-label', caption.textContent);
  group.append(
    caption,
    groupButton(`📥 ${t('hop.slideSheetLink.sheetTable')}`, t('hop.slideSheetLink.sheetTableTip'), 'import-sheet-table', cb.onImportSheetTable),
    groupButton(`📊 ${t('hop.slideSheetLink.sheetChart')}`, t('hop.slideSheetLink.sheetChartTip'), 'import-sheet-chart', cb.onImportSheetChart),
  );
  return group;
}
