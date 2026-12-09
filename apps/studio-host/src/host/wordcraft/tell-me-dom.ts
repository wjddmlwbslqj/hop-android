/**
 * DOM of the Tell Me palette (dialog shell and result rows). No state: `tell-me.ts` owns selection, focus and events.
 * Ids and classes of the document palette are unchanged; the workspace palettes only add attributes.
 */
import { t } from '../../hop-i18n';
import { isWorkspaceMode, paletteTextKeys, type PaletteEntry } from './tell-me-modes';
import type { PaletteSection, PaletteSectionKind } from './tell-me-palette';
import type { AppMode } from '../bridges/app-mode';

export interface PaletteShell {
  backdrop: HTMLElement;
  dialog: HTMLElement;
  input: HTMLInputElement;
  results: HTMLElement;
}

export const RESULTS_ID = 'hop-tell-me-results';

export function buildShell(mode: AppMode): PaletteShell {
  const keys = paletteTextKeys(mode);
  const backdrop = document.createElement('div');
  backdrop.id = 'hop-tell-me-backdrop';
  backdrop.className = 'hop-tm-backdrop';
  backdrop.dataset.mode = mode;

  const dialog = document.createElement('div');
  dialog.id = 'hop-tell-me-dialog';
  dialog.className = 'hop-tm-dialog';
  dialog.setAttribute('role', 'dialog');
  dialog.setAttribute('aria-modal', 'true');
  dialog.setAttribute('aria-label', t(keys.title));

  const searchRow = document.createElement('div');
  searchRow.className = 'hop-tm-search-row';
  const icon = document.createElement('span');
  icon.className = 'hop-tm-icon';
  icon.textContent = '🔍';
  icon.setAttribute('aria-hidden', 'true');

  const input = document.createElement('input');
  input.id = 'hop-tell-me-input';
  input.type = 'search';
  input.className = 'hop-tm-input';
  input.placeholder = t(keys.placeholder);
  input.setAttribute('aria-label', t(keys.placeholder));
  input.setAttribute('role', 'combobox');
  input.setAttribute('aria-expanded', 'true');
  input.setAttribute('aria-controls', RESULTS_ID);
  input.setAttribute('aria-autocomplete', 'list');
  if (isWorkspaceMode(mode)) {
    // Soft keyboard friendly: a "go" key, no auto-capitalisation or correction of command words.
    input.enterKeyHint = 'go';
    input.autocomplete = 'off';
    input.autocapitalize = 'off';
    input.spellcheck = false;
  }
  searchRow.append(icon, input);

  const results = document.createElement('div');
  results.id = RESULTS_ID;
  results.className = 'hop-tm-results';
  results.setAttribute('role', 'listbox');
  dialog.append(searchRow, results);
  backdrop.appendChild(dialog);
  return { backdrop, dialog, input, results };
}

const SECTION_KEYS: Record<Exclude<PaletteSectionKind, 'suggested'>, string> = {
  recent: 'hop.tellMe.recent',
  results: 'hop.tellMe.results',
  unavailable: 'hop.tellMeModes.unavailable',
};

export function sectionTitle(kind: PaletteSectionKind, mode: AppMode): string {
  return t(kind === 'suggested' ? paletteTextKeys(mode).suggested : SECTION_KEYS[kind]);
}

export function buildRow(entry: PaletteEntry, index: number, selected: boolean): HTMLButtonElement {
  const btn = document.createElement('button');
  btn.type = 'button';
  btn.id = `hop-tm-opt-${index}`;
  btn.className = `hop-tm-item${selected ? ' is-selected' : ''}${entry.enabled ? '' : ' is-disabled'}`;
  btn.dataset.cmdId = entry.id;
  btn.setAttribute('role', 'option');
  btn.setAttribute('aria-selected', String(selected));
  // Rows are reached with the arrow keys; Tab must not wander through a long list.
  btn.tabIndex = -1;

  const left = document.createElement('span');
  left.className = 'hop-tm-item-label';
  left.textContent = entry.label;
  if (!entry.enabled) {
    btn.setAttribute('aria-disabled', 'true');
    const reason = document.createElement('span');
    reason.className = 'hop-tm-item-reason';
    reason.textContent = entry.reason ?? '';
    left.appendChild(reason);
    btn.title = entry.reason ?? '';
  }

  const right = document.createElement('span');
  right.className = 'hop-tm-item-meta';
  right.textContent = entry.meta;
  btn.append(left, right);
  return btn;
}

export function buildHeading(text: string): HTMLElement {
  const heading = document.createElement('div');
  heading.className = 'hop-tm-section';
  heading.setAttribute('role', 'presentation');
  heading.textContent = text;
  return heading;
}

export function buildMessage(text: string): HTMLElement {
  const empty = document.createElement('div');
  empty.className = 'hop-tm-empty';
  empty.textContent = text;
  return empty;
}

/** Paints `sections` into `results`; returns the flat list of rows in display order and their buttons. */
export function paintSections(
  results: HTMLElement,
  sections: readonly PaletteSection[],
  mode: AppMode,
): { rows: PaletteEntry[]; buttons: HTMLButtonElement[] } {
  results.replaceChildren();
  const rows: PaletteEntry[] = [];
  const buttons: HTMLButtonElement[] = [];
  for (const section of sections) {
    results.appendChild(buildHeading(sectionTitle(section.kind, mode)));
    for (const entry of section.entries) {
      const index = rows.length;
      const btn = buildRow(entry, index, false);
      rows.push(entry);
      buttons.push(btn);
      results.appendChild(btn);
    }
  }
  return { rows, buttons };
}
