import { childElements, escapeXml, firstChild, type XmlElement } from '../../core/docx/xml';
import type { DefinedName, Workbook, Worksheet } from '../engine/workbook-model';

/**
 * Defined names (`<definedNames>` of workbook.xml). HOP has no UI for them, but formulas of a foreign file use
 * them, so they are written back unchanged; without them Excel shows `#NAME?` in those formulas.
 */

/** Excel recreates the auto-filter name itself from `<autoFilter>`. */
const AUTO_FILTER_NAME = '_xlnm._FilterDatabase';

export function buildDefinedNamesXml(wb: Workbook): string {
  const names = (wb.definedNames ?? []).filter((n) => n.name !== '' && n.ref.trim() !== '');
  const written: string[] = [];
  for (const entry of names) {
    let scope = '';
    if (entry.sheetId !== undefined) {
      const index = wb.sheets.findIndex((sheet) => sheet.id === entry.sheetId);
      if (index < 0) continue; // the sheet of a sheet-scoped name was deleted
      scope = ` localSheetId="${index}"`;
    }
    written.push(
      `<definedName name="${escapeXml(entry.name)}"${scope}${entry.hidden ? ' hidden="1"' : ''}>${escapeXml(entry.ref)}</definedName>`,
    );
  }
  return written.length > 0 ? `<definedNames>${written.join('')}</definedNames>` : '';
}

/** `sheets` are the worksheets in `<sheets>` order (index = `localSheetId`). */
export function readDefinedNames(workbookEl: XmlElement, sheets: readonly Worksheet[]): DefinedName[] {
  const out: DefinedName[] = [];
  for (const el of childElements(firstChild(workbookEl, 'definedNames'), 'definedName')) {
    const name = el.attrs.name;
    const ref = el.children.filter((c): c is string => typeof c === 'string').join('').trim();
    if (!name || !ref || name === AUTO_FILTER_NAME) continue;
    const localIndex = el.attrs.localSheetId === undefined ? -1 : Number(el.attrs.localSheetId);
    if (el.attrs.localSheetId !== undefined && !sheets[localIndex]) continue;
    out.push({
      name,
      ref,
      ...(localIndex >= 0 ? { sheetId: sheets[localIndex].id } : {}),
      ...(el.attrs.hidden === '1' || el.attrs.hidden === 'true' ? { hidden: true } : {}),
    });
  }
  return out;
}
