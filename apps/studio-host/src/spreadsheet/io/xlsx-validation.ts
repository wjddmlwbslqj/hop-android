import { childElements, escapeXml, firstChild, textContent, type XmlElement } from '../../core/docx/xml';
import type { SheetValidation } from '../engine/workbook-model';

/**
 * Data validation <-> `<dataValidations>`. HOP keeps the rules of a foreign file and writes them back;
 * it does not enforce them while typing.
 */

/** Attributes of `CT_DataValidation` that are copied (everything else is ignored, so no unknown text is echoed into the file). */
const ATTRIBUTES = [
  'type',
  'errorStyle',
  'imeMode',
  'operator',
  'allowBlank',
  'showDropDown',
  'showInputMessage',
  'showErrorMessage',
  'errorTitle',
  'error',
  'promptTitle',
  'prompt',
  'sqref',
] as const;

/** Excel's own limit for the number of rules per sheet. */
const MAX_RULES = 65534;

export function buildDataValidationsXml(validations: readonly SheetValidation[] | undefined): string {
  const rules = (validations ?? []).filter((v) => (v.attrs.sqref ?? '').trim() !== '').slice(0, MAX_RULES);
  if (rules.length === 0) return '';
  const body = rules
    .map((rule) => {
      const attrs = ATTRIBUTES.filter((name) => rule.attrs[name] !== undefined)
        .map((name) => ` ${name}="${escapeXml(rule.attrs[name])}"`)
        .join('');
      const f1 = rule.formula1 !== undefined ? `<formula1>${escapeXml(rule.formula1)}</formula1>` : '';
      const f2 = rule.formula2 !== undefined ? `<formula2>${escapeXml(rule.formula2)}</formula2>` : '';
      return `<dataValidation${attrs}>${f1}${f2}</dataValidation>`;
    })
    .join('');
  return `<dataValidations count="${rules.length}">${body}</dataValidations>`;
}

export function readDataValidations(ws: XmlElement): SheetValidation[] {
  const container = firstChild(ws, 'dataValidations');
  return childElements(container, 'dataValidation')
    .map((el): SheetValidation => {
      const attrs: Record<string, string> = {};
      for (const name of ATTRIBUTES) {
        if (el.attrs[name] !== undefined) attrs[name] = el.attrs[name];
      }
      const f1 = firstChild(el, 'formula1');
      const f2 = firstChild(el, 'formula2');
      return { attrs, ...(f1 ? { formula1: textContent(f1) } : {}), ...(f2 ? { formula2: textContent(f2) } : {}) };
    })
    .filter((rule) => (rule.attrs.sqref ?? '').trim() !== '');
}
