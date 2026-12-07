import type { CharFormat } from '../model';
import { el, type XmlElement } from '../xml';
import { W_NS } from './namespaces';
import { runPropertyElements } from './run-props';

const W_ROOT = { 'xmlns:w': W_NS };
/** Default tab stop in twips (HWP's default 40pt tab grid). */
const DEFAULT_TAB_STOP = 800;
const WORD_2013_COMPAT = 15;

/**
 * `word/styles.xml`: document defaults carry the dominant run formatting so
 * most runs need no direct properties; paragraphs always carry their own
 * direct formatting, so the styles never decide appearance.
 */
export function buildStyles(baseChar: CharFormat): XmlElement {
  const rPrDefault = el('w:rPr', {}, [
    ...runPropertyElements(baseChar, null),
    el('w:lang', { 'w:val': 'en-US', 'w:eastAsia': 'ko-KR', 'w:bidi': 'ar-SA' }),
  ]);
  return el('w:styles', W_ROOT, [
    el('w:docDefaults', {}, [
      el('w:rPrDefault', {}, [rPrDefault]),
      el('w:pPrDefault', {}, [el('w:pPr', {}, [el('w:spacing', { 'w:after': 0, 'w:line': 240, 'w:lineRule': 'auto' })])]),
    ]),
    style('paragraph', 'Normal', 'Normal', { isDefault: true, extra: [el('w:qFormat')] }),
    style('character', 'DefaultParagraphFont', 'Default Paragraph Font', { isDefault: true, extra: hidden(1) }),
    style('table', 'TableNormal', 'Normal Table', { isDefault: true, extra: [...hidden(99), tableNormalProps()] }),
    style('numbering', 'NoList', 'No List', { isDefault: true, extra: hidden(99) }),
    style('table', 'TableGrid', 'Table Grid', { basedOn: 'TableNormal', extra: [el('w:uiPriority', { 'w:val': 39 }), tableGridProps()] }),
  ]);
}

interface StyleOptions {
  isDefault?: boolean;
  basedOn?: string;
  extra: XmlElement[];
}

/** CT_Style order: name, basedOn, uiPriority, semiHidden, unhideWhenUsed, qFormat, pPr, rPr, tblPr. */
function style(type: string, styleId: string, name: string, options: StyleOptions): XmlElement {
  const attrs: Record<string, string | number> = { 'w:type': type };
  if (options.isDefault) attrs['w:default'] = 1;
  attrs['w:styleId'] = styleId;
  return el('w:style', attrs, [
    el('w:name', { 'w:val': name }),
    ...(options.basedOn ? [el('w:basedOn', { 'w:val': options.basedOn })] : []),
    ...options.extra,
  ]);
}

function hidden(priority: number): XmlElement[] {
  return [el('w:uiPriority', { 'w:val': priority }), el('w:semiHidden'), el('w:unhideWhenUsed')];
}

function tableNormalProps(): XmlElement {
  const side = (edge: string, value: number): XmlElement => el(`w:${edge}`, { 'w:w': value, 'w:type': 'dxa' });
  return el('w:tblPr', {}, [
    el('w:tblInd', { 'w:w': 0, 'w:type': 'dxa' }),
    el('w:tblCellMar', {}, [side('top', 0), side('left', 108), side('bottom', 0), side('right', 108)]),
  ]);
}

function tableGridProps(): XmlElement {
  const line = (edge: string): XmlElement => el(`w:${edge}`, { 'w:val': 'single', 'w:sz': 4, 'w:space': 0, 'w:color': 'auto' });
  return el('w:tblPr', {}, [
    el('w:tblBorders', {}, ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(line)),
  ]);
}

/** `word/settings.xml` in CT_Settings order. */
export function buildSettings(notePr: XmlElement[]): XmlElement {
  return el('w:settings', W_ROOT, [
    el('w:zoom', { 'w:percent': 100 }),
    el('w:defaultTabStop', { 'w:val': DEFAULT_TAB_STOP }),
    el('w:characterSpacingControl', { 'w:val': 'doNotCompress' }),
    ...notePr,
    el('w:compat', {}, [
      el('w:compatSetting', {
        'w:name': 'compatibilityMode', 'w:uri': 'http://schemas.microsoft.com/office/word', 'w:val': WORD_2013_COMPAT,
      }),
    ]),
  ]);
}
