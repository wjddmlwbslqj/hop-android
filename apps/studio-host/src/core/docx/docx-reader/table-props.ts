import type { BoxMargins, Color } from '../model';
import { attr, firstChild, type XmlElement } from '../xml';
import { twipsToHwp } from '../units';
import { readBorderSet, readMargins, type BorderSet } from './borders';
import { numberAttr, shadingFill, valAttr } from './ooxml-values';

export interface TableProps {
  borders: BorderSet;
  cellMargins: BoxMargins;
  align: 'left' | 'center' | 'right';
  indentLeft: number;
  shading: Color | null;
}

export interface CellProps {
  borders: BorderSet;
  margins: Partial<BoxMargins>;
  shading: Color | null | undefined;
  verticalAlign: 'top' | 'center' | 'bottom' | undefined;
}

/** Word's built-in cell margins: 0 top/bottom, 0.08" (108 twips) left/right. */
const DEFAULT_CELL_MARGINS: BoxMargins = { top: 0, bottom: 0, left: twipsToHwp(108), right: twipsToHwp(108) };

/** Merges `w:tblPr` elements in cascade order (table style chain, then the table's own). */
export function resolveTableProps(chain: Array<XmlElement | null>): TableProps {
  const props: TableProps = {
    borders: {},
    cellMargins: { ...DEFAULT_CELL_MARGINS },
    align: 'left',
    indentLeft: 0,
    shading: null,
  };
  for (const tblPr of chain) {
    if (!tblPr) continue;
    Object.assign(props.borders, readBorderSet(firstChild(tblPr, 'w:tblBorders')));
    Object.assign(props.cellMargins, readMargins(firstChild(tblPr, 'w:tblCellMar')));
    const jc = valAttr(firstChild(tblPr, 'w:jc'));
    if (jc === 'center') props.align = 'center';
    else if (jc === 'right' || jc === 'end') props.align = 'right';
    else if (jc === 'left' || jc === 'start') props.align = 'left';
    const indent = firstChild(tblPr, 'w:tblInd');
    if (indent && (attr(indent, 'w:type') ?? 'dxa') === 'dxa') props.indentLeft = twipsToHwp(numberAttr(indent, 'w:w') ?? 0);
    const shading = shadingFill(firstChild(tblPr, 'w:shd'));
    if (shading !== undefined) props.shading = shading;
  }
  return props;
}

/** Merges `w:tcPr` elements in cascade order. */
export function resolveCellProps(chain: Array<XmlElement | null>): CellProps {
  const props: CellProps = { borders: {}, margins: {}, shading: undefined, verticalAlign: undefined };
  for (const tcPr of chain) {
    if (!tcPr) continue;
    Object.assign(props.borders, readBorderSet(firstChild(tcPr, 'w:tcBorders')));
    Object.assign(props.margins, readMargins(firstChild(tcPr, 'w:tcMar')));
    const shading = shadingFill(firstChild(tcPr, 'w:shd'));
    if (shading !== undefined) props.shading = shading;
    const vAlign = valAttr(firstChild(tcPr, 'w:vAlign'));
    if (vAlign === 'center' || vAlign === 'both') props.verticalAlign = 'center';
    else if (vAlign === 'bottom') props.verticalAlign = 'bottom';
    else if (vAlign === 'top') props.verticalAlign = 'top';
  }
  return props;
}
