import { parseXml, type XmlElement } from '../../core/docx/xml';
import { readZipEntries } from '../../core/docx/zip';
import { recalculateWorkbook } from '../engine/calc-engine';
import { parseCellRef, parseRangeRef } from '../engine/cell-ref';
import { parseUserInput } from '../engine/number-format';
import {
  cellKey,
  createEmptySheet,
  createWorkbook,
  type CellBorders,
  type CellStyle,
  type CellValue,
  type Workbook,
} from '../engine/workbook-model';

const BUILTIN_NUM_FMTS: Record<number, string> = {
  0: 'General',
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  14: 'yyyy-mm-dd',
  15: 'dd-mmm-yy',
  16: 'dd-mmm',
  17: 'mmm-yy',
  20: 'hh:mm',
  21: 'hh:mm:ss',
  22: 'yyyy-mm-dd hh:mm',
};

const decoder = new TextDecoder('utf-8');

function childEls(el: XmlElement | undefined, local?: string): XmlElement[] {
  if (!el) return [];
  const out: XmlElement[] = [];
  for (const child of el.children) {
    if (typeof child !== 'string' && (!local || child.local === local)) {
      out.push(child);
    }
  }
  return out;
}

function firstChild(el: XmlElement | undefined, local: string): XmlElement | undefined {
  if (!el) return undefined;
  for (const child of el.children) {
    if (typeof child !== 'string' && child.local === local) return child;
  }
  return undefined;
}

function textContent(el: XmlElement | undefined): string {
  if (!el) return '';
  let out = '';
  for (const child of el.children) {
    out += typeof child === 'string' ? child : textContent(child);
  }
  return out;
}

function resolveTarget(baseDir: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const parts = `${baseDir}/${target}`.split('/');
  const stack: string[] = [];
  for (const p of parts) {
    if (!p || p === '.') continue;
    if (p === '..') stack.pop();
    else stack.push(p);
  }
  return stack.join('/');
}

function normalizeArgb(rgb?: string): string | undefined {
  if (!rgb) return undefined;
  const clean = rgb.trim().replace(/^#/, '');
  if (clean.length === 8) return `#${clean.slice(2)}`;
  if (clean.length === 6) return `#${clean}`;
  return undefined;
}

function parseSharedStrings(entries: Map<string, Uint8Array>): string[] {
  const bytes = entries.get('xl/sharedStrings.xml');
  if (!bytes) return [];
  const root = parseXml(decoder.decode(bytes));
  const sst = firstChild(root, 'sst') ?? root;
  return childEls(sst, 'si').map((si) => {
    const t = firstChild(si, 't');
    if (t) return textContent(t);
    return childEls(si, 'r').map((r) => textContent(firstChild(r, 't'))).join('');
  });
}

function parseStyles(entries: Map<string, Uint8Array>): CellStyle[] {
  const bytes = entries.get('xl/styles.xml');
  if (!bytes) return [];
  const root = parseXml(decoder.decode(bytes));
  const ss = firstChild(root, 'styleSheet') ?? root;

  const numFmts = { ...BUILTIN_NUM_FMTS };
  for (const nf of childEls(firstChild(ss, 'numFmts'), 'numFmt')) {
    const id = Number(nf.attrs.numFmtId);
    if (Number.isFinite(id) && nf.attrs.formatCode) {
      numFmts[id] = nf.attrs.formatCode;
    }
  }

  const fonts: Array<Partial<CellStyle>> = childEls(firstChild(ss, 'fonts'), 'font').map((f) => {
    const sz = Number(firstChild(f, 'sz')?.attrs.val);
    const name = firstChild(f, 'name')?.attrs.val;
    const color = normalizeArgb(firstChild(f, 'color')?.attrs.rgb);
    return {
      ...(name ? { fontFamily: name } : {}),
      ...(Number.isFinite(sz) && sz > 0 ? { fontSizePt: sz } : {}),
      ...(firstChild(f, 'b') ? { bold: true } : {}),
      ...(firstChild(f, 'i') ? { italic: true } : {}),
      ...(firstChild(f, 'u') ? { underline: true } : {}),
      ...(firstChild(f, 'strike') ? { strikethrough: true } : {}),
      ...(color ? { color } : {}),
    };
  });

  const fills: Array<string | undefined> = childEls(firstChild(ss, 'fills'), 'fill').map((fill) => {
    const pat = firstChild(fill, 'patternFill');
    if (!pat || pat.attrs.patternType === 'none' || pat.attrs.patternType === 'gray125') return undefined;
    return normalizeArgb(firstChild(pat, 'fgColor')?.attrs.rgb);
  });

  const borders: Array<CellBorders | undefined> = childEls(firstChild(ss, 'borders'), 'border').map((b) => {
    const out: CellBorders = {};
    for (const side of ['top', 'right', 'bottom', 'left'] as const) {
      const sEl = firstChild(b, side);
      const st = sEl?.attrs.style;
      if (st && st !== 'none') {
        const col = normalizeArgb(firstChild(sEl, 'color')?.attrs.rgb);
        out[side] = {
          style: st === 'double' ? 'double' : st === 'medium' || st === 'thick' ? 'medium' : 'thin',
          ...(col ? { color: col } : {}),
        };
      }
    }
    return Object.keys(out).length > 0 ? out : undefined;
  });

  return childEls(firstChild(ss, 'cellXfs'), 'xf').map((xf) => {
    const font = fonts[Number(xf.attrs.fontId)] ?? {};
    const bg = fills[Number(xf.attrs.fillId)];
    const border = borders[Number(xf.attrs.borderId)];
    const numFmtId = Number(xf.attrs.numFmtId);
    const numFmt = numFmts[numFmtId];
    const alignEl = firstChild(xf, 'alignment');
    const h = alignEl?.attrs.horizontal;
    const hAlign = h === 'left' || h === 'center' || h === 'right' ? h : undefined;
    const wrap = alignEl?.attrs.wrapText === '1' || alignEl?.attrs.wrapText === 'true' ? true : undefined;

    return {
      ...font,
      ...(bg ? { bg } : {}),
      ...(border ? { borders: border } : {}),
      ...(numFmt && numFmt !== 'General' ? { numFmt } : {}),
      ...(hAlign ? { hAlign } : {}),
      ...(wrap ? { wrap } : {}),
    };
  });
}

export async function readXlsxBytes(bytes: Uint8Array, fileName = 'workbook.xlsx'): Promise<Workbook> {
  const entries = await readZipEntries(bytes);
  const sharedStrings = parseSharedStrings(entries);
  const cellStyles = parseStyles(entries);

  const wbBytes = entries.get('xl/workbook.xml');
  if (!wbBytes) throw new Error('Invalid XLSX: missing xl/workbook.xml');
  const wbRoot = parseXml(decoder.decode(wbBytes));
  const wbEl = firstChild(wbRoot, 'workbook') ?? wbRoot;

  const relMap = new Map<string, string>();
  const relBytes = entries.get('xl/_rels/workbook.xml.rels');
  if (relBytes) {
    const relRoot = parseXml(decoder.decode(relBytes));
    for (const rel of childEls(firstChild(relRoot, 'Relationships') ?? relRoot, 'Relationship')) {
      if (rel.attrs.Id && rel.attrs.Target) {
        relMap.set(rel.attrs.Id, resolveTarget('xl', rel.attrs.Target));
      }
    }
  }

  const sheets = [];
  const sheetEls = childEls(firstChild(wbEl, 'sheets'), 'sheet');
  for (let i = 0; i < sheetEls.length; i += 1) {
    const sMeta = sheetEls[i];
    const name = sMeta.attrs.name || `Sheet${i + 1}`;
    const rId = sMeta.attrs['r:id'] || sMeta.attrs.id || '';
    const sheetPath = relMap.get(rId) || `xl/worksheets/sheet${i + 1}.xml`;
    const sheetBytes = entries.get(sheetPath);
    const sheet = createEmptySheet(name, `sheet-${i + 1}`);

    if (sheetBytes) {
      const wsRoot = parseXml(decoder.decode(sheetBytes));
      const ws = firstChild(wsRoot, 'worksheet') ?? wsRoot;

      const sheetViews = firstChild(ws, 'sheetViews');
      const sheetView = firstChild(sheetViews, 'sheetView');
      if (sheetView?.attrs.showGridLines === '0') sheet.showGridlines = false;
      const pane = firstChild(sheetView, 'pane');
      if (pane && pane.attrs.state?.startsWith('frozen')) {
        const ySplit = Number(pane.attrs.ySplit ?? 0);
        const xSplit = Number(pane.attrs.xSplit ?? 0);
        if (ySplit > 0 || xSplit > 0) {
          sheet.freeze = { row: Math.round(ySplit), col: Math.round(xSplit) };
        }
      }

      for (const colEl of childEls(firstChild(ws, 'cols'), 'col')) {
        const min = Number(colEl.attrs.min);
        const max = Number(colEl.attrs.max);
        const wChars = Number(colEl.attrs.width);
        if (Number.isFinite(min) && Number.isFinite(max) && Number.isFinite(wChars) && wChars > 0) {
          const px = Math.max(36, Math.min(420, Math.round(wChars * 8)));
          for (let c = min - 1; c <= max - 1; c += 1) {
            if (c >= 0 && c < 256) sheet.colWidths[c] = px;
          }
        }
      }

      const sheetData = firstChild(ws, 'sheetData');
      for (const rowEl of childEls(sheetData, 'row')) {
        const rowNum = Number(rowEl.attrs.r);
        const rIdx = Number.isFinite(rowNum) && rowNum > 0 ? rowNum - 1 : -1;
        const ht = Number(rowEl.attrs.ht);
        if (rIdx >= 0 && Number.isFinite(ht) && ht > 0) {
          sheet.rowHeights[rIdx] = Math.max(18, Math.round((ht * 96) / 72));
        }

        for (const cEl of childEls(rowEl, 'c')) {
          const coord = cEl.attrs.r ? parseCellRef(cEl.attrs.r) : null;
          if (!coord) continue;

          const fEl = firstChild(cEl, 'f');
          const vEl = firstChild(cEl, 'v');
          const isEl = firstChild(cEl, 'is');
          const tAttr = cEl.attrs.t ?? '';
          const sIdx = Number(cEl.attrs.s);
          const style = Number.isFinite(sIdx) && cellStyles[sIdx] ? { ...cellStyles[sIdx] } : undefined;

          let raw = '';
          let val: CellValue = null;
          if (fEl) {
            const fTxt = textContent(fEl);
            raw = fTxt.startsWith('=') ? fTxt : `=${fTxt}`;
            const cached = textContent(vEl);
            if (cached !== '' && !Number.isNaN(Number(cached))) val = Number(cached);
          } else if (tAttr === 's') {
            const sIndex = Number(textContent(vEl));
            raw = sharedStrings[sIndex] ?? '';
            val = raw;
          } else if (tAttr === 'inlineStr') {
            raw = textContent(firstChild(isEl, 't')) || textContent(isEl);
            val = raw;
          } else if (tAttr === 'b') {
            const b = textContent(vEl) === '1';
            raw = b ? 'TRUE' : 'FALSE';
            val = b;
          } else if (tAttr === 'str') {
            raw = textContent(vEl);
            val = raw;
          } else if (vEl) {
            raw = textContent(vEl);
            const parsed = parseUserInput(raw);
            val = parsed.value;
          }

          if (raw !== '' || style) {
            sheet.cells[cellKey(coord.row, coord.col)] = {
              raw,
              value: val,
              ...(style && Object.keys(style).length > 0 ? { style } : {}),
            };
          }
        }
      }

      for (const mEl of childEls(firstChild(ws, 'mergeCells'), 'mergeCell')) {
        const range = mEl.attrs.ref ? parseRangeRef(mEl.attrs.ref) : null;
        if (range) sheet.merges.push(range);
      }

      const afEl = firstChild(ws, 'autoFilter');
      if (afEl?.attrs.ref) {
        const range = parseRangeRef(afEl.attrs.ref);
        if (range) sheet.filter = { range, columns: {} };
      }
    }

    sheets.push(sheet);
  }

  const wb = createWorkbook(fileName, sheets.length > 0 ? sheets : [createEmptySheet('Sheet1')]);
  recalculateWorkbook(wb);
  return wb;
}
