import { recalculateWorkbook } from '../engine/calc-engine';
import { formatCellValue, parseUserInput } from '../engine/number-format';
import {
  cellKey,
  createEmptySheet,
  createWorkbook,
  getCell,
  parseCellKey,
  type Workbook,
  type Worksheet,
} from '../engine/workbook-model';

export function parseCsvRows(text: string, delimiter = ','): string[][] {
  const clean = text.charCodeAt(0) === 0xfeff ? text.slice(1) : text;
  const rows: string[][] = [];
  let currentRow: string[] = [];
  let field = '';
  let inQuotes = false;

  for (let i = 0; i < clean.length; i += 1) {
    const ch = clean[i];
    if (inQuotes) {
      if (ch === '"') {
        if (clean[i + 1] === '"') {
          field += '"';
          i += 1;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
      continue;
    }

    if (ch === '"') {
      inQuotes = true;
    } else if (ch === delimiter) {
      currentRow.push(field);
      field = '';
    } else if (ch === '\r') {
      if (clean[i + 1] === '\n') i += 1;
      currentRow.push(field);
      rows.push(currentRow);
      currentRow = [];
      field = '';
    } else if (ch === '\n') {
      currentRow.push(field);
      rows.push(currentRow);
      currentRow = [];
      field = '';
    } else {
      field += ch;
    }
  }

  if (field.length > 0 || currentRow.length > 0) {
    currentRow.push(field);
    rows.push(currentRow);
  }
  return rows;
}

export function parseDelimitedToWorkbook(
  text: string,
  fileName = 'sheet.csv',
  delimiter?: string,
): Workbook {
  const sep = delimiter ?? (fileName.toLowerCase().endsWith('.tsv') ? '\t' : ',');
  const rows = parseCsvRows(text, sep);
  const sheetName = fileName.replace(/\.(csv|tsv)$/i, '').slice(0, 31) || 'Sheet1';
  const sheet = createEmptySheet(sheetName, 'sheet-csv');

  for (let r = 0; r < rows.length; r += 1) {
    for (let c = 0; c < rows[r].length; c += 1) {
      const raw = rows[r][c];
      if (raw === '') continue;
      const parsed = parseUserInput(raw);
      sheet.cells[cellKey(r, c)] = {
        raw,
        value: parsed.value,
        ...(parsed.inferredNumFmt ? { style: { numFmt: parsed.inferredNumFmt } } : {}),
      };
    }
  }

  const wb = createWorkbook(fileName, [sheet]);
  recalculateWorkbook(wb);
  return wb;
}

function escapeDelimitedField(val: string, delimiter: string): string {
  if (val.includes('"') || val.includes('\n') || val.includes('\r') || val.includes(delimiter)) {
    return `"${val.replace(/"/g, '""')}"`;
  }
  return val;
}

export function exportSheetToDelimited(sheet: Worksheet, delimiter = ','): string {
  let maxRow = -1;
  let maxCol = -1;
  for (const key of Object.keys(sheet.cells)) {
    const pos = parseCellKey(key);
    if (!pos) continue;
    if (pos.row > maxRow) maxRow = pos.row;
    if (pos.col > maxCol) maxCol = pos.col;
  }
  if (maxRow < 0 || maxCol < 0) return '';

  const lines: string[] = [];
  for (let r = 0; r <= maxRow; r += 1) {
    const fields: string[] = [];
    for (let c = 0; c <= maxCol; c += 1) {
      const cell = getCell(sheet, r, c);
      const formatted = cell ? formatCellValue(cell.value, cell.style?.numFmt).text : '';
      fields.push(escapeDelimitedField(formatted, delimiter));
    }
    lines.push(fields.join(delimiter));
  }
  return `${lines.join('\r\n')}\r\n`;
}
