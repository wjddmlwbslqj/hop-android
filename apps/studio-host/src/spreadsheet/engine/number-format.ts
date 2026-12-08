import { isCellError, type CellValue } from './workbook-model';

const EXCEL_EPOCH_MS = Date.UTC(1899, 11, 30);
const MS_PER_DAY = 86_400_000;

export function dateToExcelSerial(date: Date): number {
  const utc = Date.UTC(date.getFullYear(), date.getMonth(), date.getDate());
  return Math.round((utc - EXCEL_EPOCH_MS) / MS_PER_DAY);
}

export function excelSerialToDate(serial: number): Date {
  const ms = EXCEL_EPOCH_MS + serial * MS_PER_DAY;
  return new Date(ms);
}

export interface ParsedInput {
  value: CellValue;
  inferredNumFmt?: string;
}

export function parseUserInput(raw: string): ParsedInput {
  if (raw === '') return { value: null };
  if (raw.startsWith('=')) return { value: null };
  if (raw.startsWith("'")) return { value: raw.slice(1) };

  const trimmed = raw.trim();
  const upper = trimmed.toUpperCase();
  if (upper === 'TRUE') return { value: true };
  if (upper === 'FALSE') return { value: false };

  // ISO date YYYY-MM-DD
  const isoDate = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(trimmed);
  if (isoDate) {
    const y = Number(isoDate[1]);
    const m = Number(isoDate[2]);
    const d = Number(isoDate[3]);
    if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      const dt = new Date(Date.UTC(y, m - 1, d));
      const serial = Math.round((dt.getTime() - EXCEL_EPOCH_MS) / MS_PER_DAY);
      return { value: serial, inferredNumFmt: 'yyyy-mm-dd' };
    }
  }

  // Percentage e.g. 42.5%
  const pctMatch = /^([-+]?[\d,]+(?:\.\d+)?)\s*%$/.exec(trimmed);
  if (pctMatch) {
    const num = Number(pctMatch[1].replace(/,/g, ''));
    if (Number.isFinite(num)) {
      return { value: num / 100, inferredNumFmt: '0.0%' };
    }
  }

  // Currency prefix ₩, $, €, ¥
  const curMatch = /^([₩$€¥])\s*([-+]?[\d,]+(?:\.\d+)?)$/.exec(trimmed);
  if (curMatch) {
    const sym = curMatch[1];
    const num = Number(curMatch[2].replace(/,/g, ''));
    if (Number.isFinite(num)) {
      const decimals = curMatch[2].includes('.') ? '.00' : '';
      return { value: num, inferredNumFmt: `${sym}#,##0${decimals}` };
    }
  }

  // Plain or comma-separated number
  const numCandidate = trimmed.replace(/,/g, '');
  if (/^[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?$/.test(numCandidate)) {
    const num = Number(numCandidate);
    if (Number.isFinite(num)) {
      return {
        value: num,
        inferredNumFmt: trimmed.includes(',') ? '#,##0' : undefined,
      };
    }
  }

  return { value: raw };
}

export interface FormattedCell {
  text: string;
  colorHint?: string;
}

function pad2(n: number): string {
  return String(Math.floor(n)).padStart(2, '0');
}

function formatWithDecimals(num: number, decimals: number, useGrouping: boolean): string {
  const fixed = Math.abs(num).toFixed(decimals);
  if (!useGrouping) return `${num < 0 ? '-' : ''}${fixed}`;
  const [intPart, fracPart] = fixed.split('.');
  const grouped = intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  const body = fracPart !== undefined ? `${grouped}.${fracPart}` : grouped;
  return `${num < 0 ? '-' : ''}${body}`;
}

export function formatCellValue(value: CellValue, numFmt?: string): FormattedCell {
  if (value === null || value === undefined) return { text: '' };
  if (typeof value === 'boolean') return { text: value ? 'TRUE' : 'FALSE' };
  if (isCellError(value)) return { text: value.error, colorHint: '#dc2626' };
  if (typeof value === 'string') return { text: value };
  if (!Number.isFinite(value)) return { text: '#NUM!', colorHint: '#dc2626' };

  const fmt = (numFmt ?? '').trim();
  if (!fmt || fmt === 'General') {
    const rounded = Math.abs(value - Math.round(value)) < 1e-12 ? Math.round(value) : Number(value.toPrecision(12));
    return { text: String(rounded) };
  }

  const lower = fmt.toLowerCase();
  if (lower.includes('yyyy') || lower.includes('mm/dd') || lower.includes('mm-dd') || lower.includes('hh:mm')) {
    const dt = excelSerialToDate(value);
    const y = dt.getUTCFullYear();
    const m = pad2(dt.getUTCMonth() + 1);
    const d = pad2(dt.getUTCDate());
    if (lower.includes('hh:mm') && !lower.includes('yy')) {
      const frac = Math.abs(value % 1);
      const totalMins = Math.round(frac * 1440);
      return { text: `${pad2(totalMins / 60)}:${pad2(totalMins % 60)}` };
    }
    if (lower.includes('mm/dd/yyyy')) return { text: `${m}/${d}/${y}` };
    return { text: `${y}-${m}-${d}` };
  }

  if (fmt.includes('%')) {
    const dotMatch = /\.([0#]+)/.exec(fmt);
    const dec = dotMatch ? dotMatch[1].length : 0;
    return { text: `${formatWithDecimals(value * 100, dec, fmt.includes(','))}%` };
  }

  if (lower.includes('0.00e') || lower.includes('e+')) {
    return { text: value.toExponential(2).toUpperCase() };
  }

  const dotMatch = /\.([0#]+)/.exec(fmt);
  const decimals = dotMatch ? dotMatch[1].length : 0;
  const grouping = fmt.includes(',');
  const currencyMatch = /[₩$€¥£]/.exec(fmt);
  const symbol = currencyMatch ? currencyMatch[0] : '';

  const colorHint = value < 0 && fmt.includes('[Red]') ? '#dc2626' : undefined;
  const formatted = formatWithDecimals(value, decimals, grouping);
  if (symbol) {
    if (value < 0) return { text: `-${symbol}${formatted.slice(1)}`, colorHint };
    return { text: `${symbol}${formatted}`, colorHint };
  }
  return { text: formatted, colorHint };
}
