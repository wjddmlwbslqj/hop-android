import type { TableSnapshot } from '../transfer/types';

/**
 * Pure text assembly for reading sheet rows aloud (one utterance per unit; Android TTS speaks one
 * utterance at a time). All words come from the caller-supplied labels, so the module stays free
 * of i18n and DOM.
 */
export interface SheetSpeechLabels {
  /** Spoken row marker, e.g. "3행" / "Row 3". Receives the 1-based sheet row. */
  rowLabel(row: number): string;
  /** Word announcing the header sentence, e.g. "머리글" / "Header". */
  headerLabel: string;
  /** Spoken in place of error values (#DIV/0! ...). Omitted: read as displayed. */
  errorLabel?: string;
  /** Between a column header and its value (default a space). */
  pairJoiner?: string;
  /** Between pairs (default ", "). */
  listSeparator?: string;
}

export interface SheetSpeechOptions {
  labels: SheetSpeechLabels;
  /** First snapshot row holds column headers. */
  headerRow: boolean;
  /** Read the header row itself as a sentence (default true when `headerRow`). */
  announceHeader?: boolean;
  /** Prefix data rows with their row label (default true). */
  includeRowLabel?: boolean;
  /** Utterances produced at most (default 500). */
  maxUnits?: number;
  /** Utterance length cap in characters; longer rows are split at separators (default 300). */
  maxUnitChars?: number;
}

export interface SpeechUnit {
  text: string;
  /** Index of the snapshot row this unit came from. */
  rowIndex: number;
  /** 0-based sheet row (from `sourceRows` when present). */
  sheetRow: number;
  isHeader: boolean;
}

const DEFAULT_MAX_UNITS = 500;
const DEFAULT_MAX_CHARS = 300;
const ERROR_TEXT = /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|N\/A|NUM!|CIRC!|NULL!)$/;

/** Collapses whitespace/newlines and strips control characters. */
export function cleanSpeechText(text: string): string {
  // eslint-disable-next-line no-control-regex
  return text.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f]/g, '').replace(/\s+/g, ' ').trim();
}

function spokenCell(text: string, labels: SheetSpeechLabels): string {
  const clean = cleanSpeechText(text);
  return labels.errorLabel && ERROR_TEXT.test(clean) ? labels.errorLabel : clean;
}

function hardSplit(text: string, max: number): string[] {
  const out: string[] = [];
  let rest = [...text];
  while (rest.length > max) {
    let cut = rest.slice(0, max).lastIndexOf(' ');
    if (cut < max * 0.5) cut = max;
    out.push(rest.slice(0, cut).join('').trim());
    rest = rest.slice(cut);
    while (rest[0] === ' ') rest = rest.slice(1);
  }
  if (rest.length > 0) out.push(rest.join(''));
  return out;
}

/** Splits at list separators first, then at spaces, then by length. Never returns empty parts. */
export function splitSpeechText(text: string, maxChars: number, separator = ', '): string[] {
  const max = Math.max(20, Math.floor(maxChars));
  if ([...text].length <= max) return text === '' ? [] : [text];
  const out: string[] = [];
  let current = '';
  for (const piece of text.split(separator)) {
    const candidate = current === '' ? piece : `${current}${separator}${piece}`;
    if ([...candidate].length <= max) {
      current = candidate;
      continue;
    }
    if (current !== '') out.push(current);
    current = piece;
  }
  if (current !== '') out.push(current);
  return out.flatMap((part) => ([...part].length > max ? hardSplit(part, max) : [part])).filter((p) => p !== '');
}

function rowCells(snapshot: TableSnapshot, row: number, labels: SheetSpeechLabels): string[] {
  return snapshot.cells[row].map((cell) => spokenCell(cell.text, labels));
}

function joinPairs(headers: string[] | null, values: string[], labels: SheetSpeechLabels): string {
  const joiner = labels.pairJoiner ?? ' ';
  const parts: string[] = [];
  values.forEach((value, c) => {
    if (value === '') return;
    const head = headers?.[c] ?? '';
    parts.push(head === '' ? value : `${head}${joiner}${value}`);
  });
  return parts.join(labels.listSeparator ?? ', ');
}

/**
 * One utterance per row ("헤더1 값1, 헤더2 값2, ..."), numbers and dates exactly as displayed.
 * With `headerRow`, row 0 supplies the headers; it is announced first as "Header: h1, h2, ..."
 * unless `announceHeader` is false. Empty rows are skipped. Rows longer than `maxUnitChars`
 * become several utterances; the total is capped at `maxUnits`.
 */
export function buildSpeechUnits(snapshot: TableSnapshot, opts: SheetSpeechOptions): SpeechUnit[] {
  const { labels } = opts;
  const maxUnits = opts.maxUnits ?? DEFAULT_MAX_UNITS;
  const maxChars = opts.maxUnitChars ?? DEFAULT_MAX_CHARS;
  const separator = labels.listSeparator ?? ', ';
  const headers = opts.headerRow && snapshot.rows > 0 ? rowCells(snapshot, 0, labels) : null;
  const units: SpeechUnit[] = [];
  const push = (text: string, rowIndex: number, isHeader: boolean) => {
    const sheetRow = snapshot.sourceRows?.[rowIndex] ?? rowIndex;
    for (const part of splitSpeechText(text, maxChars, separator)) {
      if (units.length < maxUnits) units.push({ text: part, rowIndex, sheetRow, isHeader });
    }
  };
  for (let r = 0; r < snapshot.rows && units.length < maxUnits; r += 1) {
    const values = rowCells(snapshot, r, labels);
    if (values.every((v) => v === '')) continue;
    if (r === 0 && headers) {
      if (opts.announceHeader !== false) push(`${labels.headerLabel}: ${values.filter((v) => v !== '').join(separator)}`, r, true);
      continue;
    }
    const body = joinPairs(headers, values, labels);
    const sheetRow = snapshot.sourceRows?.[r] ?? r;
    push(opts.includeRowLabel === false ? body : `${labels.rowLabel(sheetRow + 1)}. ${body}`, r, false);
  }
  return units;
}

/** The plain string form: `buildSpeechUnits(...).map((u) => u.text)`. */
export function buildSheetSpeechUnits(snapshot: TableSnapshot, opts: SheetSpeechOptions): string[] {
  return buildSpeechUnits(snapshot, opts).map((unit) => unit.text);
}
