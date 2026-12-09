/**
 * Row-list editing for the slide outline panel (pure, immutable). Every function takes the current
 * rows and returns `{ rows, focus, changed }`; the panel renders `rows` and puts the caret into row
 * `focus` (-1 = leave it). `applyOutlineEdits` (slide-outline-model.ts) turns the rows back into a deck.
 *
 * KEYBOARD MODEL (what the panel should bind):
 *   Enter            outlineEnter      caret at the end: new row below (a new SLIDE after a title row, placed
 *                                      after the slide's last row); caret inside the text: the text is split;
 *                                      on an EMPTY bullet row it promotes the row instead (Shift+Tab)
 *   Tab              outlineIndent     bullet: one level deeper, with its sub-items (max previous row + 1);
 *                                      title row: the slide becomes a bullet of the previous slide
 *   Shift+Tab        outlineOutdent    bullet: one level up with its sub-items; level 1 becomes a NEW SLIDE
 *   Backspace/Delete on an empty row   outlineRemove       bullet: row removed; title: the title row is removed and
 *                                      its bullets join the previous slide; notes: text cleared
 *   (command)        outlineRemoveSlide  deletes a slide with all of its rows
 *   Alt+Up / Alt+Down  outlineMove     moves the row with its sub-items among its siblings (a title moves the
 *                                      whole slide)
 *   Notes rows ('notes') are plain text fields: Enter/Tab/Shift+Tab/Move do nothing on them.
 * Levels are kept valid after every operation (a row is never deeper than the previous row + 1).
 * Notes rows belong to a slide by `slideId`, so promoting a bullet in the middle of a slide never
 * hands that slide's notes to the new slide.
 */
import { MAX_OUTLINE_LEVEL, type OutlineRow } from './slide-outline-model';

export interface OutlineEdit {
  rows: OutlineRow[];
  /** Row index that should receive the caret afterwards, -1 = unchanged. */
  focus: number;
  changed: boolean;
}

export type RowKeyFactory = () => string;

let keyCounter = 0;
const defaultKey: RowKeyFactory = () => {
  keyCounter += 1;
  return `new:${keyCounter.toString(36)}`;
};

const isTitle = (row: OutlineRow): boolean => row.kind === 'title' || row.level <= 0;
const noop = (rows: readonly OutlineRow[]): OutlineEdit => ({ rows: rows as OutlineRow[], focus: -1, changed: false });
const done = (rows: OutlineRow[], focus: number): OutlineEdit => ({ rows: normalizeLevels(rows), focus, changed: true });

/** [start, end) of the slide group that contains row `i` (start = its title row). */
export function groupBounds(rows: readonly OutlineRow[], i: number): { start: number; end: number } {
  let start = Math.max(0, Math.min(i, rows.length - 1));
  while (start > 0 && !isTitle(rows[start])) start -= 1;
  let end = start + 1;
  while (end < rows.length && !isTitle(rows[end])) end += 1;
  return { start, end };
}

/** End (exclusive) of row `i` together with its deeper sub-items; a title covers its whole slide. */
export function blockEnd(rows: readonly OutlineRow[], i: number): number {
  if (isTitle(rows[i])) return groupBounds(rows, i).end;
  let end = i + 1;
  while (end < rows.length && !isTitle(rows[end]) && rows[end].kind !== 'notes' && rows[end].level > rows[i].level) end += 1;
  return end;
}

/** Clamps body levels to 1..previous+1 inside every group (notes rows are ignored). */
export function normalizeLevels(rows: readonly OutlineRow[]): OutlineRow[] {
  let prev = 0;
  return rows.map((row) => {
    if (isTitle(row)) { prev = 0; return row; }
    if (row.kind === 'notes') return row;
    const level = Math.max(1, Math.min(MAX_OUTLINE_LEVEL, prev + 1, Math.trunc(row.level)));
    prev = level;
    return level === row.level ? row : { ...row, level };
  });
}

function splitCaret(text: string, caret: number | undefined): number {
  const at = Math.max(0, Math.min(text.length, Math.trunc(caret ?? text.length)));
  const code = text.charCodeAt(at - 1);
  return at > 0 && at < text.length && code >= 0xd800 && code <= 0xdbff ? at - 1 : at;
}

function newRow(kind: OutlineRow['kind'], level: number, text: string, makeKey: RowKeyFactory): OutlineRow {
  return { key: makeKey(), kind, level, text, slideId: null };
}

function shifted(rows: readonly OutlineRow[], from: number, to: number, delta: number): OutlineRow[] {
  return rows.map((r, k) => (k >= from && k < to && r.kind !== 'notes' ? { ...r, level: r.level + delta } : r));
}

export function outlineSetText(rows: readonly OutlineRow[], index: number, text: string): OutlineEdit {
  const row = rows[index];
  if (!row || row.text === text) return noop(rows);
  const next = rows.slice();
  next[index] = { ...row, text };
  return { rows: next, focus: -1, changed: true };
}

/** Enter. */
export function outlineEnter(rows: readonly OutlineRow[], index: number, caret?: number, makeKey: RowKeyFactory = defaultKey): OutlineEdit {
  const row = rows[index];
  if (!row || row.kind === 'notes') return noop(rows);
  if (!isTitle(row) && row.text.trim() === '') return outlineOutdent(rows, index, makeKey);
  const at = splitCaret(row.text, caret);
  const head = { ...row, text: row.text.slice(0, at) };
  const tail = row.text.slice(at);
  if (isTitle(row)) {
    const end = groupBounds(rows, index).end;
    return done([...rows.slice(0, index), head, ...rows.slice(index + 1, end), newRow('title', 0, tail, makeKey), ...rows.slice(end)], end);
  }
  const sibling = newRow(row.kind === 'text' ? 'text' : 'bullet', row.level, tail, makeKey);
  return done([...rows.slice(0, index), head, sibling, ...rows.slice(index + 1)], index + 1);
}

function demoteTitle(rows: readonly OutlineRow[], index: number): OutlineEdit {
  const { start, end } = groupBounds(rows, index);
  if (start !== index || index === 0) return noop(rows);
  const prev = groupBounds(rows, index - 1);
  const own = rows.slice(start, end);
  const notesText = own.find((r) => r.kind === 'notes')?.text ?? '';
  const parentSlide = rows[prev.start].slideId;
  const moved = own.filter((r) => r.kind !== 'notes').map((r, k): OutlineRow => {
    if (k > 0) return { ...r, level: Math.min(MAX_OUTLINE_LEVEL, r.level + 1) };
    const { elementId: _e, paragraphIndex: _p, ...rest } = r; // eslint-disable-line @typescript-eslint/no-unused-vars
    return { ...rest, kind: 'bullet', level: 1, slideId: parentSlide };
  });
  const before = rows.slice(prev.start, start);
  const notesAt = before.findIndex((r) => r.kind === 'notes');
  if (notesAt >= 0 && notesText.trim() !== '') {
    const old = before[notesAt];
    before[notesAt] = { ...old, text: old.text.trim() === '' ? notesText : `${old.text}\n${notesText}` };
  }
  const at = notesAt >= 0 ? notesAt : before.length;
  const next = [...rows.slice(0, prev.start), ...before.slice(0, at), ...moved, ...before.slice(at), ...rows.slice(end)];
  return done(next, prev.start + at);
}

/** Tab. */
export function outlineIndent(rows: readonly OutlineRow[], index: number): OutlineEdit {
  const row = rows[index];
  if (!row || row.kind === 'notes') return noop(rows);
  if (isTitle(row)) return demoteTitle(rows, index);
  let prev = 0;
  for (let k = index - 1; k >= 0; k -= 1) {
    if (rows[k].kind === 'notes') continue;
    prev = isTitle(rows[k]) ? 0 : rows[k].level;
    break;
  }
  if (row.level > prev || row.level + 1 > MAX_OUTLINE_LEVEL) return noop(rows);
  return done(shifted(rows, index, blockEnd(rows, index), 1), index);
}

/** Shift+Tab. */
export function outlineOutdent(rows: readonly OutlineRow[], index: number, makeKey: RowKeyFactory = defaultKey): OutlineEdit {
  const row = rows[index];
  if (!row || row.kind === 'notes' || isTitle(row)) return noop(rows);
  const end = blockEnd(rows, index);
  if (row.level > 1) return done(shifted(rows, index, end, -1), index);
  const promoted: OutlineRow = { key: makeKey(), kind: 'title', level: 0, text: row.text, slideId: null };
  const children = shifted(rows, index + 1, end, -1).slice(index + 1, end);
  return done([...rows.slice(0, index), promoted, ...children, ...rows.slice(end)], index);
}

/** Backspace/Delete on an empty row (or a command on any row). */
export function outlineRemove(rows: readonly OutlineRow[], index: number): OutlineEdit {
  const row = rows[index];
  if (!row) return noop(rows);
  if (row.kind === 'notes') return outlineSetText(rows, index, '');
  if (!isTitle(row)) return done([...rows.slice(0, index), ...rows.slice(index + 1)], Math.max(0, index - 1));
  const { start, end } = groupBounds(rows, index);
  if (start === 0) return noop(rows);
  const body = rows.slice(start + 1, end).filter((r) => r.kind !== 'notes');
  return done([...rows.slice(0, start), ...body, ...rows.slice(end)], start - 1);
}

/** Deletes the whole slide that contains row `index`; refuses to delete the last slide. */
export function outlineRemoveSlide(rows: readonly OutlineRow[], index: number): OutlineEdit {
  if (!rows[index] || rows.filter(isTitle).length <= 1) return noop(rows);
  const { start, end } = groupBounds(rows, index);
  const next = [...rows.slice(0, start), ...rows.slice(end)];
  return { rows: next, focus: Math.min(start, next.length - 1), changed: true };
}

function siblingStart(rows: readonly OutlineRow[], index: number, groupStart: number): number {
  let k = index - 1;
  while (k > groupStart && rows[k].kind !== 'notes' && rows[k].level > rows[index].level) k -= 1;
  return k > groupStart && rows[k].kind !== 'notes' && rows[k].level === rows[index].level ? k : -1;
}

/** Alt+Up (dir -1) / Alt+Down (dir 1): moves the row with its sub-items (a title moves its whole slide). */
export function outlineMove(rows: readonly OutlineRow[], index: number, dir: -1 | 1): OutlineEdit {
  const row = rows[index];
  if (!row || row.kind === 'notes') return noop(rows);
  const end = blockEnd(rows, index);
  const group = groupBounds(rows, index);
  if (dir < 0) {
    const start = isTitle(row) ? (index > 0 ? groupBounds(rows, index - 1).start : -1) : siblingStart(rows, index, group.start);
    if (start < 0) return noop(rows);
    return done([...rows.slice(0, start), ...rows.slice(index, end), ...rows.slice(start, index), ...rows.slice(end)], start);
  }
  const hasNext = isTitle(row) ? end < rows.length : end < group.end && rows[end].kind !== 'notes' && rows[end].level === row.level;
  if (!hasNext) return noop(rows);
  const nextEnd = blockEnd(rows, end);
  return done([...rows.slice(0, index), ...rows.slice(end, nextEnd), ...rows.slice(index, end), ...rows.slice(nextEnd)], index + (nextEnd - end));
}
