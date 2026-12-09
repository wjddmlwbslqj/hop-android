/**
 * DOM-free keyboard glue of the slide outline panel: maps one key event on one outline row to what the panel should do.
 * The row-list algebra itself lives in `slide-outline-edit.ts`; this module adds the editor-specific rules on top
 * (caret rules, merge on Backspace, arrow navigation between rows, undo routing) so they are unit-testable in node.
 *
 *   Enter            split the row at the caret (selection is replaced); empty bullet -> outdent
 *   Tab / Shift+Tab  indent / outdent (the panel traps Tab; Escape leaves the field)
 *   Backspace        empty row: remove it. Caret at 0 of a deeper bullet: outdent. Caret at 0 of a level-1 bullet
 *                    below another bullet: merge into it. Anything else is native text editing.
 *   Delete           empty row: remove it
 *   Alt+Up / Down    move the row (with its sub-items; a title moves its whole slide)
 *   Up / Down        at the first / last line of the row: caret into the previous / next row
 *   Ctrl/Cmd+Z, Y    route to the DECK history (the panel flushes its pending batch first)
 *   Escape           leave the row list
 * IME safety: a composing key event (isComposing / keyCode 229) is never interpreted.
 */
import {
  outlineEnter,
  outlineIndent,
  outlineMove,
  outlineOutdent,
  outlineRemove,
  outlineSetText,
  type OutlineEdit,
  type RowKeyFactory,
} from './slide-outline-edit';
import type { OutlineRow } from './slide-outline-model';

export interface OutlineKeyEvent {
  key: string;
  shiftKey?: boolean;
  altKey?: boolean;
  ctrlKey?: boolean;
  metaKey?: boolean;
  isComposing?: boolean;
  keyCode?: number;
}

export interface OutlineCaret {
  start: number;
  end: number;
  length: number;
  /** the row's text fits on one visual line (no soft wrap), so Up/Down always leave it */
  singleLine?: boolean;
}

/** Where the caret goes in the row that receives the focus. A number is an absolute UTF-16 offset (clamped by the view). */
export type CaretTarget = number | 'start' | 'end' | 'keep';

export type OutlineKeyAction =
  /** not ours: let the browser handle the key */
  | { type: 'pass' }
  | { type: 'edit'; edit: OutlineEdit; caret: CaretTarget }
  | { type: 'focus'; index: number; caret: CaretTarget }
  | { type: 'undo' }
  | { type: 'redo' }
  | { type: 'leave' };

export function isComposingOutlineKey(e: Pick<OutlineKeyEvent, 'isComposing' | 'keyCode'>): boolean {
  return Boolean(e.isComposing) || e.keyCode === 229;
}

const PASS: OutlineKeyAction = { type: 'pass' };
const isTitleRow = (row: OutlineRow): boolean => row.kind === 'title' || row.level <= 0;
const isBodyRow = (row: OutlineRow): boolean => !isTitleRow(row) && row.kind !== 'notes';
const edit = (e: OutlineEdit, caret: CaretTarget = 'keep'): OutlineKeyAction => ({ type: 'edit', edit: e, caret });

function resolveEnter(rows: readonly OutlineRow[], index: number, caret: OutlineCaret, makeKey?: RowKeyFactory): OutlineKeyAction {
  const row = rows[index];
  let working = rows;
  const start = Math.min(caret.start, caret.end);
  const end = Math.max(caret.start, caret.end);
  if (end > start) {
    // the selection is replaced by the line break: delete it first, then split at its start
    working = outlineSetText(rows, index, row.text.slice(0, start) + row.text.slice(end)).rows;
  }
  const result = outlineEnter(working, index, start, makeKey);
  if (!result.changed) return PASS;
  // outlineEnter on an empty bullet outdents (the row keeps the focus); every other split puts the caret at the tail's start
  const outdented = row.text.trim() === '' && isBodyRow(row);
  return edit(result, outdented ? 'start' : 0);
}

function resolveBackspace(rows: readonly OutlineRow[], index: number, caret: OutlineCaret, makeKey?: RowKeyFactory): OutlineKeyAction {
  const row = rows[index];
  if (caret.start !== caret.end) return PASS;
  if (row.text.trim() === '') {
    const removed = outlineRemove(rows, index);
    return removed.changed ? edit(removed, 'end') : PASS;
  }
  if (caret.start !== 0 || !isBodyRow(row)) return PASS;
  if (row.level > 1) {
    const outdented = outlineOutdent(rows, index, makeKey);
    return outdented.changed ? edit(outdented, 0) : PASS;
  }
  const prev = rows[index - 1];
  if (!prev || !isBodyRow(prev)) return PASS;
  const joined = outlineSetText(rows, index - 1, prev.text + row.text);
  const removed = outlineRemove(joined.rows, index);
  return edit({ rows: removed.rows, focus: index - 1, changed: true }, prev.text.length);
}

function resolveDelete(rows: readonly OutlineRow[], index: number, caret: OutlineCaret): OutlineKeyAction {
  if (caret.start !== caret.end || rows[index].text.trim() !== '') return PASS;
  const removed = outlineRemove(rows, index);
  return removed.changed ? edit(removed, 'end') : PASS;
}

function resolveVertical(rows: readonly OutlineRow[], index: number, caret: OutlineCaret, dir: -1 | 1): OutlineKeyAction {
  const target = index + dir;
  if (target < 0 || target >= rows.length) return PASS;
  const atEdge = dir < 0 ? caret.start === 0 && caret.end === 0 : caret.start === caret.length && caret.end === caret.length;
  if (!caret.singleLine && !atEdge) return PASS;
  return { type: 'focus', index: target, caret: caret.start };
}

/**
 * Interprets one keydown on row `index`. `pass` means the key is not handled (no preventDefault); every other action
 * must be preventDefault-ed by the caller. Out-of-range rows pass.
 */
export function resolveOutlineKey(
  rows: readonly OutlineRow[],
  index: number,
  e: OutlineKeyEvent,
  caret: OutlineCaret,
  makeKey?: RowKeyFactory,
): OutlineKeyAction {
  const row = rows[index];
  if (!row || isComposingOutlineKey(e)) return PASS;
  const mod = Boolean(e.ctrlKey || e.metaKey);
  const key = e.key.length === 1 ? e.key.toLowerCase() : e.key;
  if (mod) {
    if (e.altKey) return PASS;
    if (key === 'z') return { type: e.shiftKey ? 'redo' : 'undo' };
    if (key === 'y' && !e.shiftKey) return { type: 'redo' };
    return PASS;
  }
  if (e.altKey) {
    if (e.shiftKey) return PASS;
    if (key === 'ArrowUp') return edit(outlineMove(rows, index, -1));
    if (key === 'ArrowDown') return edit(outlineMove(rows, index, 1));
    return PASS;
  }
  switch (key) {
    case 'Enter': return resolveEnter(rows, index, caret, makeKey);
    case 'Tab': return edit(e.shiftKey ? outlineOutdent(rows, index, makeKey) : outlineIndent(rows, index));
    case 'Backspace': return e.shiftKey ? PASS : resolveBackspace(rows, index, caret, makeKey);
    case 'Delete': return e.shiftKey ? PASS : resolveDelete(rows, index, caret);
    case 'ArrowUp': return e.shiftKey ? PASS : resolveVertical(rows, index, caret, -1);
    case 'ArrowDown': return e.shiftKey ? PASS : resolveVertical(rows, index, caret, 1);
    case 'Escape': return { type: 'leave' };
    default: return PASS;
  }
}

/** Splits pasted / dropped text into outline lines (CR, LF, CRLF; trailing empty line dropped; other whitespace kept). */
export function splitOutlineLines(text: string): string[] {
  const lines = text.replace(/\r\n?/g, '\n').split('\n');
  while (lines.length > 1 && lines[lines.length - 1] === '') lines.pop();
  return lines;
}

/**
 * Multi-line paste / newline inserted by an IME or drag-drop: the first line joins the text before the caret, the last
 * line joins the text after the selection, and the lines in between become sibling rows of the same kind and level.
 * Returns null for single-line text (native paste is right then).
 */
export function pasteIntoOutline(
  rows: readonly OutlineRow[],
  index: number,
  caret: Pick<OutlineCaret, 'start' | 'end'>,
  text: string,
  makeKey: RowKeyFactory,
): { edit: OutlineEdit; caret: number } | null {
  const row = rows[index];
  const lines = splitOutlineLines(text);
  if (!row || lines.length < 2) return null;
  const start = Math.min(caret.start, caret.end);
  const end = Math.max(caret.start, caret.end);
  const head = row.text.slice(0, start) + lines[0];
  const tail = row.text.slice(end);
  const last = lines[lines.length - 1];
  const asTitle = isTitleRow(row);
  const extra = lines.slice(1).map((line, i): OutlineRow => ({
    key: makeKey(),
    kind: asTitle ? 'title' : row.kind,
    level: row.level,
    text: i === lines.length - 2 ? line + tail : line,
    slideId: null,
  }));
  if (asTitle) {
    // new slides go after the pasted-into slide (keep its body rows with the slide that owns them)
    let end2 = index + 1;
    while (end2 < rows.length && !isTitleRow(rows[end2])) end2 += 1;
    const next = [...rows.slice(0, index), { ...row, text: head }, ...rows.slice(index + 1, end2), ...extra, ...rows.slice(end2)];
    return { edit: { rows: next, focus: end2 + extra.length - 1, changed: true }, caret: last.length };
  }
  const next = [...rows.slice(0, index), { ...row, text: head }, ...extra, ...rows.slice(index + 1)];
  return { edit: { rows: next, focus: index + extra.length, changed: true }, caret: last.length };
}

/**
 * A line break that already reached the row's text (soft keyboards insert "\n" without a usable keydown; drag & drop):
 * everything after the first break is moved into new sibling rows, empty lines included, so it behaves like Enter.
 * Returns null when the value has no line break.
 */
export function breakRowAtNewlines(
  rows: readonly OutlineRow[],
  index: number,
  value: string,
  makeKey: RowKeyFactory,
): { edit: OutlineEdit; caret: number } | null {
  const row = rows[index];
  const lines = value.replace(/\r\n?/g, '\n').split('\n');
  if (!row || lines.length < 2) return null;
  const asTitle = isTitleRow(row);
  const extra = lines.slice(1).map((line): OutlineRow => ({
    key: makeKey(), kind: asTitle ? 'title' : row.kind, level: row.level, text: line, slideId: null,
  }));
  let at = index + 1;
  if (asTitle) while (at < rows.length && !isTitleRow(rows[at])) at += 1;
  const next = [...rows.slice(0, index), { ...row, text: lines[0] }, ...rows.slice(index + 1, at), ...extra, ...rows.slice(at)];
  return { edit: { rows: next, focus: at + extra.length - 1, changed: true }, caret: 0 };
}
