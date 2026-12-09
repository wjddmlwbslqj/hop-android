/**
 * Toolbar actions of the outline panel as pure row-list edits (the touch alternative to the keyboard model in
 * `outline-keys.ts`), plus the content comparison the panel uses to skip needless re-renders.
 */
import {
  blockEnd,
  groupBounds,
  normalizeLevels,
  outlineIndent,
  outlineMove,
  outlineOutdent,
  outlineRemove,
  outlineRemoveSlide,
  type OutlineEdit,
  type RowKeyFactory,
} from './slide-outline-edit';
import type { OutlineRow } from './slide-outline-model';

export type OutlineToolKind = 'outdent' | 'indent' | 'up' | 'down' | 'addRow' | 'addSlide' | 'delete';

export type OutlineToolResult =
  | { type: 'edit'; edit: OutlineEdit }
  /** deleting would leave the deck without a slide */
  | { type: 'lastSlide' }
  | { type: 'none' };

const isTitleRow = (row: OutlineRow): boolean => row.kind === 'title' || row.level <= 0;
const NONE: OutlineToolResult = { type: 'none' };

/** What the tool does to the row at `index`; `focus` of the edit is always a valid row index (-1 is mapped to a neighbour). */
export function outlineToolEdit(rows: readonly OutlineRow[], index: number, kind: OutlineToolKind, makeKey: RowKeyFactory): OutlineToolResult {
  const row = rows[index];
  if (!row) return NONE;
  let edit: OutlineEdit;
  switch (kind) {
    case 'outdent': edit = outlineOutdent(rows, index, makeKey); break;
    case 'indent': edit = outlineIndent(rows, index); break;
    case 'up': edit = outlineMove(rows, index, -1); break;
    case 'down': edit = outlineMove(rows, index, 1); break;
    case 'addRow': {
      // always a new sibling directly below (a title gets its first bullet): unlike Enter it never promotes an empty row
      const added: OutlineRow = isTitleRow(row)
        ? { key: makeKey(), kind: 'bullet', level: 1, text: '', slideId: null }
        : { key: makeKey(), kind: row.kind === 'notes' ? 'text' : row.kind, level: row.level, text: '', slideId: null };
      // after the row's own sub-items: the new sibling must not adopt them
      const at = isTitleRow(row) ? index + 1 : blockEnd(rows, index);
      edit = { rows: normalizeLevels([...rows.slice(0, at), added, ...rows.slice(at)]), focus: at, changed: true };
      break;
    }
    case 'addSlide': {
      const at = groupBounds(rows, index).end;
      const title: OutlineRow = { key: makeKey(), kind: 'title', level: 0, text: '', slideId: null };
      edit = { rows: [...rows.slice(0, at), title, ...rows.slice(at)], focus: at, changed: true };
      break;
    }
    case 'delete':
      if (!isTitleRow(row)) edit = outlineRemove(rows, index);
      else if (rows.filter(isTitleRow).length <= 1) return { type: 'lastSlide' };
      else edit = outlineRemoveSlide(rows, index);
      break;
    default: return NONE;
  }
  if (!edit.changed) return NONE;
  const focus = edit.focus >= 0 && edit.focus < edit.rows.length ? edit.focus : Math.min(index, edit.rows.length - 1);
  return { type: 'edit', edit: { ...edit, focus } };
}

/** Same rows as far as the user can tell (keys are UI identity only and may differ). */
export function sameOutlineContent(a: readonly OutlineRow[], b: readonly OutlineRow[]): boolean {
  return a.length === b.length && a.every((row, i) => {
    const o = b[i];
    return row.kind === o.kind && row.level === o.level && row.text === o.text && row.slideId === o.slideId;
  });
}
