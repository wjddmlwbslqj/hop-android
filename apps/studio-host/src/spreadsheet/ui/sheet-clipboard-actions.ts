import { t } from '../../hop-i18n';
import { setCellFromUserInput } from '../engine/cell-edit';
import { formatCellValue } from '../engine/number-format';
import { cellKey, clearRange, GRID_MAX_COLS, GRID_MAX_ROWS, type CellData } from '../engine/workbook-model';
import { buildClipPayload, planPaste, type ClipPayload, type SheetClip } from './sheet-clipboard';
import type { SheetHostContext } from './sheet-host-context';

/** Copy / cut / paste of the grid selection (ribbon buttons, keyboard shortcuts and native clipboard events). */
export interface ClipboardActions {
  /** Payload of the selection; `cut` also clears it (one undo step). */
  take(cut: boolean): ClipPayload;
  /** Ribbon buttons: go through the async Clipboard API. */
  copy(): void;
  cut(): void;
  paste(): void;
  /** Writes clipboard content at the cursor as ONE undo step (clamped to the grid, with a notice). */
  pasteContent(source: { clip: SheetClip | null; text: string }): void;
  /** The payload of the last in-app copy when `text` is exactly its TSV (clipboards that dropped the HTML). */
  matchLast(text: string): SheetClip | null;
}

const GRID_BOUNDS = { rows: GRID_MAX_ROWS, cols: GRID_MAX_COLS };

async function writeSystemClipboard(payload: ClipPayload): Promise<void> {
  const clipboard = navigator.clipboard;
  if (!clipboard) return;
  if (typeof ClipboardItem === 'function' && typeof clipboard.write === 'function') {
    try {
      await clipboard.write([
        new ClipboardItem({
          'text/plain': new Blob([payload.tsv], { type: 'text/plain' }),
          'text/html': new Blob([payload.html], { type: 'text/html' }),
        }),
      ]);
      return;
    } catch {
      // HTML items can be refused (permissions, WebView): fall back to text.
    }
  }
  await clipboard.writeText?.(payload.tsv).catch(() => undefined);
}

export function createClipboardActions(ctx: SheetHostContext): ClipboardActions {
  const { state } = ctx;
  const displayText = (cell: CellData | undefined) => (cell ? formatCellValue(cell.value, cell.style?.numFmt).text : '');
  /** The last in-app copy: the ribbon Paste can only read text, this restores formulas/styles for it. */
  let last: ClipPayload | null = null;

  const take: ClipboardActions['take'] = (cut) => {
    const range = ctx.currentRange();
    const payload = buildClipPayload(ctx.sheet(), range, displayText, cut);
    last = payload;
    if (cut) {
      ctx.commitHistory();
      clearRange(ctx.sheet(), range, 'contents');
      ctx.sync(false);
    }
    return payload;
  };

  const pasteContent: ClipboardActions['pasteContent'] = (source) => {
    const plan = planPaste(source, state.active, GRID_BOUNDS);
    if (plan.cells.length === 0) {
      if (plan.clamped) ctx.toast(t('hop.sheetGridInput.pasteOutside'));
      return;
    }
    ctx.commitHistory();
    const sheet = ctx.sheet();
    for (const cell of plan.cells) {
      setCellFromUserInput(sheet, cell.row, cell.col, cell.raw);
      if (!source.clip) continue;
      const key = cellKey(cell.row, cell.col);
      if (!cell.style && !sheet.cells[key]) continue;
      const target = sheet.cells[key] ?? { raw: '', value: null };
      if (cell.style) target.style = { ...cell.style };
      else delete target.style;
      sheet.cells[key] = target;
    }
    state.anchor = { row: state.active.row + plan.rows - 1, col: state.active.col + plan.cols - 1 };
    ctx.sync(false);
    if (plan.clamped) ctx.toast(t('hop.sheetGridInput.pasteClamped', { rows: String(plan.rows), cols: String(plan.cols) }));
  };

  const matchLast: ClipboardActions['matchLast'] = (text) =>
    last && last.tsv === text.replace(/\r\n/g, '\n').replace(/\n$/, '') ? last.clip : null;

  return {
    take,
    pasteContent,
    matchLast,
    copy() {
      void writeSystemClipboard(take(false));
      ctx.toast(t('hop.sheet.copied'));
    },
    cut() {
      void writeSystemClipboard(take(true));
    },
    paste() {
      void navigator.clipboard?.readText?.().then((text) => {
        if (!text) return;
        pasteContent({ clip: matchLast(text), text });
      }).catch(() => undefined);
    },
  };
}
