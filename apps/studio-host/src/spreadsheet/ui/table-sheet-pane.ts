/**
 * Document table side pane (compat shim).
 *
 * The implementation lives in `spreadsheet/side-sheet/**` (shared by the document, slide and canvas
 * workspaces). This file keeps the original entry point: it opens the shared side sheet in the document
 * editor row when the "insert table" command fires and hands the result to `onInsertTable`.
 */
import type { EventBus } from '@/upstream/core';
import { OPEN_TABLE_SHEET_EVENT } from '../../command/commands/table';
import { t } from '../../hop-i18n';
import { createSideSheetController, tableSnapshotToSheetTable } from '../side-sheet';
import type { SideSheetController, SideSheetResult } from '../side-sheet';
import type { SheetTableSnapshot } from '../table-insert';

export interface TableSheetPaneOptions {
  eventBus: EventBus;
  editorRow?: HTMLElement | null;
  studioRoot?: HTMLElement | null;
  /** Resolve `false` when nothing was inserted (e.g. no document is open): the pane then stays open. */
  onInsertTable: (snapshot: SheetTableSnapshot) => Promise<boolean | void> | boolean | void;
}

export interface TableSheetPaneController {
  /** The pane element while open; a detached placeholder while closed. */
  readonly element: HTMLElement;
  open(): void;
  close(): void;
  isOpen(): boolean;
  destroy(): void;
}

const PANE_ID = 'hop-table-sheet-pane';
const ID_PREFIX = 'hop-ts';

function byId(id: string): HTMLElement | null {
  return typeof document === 'undefined' ? null : document.getElementById(id);
}

function toInsertResult(options: TableSheetPaneOptions, result: SideSheetResult): Promise<boolean | void> | boolean | void {
  if (result.kind !== 'table') return false;
  return options.onInsertTable(tableSnapshotToSheetTable(result.snapshot, result.headerRow));
}

export function mountTableSheetPane(options: TableSheetPaneOptions): TableSheetPaneController {
  let sheet: SideSheetController | null = null;
  let placeholder: HTMLElement | null = null;

  const open = (): void => {
    if (sheet?.isOpen()) {
      sheet.focus();
      return;
    }
    const container = options.editorRow ?? byId('hop-editor-row');
    if (!container) return;
    sheet = createSideSheetController({
      container,
      idPrefix: ID_PREFIX,
      paneId: PANE_ID,
      mode: 'table',
      legacyOpenAttrRoot: options.studioRoot ?? byId('studio-root'),
      labels: { applyLabel: t('hop.tableSheet.insertIntoDoc') },
      onApply: (result) => toInsertResult(options, result),
      onClose: () => {
        sheet = null;
      },
    });
  };

  const close = (): void => {
    sheet?.close();
    sheet = null;
  };

  const unsubOpen = options.eventBus.on(OPEN_TABLE_SHEET_EVENT, () => open());
  const unsubSwap = options.eventBus.on('document-swapped', () => close());

  return {
    get element(): HTMLElement {
      if (sheet) return sheet.element;
      placeholder ??= document.createElement('aside');
      return placeholder;
    },
    open,
    close,
    isOpen: () => sheet?.isOpen() ?? false,
    destroy() {
      close();
      if (typeof unsubOpen === 'function') unsubOpen();
      if (typeof unsubSwap === 'function') unsubSwap();
    },
  };
}
