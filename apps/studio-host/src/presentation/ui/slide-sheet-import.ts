/**
 * Ribbon imports of the slide workspace: "Sheet table" and "Sheet chart" ask the spreadsheet workspace (through the
 * transfer hub) for what is selected there and put it on the current slide.
 *
 * The sheet host always boots with a sample workbook, so "is a sheet open?" is answered by the caller
 * (`isSheetOpen`: the user has been in the sheet workspace), not by the hub.
 */
import type { QueryMap, WorkspaceTransferHub } from '../../host/workspace-transfer';
import { t } from '../../hop-i18n';
import { snapshotFromLegacyTable } from '../model/slide-sheet-link';
import { createReceiveAnnouncer, type Notify } from './slide-sheet-announce';
import { receiveChart, receiveTable, senderCounts, type SlideImportHost } from './slide-sheet-receive';
import { chartTruncatedMessage } from '../../host/chart-truncation-notice';

/** The same readable-table cap as the sheet's own "send to slides" button. */
export const IMPORT_MAX_ROWS = 14;
export const IMPORT_MAX_COLS = 8;

export interface LegacySheetTableLike {
  headers: string[];
  rows: string[][];
}

export interface SheetImportDeps {
  host: SlideImportHost;
  hub: Pick<WorkspaceTransferHub, 'hasQuery' | 'query'>;
  /** The user opened the sheet workspace at least once (it holds a workbook they can select from). */
  isSheetOpen(): boolean;
  /** Pre-hub path (`getActiveSheetTable`), used only while nobody answers `sheet.requestSelection`. */
  legacyTable?: () => LegacySheetTableLike | null;
  notify: Notify;
  showSlides?: () => void;
}

export interface SheetImport {
  /** Returns whether a table was added (a toast says why not). */
  importTable(): boolean;
  importChart(): boolean;
}

type TableSnapshotLike = QueryMap['sheet.requestSelection']['result'];

export function createSheetImport(deps: SheetImportDeps): SheetImport {
  const { host, hub, notify } = deps;
  const announce = createReceiveAnnouncer(notify, deps.showSlides);

  const readTable = (): TableSnapshotLike => {
    if (hub.hasQuery('sheet.requestSelection')) {
      return hub.query('sheet.requestSelection', { maxRows: IMPORT_MAX_ROWS, maxCols: IMPORT_MAX_COLS });
    }
    const legacy = deps.legacyTable?.() ?? null;
    return legacy ? snapshotFromLegacyTable(legacy) : null;
  };

  return {
    importTable() {
      if (!deps.isSheetOpen()) {
        notify(t('hop.slideSheetLink.noSheet'));
        return false;
      }
      const snapshot = readTable();
      if (!snapshot) {
        notify(t('hop.slideSheetLink.noSheetTable'));
        return false;
      }
      const name = t('hop.slides.sheetTableName');
      return announce.table(receiveTable(host, snapshot, { name, sourceCounts: senderCounts(snapshot) }));
    },

    importChart() {
      if (!deps.isSheetOpen()) {
        notify(t('hop.slideSheetLink.noSheet'));
        return false;
      }
      const transfer = hub.hasQuery('sheet.requestChart') ? hub.query('sheet.requestChart') : null;
      if (!transfer) {
        notify(t('hop.slideSheetLink.noSheetChart'));
        return false;
      }
      const done = announce.chart(receiveChart(host, transfer));
      if (done && transfer.truncated) notify(chartTruncatedMessage(transfer.truncated));
      return done;
    },
  };
}
