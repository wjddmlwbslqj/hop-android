import type { ActionNeed, ActionProbe } from '../host/wordcraft/tell-me-modes';
import { suggestChartRange } from './transfer/chart-transfer';
import type { SheetHostController } from './ui/sheet-host-types';

/** The slice of the sheet host the palette reads; structural so tests can pass a small fake. */
export type SheetProbeHost = Pick<SheetHostController, 'getWorkbook' | 'getSelection' | 'getTransferTable' | 'getTransferChart' | 'isReadingAloud'>;

/**
 * Answers the preconditions of sheet actions from the live workbook (`data`: the selection resolves to a table,
 * `chart`: a chart can be sent, `chart-data`: numbers to plot, `reading`: the sheet is being read aloud). Memoized per need for one palette opening; a host
 * that throws never breaks the palette (the action stays available and the host explains itself when it runs).
 */
export function createSheetProbe(host: SheetProbeHost | null | undefined): ActionProbe {
  const memo = new Map<ActionNeed, boolean>();

  const answer = (need: ActionNeed): boolean => {
    if (!host) return true;
    switch (need) {
      case 'data':
        return host.getTransferTable() !== null;
      case 'chart':
        return host.getTransferChart() !== null;
      case 'reading':
        return host.isReadingAloud();
      case 'chart-data': {
        const selection = host.getSelection();
        const sheet = host.getWorkbook().sheets[selection.sheetIndex];
        return Boolean(sheet) && suggestChartRange(sheet, selection.range) !== null;
      }
      default:
        return true;
    }
  };

  return (need) => {
    const known = memo.get(need);
    if (known !== undefined) return known;
    let result: boolean;
    try {
      result = answer(need);
    } catch {
      result = true;
    }
    memo.set(need, result);
    return result;
  };
}
