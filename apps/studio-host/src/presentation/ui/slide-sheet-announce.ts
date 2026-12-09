/**
 * Turns the outcome of a sheet -> slide hand-over into ONE toast. When the slide workspace is not on screen (the user
 * stays in the sheet) the toast carries a "Go to slides" action instead of moving the user.
 */
import { t } from '../../hop-i18n';
import { chartReceivedMessage, receiveFailureMessage, tableReceivedMessage } from './slide-sheet-messages';
import type { ChartReceive, TableReceive } from './slide-sheet-receive';

export interface ToastActionLike {
  label: string;
  onClick: () => void;
}

export type Notify = (message: string, action?: ToastActionLike) => void;

export interface ReceiveAnnouncer {
  /** Toasts the result; returns whether the table / chart was added. */
  table(result: TableReceive): boolean;
  chart(result: ChartReceive): boolean;
}

export function createReceiveAnnouncer(notify: Notify, showSlides?: () => void): ReceiveAnnouncer {
  const goTo = (visible: boolean): ToastActionLike | undefined =>
    !visible && showSlides ? { label: t('hop.slideSheetLink.goToSlides'), onClick: showSlides } : undefined;
  return {
    table(result) {
      if (!result.ok) {
        notify(receiveFailureMessage('table'));
        return false;
      }
      notify(tableReceivedMessage(result), goTo(result.visible));
      return true;
    },
    chart(result) {
      if (!result.ok) {
        notify(receiveFailureMessage('chart'));
        return false;
      }
      notify(chartReceivedMessage(result), goTo(result.visible));
      return true;
    },
  };
}
