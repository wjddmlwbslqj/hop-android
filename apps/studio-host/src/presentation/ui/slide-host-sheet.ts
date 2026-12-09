/**
 * The slide host's link to the spreadsheet workspace, composed in one place so slide-host.ts only wires it:
 *  - the side sheet (insert / edit a table or chart in a spreadsheet instance next to the slide),
 *  - the ribbon imports ("Sheet table" / "Sheet chart"),
 *  - the boot-deck rule for data that arrives while the user never opened the slides.
 */
import { showToast } from '@/upstream/ui';
import { workspaceTransferHub } from '../../host/workspace-transfer';
import type { ChartKind } from '../../charts/chart-spec';
import { createImportDeck, findElementInDeck } from '../model/slide-sheet-link';
import type { SlideEdit } from './slide-host-edit';
import type { SlideHostState } from './slide-host-state';
import type { PresentationHostOptions } from './slide-host-types';
import type { Notify } from './slide-sheet-announce';
import { createSheetImport, type SheetImport } from './slide-sheet-import';
import type { SlideImportHost } from './slide-sheet-receive';
import { createSlideSideSheet, type SlideSideSheet, type TableSessionOptions } from './slide-side-sheet';

export interface SlideSheetLinkDeps {
  state: SlideHostState;
  edit: SlideEdit;
  lang: () => 'ko' | 'en';
  /** re-render everything */
  sync: () => void;
  goToSlide(slideId: string): boolean;
  isVisible(): boolean;
  /** `.hop-sl-main` */
  container: HTMLElement;
  /** the canvas viewport */
  layoutTarget: HTMLElement;
  options: Pick<PresentationHostOptions, 'hub' | 'isSheetOpen' | 'getActiveSheetTable'>;
}

export interface SlideSheetLink {
  openTable(elementId?: string, options?: TableSessionOptions): boolean;
  openChart(elementId?: string, kind?: ChartKind): boolean;
  /** Opens the editor that fits a table / chart element; false for any other element (it is not handled here). */
  editInSheet(elementId: string): boolean;
  closeSideSheet: SlideSideSheet['close'];
  isSideSheetOpen: SlideSideSheet['isOpen'];
  importSheetTable: SheetImport['importTable'];
  importSheetChart: SheetImport['importChart'];
  ensureUserDeck(): boolean;
  /** The user has the slides on screen: their deck (even the sample) is theirs now. */
  markEngaged(): void;
  destroy(): void;
}

const toast: Notify = (message, action) => showToast({ message, ...(action ? { action } : {}) });

export function createSlideSheetLink(deps: SlideSheetLinkDeps): SlideSheetLink {
  const { state, edit, lang, sync } = deps;
  let engaged = false;

  const sideSheet = createSlideSideSheet({
    container: deps.container,
    layoutTarget: deps.layoutTarget,
    state,
    edit,
    lang,
    goToSlide: deps.goToSlide,
    select: (elementId) => { state.setSelectedId(elementId); sync(); },
    relayout: sync,
    notify: (message) => toast(message),
  });

  const ensureUserDeck = (): boolean => {
    if (engaged) return false;
    engaged = true;
    state.replaceDeck(createImportDeck(lang()));
    sync();
    return true;
  };

  const importHost: SlideImportHost = {
    isVisible: deps.isVisible,
    getDeck: state.getDeck,
    getSelection: state.getSelection,
    addElement: (slideId, element) => edit.addElementTo(slideId, element),
    ensureUserDeck,
    insertBlankSlide: () => {
      edit.insertSlide('blank');
      // The chart that follows goes on this slide: slide + chart are ONE undo step (jr-16).
      state.joinNextMutation();
      return true;
    },
  };
  const sheetImport = createSheetImport({
    host: importHost,
    hub: deps.options.hub ?? workspaceTransferHub,
    isSheetOpen: deps.options.isSheetOpen ?? (() => true),
    legacyTable: deps.options.getActiveSheetTable,
    notify: toast,
  });

  return {
    openTable: sideSheet.openTable,
    openChart: sideSheet.openChart,
    editInSheet(elementId) {
      const kind = findElementInDeck(state.getDeck(), elementId)?.element.kind;
      if (kind === 'table') sideSheet.openTable(elementId);
      else if (kind === 'chart') sideSheet.openChart(elementId);
      return kind === 'table' || kind === 'chart';
    },
    closeSideSheet: sideSheet.close,
    isSideSheetOpen: sideSheet.isOpen,
    importSheetTable: sheetImport.importTable,
    importSheetChart: sheetImport.importChart,
    ensureUserDeck,
    markEngaged() { engaged = true; },
    destroy: sideSheet.destroy,
  };
}
