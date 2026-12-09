/**
 * What "Apply" does in the slide side sheet: insert a new table / chart through `addElementTo`, or update the bound
 * element in place through `replaceElement` (identity, position, rotation, animation and z-order stay). Each apply is
 * ONE history step. The element is looked up by id at apply time because undo replaces the deck while the pane is open.
 */
import { t } from '../../hop-i18n';
import type { SideSheetResult } from '../../spreadsheet/side-sheet';
import {
  chartElementFromSpec,
  chartPatch,
  findElementInDeck,
  tableForSlide,
  tablePatch,
  updateTableForSlide,
} from '../model/slide-sheet-link';
import type { SlideEdit } from './slide-host-edit';
import type { SlideHostState } from './slide-host-state';

export interface SheetApplierDeps {
  state: Pick<SlideHostState, 'getDeck' | 'getSlide'>;
  edit: Pick<SlideEdit, 'addElementTo' | 'replaceElement'>;
  lang: () => 'ko' | 'en';
  notify: (message: string) => void;
}

export interface SheetApplier {
  /** `elementId` = the element the pane is bound to (null for a new one). Returns false to keep the pane open. */
  applyTable(result: SideSheetResult, elementId: string | null): boolean;
  applyChart(result: SideSheetResult, elementId: string | null): boolean;
}

export function createSheetApplier(deps: SheetApplierDeps): SheetApplier {
  const { state, edit, notify } = deps;
  const activeSlideId = () => state.getSlide().id;

  return {
    applyTable(result, elementId) {
      if (result.kind !== 'table') return false;
      const deck = state.getDeck();
      const bound = elementId ? findElementInDeck(deck, elementId) : null;
      if (bound && bound.element.kind === 'table') {
        const updated = updateTableForSlide(bound.element, result.snapshot, deck, { headerRow: result.headerRow });
        if (!edit.replaceElement(bound.slideId, bound.element.id, tablePatch(updated.element))) return false;
        notify(updated.fits ? t('hop.slideSheetLink.tableUpdated') : `${t('hop.slideSheetLink.tableUpdated')}\n${t('hop.slideSheetLink.tableOverflow')}`);
        return true;
      }
      const imported = tableForSlide(result.snapshot, deck, { headerRow: result.headerRow, name: t('hop.slides.table'), slide: state.getSlide() });
      if (!edit.addElementTo(activeSlideId(), imported.element)) return false;
      const done = t(elementId ? 'hop.slideSheetLink.targetGoneTable' : 'hop.slideSheetLink.tableInserted');
      notify(imported.fits ? done : `${done}\n${t('hop.slideSheetLink.tableOverflow')}`);
      return true;
    },

    applyChart(result, elementId) {
      if (result.kind !== 'chart') return false;
      const deck = state.getDeck();
      const bound = elementId ? findElementInDeck(deck, elementId) : null;
      if (bound && bound.element.kind === 'chart') {
        if (!edit.replaceElement(bound.slideId, bound.element.id, chartPatch(result.spec))) return false;
        notify(t('hop.slideSheetLink.chartUpdated'));
        return true;
      }
      const element = chartElementFromSpec(result.spec, deck, { lang: deps.lang(), slide: state.getSlide() });
      if (!edit.addElementTo(activeSlideId(), element)) return false;
      notify(t(elementId ? 'hop.slideSheetLink.targetGoneChart' : 'hop.slideSheetLink.chartInserted'));
      return true;
    },
  };
}
