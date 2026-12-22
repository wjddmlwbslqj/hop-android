/**
 * `runCommand(id)`: one table of host commands for Tell Me, the mobile action bar and any other caller that is not
 * the ribbon. Returns `false` when the id is unknown or the command does not apply (e.g. nothing selected).
 */
import { canDeleteSlide } from '../model/slide-edit-ops';
import type { SlideChartType } from '../model/slide-model';
import type { SlideEdit } from './slide-host-edit';
import type { SlideFiles } from './slide-host-files';
import type { SlideFormat } from './slide-host-format';
import type { SlideViewState } from './slide-host-panels';
import type { SlideHostState } from './slide-host-state';
import type { SlidePolish } from './slide-host-polish';
import type { SlidePrint } from './slide-host-print';
import type { SlideHostCommandId } from './slide-host-types';
import type { SlideInsightsController } from './slide-insights-types';

export interface SlideCommandDeps {
  state: SlideHostState;
  edit: SlideEdit;
  format: SlideFormat;
  files: SlideFiles;
  view: SlideViewState;
  sync: () => void;
  undo: () => void;
  redo: () => void;
  present: (fromCurrent: boolean) => void;
  startInlineEdit: (elId: string) => void;
  openTable: (elementId?: string) => boolean;
  openChart: (elementId?: string, chartType?: SlideChartType) => boolean;
  editInSheet: (elementId: string) => boolean;
  /** slide tools (outline panel, find bar); absent: those commands do not apply */
  tools?: { toggleOutline(): void; openFind(opts?: { replace?: boolean }): void };
  /** statistics / read aloud / export dialog; absent: those commands do not apply */
  insights?: Pick<SlideInsightsController, 'openStats' | 'startReadAloud' | 'stopReadAloud' | 'getReadAloudState' | 'openExportDialog'>;
  /** text polish (font family / size, format painter); absent: those commands do not apply */
  polish?: Pick<SlidePolish, 'commands' | 'withEditor'>;
  /** print / save as PDF (options dialog); absent: `export.print` does not apply */
  print?: Pick<SlidePrint, 'open'>;
  /** dark / focus mode toggles; absent: those commands do not apply */
  viewModes?: { toggleDark(): boolean; toggleFocus(): boolean };
}

export function createSlideCommandRunner(d: SlideCommandDeps): (id: SlideHostCommandId, arg?: string | number) => boolean {
  const { state, edit, format, files, view, sync } = d;
  const selectedId = () => state.getSelectedId();
  const hasTextual = () => {
    const el = state.getSelectedElement();
    return Boolean(el && (el.kind === 'text' || el.kind === 'shape'));
  };
  const onSelected = (fn: (id: string) => void) => () => {
    const id = selectedId();
    if (!id) return false;
    fn(id);
    return true;
  };
  const onTextual = (fn: () => void) => () => {
    if (!hasTextual()) return false;
    fn();
    return true;
  };
  const run = (fn: () => void) => () => { fn(); return true; };
  const step = (delta: number) => () => {
    const moved = state.setActiveSlide(state.getDeck().activeSlideIndex + delta);
    if (moved) sync();
    return moved;
  };
  const toggleView = (key: 'sorterOpen' | 'gridOn' | 'inspectorOpen') => run(() => { view[key] = !view[key]; sync(); });

  const table: Record<SlideHostCommandId, (arg?: string | number) => boolean> = {
    undo: () => { const can = state.canUndo(); d.undo(); return can; },
    redo: () => { const can = state.canRedo(); d.redo(); return can; },
    'slide.new': run(() => edit.insertSlide('title-content')),
    'slide.duplicate': run(() => edit.duplicateActiveSlide()),
    'slide.delete': () => {
      const deck = state.getDeck();
      if (!canDeleteSlide(deck, deck.activeSlideIndex)) return false;
      edit.deleteActiveSlide();
      return true;
    },
    'slide.next': step(1),
    'slide.previous': step(-1),
    // tables and charts are edited in the side sheet; text, shapes (and F2) edit in place
    'element.edit': onSelected((id) => { if (!d.editInSheet(id)) d.startInlineEdit(id); }),
    'element.delete': () => edit.deleteSelected(),
    'element.duplicate': onSelected((id) => edit.duplicateElementById(id)),
    'element.copy': () => edit.copySelected(),
    'element.paste': () => edit.pasteClipboard(),
    'element.bringToFront': onSelected((id) => edit.arrangeZ(id, 'front')),
    'element.sendToBack': onSelected((id) => edit.arrangeZ(id, 'back')),
    'insert.textBox': run(() => edit.insertTextBox()),
    'insert.table': () => d.openTable(),
    'insert.chart': () => d.openChart(undefined, 'column'),
    'format.bold': onTextual(() => format.toggleTextFormat('bold')),
    'format.italic': onTextual(() => format.toggleTextFormat('italic')),
    'format.underline': onTextual(() => format.toggleTextFormat('underline')),
    'format.strikethrough': onTextual(() => format.toggleTextFormat('strikethrough')),
    'format.fontUp': onTextual(() => format.changeFontSize(2)),
    'format.fontDown': onTextual(() => format.changeFontSize(-2)),
    'view.sorter': toggleView('sorterOpen'),
    'view.grid': toggleView('gridOn'),
    'view.inspector': toggleView('inspectorOpen'),
    'present.start': run(() => d.present(false)),
    'present.current': run(() => d.present(true)),
    'export.pptx': run(() => { void files.exportPptx(); }),
    'export.convertFormat': run(() => files.convertFormat()),
    'export.png': run(() => { void files.exportPng(); }),
    'export.print': () => { if (!d.print) return false; void d.print.open(); return true; },
    'view.outline': () => { if (!d.tools) return false; d.tools.toggleOutline(); return true; },
    'edit.find': () => { if (!d.tools) return false; d.tools.openFind({ replace: false }); return true; },
    'edit.replace': () => { if (!d.tools) return false; d.tools.openFind({ replace: true }); return true; },
    'view.stats': () => { if (!d.insights) return false; d.insights.openStats(); return true; },
    // the bar explains an unsupported / empty case itself, so the command counts as handled
    'speech.read': () => { if (!d.insights) return false; d.insights.startReadAloud(); return true; },
    'speech.stop': () => {
      if (!d.insights?.getReadAloudState().visible) return false;
      d.insights.stopReadAloud();
      return true;
    },
    'export.markdown': () => { if (!d.insights) return false; d.insights.openExportDialog('markdown'); return true; },
    'export.handout': () => { if (!d.insights) return false; d.insights.openExportDialog('handout'); return true; },
    'export.pngZip': () => { if (!d.insights) return false; d.insights.openExportDialog('png-zip'); return true; },
    'format.fontFamily': (arg) => d.polish?.commands.fontFamily(arg) ?? false,
    'format.fontSize': (arg) => d.polish?.commands.fontSize(arg) ?? false,
    'format.formatPainter': (arg) => d.polish?.commands.formatPainter(arg) ?? false,
    'format.bullet': () => {
      if (state.getSelectedElement()?.kind !== 'text') return false;
      format.toggleBullet('bullet');
      return true;
    },
    'view.dark': () => d.viewModes?.toggleDark() ?? false,
    'view.focus': () => d.viewModes?.toggleFocus() ?? false,
  };

  const run1 = (id: SlideHostCommandId, arg?: string | number) => (Object.prototype.hasOwnProperty.call(table, id) ? table[id](arg) : false);
  // The inline text editor is committed before any command re-renders the stage; format commands re-open it after.
  return (id, arg) => (d.polish ? d.polish.withEditor(id.startsWith('format.') && id !== 'format.formatPainter', () => run1(id, arg)) : run1(id, arg));
}
