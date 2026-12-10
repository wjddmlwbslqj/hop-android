/**
 * Maps ribbon and inspector callbacks onto the host's edit/format/files modules. Pure glue: no state of its own.
 */
import type { SlideChartType } from '../model/slide-model';
import type { SlideHostState } from './slide-host-state';
import type { SlideEdit } from './slide-host-edit';
import type { SlideFiles } from './slide-host-files';
import type { SlideFormat } from './slide-host-format';
import type { SlideViewState } from './slide-host-panels';
import type { PresentationHostOptions } from './slide-host-types';
import type { SlideInspectorCallbacks } from './slide-inspector';
import type { SlideRibbonCallbacks } from './slide-ribbon';

export interface SlideWiringDeps {
  state: SlideHostState;
  edit: SlideEdit;
  format: SlideFormat;
  files: SlideFiles;
  view: SlideViewState;
  options: Pick<PresentationHostOptions, 'onOpenFilePicker' | 'onExitToDocuments'>;
  sync: () => void;
  undo: () => void;
  redo: () => void;
  present: (fromCurrent: boolean) => void;
  startInlineEdit: (elId: string) => void;
  /** side sheet (spreadsheet instance) for tables and charts: insert a new one, or edit `elementId` */
  openTable: (elementId?: string) => boolean;
  openChart: (elementId?: string, chartType?: SlideChartType) => boolean;
  /** open the selected-kind editor of a table / chart element; false for other kinds */
  editInSheet: (elementId: string) => boolean;
  importSheetTable: () => boolean;
  importSheetChart: () => boolean;
}

export function buildRibbonCallbacks(d: SlideWiringDeps): SlideRibbonCallbacks {
  const { state, edit, format, files, view, sync } = d;
  const withSelection = (fn: (id: string) => void) => () => {
    const id = state.getSelectedId();
    if (id) fn(id);
  };
  const toggle = (key: 'sorterOpen' | 'gridOn' | 'inspectorOpen') => () => {
    view[key] = !view[key];
    sync();
  };

  return {
    onUndo: d.undo,
    onRedo: d.redo,
    onNewSlide: (layout) => edit.insertSlide(layout),
    onDuplicateSlide: () => edit.duplicateActiveSlide(),
    onDeleteSlide: () => edit.deleteActiveSlide(),
    onInsertTextBox: () => edit.insertTextBox(),
    onInsertShape: (preset) => edit.insertShape(preset),
    onInsertImageFile: (file) => edit.insertImageFile(file),
    onInsertTable: () => { d.openTable(); },
    onInsertChart: (chartType) => { d.openChart(undefined, chartType); },
    onImportSheetTable: () => { d.importSheetTable(); },
    onImportSheetChart: () => { d.importSheetChart(); },
    onInsertSlideToDoc: () => files.insertSlideIntoDocument(),
    onToggleTextFormat: (prop) => format.toggleTextFormat(prop),
    onChangeFontSize: (delta) => format.changeFontSize(delta),
    onSetAlign: (align) => format.setAlign(align),
    onToggleBullet: (kind) => format.toggleBullet(kind),
    onSetFillColor: (color) => format.setFillColor(color),
    onSetTextColor: (color) => format.setTextColor(color),
    onApplyTheme: (themeId) => format.applyTheme(themeId),
    onSetAspectRatio: (aspect) => format.setAspectRatio(aspect),
    onSetSlideBg: (color) => format.setSlideBg(color),
    onSetTransition: (tr) => format.setTransition(tr),
    onApplyTransitionAll: () => format.applyTransitionToAll(),
    onSetAnimation: (eff) => format.setAnimation(eff),
    onPresent: d.present,
    onToggleSorter: toggle('sorterOpen'),
    onToggleGrid: toggle('gridOn'),
    onToggleInspector: toggle('inspectorOpen'),
    onArrangeZ: (act) => withSelection((id) => edit.arrangeZ(id, act))(),
    onAlignSlide: (align) => withSelection((id) => edit.alignToSlide(id, align))(),
    onLoadSample: (id) => files.loadSample(id),
    onOpenFile: d.options.onOpenFilePicker,
    onExportPptx: () => { void files.exportPptx(); },
    onExportPng: () => { void files.exportPng(); },
    onConvertFormat: () => files.convertFormat(),
    conversionTarget: () => files.conversionTarget(),
    onExitToDocs: d.options.onExitToDocuments,
  };
}

export function buildInspectorCallbacks(d: SlideWiringDeps): SlideInspectorCallbacks {
  const { state, edit, format, sync } = d;
  return {
    onSelectElement: (id) => { state.setSelectedId(id); sync(); },
    onBeforeMutate: state.beforeMutate,
    onMutated: () => sync(),
    onEditElement: d.startInlineEdit,
    onEditInSheet: (id) => { d.editInSheet(id); },
    onDuplicateElement: (id) => edit.duplicateElementById(id),
    onDeleteElement: (id) => edit.deleteElement(id),
    onArrangeZ: (id, dir) => edit.arrangeZ(id, dir),
    onAlignSlide: (id, align) => edit.alignToSlide(id, align),
    onModifyTable: (id, op) => format.modifyTable(id, op),
  };
}
