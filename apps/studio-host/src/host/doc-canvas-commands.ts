/**
 * Commands of the document side canvas, added to the existing insert group:
 *  - insert:diagram       draw shapes, arrows and text next to the page and insert the result as a picture
 *  - insert:chart         enter chart data in the side sheet and insert the chart
 *  - insert:graphic-edit  re-open the selected diagram / chart picture (enabled only for such a picture)
 * "Insert" commands stay enabled without a document so that a click explains what to do instead of doing nothing.
 */
import type { CommandDef } from '@/upstream/commands';
import { t } from '../hop-i18n';
import { createDocCanvasController, type DocCanvasController } from '../presentation/side-canvas/canvas-controller';
import { getAppBridges } from './bridges/mount-bridges';
import { showToastLater } from './bridges/toast-later';

let controller: DocCanvasController | null = null;

/** The one side canvas controller of the app, created on first use. */
export function getDocCanvasController(): DocCanvasController {
  controller ??= createDocCanvasController({
    getContainer: () => document.getElementById('hop-editor-row'),
    getBridge: () => getAppBridges()?.docCanvas ?? null,
    t,
    notify: showToastLater,
  });
  return controller;
}

export const docCanvasCommands: CommandDef[] = [
  {
    id: 'insert:diagram',
    label: t('hop.docCanvas.cmd.diagram'),
    execute: () => getDocCanvasController().openDiagram(),
  },
  {
    id: 'insert:chart',
    label: t('hop.docCanvas.cmd.chart'),
    execute: () => getDocCanvasController().openChart(),
  },
  {
    id: 'insert:graphic-edit',
    label: t('hop.docCanvas.cmd.edit'),
    canExecute: (ctx) => ctx.hasDocument && ctx.inPictureObjectSelection && getAppBridges()?.docCanvas.readEditTarget() != null,
    execute: () => getDocCanvasController().editSelected(),
  },
];
