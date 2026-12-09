/**
 * Tool row of the side canvas: shapes, text box, picture, chart | undo, redo | order, delete, edit.
 * `update()` re-reads the session to enable and disable the buttons that depend on selection and history.
 */
import { button, el, separator } from './canvas-dom';
import type { CanvasEditor } from './canvas-editor';
import { createShapePicker, type ShapePicker } from './canvas-shape-picker';

export interface CanvasToolbar {
  readonly element: HTMLElement;
  readonly shapePicker: ShapePicker;
  update(): void;
  destroy(): void;
}

export interface CanvasToolbarOptions {
  editor: CanvasEditor;
  t(key: string): string;
  onChartTool(): void;
}

function pictureInput(onFiles: (files: FileList | null) => void): HTMLInputElement {
  const input = el('input', 'hop-dc-file', { type: 'file', accept: 'image/*', multiple: '', tabindex: '-1', 'aria-hidden': 'true' });
  input.addEventListener('change', () => {
    onFiles(input.files);
    input.value = '';
  });
  return input;
}

export function createCanvasToolbar(options: CanvasToolbarOptions): CanvasToolbar {
  const { editor, t } = options;
  const bar = el('div', 'hop-dc-toolbar', { role: 'toolbar', 'aria-label': t('hop.docCanvas.ariaLabel') });
  const picker = createShapePicker({ t, onPick: (preset) => editor.addShape(preset) });
  const file = pictureInput((files) => void editor.addPictures(files));

  const undo = button({ label: t('hop.docCanvas.tool.undo'), icon: 'undo', onClick: () => editor.undo() });
  const redo = button({ label: t('hop.docCanvas.tool.redo'), icon: 'redo', onClick: () => editor.redo() });
  const front = button({ label: t('hop.docCanvas.tool.front'), icon: 'front', onClick: () => editor.reorder('front') });
  const back = button({ label: t('hop.docCanvas.tool.back'), icon: 'back', onClick: () => editor.reorder('back') });
  const remove = button({ label: t('hop.docCanvas.tool.delete'), icon: 'trash', className: 'is-danger', onClick: () => editor.deleteSelected() });
  const edit = button({ label: t('hop.docCanvas.tool.edit'), icon: 'edit', onClick: () => editor.editSelected() });

  bar.append(
    picker.element,
    button({ label: t('hop.docCanvas.tool.text'), icon: 'text', text: t('hop.docCanvas.tool.text'), onClick: () => editor.addTextBox() }),
    button({ label: t('hop.docCanvas.tool.picture'), icon: 'picture', text: t('hop.docCanvas.tool.picture'), onClick: () => file.click() }),
    button({ label: t('hop.docCanvas.tool.chart'), icon: 'chart', text: t('hop.docCanvas.tool.chart'), onClick: options.onChartTool }),
    separator(),
    undo,
    redo,
    separator(),
    edit,
    front,
    back,
    remove,
    file,
  );

  return {
    element: bar,
    shapePicker: picker,
    update() {
      const { session } = editor;
      const selected = session.selected;
      undo.disabled = !session.canUndo();
      redo.disabled = !session.canRedo();
      front.disabled = !selected;
      back.disabled = !selected;
      remove.disabled = !selected;
      edit.disabled = !selected || (selected.kind !== 'text' && selected.kind !== 'shape' && selected.kind !== 'chart');
    },
    destroy: () => picker.destroy(),
  };
}
