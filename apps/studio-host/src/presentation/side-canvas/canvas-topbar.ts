/**
 * Canvas settings row: ratio presets, background (white / transparent) and zoom.
 */
import { button, el, segmented } from './canvas-dom';
import type { CanvasEditor } from './canvas-editor';
import { CANVAS_PRESETS, type CanvasRatioId } from './canvas-presets';
import type { CanvasStage } from './canvas-stage';
import type { CanvasBackground } from './canvas-deck';

export interface CanvasTopbar {
  readonly element: HTMLElement;
  update(): void;
}

export function createCanvasTopbar(options: { editor: CanvasEditor; stage: CanvasStage; t(key: string): string }): CanvasTopbar {
  const { editor, stage, t } = options;
  const bar = el('div', 'hop-dc-topbar');

  const ratio = segmented<CanvasRatioId>(
    t('hop.docCanvas.ratioLabel'),
    CANVAS_PRESETS.map((preset) => ({ value: preset.id, text: preset.ratio, label: t(`hop.docCanvas.ratio.${preset.id}`) })),
    (id) => editor.setRatio(id),
  );
  const background = segmented<CanvasBackground>(
    t('hop.docCanvas.backgroundLabel'),
    [
      { value: 'white', text: t('hop.docCanvas.bg.white'), label: t('hop.docCanvas.bg.white') },
      { value: 'transparent', text: t('hop.docCanvas.bg.transparent'), label: t('hop.docCanvas.bg.transparent') },
    ],
    (value) => editor.setBackground(value),
  );
  const zoom = el('div', 'hop-dc-zoom');
  zoom.append(
    button({ label: t('hop.docCanvas.zoomOut'), icon: 'zoomOut', onClick: () => stage.zoomBy(1 / 1.25) }),
    button({ label: t('hop.docCanvas.zoomFit'), icon: 'fit', onClick: () => stage.zoomFit() }),
    button({ label: t('hop.docCanvas.zoomIn'), icon: 'zoomIn', onClick: () => stage.zoomBy(1.25) }),
  );
  bar.append(ratio.element, background.element, zoom);

  return {
    element: bar,
    update() {
      ratio.set(editor.session.ratioId === 'custom' ? null : editor.session.ratioId);
      background.set(editor.session.background);
    },
  };
}
