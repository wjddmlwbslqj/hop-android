/**
 * "Shapes" toolbar button with a popover grid of shape previews (the same SVG the canvas draws, so what you pick is
 * what you get). Closes on pick, outside press and Escape.
 */
import type { ShapePreset } from '../model/slide-model';
import { renderShapeSvg } from '../ui/slide-shapes-svg';
import { button, el } from './canvas-dom';
import { DIAGRAM_SHAPES, isLinePreset, newShape } from './canvas-elements';

export interface ShapePicker {
  readonly element: HTMLElement;
  isOpen(): boolean;
  close(): void;
  destroy(): void;
}

export interface ShapePickerOptions {
  t(key: string): string;
  onPick(preset: ShapePreset): void;
}

const PREVIEW_CANVAS = { w: 640, h: 360 };
const PREVIEW_LINE_COLOR = '#7b8ba3';

function previewOf(preset: ShapePreset): SVGSVGElement {
  const shape = newShape(preset, PREVIEW_CANVAS);
  shape.w = 52;
  shape.h = 34;
  shape.strokeWidth = Math.min(shape.strokeWidth, 2);
  // the canvas draws lines in a dark slate; on the (possibly dark) picker a mid tone reads on both
  if (isLinePreset(preset)) shape.stroke = PREVIEW_LINE_COLOR;
  const svg = renderShapeSvg(shape, `dcp-${preset}`);
  svg.setAttribute('width', '100%');
  svg.setAttribute('height', '100%');
  svg.setAttribute('aria-hidden', 'true');
  return svg;
}

export function createShapePicker(options: ShapePickerOptions): ShapePicker {
  const wrapper = el('div', 'hop-dc-shapes');
  const popover = el('div', 'hop-dc-pop', { role: 'menu', 'aria-label': options.t('hop.docCanvas.tool.shapes') });
  popover.hidden = true;
  let open = false;

  const trigger = button({
    label: options.t('hop.docCanvas.tool.shapes'),
    icon: 'shapes',
    text: options.t('hop.docCanvas.tool.shapes'),
    onClick: () => (open ? close() : show()),
  });
  trigger.setAttribute('aria-haspopup', 'menu');
  trigger.setAttribute('aria-expanded', 'false');

  for (const preset of DIAGRAM_SHAPES) {
    const label = options.t(`hop.docCanvas.shape.${preset}`);
    const item = el('button', 'hop-dc-shape-btn', { type: 'button', role: 'menuitem', title: label, 'aria-label': label });
    item.append(previewOf(preset));
    item.addEventListener('click', () => {
      close();
      options.onPick(preset);
    });
    popover.append(item);
  }
  wrapper.append(trigger, popover);

  const onOutside = (event: PointerEvent): void => {
    if (!wrapper.contains(event.target as Node)) close();
  };

  function show(): void {
    open = true;
    popover.hidden = false;
    trigger.setAttribute('aria-expanded', 'true');
    document.addEventListener('pointerdown', onOutside, true);
  }

  function close(): void {
    if (!open) return;
    open = false;
    popover.hidden = true;
    trigger.setAttribute('aria-expanded', 'false');
    document.removeEventListener('pointerdown', onOutside, true);
  }

  return { element: wrapper, isOpen: () => open, close, destroy: close };
}
