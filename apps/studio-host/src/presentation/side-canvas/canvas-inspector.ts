/**
 * Format row of the side canvas: fill, outline, text color, size, bold, line width, opacity for the selected object.
 * Only the controls that make sense for the selection are shown. Every change is one undo step (`editor.format`).
 */
import type { SlideElement } from '../model/slide-model';
import { button, el } from './canvas-dom';
import type { CanvasEditor } from './canvas-editor';
import { isLinePreset } from './canvas-elements';
import {
  changeFontSize, isTextual, readTextStyle, setFill, setOpacity, setOutline, setStrokeWidth, setTextColor, toggleBold,
} from './canvas-format';

export interface CanvasInspector {
  readonly element: HTMLElement;
  update(): void;
}

const WIDTHS = [0, 1, 2, 3, 4, 6, 8];
const OPACITIES = [100, 75, 50, 25];

/** `<input type=color>` only takes #rrggbb. */
export function toColorInputValue(value: string | undefined, fallback: string): string {
  const hex = /^#([0-9a-f]{3}|[0-9a-f]{6})([0-9a-f]{2})?$/i.exec(value ?? '');
  if (!hex) return fallback;
  const body = hex[1].length === 3 ? hex[1].split('').map((c) => c + c).join('') : hex[1];
  return `#${body}`.toLowerCase();
}

interface ColorField {
  element: HTMLElement;
  input: HTMLInputElement;
}

function colorField(label: string, noneLabel: string | null, onPick: (value: string) => void): ColorField {
  const wrap = el('label', 'hop-dc-field hop-dc-color', { title: label });
  const caption = el('span', 'hop-dc-field-label');
  caption.textContent = label;
  const input = el('input', 'hop-dc-color-input', { type: 'color', 'aria-label': label });
  input.addEventListener('change', () => onPick(input.value));
  wrap.append(caption, input);
  if (noneLabel) {
    const none = button({ label: noneLabel, icon: 'none', className: 'hop-dc-mini', onClick: (event) => { event.preventDefault(); onPick('none'); } });
    wrap.append(none);
  }
  return { element: wrap, input };
}

function selectField(label: string, values: readonly number[], format: (n: number) => string, onPick: (n: number) => void) {
  const wrap = el('label', 'hop-dc-field', { title: label });
  const caption = el('span', 'hop-dc-field-label');
  caption.textContent = label;
  const select = el('select', 'hop-dc-select', { 'aria-label': label });
  for (const value of values) {
    const option = el('option', '', { value: String(value) });
    option.textContent = format(value);
    select.append(option);
  }
  select.addEventListener('change', () => onPick(Number(select.value)));
  wrap.append(caption, select);
  return { element: wrap, select };
}

function nearest(values: readonly number[], target: number): number {
  return values.reduce((best, value) => (Math.abs(value - target) < Math.abs(best - target) ? value : best), values[0]);
}

export function createCanvasInspector(options: { editor: CanvasEditor; t(key: string): string }): CanvasInspector {
  const { editor, t } = options;
  const root = el('div', 'hop-dc-inspector', { role: 'group', 'aria-label': t('hop.docCanvas.fmt.group') });
  root.hidden = true;

  const fill = colorField(t('hop.docCanvas.fmt.fill'), t('hop.docCanvas.fmt.none'), (v) => editor.format((e) => setFill(e, v)));
  const outline = colorField(t('hop.docCanvas.fmt.outline'), t('hop.docCanvas.fmt.none'), (v) => editor.format((e) => setOutline(e, v)));
  const textColor = colorField(t('hop.docCanvas.fmt.textColor'), null, (v) => editor.format((e) => setTextColor(e, v)));
  const width = selectField(t('hop.docCanvas.fmt.width'), WIDTHS, (n) => `${n}`, (n) => editor.format((e) => setStrokeWidth(e, n)));
  const opacity = selectField(t('hop.docCanvas.fmt.opacity'), OPACITIES, (n) => `${n}%`, (n) => editor.format((e) => setOpacity(e, n / 100)));
  const smaller = button({ label: t('hop.docCanvas.fmt.fontDown'), className: 'hop-dc-mini', onClick: () => editor.format((e) => changeFontSize(e, -2)) });
  const larger = button({ label: t('hop.docCanvas.fmt.fontUp'), className: 'hop-dc-mini', onClick: () => editor.format((e) => changeFontSize(e, 2)) });
  const bold = button({ label: t('hop.docCanvas.fmt.bold'), className: 'hop-dc-mini hop-dc-bold', onClick: () => editor.format((e) => toggleBold(e)) });
  smaller.textContent = 'A\u2212';
  larger.textContent = 'A+';
  bold.textContent = 'B';
  const sizeGroup = el('span', 'hop-dc-group');
  sizeGroup.append(smaller, larger, bold);

  root.append(fill.element, outline.element, textColor.element, sizeGroup, width.element, opacity.element);

  const showFor = (selected: SlideElement): void => {
    const textual = isTextual(selected);
    const line = selected.kind === 'shape' && isLinePreset(selected.preset);
    fill.element.hidden = !(selected.kind === 'shape' || selected.kind === 'text') || line;
    outline.element.hidden = selected.kind === 'chart';
    textColor.element.hidden = !textual;
    sizeGroup.hidden = !textual;
    width.element.hidden = selected.kind === 'chart';
  };

  return {
    element: root,
    update() {
      const selected = editor.session.selected;
      root.hidden = !selected;
      if (!selected) return;
      showFor(selected);
      const filled = selected.kind === 'shape' || selected.kind === 'text' ? selected.fill : undefined;
      fill.input.value = toColorInputValue(filled, '#2563eb');
      const stroke = selected.kind === 'shape' || selected.kind === 'text' || selected.kind === 'image' ? selected.stroke : undefined;
      outline.input.value = toColorInputValue(stroke, '#334155');
      textColor.input.value = toColorInputValue(readTextStyle(selected)?.color, '#1e293b');
      const strokeWidth = selected.kind === 'shape' || selected.kind === 'text' || selected.kind === 'image' ? selected.strokeWidth ?? 0 : 0;
      width.select.value = String(nearest(WIDTHS, strokeWidth));
      opacity.select.value = String(nearest(OPACITIES, Math.round((selected.opacity ?? 1) * 100)));
      bold.classList.toggle('is-on', Boolean(readTextStyle(selected)?.bold));
    },
  };
}
