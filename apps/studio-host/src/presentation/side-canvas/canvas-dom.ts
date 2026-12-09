/**
 * Small DOM builders shared by the side canvas pane (buttons, icons, segmented controls). No state, no listeners that
 * outlive the element, so the pane can be torn down by removing its root.
 */
const SVG_NS = 'http://www.w3.org/2000/svg';

/** 24x24 stroke icons (feather-style outlines). */
const ICONS = {
  shapes: '<rect x="3" y="12" width="9" height="9" rx="1"/><circle cx="16.5" cy="7.5" r="4.5"/>',
  text: '<path d="M4 7V5h16v2"/><path d="M12 5v14"/><path d="M9 19h6"/>',
  picture: '<rect x="3" y="4" width="18" height="16" rx="2"/><circle cx="9" cy="10" r="2"/><path d="M21 16l-5-5-9 9"/>',
  chart: '<path d="M4 20V10"/><path d="M10 20V4"/><path d="M16 20v-7"/><path d="M22 20H2"/>',
  undo: '<path d="M3 7v6h6"/><path d="M21 17a9 9 0 0 0-15-6.7L3 13"/>',
  redo: '<path d="M21 7v6h-6"/><path d="M3 17a9 9 0 0 1 15-6.7L21 13"/>',
  trash: '<path d="M3 6h18"/><path d="M8 6V4h8v2"/><path d="M19 6l-1 14H6L5 6"/>',
  front: '<rect x="8" y="8" width="12" height="12" rx="1"/><path d="M4 16V4h12"/>',
  back: '<rect x="4" y="4" width="12" height="12" rx="1"/><path d="M20 8v12H8"/>',
  fit: '<path d="M4 9V4h5"/><path d="M20 9V4h-5"/><path d="M4 15v5h5"/><path d="M20 15v5h-5"/>',
  zoomIn: '<circle cx="11" cy="11" r="7"/><path d="M21 21l-4.5-4.5"/><path d="M8 11h6"/><path d="M11 8v6"/>',
  zoomOut: '<circle cx="11" cy="11" r="7"/><path d="M21 21l-4.5-4.5"/><path d="M8 11h6"/>',
  edit: '<path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4z"/>',
  none: '<circle cx="12" cy="12" r="8"/><path d="M6 18L18 6"/>',
} as const;

export type IconName = keyof typeof ICONS;

export function icon(name: IconName): SVGSVGElement {
  const svg = document.createElementNS(SVG_NS, 'svg');
  svg.setAttribute('viewBox', '0 0 24 24');
  svg.setAttribute('width', '18');
  svg.setAttribute('height', '18');
  svg.setAttribute('fill', 'none');
  svg.setAttribute('stroke', 'currentColor');
  svg.setAttribute('stroke-width', '2');
  svg.setAttribute('stroke-linecap', 'round');
  svg.setAttribute('stroke-linejoin', 'round');
  svg.setAttribute('aria-hidden', 'true');
  svg.innerHTML = ICONS[name];
  return svg;
}

export function el<K extends keyof HTMLElementTagNameMap>(
  tag: K,
  className: string,
  attrs: Record<string, string> = {},
): HTMLElementTagNameMap[K] {
  const node = document.createElement(tag);
  if (className) node.className = className;
  for (const [key, value] of Object.entries(attrs)) node.setAttribute(key, value);
  return node;
}

export interface ButtonOptions {
  label: string;
  icon?: IconName;
  /** visible text next to the icon (hidden on narrow panes through CSS) */
  text?: string;
  className?: string;
  onClick(event: MouseEvent): void;
}

/** Toolbar button. The pointer-down default (focus change) is cancelled so the canvas selection and the inline editor keep focus. */
export function button(options: ButtonOptions): HTMLButtonElement {
  const node = el('button', `hop-dc-btn ${options.className ?? ''}`.trim(), { type: 'button', title: options.label, 'aria-label': options.label });
  if (options.icon) node.append(icon(options.icon));
  if (options.text) {
    const text = el('span', 'hop-dc-btn-text');
    text.textContent = options.text;
    node.append(text);
  }
  node.addEventListener('pointerdown', (event) => {
    if (event.pointerType === 'mouse') event.preventDefault();
  });
  node.addEventListener('click', options.onClick);
  return node;
}

export interface SegmentOption<T extends string> {
  value: T;
  label: string;
  text: string;
}

export interface Segmented<T extends string> {
  element: HTMLElement;
  set(value: T | null): void;
}

/** Radio-like button group (ratio, background). */
export function segmented<T extends string>(
  groupLabel: string,
  options: readonly SegmentOption<T>[],
  onPick: (value: T) => void,
): Segmented<T> {
  const group = el('div', 'hop-dc-seg', { role: 'radiogroup', 'aria-label': groupLabel });
  const buttons = new Map<T, HTMLButtonElement>();
  for (const option of options) {
    const node = el('button', 'hop-dc-seg-btn', { type: 'button', role: 'radio', title: option.label, 'aria-label': option.label, 'aria-checked': 'false' });
    node.textContent = option.text;
    node.addEventListener('pointerdown', (event) => {
      if (event.pointerType === 'mouse') event.preventDefault();
    });
    node.addEventListener('click', () => onPick(option.value));
    buttons.set(option.value, node);
    group.append(node);
  }
  return {
    element: group,
    set(value) {
      for (const [key, node] of buttons) {
        const on = key === value;
        node.setAttribute('aria-checked', String(on));
        node.classList.toggle('is-on', on);
      }
    },
  };
}

export function separator(): HTMLElement {
  return el('span', 'hop-dc-sep', { 'aria-hidden': 'true' });
}
