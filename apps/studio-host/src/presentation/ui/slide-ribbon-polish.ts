/**
 * Home-tab controls of the slide ribbon that belong to the text polish: format painter, font family, font size and
 * strikethrough, plus the "pressed" state of bold / italic / underline / strikethrough. Same split as
 * `slide-ribbon-sheet.ts`: the ribbon only appends the returned nodes and forwards `sync`.
 */
import { t } from '../../hop-i18n';
import type { TextStyleState } from '../model/slide-text-style';
import { createTextControls, type TextControls, type TextControlsHost } from './slide-text-controls';

/** Host side of the polish controls (absent: the ribbon renders without them). */
export interface RibbonTextControls extends TextControlsHost {
  /** one press arms, a quick second press keeps it armed, a press while armed cancels */
  toggleFormatPainter(): void;
}

export interface PolishGroupDeps {
  textControls?: RibbonTextControls;
  onToggleTextFormat(prop: 'bold' | 'italic' | 'underline' | 'strikethrough'): void;
}

export interface PolishSyncOptions {
  hasSelection: boolean;
  textStyle?: TextStyleState | null;
  painter?: { armed: boolean; sticky: boolean };
}

export interface PolishGroup {
  /** painter + family + size (before the A+ / A- buttons) */
  font: HTMLElement[];
  /** strikethrough (after underline) */
  strike: HTMLElement[];
  /** `root` is the ribbon element (its bold / italic / underline buttons show the pressed state) */
  sync(opts: PolishSyncOptions, root: ParentNode): void;
  destroy(): void;
}

function button(label: string, action: string, title: string, cls: string): HTMLButtonElement {
  const b = document.createElement('button');
  b.type = 'button';
  b.className = `hop-sl-btn ${cls}`.trim();
  b.dataset.slAction = action;
  b.textContent = label;
  b.title = title;
  b.setAttribute('aria-label', title);
  return b;
}

export function createPolishGroup(deps: PolishGroupDeps): PolishGroup {
  const host = deps.textControls;
  if (!host) return { font: [], strike: [], sync() {}, destroy() {} };

  const painter = button(`🖌 ${t('hop.slidePolish.painter')}`, 'format-painter', t('hop.slidePolish.painterTip'), 'hop-sl-btn-painter');
  painter.setAttribute('aria-pressed', 'false');
  painter.addEventListener('click', () => host.toggleFormatPainter());

  const strike = button('S', 'strikethrough', t('hop.slidePolish.strike'), 'hop-sl-btn-strike');
  strike.setAttribute('aria-pressed', 'false');
  strike.addEventListener('click', () => deps.onToggleTextFormat('strikethrough'));

  const controls: TextControls = createTextControls(host);

  return {
    font: [painter, controls.family.element, controls.size.element],
    strike: [strike],
    sync(opts, root) {
      const pressed = (action: string) => root.querySelector<HTMLButtonElement>(`[data-sl-action="${action}"]`);
      const style = opts.textStyle ?? null;
      controls.sync(style);
      strike.disabled = style === null;
      const toggles: Array<[HTMLButtonElement | null, boolean]> = [
        [pressed('bold'), Boolean(style?.bold)],
        [pressed('italic'), Boolean(style?.italic)],
        [pressed('underline'), Boolean(style?.underline)],
        [strike, Boolean(style?.strikethrough)],
      ];
      for (const [btn, on] of toggles) {
        btn?.classList.toggle('is-active', on);
        btn?.setAttribute('aria-pressed', String(on));
      }
      const armed = Boolean(opts.painter?.armed);
      painter.classList.toggle('is-active', armed);
      painter.classList.toggle('is-sticky', armed && Boolean(opts.painter?.sticky));
      painter.setAttribute('aria-pressed', String(armed));
      painter.disabled = !armed && !opts.hasSelection;
    },
    destroy() {
      controls.destroy();
    },
  };
}
