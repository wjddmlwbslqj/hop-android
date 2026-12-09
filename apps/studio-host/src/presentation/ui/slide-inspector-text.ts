/** Font family / size rows of the slide inspector (text boxes and shapes); same controls and host as the ribbon. */
import { t } from '../../hop-i18n';
import type { SlideElement } from '../model/slide-model';
import { readTextStyle } from '../model/slide-text-style';
import { createTextControls, type TextControlsHost } from './slide-text-controls';

export function createInspectorTextRows(
  el: SlideElement,
  host: TextControlsHost,
  mkRow: (label: string, control: HTMLElement) => HTMLElement,
): HTMLElement {
  const wrap = document.createElement('div');
  wrap.className = 'hop-sl-insp-text';
  const style = readTextStyle(el);
  if (!style) {
    wrap.hidden = true;
    return wrap;
  }
  const controls = createTextControls(host);
  controls.sync(style);
  wrap.dataset.slInsp = 'text-controls';
  wrap.append(
    mkRow(t('hop.slidePolish.fontFamily'), controls.family.element),
    mkRow(t('hop.slidePolish.fontSize'), controls.size.element),
  );
  return wrap;
}
