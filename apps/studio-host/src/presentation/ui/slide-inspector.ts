import { t } from '../../hop-i18n';
import type { ElementAnimationEffect, PresentationDeck, Slide, SlideElement } from '../model/slide-model';
import { createChartKindRow } from './slide-inspector-chart';
import { createInspectorTextRows } from './slide-inspector-text';
import type { TextControlsHost } from './slide-text-controls';

/** Kind shown after the name in the object list ("Text box (text)"). */
const KIND_LABEL_KEYS: Record<SlideElement['kind'], string> = {
  text: 'hop.brandingLeaks.kindText',
  shape: 'hop.brandingLeaks.kindShape',
  image: 'hop.brandingLeaks.kindImage',
  table: 'hop.brandingLeaks.kindTable',
  chart: 'hop.brandingLeaks.kindChart',
};

export interface SlideInspectorCallbacks {
  onSelectElement(elId: string | null): void;
  onBeforeMutate(): void;
  onMutated(structural?: boolean): void;
  onEditElement(elId: string): void;
  /** open a table / chart in the side sheet (spreadsheet instance) */
  onEditInSheet(elId: string): void;
  onDuplicateElement(elId: string): void;
  onDeleteElement(elId: string): void;
  onArrangeZ(elId: string, dir: 'front' | 'back'): void;
  onAlignSlide(elId: string, align: 'center' | 'middle'): void;
  onModifyTable(elId: string, op: 'addRow' | 'delRow' | 'addCol' | 'delCol'): void;
  /** font family / size controls for text and shape elements; absent: the rows are not rendered */
  textControls?: TextControlsHost;
}

export interface SlideInspectorController {
  element: HTMLElement;
  render(deck: PresentationDeck, slide: Slide, selectedId: string | null): void;
  destroy(): void;
}

export function createSlideInspector(cb: SlideInspectorCallbacks): SlideInspectorController {
  const root = document.createElement('aside');
  root.id = 'hop-sl-inspector';
  root.className = 'hop-sl-inspector';

  const mkRow = (label: string, control: HTMLElement) => {
    const row = document.createElement('label');
    row.className = 'hop-sl-insp-row';
    const lbl = document.createElement('span');
    lbl.textContent = label;
    row.append(lbl, control);
    return row;
  };

  const mkNum = (val: number, onChange: (n: number) => void) => {
    const inp = document.createElement('input');
    inp.type = 'number';
    inp.className = 'hop-sl-insp-num';
    inp.value = String(Math.round(val));
    inp.addEventListener('change', () => {
      const n = Number.parseFloat(inp.value);
      if (Number.isFinite(n)) {
        cb.onBeforeMutate();
        onChange(n);
        cb.onMutated(true);
      }
    });
    return inp;
  };

  const mkBtn = (text: string, fn: () => void, cls = '') => {
    const b = document.createElement('button');
    b.type = 'button';
    b.className = `hop-sl-btn ${cls}`.trim();
    b.textContent = text;
    b.addEventListener('click', fn);
    return b;
  };

  const renderElementPanel = (el: SlideElement) => {
    const hdr = document.createElement('div');
    hdr.className = 'hop-sl-insp-title';
    hdr.textContent = `${t('hop.slides.inspector')}: ${el.name}`;
    root.appendChild(hdr);

    const grid = document.createElement('div');
    grid.className = 'hop-sl-insp-grid';
    grid.append(
      mkRow('X', mkNum(el.x, (n) => { el.x = Math.round(n); })),
      mkRow('Y', mkNum(el.y, (n) => { el.y = Math.round(n); })),
      mkRow('W', mkNum(el.w, (n) => { el.w = Math.max(16, Math.round(n)); })),
      mkRow('H', mkNum(el.h, (n) => { el.h = Math.max(12, Math.round(n)); })),
      mkRow(t('hop.slides.rotate'), mkNum(el.rotation, (n) => { el.rotation = Math.round(n); })),
    );
    root.appendChild(grid);
    if (cb.textControls) root.appendChild(createInspectorTextRows(el, cb.textControls, mkRow));

    const opRange = document.createElement('input');
    opRange.type = 'range';
    opRange.min = '0.1';
    opRange.max = '1';
    opRange.step = '0.05';
    opRange.value = String(el.opacity ?? 1);
    opRange.addEventListener('change', () => {
      cb.onBeforeMutate();
      el.opacity = Number.parseFloat(opRange.value) || 1;
      cb.onMutated(true);
    });
    root.appendChild(mkRow(t('hop.slides.opacity'), opRange));

    const animSel = document.createElement('select');
    animSel.className = 'hop-sl-select';
    for (const eff of ['none', 'appear', 'fadeIn', 'flyIn', 'zoomIn'] as ElementAnimationEffect[]) {
      const o = document.createElement('option');
      o.value = eff;
      o.textContent = eff;
      o.selected = el.animation === eff;
      animSel.appendChild(o);
    }
    animSel.addEventListener('change', () => {
      cb.onBeforeMutate();
      el.animation = animSel.value as ElementAnimationEffect;
      cb.onMutated(true);
    });
    root.appendChild(mkRow(t('hop.slides.animation'), animSel));
    if (el.kind === 'chart') root.appendChild(createChartKindRow(el, cb));

    const actionWrap = document.createElement('div');
    actionWrap.className = 'hop-sl-insp-actions';
    if (el.kind === 'text' || el.kind === 'shape') {
      actionWrap.appendChild(mkBtn(t('hop.slides.editContent'), () => cb.onEditElement(el.id), 'is-primary'));
    }
    if (el.kind === 'table' || el.kind === 'chart') {
      const editBtn = mkBtn(t('hop.slideSheetLink.editInSheet'), () => cb.onEditInSheet(el.id), 'is-primary');
      editBtn.dataset.slInsp = 'edit-in-sheet';
      editBtn.title = t('hop.slideSheetLink.editInSheetTip');
      actionWrap.appendChild(editBtn);
    }
    if (el.kind === 'table') {
      actionWrap.append(
        mkBtn(t('hop.tableSheet.addRow'), () => cb.onModifyTable(el.id, 'addRow')),
        mkBtn(t('hop.tableSheet.removeRow'), () => cb.onModifyTable(el.id, 'delRow')),
        mkBtn(t('hop.tableSheet.addCol'), () => cb.onModifyTable(el.id, 'addCol')),
        mkBtn(t('hop.tableSheet.removeCol'), () => cb.onModifyTable(el.id, 'delCol')),
      );
    }
    actionWrap.append(
      mkBtn(t('hop.slides.bringFront'), () => cb.onArrangeZ(el.id, 'front')),
      mkBtn(t('hop.slides.sendBack'), () => cb.onArrangeZ(el.id, 'back')),
      mkBtn(t('hop.deck.alignCenter'), () => cb.onAlignSlide(el.id, 'center')),
      mkBtn(t('hop.deck.alignMiddle'), () => cb.onAlignSlide(el.id, 'middle')),
      mkBtn(t('hop.slides.duplicateEl'), () => cb.onDuplicateElement(el.id)),
      mkBtn(t('hop.slides.deleteEl'), () => cb.onDeleteElement(el.id)),
    );
    root.appendChild(actionWrap);
  };

  const renderSlidePanel = (slide: Slide) => {
    const hdr = document.createElement('div');
    hdr.className = 'hop-sl-insp-title';
    hdr.textContent = t('hop.slides.slideObjects');
    root.appendChild(hdr);

    const titleIn = document.createElement('input');
    titleIn.type = 'text';
    titleIn.className = 'hop-sl-modal-input';
    titleIn.value = slide.title;
    titleIn.addEventListener('change', () => {
      cb.onBeforeMutate();
      slide.title = titleIn.value.trim() || slide.title;
      cb.onMutated(true);
    });
    root.appendChild(titleIn);

    const list = document.createElement('div');
    list.className = 'hop-sl-layer-list';
    for (const item of [...slide.elements].sort((a, b) => b.zIndex - a.zIndex)) {
      const btn = mkBtn(`${item.name} (${t(KIND_LABEL_KEYS[item.kind])})`, () => cb.onSelectElement(item.id));
      btn.classList.add('hop-sl-layer-item');
      list.appendChild(btn);
    }
    root.appendChild(list);
  };

  return {
    element: root,
    render(_deck, slide, selectedId) {
      root.innerHTML = '';
      const el = selectedId ? slide.elements.find((item) => item.id === selectedId) : undefined;
      if (el) renderElementPanel(el);
      else renderSlidePanel(slide);
    },
    destroy() {
      root.remove();
    },
  };
}
