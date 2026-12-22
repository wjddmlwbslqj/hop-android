import { CHART_PALETTE } from '../../charts/chart-palette';
import { getLocale, t } from '../../hop-i18n';
import { requestTellMe } from '../../host/wordcraft/tell-me-request';
import { GLYPH_BUTTON_LABEL_KEYS } from './slide-ribbon-labels';
import type { SampleDeckId } from '../model/sample-decks';
import type {
  ElementAnimationEffect,
  ShapePreset,
  SlideAspectRatio,
  SlideChartType,
  SlideLayoutKind,
  SlideTransitionType,
} from '../model/slide-model';
import { SLIDE_THEMES, type SlideThemeId } from '../model/themes';
import type { TextStyleState } from '../model/slide-text-style';
import { createPolishGroup, type RibbonTextControls } from './slide-ribbon-polish';
import { createFromSheetGroup } from './slide-ribbon-sheet';
import { createSlideViewButtons, type SlideViewButtonCallbacks } from './slide-ribbon-view';
import type { SlideViewModeState } from './slide-view-modes';

export type SlideRibbonTabId = 'home' | 'insert' | 'design' | 'transitions' | 'show';

export interface SlideRibbonCallbacks extends SlideViewButtonCallbacks {
  onUndo(): void;
  onRedo(): void;
  onNewSlide(layout: SlideLayoutKind): void;
  onDuplicateSlide(): void;
  onDeleteSlide(): void;
  onInsertTextBox(): void;
  onInsertShape(preset: ShapePreset): void;
  onInsertImageFile(file: File): void;
  onInsertTable(rows: number, cols: number): void;
  onInsertChart(chartType: SlideChartType): void;
  onImportSheetTable(): void;
  onImportSheetChart(): void;
  onInsertSlideToDoc(): void;
  onToggleTextFormat(prop: 'bold' | 'italic' | 'underline' | 'strikethrough'): void;
  onChangeFontSize(delta: number): void;
  onSetAlign(align: 'left' | 'center' | 'right'): void;
  onToggleBullet(kind: 'bullet' | 'number'): void;
  onSetFillColor(color: string): void;
  onSetTextColor(color: string): void;
  onApplyTheme(themeId: SlideThemeId): void;
  onSetAspectRatio(aspect: SlideAspectRatio): void;
  onSetSlideBg(color: string): void;
  onSetTransition(transition: SlideTransitionType): void;
  onApplyTransitionAll(): void;
  onSetAnimation(effect: ElementAnimationEffect): void;
  onPresent(fromCurrent: boolean): void;
  onToggleSorter(): void;
  onToggleGrid(): void;
  onToggleInspector(): void;
  onArrangeZ(action: 'front' | 'back'): void;
  onAlignSlide(align: 'center' | 'middle'): void;
  onLoadSample(id: SampleDeckId): void;
  onOpenFile(): void;
  onExportPptx(): void;
  onExportPng(): void;
  /** "convert format": saves the deck as the counterpart of its file format */
  onConvertFormat?(): void;
  conversionTarget?(): 'ppt' | 'pptx';
  onExitToDocs(): void;
  /** slide tools (outline / script panel, find / replace); the buttons only exist when the host provides them */
  onToggleOutline?(): void;
  onFind?(): void;
  onReplace?(): void;
  /** insights: statistics popup, read aloud, export dialog (Markdown / handout / PNG ZIP) */
  onStats?(): void;
  onReadAloud?(): void;
  onExportMore?(): void;
  /** print / save as PDF (options dialog); the button only exists when the host provides it */
  onPrint?(): void;
  /** text polish (format painter, font family / size, strikethrough state); absent: the controls are not rendered */
  textControls?: RibbonTextControls;
}

export interface SlideRibbonController {
  element: HTMLElement;
  syncSelection(opts: {
    hasSelection: boolean;
    transition: SlideTransitionType;
    themeId: SlideThemeId;
    aspect: SlideAspectRatio;
    sorterOpen: boolean;
    gridOn: boolean;
    inspectorOpen: boolean;
    fill?: string;
    textColor?: string;
    textStyle?: TextStyleState | null;
    painter?: { armed: boolean; sticky: boolean };
  }): void;
  /** mirror the dark / focus mode state onto the Show tab toggles */
  syncViewModes(state: SlideViewModeState): void;
  destroy(): void;
}

type PillFactory = (label: string, action: string, fn: () => void) => HTMLButtonElement;

/** The target format depends on the open file, so the tooltip is refreshed each time the pointer arrives. */
function convertFormatPill(mkPill: PillFactory, cb: SlideRibbonCallbacks): HTMLButtonElement {
  const pill = mkPill(`🔁 ${t('hop.pptLegacy.ribbonConvert')}`, 'convert-format', () => cb.onConvertFormat?.());
  const refreshTitle = () => {
    pill.title = t('hop.pptLegacy.convertTip', { format: (cb.conversionTarget?.() ?? 'ppt').toUpperCase() });
  };
  refreshTitle();
  pill.addEventListener('pointerenter', refreshTitle);
  pill.addEventListener('focus', refreshTitle);
  return pill;
}

export function createSlideRibbon(cb: SlideRibbonCallbacks): SlideRibbonController {
  const root = document.createElement('div');
  root.id = 'hop-sl-ribbon';
  root.className = 'hop-sl-ribbon';

  const tabStrip = document.createElement('div');
  tabStrip.className = 'hop-sl-tabstrip';
  const tabsRow = document.createElement('div');
  tabsRow.className = 'hop-sl-tabs';
  tabsRow.setAttribute('role', 'tablist');
  const quickRow = document.createElement('div');
  quickRow.className = 'hop-sl-quick';

  const mkPill = (label: string, action: string, fn: () => void, primary = false) => {
    const b = document.createElement('button');
    b.type = 'button';
    b.className = `hop-sl-pill${primary ? ' is-primary' : ''}`;
    b.dataset.slAction = action;
    b.textContent = label;
    const nameKey = GLYPH_BUTTON_LABEL_KEYS[action];
    if (nameKey) {
      b.setAttribute('aria-label', t(nameKey));
      b.title = t(nameKey);
    }
    b.addEventListener('click', fn);
    return b;
  };

  // mousedown must not move the focus off the workspace: Esc in the palette returns it to where the user was
  const tellMe = mkPill(`🔍 ${t('hop.wordRibbon.tellMeBtn')}`, 'tell-me', () => requestTellMe());
  tellMe.title = t('hop.tellMeModes.buttonTip');
  tellMe.addEventListener('mousedown', (e) => e.preventDefault());

  quickRow.append(
    mkPill(`▶ ${t('hop.slides.present')}`, 'present-start', () => cb.onPresent(false), true),
    mkPill(`💾 ${t('hop.slides.exportPptx')}`, 'export-pptx', cb.onExportPptx),
    mkPill('🖼️ PNG', 'export-png', cb.onExportPng),
    ...(cb.onConvertFormat ? [convertFormatPill(mkPill, cb)] : []),
    ...(cb.onExportMore ? [mkPill(t('hop.slideExport.ribbonExport'), 'export-more', cb.onExportMore)] : []),
    ...(cb.onPrint ? [Object.assign(mkPill(`🖨️ ${t('hop.slidePrint.ribbon')}`, 'print', cb.onPrint), { title: t('hop.slidePrint.ribbonTip') })] : []),
    mkPill(`📄 ${t('hop.slides.insertToDoc')}`, 'insert-to-doc', cb.onInsertSlideToDoc),
    tellMe,
    mkPill(`← ${t('hop.sheet.backToDocs')}`, 'back-to-docs', cb.onExitToDocs),
  );
  tabStrip.append(tabsRow, quickRow);

  const body = document.createElement('div');
  body.className = 'hop-sl-ribbon-body';
  const tabButtons = new Map<SlideRibbonTabId, HTMLButtonElement>();
  const panels = new Map<SlideRibbonTabId, HTMLDivElement>();
  let activeTab: SlideRibbonTabId = 'home';

  const setTab = (id: SlideRibbonTabId) => {
    activeTab = id;
    for (const [k, b] of tabButtons) b.classList.toggle('is-active', k === id);
    for (const [k, p] of panels) p.hidden = k !== id;
  };

  const tabDefs: Array<[SlideRibbonTabId, string]> = [
    ['home', t('hop.wordRibbon.tabHome')],
    ['insert', t('hop.wordRibbon.tabInsert')],
    ['design', t('hop.slides.tabDesign')],
    ['transitions', t('hop.slides.tabTransitions')],
    ['show', t('hop.slides.tabShow')],
  ];
  for (const [id, label] of tabDefs) {
    const b = document.createElement('button');
    b.type = 'button';
    b.className = `hop-sl-tab${id === activeTab ? ' is-active' : ''}`;
    b.dataset.slTab = id;
    b.textContent = label;
    b.addEventListener('click', () => setTab(id));
    tabsRow.appendChild(b);
    tabButtons.set(id, b);

    const p = document.createElement('div');
    p.className = 'hop-sl-panel';
    p.dataset.slPanel = id;
    p.hidden = id !== activeTab;
    body.appendChild(p);
    panels.set(id, p);
  }

  const mkBtn = (label: string, action: string, fn: () => void, cls = '') => {
    const b = document.createElement('button');
    b.type = 'button';
    b.className = `hop-sl-btn ${cls}`.trim();
    b.dataset.slAction = action;
    b.textContent = label;
    const nameKey = GLYPH_BUTTON_LABEL_KEYS[action];
    if (nameKey) {
      b.setAttribute('aria-label', t(nameKey));
      b.title = t(nameKey);
    }
    b.addEventListener('click', fn);
    return b;
  };

  const imgInput = document.createElement('input');
  imgInput.type = 'file';
  imgInput.accept = 'image/*';
  imgInput.hidden = true;
  imgInput.addEventListener('change', () => {
    const file = imgInput.files?.[0];
    if (file) cb.onInsertImageFile(file);
    imgInput.value = '';
  });
  root.append(tabStrip, body, imgInput);

  // Home panel
  const homeP = panels.get('home')!;
  const layoutSel = document.createElement('select');
  layoutSel.className = 'hop-sl-select';
  layoutSel.setAttribute('aria-label', t('hop.slides.layout'));
  const layouts: Array<[SlideLayoutKind, string]> = [
    ['title-content', t('hop.slides.layoutContent')],
    ['title', t('hop.slides.layoutTitle')],
    ['two-column', t('hop.slides.layoutTwoCol')],
    ['section', t('hop.slides.layoutSection')],
    ['blank', t('hop.slides.layoutBlank')],
  ];
  for (const [val, label] of layouts) {
    const opt = document.createElement('option');
    opt.value = val;
    opt.textContent = label;
    layoutSel.appendChild(opt);
  }

  const fillInput = document.createElement('input');
  fillInput.type = 'color';
  fillInput.className = 'hop-sl-color';
  fillInput.title = t('hop.slides.fillColor');
  fillInput.value = CHART_PALETTE[0];
  fillInput.addEventListener('input', () => cb.onSetFillColor(fillInput.value));

  const textColorInput = document.createElement('input');
  textColorInput.type = 'color';
  textColorInput.className = 'hop-sl-color';
  textColorInput.title = t('hop.slides.textColor');
  textColorInput.value = '#0F172A';
  textColorInput.addEventListener('input', () => cb.onSetTextColor(textColorInput.value));

  const polish = createPolishGroup(cb);
  homeP.append(
    mkBtn('↩', 'undo', cb.onUndo),
    mkBtn('↪', 'redo', cb.onRedo),
    layoutSel,
    mkBtn(`+ ${t('hop.slides.newSlide')}`, 'new-slide', () => cb.onNewSlide(layoutSel.value as SlideLayoutKind)),
    mkBtn(t('hop.slides.duplicateSlide'), 'dup-slide', cb.onDuplicateSlide),
    mkBtn(t('hop.slides.deleteSlide'), 'del-slide', cb.onDeleteSlide),
    ...polish.font,
    mkBtn('A+', 'font-up', () => cb.onChangeFontSize(2)),
    mkBtn('A−', 'font-down', () => cb.onChangeFontSize(-2)),
    mkBtn('B', 'bold', () => cb.onToggleTextFormat('bold')),
    mkBtn('I', 'italic', () => cb.onToggleTextFormat('italic')),
    mkBtn('U', 'underline', () => cb.onToggleTextFormat('underline')),
    ...polish.strike,
    mkBtn('⬅', 'align-left', () => cb.onSetAlign('left')),
    mkBtn('⬌', 'align-center', () => cb.onSetAlign('center')),
    mkBtn('➡', 'align-right', () => cb.onSetAlign('right')),
    mkBtn('•', 'bullet', () => cb.onToggleBullet('bullet')),
    mkBtn('1.', 'number', () => cb.onToggleBullet('number')),
    fillInput,
    textColorInput,
  );
  if (cb.onFind) homeP.append(mkBtn(`🔍 ${t('hop.slideFind.ribbonFind')}`, 'find', cb.onFind));
  if (cb.onReplace) homeP.append(mkBtn(t('hop.slideFind.ribbonReplace'), 'replace', cb.onReplace));
  // A phone shows the Home tab, not the quick row: the same palette entry next to Find / Replace (CSS: narrow screens only)
  const tellMeHome = mkBtn(`🔍 ${t('hop.wordRibbon.tellMeBtn')}`, 'tell-me-home', () => requestTellMe());
  tellMeHome.title = t('hop.tellMeModes.buttonTip');
  tellMeHome.addEventListener('mousedown', (e) => e.preventDefault());
  homeP.append(tellMeHome);

  // Insert panel
  const insertP = panels.get('insert')!;
  const shapes: Array<[ShapePreset, string, string]> = [
    ['rect', '▭', 'rect'],
    ['roundRect', '▢', 'roundRect'],
    ['ellipse', '◯', 'ellipse'],
    ['triangle', '△', 'triangle'],
    ['rightArrow', '➔', 'arrow'],
    ['callout', '💬', 'callout'],
    ['star5', '★', 'star'],
    ['arrowLine', '↗', 'line'],
  ];
  insertP.append(
    mkBtn(`T ${t('hop.slides.textBox')}`, 'add-text', cb.onInsertTextBox),
    ...shapes.map(([preset, icon, id]) => mkBtn(icon, `shape-${id}`, () => cb.onInsertShape(preset))),
    mkBtn(`🖼️ ${t('hop.slides.image')}`, 'add-image', () => imgInput.click()),
    mkBtn(`⊞ ${t('hop.slides.table')}`, 'add-table', () => cb.onInsertTable(3, 3)),
    mkBtn(`📊 ${t('hop.slides.chartColumn')}`, 'add-chart-col', () => cb.onInsertChart('column')),
    mkBtn(`📈 ${t('hop.slides.chartLine')}`, 'add-chart-line', () => cb.onInsertChart('line')),
    mkBtn(`🥧 ${t('hop.slides.chartPie')}`, 'add-chart-pie', () => cb.onInsertChart('pie')),
    createFromSheetGroup(cb),
  );

  // Design panel
  const designP = panels.get('design')!;
  const bgInput = document.createElement('input');
  bgInput.type = 'color';
  bgInput.className = 'hop-sl-color';
  bgInput.value = '#FFFFFF';
  bgInput.title = t('hop.slides.bgColor');
  bgInput.addEventListener('input', () => cb.onSetSlideBg(bgInput.value));

  for (const th of SLIDE_THEMES) {
    const b = document.createElement('button');
    b.type = 'button';
    b.className = 'hop-sl-theme-chip';
    b.dataset.slTheme = th.id;
    const sw = document.createElement('span');
    sw.className = 'hop-sl-theme-swatch';
    sw.style.background = th.bg;
    sw.style.borderColor = th.accent1;
    const lbl = document.createElement('span');
    lbl.textContent = getLocale() === 'en' ? th.nameEn : th.nameKo;
    b.append(sw, lbl);
    b.addEventListener('click', () => cb.onApplyTheme(th.id));
    designP.appendChild(b);
  }
  designP.append(
    mkBtn('16:9', 'aspect-16-9', () => cb.onSetAspectRatio('16:9')),
    mkBtn('4:3', 'aspect-4-3', () => cb.onSetAspectRatio('4:3')),
    bgInput,
  );

  // Transitions panel
  const transP = panels.get('transitions')!;
  const transOpts: Array<[SlideTransitionType, string]> = [
    ['none', t('hop.deck.transitionNone')],
    ['fade', t('hop.deck.transitionFade')],
    ['push', t('hop.deck.transitionSlide')],
    ['wipe', t('hop.brandingLeaks.transitionWipe')],
    ['zoom', t('hop.deck.transitionZoom')],
    ['morph', t('hop.brandingLeaks.transitionMorph')],
  ];
  for (const [kind, lbl] of transOpts) {
    transP.appendChild(mkBtn(lbl, `trans-${kind}`, () => cb.onSetTransition(kind)));
  }
  transP.append(
    mkBtn(t('hop.slides.applyAll'), 'trans-apply-all', cb.onApplyTransitionAll),
    mkBtn(`✨ ${t('hop.slides.animFadeIn')}`, 'anim-fade', () => cb.onSetAnimation('fadeIn')),
    mkBtn(`✨ ${t('hop.slides.animFlyIn')}`, 'anim-fly', () => cb.onSetAnimation('flyIn')),
    mkBtn(t('hop.slides.animNone'), 'anim-none', () => cb.onSetAnimation('none')),
  );

  // Show panel
  const showP = panels.get('show')!;
  const viewButtons = createSlideViewButtons(cb);
  showP.append(
    mkBtn(`▶ ${t('hop.slides.presentStart')}`, 'show-start', () => cb.onPresent(false)),
    mkBtn(`▷ ${t('hop.slides.presentCurrent')}`, 'show-cur', () => cb.onPresent(true)),
    mkBtn(t('hop.deck.slideSorter'), 'toggle-sorter', cb.onToggleSorter),
    mkBtn(t('hop.deck.gridGuides'), 'toggle-grid', cb.onToggleGrid),
    mkBtn(t('hop.slides.inspector'), 'toggle-inspector', cb.onToggleInspector),
    ...(cb.onToggleOutline ? [mkBtn(t('hop.slideOutline.title'), 'toggle-outline', cb.onToggleOutline)] : []),
    ...(cb.onStats ? [mkBtn(t('hop.slideStats.ribbon'), 'stats', cb.onStats)] : []),
    ...(cb.onReadAloud ? [mkBtn(t('hop.slideSpeech.ribbon'), 'read-aloud', cb.onReadAloud)] : []),
    ...viewButtons.elements,
    mkBtn(t('hop.slides.bringFront'), 'z-front', () => cb.onArrangeZ('front')),
    mkBtn(t('hop.slides.sendBack'), 'z-back', () => cb.onArrangeZ('back')),
    mkBtn(t('hop.deck.alignCenter'), 'align-center-slide', () => cb.onAlignSlide('center')),
    mkBtn(`📂 ${t('hop.slides.openFile')}`, 'open-file', cb.onOpenFile),
    mkBtn(t('hop.slides.samplePitch'), 'sample-pitch', () => cb.onLoadSample('pitch')),
    mkBtn(t('hop.slides.sampleReport'), 'sample-report', () => cb.onLoadSample('report')),
    mkBtn(t('hop.slides.sampleLecture'), 'sample-lecture', () => cb.onLoadSample('lecture')),
  );

  return {
    element: root,
    syncSelection(opts) {
      root.querySelectorAll<HTMLButtonElement>('[data-sl-theme]').forEach((b) => {
        b.classList.toggle('is-active', b.dataset.slTheme === opts.themeId);
      });
      for (const tType of ['none', 'fade', 'push', 'wipe', 'zoom', 'morph'] as const) {
        root.querySelector(`[data-sl-action="trans-${tType}"]`)?.classList.toggle('is-active', opts.transition === tType);
      }
      root.querySelector('[data-sl-action="aspect-16-9"]')?.classList.toggle('is-active', opts.aspect === '16:9');
      root.querySelector('[data-sl-action="aspect-4-3"]')?.classList.toggle('is-active', opts.aspect === '4:3');
      root.querySelector('[data-sl-action="toggle-sorter"]')?.classList.toggle('is-active', opts.sorterOpen);
      root.querySelector('[data-sl-action="toggle-grid"]')?.classList.toggle('is-active', opts.gridOn);
      root.querySelector('[data-sl-action="toggle-inspector"]')?.classList.toggle('is-active', opts.inspectorOpen);
      if (opts.fill && /^#[0-9a-f]{6}$/i.test(opts.fill)) fillInput.value = opts.fill;
      if (opts.textColor && /^#[0-9a-f]{6}$/i.test(opts.textColor)) textColorInput.value = opts.textColor;
      const needsEl = ['bold', 'italic', 'underline', 'z-front', 'z-back', 'align-center-slide'];
      for (const act of needsEl) {
        const b = root.querySelector<HTMLButtonElement>(`[data-sl-action="${act}"]`);
        if (b) b.disabled = !opts.hasSelection;
      }
      polish.sync({ hasSelection: opts.hasSelection, textStyle: opts.textStyle, painter: opts.painter }, root);
    },
    syncViewModes: viewButtons.sync,
    destroy() {
      polish.destroy();
      root.remove();
    },
  };
}
