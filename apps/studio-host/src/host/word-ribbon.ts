import type { CommandDispatcher } from '@/upstream/commands';
import type { CharProperties, EventBus } from '@/upstream/core';
import { t } from '../hop-i18n';
import { enhanceCustomSelects, syncCustomSelect } from '../ui/custom-select';
import {
  WORD_ALIGN_COMMANDS,
  WORD_ARRANGE_COMMANDS,
  WORD_CHAR_STYLE_COMMANDS,
  WORD_CLIPBOARD_COMMANDS,
  WORD_DEFAULT_FONTS,
  WORD_EDITING_COMMANDS,
  WORD_FONT_SIZES,
  WORD_INSERT_COMMANDS,
  WORD_LINE_SPACINGS,
  WORD_MARGIN_PRESETS,
  WORD_PARA_LIST_COMMANDS,
  WORD_QUICK_STYLES,
  WORD_REVIEW_COMMANDS,
  WORD_TAB_DEFS,
  WORD_VIEW_COMMANDS,
  type WordMarginPreset,
  type WordQuickStylePreset,
  type WordRibbonCommandDef,
  type WordRibbonTabId,
} from './word-ribbon-config';

export type { WordRibbonTabId };

export interface WordRibbonWasmLike {
  findOrCreateFontId?(name: string): number;
  getPageDef?(sectionIdx: number): Record<string, unknown>;
  setPageDef?(sectionIdx: number, pageDef: Record<string, unknown>): { ok?: boolean };
}

export interface WordRibbonInputHandlerLike {
  getCursorPosition?(): { sectionIndex?: number; paragraphIndex?: number; charOffset?: number };
  executeOperation?(desc: {
    kind: 'snapshot';
    operationType: string;
    operation: (wasm: Record<string, unknown>) => unknown;
  }): void;
}

export interface WordRibbonOptions {
  wasm: WordRibbonWasmLike;
  eventBus: EventBus;
  dispatcher: CommandDispatcher;
  getInputHandler?: () => WordRibbonInputHandlerLike | null;
  getCanvasView?: () => { loadDocument?: () => Promise<void> } | null;
}

export interface WordRibbonController {
  element: HTMLElement;
  setEnabled(enabled: boolean): void;
  setActiveTab(tabId: WordRibbonTabId): void;
  getActiveTab(): WordRibbonTabId;
  syncFonts(docFonts?: string[]): void;
  destroy(): void;
}

function bindRibbonTap(el: HTMLElement, onActivate: () => void): void {
  let handledByMouse = false;
  el.addEventListener('mousedown', (event) => {
    event.preventDefault();
    handledByMouse = true;
    onActivate();
    globalThis.setTimeout?.(() => {
      handledByMouse = false;
    }, 250);
  });
  el.addEventListener('click', (event) => {
    if (handledByMouse) {
      handledByMouse = false;
      return;
    }
    event.preventDefault();
    onActivate();
  });
}

function makeGroup(doc: Document, children: HTMLElement[]): HTMLElement {
  const group = doc.createElement('div');
  group.className = 'hop-wr-group';
  group.append(...children);
  return group;
}

export function mountWordRibbon(options: WordRibbonOptions): WordRibbonController {
  const { wasm, eventBus, dispatcher } = options;
  const doc = document;
  const root = doc.createElement('div');
  root.id = 'hop-word-ribbon';
  root.className = 'hop-word-ribbon';
  root.setAttribute('aria-disabled', 'true');

  let activeTab: WordRibbonTabId = 'home';
  let enabled = false;
  const tabButtons = new Map<WordRibbonTabId, HTMLButtonElement>();
  const panels = new Map<WordRibbonTabId, HTMLElement>();
  const stateButtons = new Map<string, HTMLButtonElement>();
  const commandButtons: HTMLButtonElement[] = [];

  const makeCmdBtn = (def: WordRibbonCommandDef, showLabel = false): HTMLButtonElement => {
    const btn = doc.createElement('button');
    btn.type = 'button';
    btn.className = `hop-wr-btn${def.className ? ` ${def.className}` : ''}`;
    btn.dataset.cmd = def.cmd;
    const label = t(def.labelKey);
    btn.title = label;
    btn.setAttribute('aria-label', label);
    if (def.iconText) {
      const icon = doc.createElement('span');
      icon.className = 'hop-wr-btn-icon';
      icon.textContent = def.iconText;
      btn.appendChild(icon);
    }
    if (showLabel) {
      const text = doc.createElement('span');
      text.className = 'hop-wr-btn-label';
      text.textContent = label;
      btn.appendChild(text);
    }
    bindRibbonTap(btn, () => dispatcher.dispatch(def.cmd, { anchorEl: btn }));
    if (def.activeWhen) stateButtons.set(def.activeWhen, btn);
    commandButtons.push(btn);
    return btn;
  };

  const tabStrip = doc.createElement('div');
  tabStrip.className = 'hop-wr-tabstrip';
  const tabList = doc.createElement('div');
  tabList.className = 'hop-wr-tabs';
  tabList.setAttribute('role', 'tablist');

  const setActiveTab = (next: WordRibbonTabId) => {
    activeTab = next;
    for (const [id, btn] of tabButtons) {
      const selected = id === next;
      btn.classList.toggle('is-active', selected);
      btn.setAttribute('aria-selected', String(selected));
    }
    for (const [id, panel] of panels) {
      panel.hidden = id !== next;
      panel.classList.toggle('is-active', id === next);
    }
  };

  for (const def of WORD_TAB_DEFS) {
    const tab = doc.createElement('button');
    tab.type = 'button';
    tab.className = 'hop-wr-tab';
    tab.dataset.ribbonTab = def.id;
    tab.setAttribute('role', 'tab');
    tab.textContent = t(def.labelKey);
    bindRibbonTap(tab, () => setActiveTab(def.id));
    tabButtons.set(def.id, tab);
    tabList.appendChild(tab);
  }

  const tellMeBtn = doc.createElement('button');
  tellMeBtn.type = 'button';
  tellMeBtn.className = 'hop-wr-pill hop-wr-tellme-pill';
  tellMeBtn.dataset.cmd = 'tools:tell-me';
  tellMeBtn.textContent = `🔍 ${t('hop.wordRibbon.tellMeBtn')}`;
  bindRibbonTap(tellMeBtn, () => dispatcher.dispatch('tools:tell-me', { anchorEl: tellMeBtn }));

  const quickActions = doc.createElement('div');
  quickActions.className = 'hop-wr-quick-actions';
  const saveDocxBtn = doc.createElement('button');
  saveDocxBtn.type = 'button';
  saveDocxBtn.className = 'hop-wr-pill is-primary';
  saveDocxBtn.dataset.cmd = 'file:save';
  saveDocxBtn.textContent = t('hop.wordRibbon.saveDocx');
  bindRibbonTap(saveDocxBtn, () => dispatcher.dispatch('file:save', { anchorEl: saveDocxBtn }));

  const convertHwpBtn = doc.createElement('button');
  convertHwpBtn.type = 'button';
  convertHwpBtn.className = 'hop-wr-pill';
  convertHwpBtn.dataset.cmd = 'file:save-as-hwp';
  convertHwpBtn.textContent = t('hop.wordRibbon.saveAsHwp');
  bindRibbonTap(convertHwpBtn, () => dispatcher.dispatch('file:save-as-hwp', { anchorEl: convertHwpBtn }));
  commandButtons.push(saveDocxBtn, convertHwpBtn);
  quickActions.append(tellMeBtn, saveDocxBtn, convertHwpBtn);
  tabStrip.append(tabList, quickActions);

  const body = doc.createElement('div');
  body.className = 'hop-wr-body';

  const fontSelect = doc.createElement('select');
  fontSelect.className = 'sb-combo hop-wr-select hop-wr-font-select';
  fontSelect.setAttribute('aria-label', 'Word Font');
  const syncFonts = (docFonts?: string[]) => {
    const prev = fontSelect.value;
    fontSelect.replaceChildren();
    const seen = new Set<string>();
    for (const name of [...WORD_DEFAULT_FONTS, ...(docFonts ?? [])]) {
      if (!name || seen.has(name)) continue;
      const opt = doc.createElement('option');
      opt.value = name;
      opt.textContent = name;
      fontSelect.appendChild(opt);
      seen.add(name);
    }
    if (prev && seen.has(prev)) fontSelect.value = prev;
    syncCustomSelect(fontSelect);
  };
  syncFonts();
  fontSelect.addEventListener('change', () => {
    const fontName = fontSelect.value;
    const fontId = wasm.findOrCreateFontId?.(fontName);
    if (typeof fontId === 'number' && fontId >= 0) {
      eventBus.emit('format-char', { fontId } as CharProperties);
    } else if (fontName) {
      eventBus.emit('format-char', { fontFamily: fontName } as CharProperties);
    }
  });

  const sizeSelect = doc.createElement('select');
  sizeSelect.className = 'sb-combo hop-wr-select hop-wr-size-select';
  sizeSelect.setAttribute('aria-label', 'Word Font Size');
  for (const pt of WORD_FONT_SIZES) {
    const opt = doc.createElement('option');
    opt.value = String(pt);
    opt.textContent = `${pt}`;
    sizeSelect.appendChild(opt);
  }
  sizeSelect.value = '11';
  sizeSelect.addEventListener('change', () => {
    const pt = Number.parseFloat(sizeSelect.value);
    if (Number.isFinite(pt) && pt > 0) {
      eventBus.emit('format-char', { fontSize: Math.round(pt * 100) } as CharProperties);
    }
  });

  const textColorInput = doc.createElement('input');
  textColorInput.type = 'color';
  textColorInput.className = 'hop-wr-color-input';
  textColorInput.value = '#111827';
  textColorInput.title = t('ui.textColorPicker.ariaLabel');
  textColorInput.setAttribute('aria-label', t('ui.textColorPicker.ariaLabel'));
  textColorInput.addEventListener('change', () => {
    eventBus.emit('format-char', { textColor: textColorInput.value } as CharProperties);
  });

  const highlightInput = doc.createElement('input');
  highlightInput.type = 'color';
  highlightInput.className = 'hop-wr-color-input hop-wr-highlight-input';
  highlightInput.value = '#ffff00';
  highlightInput.title = 'Highlight Color';
  highlightInput.setAttribute('aria-label', 'Highlight Color');
  highlightInput.addEventListener('change', () => {
    eventBus.emit('format-char', { shadeColor: highlightInput.value } as CharProperties);
  });

  const lsSelect = doc.createElement('select');
  lsSelect.className = 'sb-ls-select hop-wr-select hop-wr-ls-select';
  lsSelect.title = t('hop.wordRibbon.lineSpacing');
  lsSelect.setAttribute('aria-label', t('hop.wordRibbon.lineSpacing'));
  for (const preset of WORD_LINE_SPACINGS) {
    const opt = doc.createElement('option');
    opt.value = preset.value;
    opt.textContent = preset.label;
    lsSelect.appendChild(opt);
  }
  lsSelect.value = '115';
  lsSelect.addEventListener('change', () => {
    const val = Number(lsSelect.value);
    if (val > 0) dispatcher.dispatch('format:line-spacing', { value: val });
  });

  const applyQuickStyle = (preset: WordQuickStylePreset) => {
    const payload: Partial<CharProperties> = {
      fontSize: preset.fontSizeHu,
      bold: preset.bold,
      italic: false,
      textColor: preset.textColor,
    };
    const fontId = wasm.findOrCreateFontId?.(preset.fontFamily);
    if (typeof fontId === 'number' && fontId >= 0) payload.fontId = fontId;
    else payload.fontFamily = preset.fontFamily;
    eventBus.emit('format-char', payload as CharProperties);
  };

  const styleBtns = WORD_QUICK_STYLES.map((preset) => {
    const btn = doc.createElement('button');
    btn.type = 'button';
    btn.className = `hop-wr-style-chip is-${preset.id}`;
    btn.dataset.wordStyle = preset.id;
    btn.textContent = t(preset.labelKey);
    bindRibbonTap(btn, () => applyQuickStyle(preset));
    commandButtons.push(btn);
    return btn;
  });

  const homePanel = doc.createElement('div');
  homePanel.className = 'hop-wr-panel';
  homePanel.dataset.ribbonPanel = 'home';
  homePanel.append(
    makeGroup(doc, WORD_CLIPBOARD_COMMANDS.map((def) => makeCmdBtn(def))),
    makeGroup(doc, [
      fontSelect,
      sizeSelect,
      ...WORD_CHAR_STYLE_COMMANDS.map((def) => makeCmdBtn(def)),
      textColorInput,
      highlightInput,
    ]),
    makeGroup(doc, [
      ...WORD_ALIGN_COMMANDS.map((def) => makeCmdBtn(def)),
      ...WORD_PARA_LIST_COMMANDS.map((def) => makeCmdBtn(def)),
      lsSelect,
    ]),
    makeGroup(doc, styleBtns),
    makeGroup(doc, WORD_EDITING_COMMANDS.map((def) => makeCmdBtn(def, true))),
  );

  const insertPanel = doc.createElement('div');
  insertPanel.className = 'hop-wr-panel';
  insertPanel.dataset.ribbonPanel = 'insert';
  insertPanel.append(makeGroup(doc, WORD_INSERT_COMMANDS.map((def) => makeCmdBtn(def, true))));

  const updatePageDef = (mutate: (def: Record<string, unknown>) => Record<string, unknown>) => {
    const ih = options.getInputHandler?.();
    const sec = ih?.getCursorPosition?.().sectionIndex ?? 0;
    const applyOnBridge = (bridge: WordRibbonWasmLike) => {
      if (typeof bridge.getPageDef !== 'function' || typeof bridge.setPageDef !== 'function') return;
      const next = mutate({ ...bridge.getPageDef(sec) });
      bridge.setPageDef(sec, next);
    };
    if (ih && typeof ih.executeOperation === 'function') {
      ih.executeOperation({
        kind: 'snapshot',
        operationType: 'pageSetup',
        operation: (opWasm) => {
          applyOnBridge(opWasm as unknown as WordRibbonWasmLike);
          return ih.getCursorPosition?.() ?? { sectionIndex: sec, paragraphIndex: 0, charOffset: 0 };
        },
      });
      return;
    }
    applyOnBridge(wasm);
    eventBus.emit('document-changed');
    void options.getCanvasView?.()?.loadDocument?.();
  };

  const applyMarginPreset = (preset: WordMarginPreset) => {
    updatePageDef((def) => ({
      ...def,
      marginTop: preset.topBottomHu,
      marginBottom: preset.topBottomHu,
      marginLeft: preset.leftRightHu,
      marginRight: preset.leftRightHu,
    }));
  };

  const applyOrientation = (landscape: boolean) => {
    updatePageDef((def) => ({ ...def, landscape }));
  };

  const marginBtns = WORD_MARGIN_PRESETS.map((preset) => {
    const btn = doc.createElement('button');
    btn.type = 'button';
    btn.className = 'hop-wr-btn';
    btn.dataset.wordMargin = preset.id;
    btn.textContent = t(preset.labelKey);
    bindRibbonTap(btn, () => applyMarginPreset(preset));
    commandButtons.push(btn);
    return btn;
  });

  const portraitBtn = doc.createElement('button');
  portraitBtn.type = 'button';
  portraitBtn.className = 'hop-wr-btn';
  portraitBtn.dataset.wordOrientation = 'portrait';
  portraitBtn.textContent = t('hop.wordRibbon.portrait');
  bindRibbonTap(portraitBtn, () => applyOrientation(false));

  const landscapeBtn = doc.createElement('button');
  landscapeBtn.type = 'button';
  landscapeBtn.className = 'hop-wr-btn';
  landscapeBtn.dataset.wordOrientation = 'landscape';
  landscapeBtn.textContent = t('hop.wordRibbon.landscape');
  bindRibbonTap(landscapeBtn, () => applyOrientation(true));
  commandButtons.push(portraitBtn, landscapeBtn);

  const layoutPanel = doc.createElement('div');
  layoutPanel.className = 'hop-wr-panel';
  layoutPanel.dataset.ribbonPanel = 'layout';
  layoutPanel.append(
    makeGroup(doc, [...marginBtns, portraitBtn, landscapeBtn, makeCmdBtn({ cmd: 'file:page-setup', labelKey: 'command.file.pageSetup.label', iconText: '⚙' }, true)]),
    makeGroup(doc, WORD_ARRANGE_COMMANDS.map((def) => makeCmdBtn(def, true))),
  );

  const reviewPanel = doc.createElement('div');
  reviewPanel.className = 'hop-wr-panel';
  reviewPanel.dataset.ribbonPanel = 'review';
  reviewPanel.append(makeGroup(doc, WORD_REVIEW_COMMANDS.map((def) => makeCmdBtn(def, true))));

  const viewPanel = doc.createElement('div');
  viewPanel.className = 'hop-wr-panel';
  viewPanel.dataset.ribbonPanel = 'view';
  viewPanel.append(makeGroup(doc, WORD_VIEW_COMMANDS.map((def) => makeCmdBtn(def, true))));

  panels.set('home', homePanel);
  panels.set('insert', insertPanel);
  panels.set('layout', layoutPanel);
  panels.set('review', reviewPanel);
  panels.set('view', viewPanel);
  body.append(homePanel, insertPanel, layoutPanel, reviewPanel, viewPanel);
  root.append(tabStrip, body);
  setActiveTab('home');

  try {
    if (typeof HTMLSelectElement !== 'undefined') enhanceCustomSelects(root);
  } catch {
    // Fake DOM tests without HTMLSelectElement leave native selects intact.
  }

  const onCharChanged = (raw: unknown) => {
    const props = (raw ?? {}) as CharProperties;
    stateButtons.get('bold')?.classList.toggle('is-active', Boolean(props.bold));
    stateButtons.get('italic')?.classList.toggle('is-active', Boolean(props.italic));
    stateButtons.get('underline')?.classList.toggle('is-active', Boolean(props.underline));
    stateButtons.get('strikethrough')?.classList.toggle('is-active', Boolean(props.strikethrough));

    const fontName = props.fontFamilies?.[0] ?? props.fontFamily;
    if (fontName) {
      const exists = Array.from(fontSelect.options).some((opt) => opt.value === fontName);
      if (!exists) {
        const opt = doc.createElement('option');
        opt.value = fontName;
        opt.textContent = fontName;
        fontSelect.appendChild(opt);
      }
      fontSelect.value = fontName;
      syncCustomSelect(fontSelect);
    }
    if (typeof props.fontSize === 'number' && props.fontSize > 0) {
      const pt = Number((props.fontSize / 100).toFixed(1));
      const str = String(pt);
      const exists = Array.from(sizeSelect.options).some((opt) => opt.value === str);
      if (!exists) {
        const opt = doc.createElement('option');
        opt.value = str;
        opt.textContent = str;
        sizeSelect.appendChild(opt);
      }
      sizeSelect.value = str;
      syncCustomSelect(sizeSelect);
    }
    if (props.textColor) textColorInput.value = props.textColor;
    if (props.shadeColor) highlightInput.value = props.shadeColor;
  };

  const onParaChanged = (raw: unknown) => {
    const props = (raw ?? {}) as { alignment?: string; lineSpacing?: number };
    const align = String(props.alignment ?? 'left').toLowerCase();
    for (const key of ['left', 'center', 'right', 'justify'] as const) {
      stateButtons.get(key)?.classList.toggle('is-active', align === key);
    }
    if (typeof props.lineSpacing === 'number' && props.lineSpacing > 0) {
      const str = String(Math.round(props.lineSpacing));
      const exists = Array.from(lsSelect.options).some((opt) => opt.value === str);
      if (!exists) {
        const opt = doc.createElement('option');
        opt.value = str;
        opt.textContent = (props.lineSpacing / 100).toFixed(2).replace(/\.?0+$/, '');
        lsSelect.appendChild(opt);
      }
      lsSelect.value = str;
      syncCustomSelect(lsSelect);
    }
  };

  const unsubChar = eventBus.on('cursor-format-changed', onCharChanged) as unknown as (() => void) | undefined;
  const unsubPara = eventBus.on('cursor-para-changed', onParaChanged) as unknown as (() => void) | undefined;

  const setEnabled = (nextEnabled: boolean) => {
    enabled = nextEnabled;
    root.setAttribute('aria-disabled', String(!nextEnabled));
    root.classList.toggle('is-disabled', !nextEnabled);
    for (const btn of commandButtons) btn.disabled = !nextEnabled;
    for (const sel of [fontSelect, sizeSelect, lsSelect]) {
      sel.disabled = !nextEnabled;
      syncCustomSelect(sel);
    }
    textColorInput.disabled = !nextEnabled;
    highlightInput.disabled = !nextEnabled;
  };
  setEnabled(false);

  return {
    element: root,
    setEnabled,
    setActiveTab,
    getActiveTab: () => activeTab,
    syncFonts,
    destroy() {
      void enabled;
      if (typeof unsubChar === 'function') unsubChar();
      if (typeof unsubPara === 'function') unsubPara();
      root.remove();
    },
  };
}
