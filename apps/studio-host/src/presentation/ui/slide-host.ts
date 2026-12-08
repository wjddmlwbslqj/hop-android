import { openOrShareFileOnAndroid } from '../../core/android-bridge';
import { detectDesktopPlatform } from '../../core/platform';
import { getLocale, t } from '../../hop-i18n';
import { showToast } from '@/upstream/ui';
import { isLegacyPptOleBytes, presentationExtFromName } from '../io/presentation-files';
import { readLegacyPptBytes } from '../io/ppt-legacy-read';
import { readPptxBytes } from '../io/pptx-read';
import { writePptxBytes } from '../io/pptx-write';
import { createSampleDeck, type SampleDeckId } from '../model/sample-decks';
import {
  alignElementToSlide,
  applyThemeToDeck,
  createChartElement,
  createImageElement,
  createShapeElement,
  createSlideFromLayout,
  createTableElement,
  createTextElement,
  DeckHistory,
  deleteSlide,
  duplicateElement,
  duplicateSlide,
  moveSlide,
  type PresentationDeck,
  reorderElementZ,
  setDeckAspect,
  type SlideElement,
} from '../model/slide-model';
import { getSlideTheme } from '../model/themes';
import { createSlideCanvas, renderStaticSlideDom } from './slide-canvas';
import { createSlideInspector } from './slide-inspector';
import { openSlidePresenter } from './slide-presenter';
import { createSlideRibbon } from './slide-ribbon';
import { renderSlideToPngBytes } from './slide-shapes-svg';

export interface PresentationHostOptions {
  studioRoot?: HTMLElement | null;
  getActiveSheetTable?: () => { headers: string[]; rows: string[][] } | null;
  onInsertSlideIntoDocument: (opts: { title: string; dataUrl: string; bytes: Uint8Array; widthPt: number; heightPt: number }) => Promise<void> | void;
  onExitToDocuments: () => void;
  onOpenFilePicker: () => void;
  onStatusMessage?: (message: string) => void;
}

export interface PresentationHostController {
  element: HTMLElement;
  isVisible(): boolean;
  show(): void;
  hide(): void;
  openBlank(): void;
  openSample(id: SampleDeckId): void;
  openFileBytes(bytes: Uint8Array, fileName: string): Promise<void>;
  getDeck(): PresentationDeck;
  exportPptxBytes(): Promise<Uint8Array>;
  destroy(): void;
}

function downloadBlob(bytes: Uint8Array, fileName: string, mime: string): void {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  const blob = new Blob([copy], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  a.click();
  window.setTimeout(() => URL.revokeObjectURL(url), 4000);
}

export function mountPresentationHost(options: PresentationHostOptions): PresentationHostController {
  const lang = (): 'ko' | 'en' => (getLocale() === 'en' ? 'en' : 'ko');
  let deck: PresentationDeck = createSampleDeck('pitch', lang());
  const history = new DeckHistory(60);
  let visible = false;
  let selectedId: string | null = null;
  let sorterOpen = false;
  let gridOn = false;
  let inspectorOpen = window.innerWidth >= 960;
  let zoomScale = 1;
  let clipboardEl: SlideElement | null = null;
  let presenterClose: (() => void) | null = null;

  const root = document.createElement('section');
  root.id = 'hop-slide-workspace';
  root.className = 'hop-sl-workspace';
  root.hidden = true;
  root.setAttribute('aria-label', t('hop.slides.title'));

  const slide = () => deck.slides[deck.activeSlideIndex] ?? deck.slides[0];
  const theme = () => getSlideTheme(deck.themeId);
  const selectedEl = () => slide().elements.find((e) => e.id === selectedId) ?? null;

  const beforeMutate = () => history.push(deck);

  const mainRow = document.createElement('div');
  mainRow.className = 'hop-sl-main';

  // Filmstrip left
  const filmstrip = document.createElement('aside');
  filmstrip.id = 'hop-sl-filmstrip';
  filmstrip.className = 'hop-sl-filmstrip';
  const filmList = document.createElement('div');
  filmList.className = 'hop-sl-film-list';
  const addSlideBtn = document.createElement('button');
  addSlideBtn.type = 'button';
  addSlideBtn.className = 'hop-sl-film-add';
  addSlideBtn.textContent = `+ ${t('hop.slides.newSlide')}`;
  addSlideBtn.addEventListener('click', () => {
    beforeMutate();
    const s = createSlideFromLayout('title-content', theme(), lang(), deck.slideWidthPt, deck.slideHeightPt);
    deck.slides.splice(deck.activeSlideIndex + 1, 0, s);
    deck.activeSlideIndex += 1;
    selectedId = null;
    syncAll();
  });
  filmstrip.append(addSlideBtn, filmList);

  // Center canvas + sorter + speaker notes
  const centerCol = document.createElement('div');
  centerCol.className = 'hop-sl-center';
  const sorterPane = document.createElement('div');
  sorterPane.id = 'hop-sl-sorter-grid';
  sorterPane.className = 'hop-sl-sorter-grid';
  sorterPane.hidden = true;

  const canvasCtrl = createSlideCanvas({
    onSelect: (id) => { selectedId = id; syncChrome(); },
    onBeforeMutate: beforeMutate,
    onMutated: () => syncAll(),
  });

  const notesWrap = document.createElement('div');
  notesWrap.className = 'hop-sl-notes-bar';
  const notesLabel = document.createElement('span');
  notesLabel.className = 'hop-sl-notes-lbl';
  notesLabel.textContent = `📝 ${t('hop.deck.speakerNotes')}`;
  const notesInput = document.createElement('textarea');
  notesInput.id = 'hop-sl-notes-input';
  notesInput.className = 'hop-sl-notes-input';
  notesInput.rows = 2;
  notesInput.placeholder = t('hop.deck.speakerNotesPlaceholder');
  notesInput.addEventListener('input', () => { slide().notes = notesInput.value; });
  notesWrap.append(notesLabel, notesInput);
  centerCol.append(canvasCtrl.element, sorterPane, notesWrap);

  const inspectorCtrl = createSlideInspector({
    onSelectElement: (id) => { selectedId = id; syncAll(); },
    onBeforeMutate: beforeMutate,
    onMutated: () => syncAll(),
    onEditElement: (id) => canvasCtrl.startInlineEdit(id),
    onDuplicateElement: (id) => {
      beforeMutate();
      const copy = duplicateElement(slide(), id);
      if (copy) selectedId = copy.id;
      syncAll();
    },
    onDeleteElement: (id) => {
      beforeMutate();
      slide().elements = slide().elements.filter((e) => e.id !== id);
      if (selectedId === id) selectedId = null;
      syncAll();
    },
    onArrangeZ: (id, dir) => { beforeMutate(); reorderElementZ(slide(), id, dir); syncAll(); },
    onAlignSlide: (id, align) => { beforeMutate(); alignElementToSlide(deck, slide(), id, align); syncAll(); },
    onModifyTable: (id, op) => {
      const tbl = slide().elements.find((e) => e.id === id);
      if (!tbl || tbl.kind !== 'table') return;
      beforeMutate();
      const th = theme();
      if (op === 'addRow') {
        const cols = tbl.rows[0]?.cells.length ?? 2;
        tbl.rows.push({ height: 42, cells: Array.from({ length: cols }, () => ({ text: '', fill: th.surface, color: th.bodyColor, align: 'center' })) });
      } else if (op === 'delRow' && tbl.rows.length > 1) {
        tbl.rows.pop();
      } else if (op === 'addCol') {
        tbl.rows.forEach((r, idx) => r.cells.push({ text: idx === 0 ? '열' : '', fill: idx === 0 ? th.tableHeaderBg : th.surface, color: idx === 0 ? th.tableHeaderText : th.bodyColor, bold: idx === 0, align: 'center' }));
        tbl.colWidths.push(100);
        tbl.w += 100;
      } else if (op === 'delCol' && (tbl.rows[0]?.cells.length ?? 0) > 1) {
        tbl.rows.forEach((r) => r.cells.pop());
        const removed = tbl.colWidths.pop() ?? 80;
        tbl.w = Math.max(80, tbl.w - removed);
      }
      tbl.h = Math.max(60, tbl.rows.reduce((sum, r) => sum + (r.height ?? 42), 0));
      syncAll();
    },
  });

  // Status bar
  const statusBar = document.createElement('div');
  statusBar.className = 'hop-sl-statusbar';
  const statusLeft = document.createElement('span');
  statusLeft.id = 'hop-sl-status-info';
  const statusRight = document.createElement('div');
  statusRight.className = 'hop-sl-status-right';
  const zoomOutB = document.createElement('button');
  zoomOutB.type = 'button';
  zoomOutB.className = 'hop-sl-btn';
  zoomOutB.textContent = '−';
  zoomOutB.addEventListener('click', () => { zoomScale = Math.max(0.5, zoomScale - 0.1); syncAll(); });
  const zoomLbl = document.createElement('span');
  const zoomInB = document.createElement('button');
  zoomInB.type = 'button';
  zoomInB.className = 'hop-sl-btn';
  zoomInB.textContent = '+';
  zoomInB.addEventListener('click', () => { zoomScale = Math.min(2, zoomScale + 0.1); syncAll(); });
  statusRight.append(zoomOutB, zoomLbl, zoomInB);
  statusBar.append(statusLeft, statusRight);

  const launchPresenter = (fromCurrent: boolean) => {
    presenterClose = openSlidePresenter({
      deck,
      startIndex: fromCurrent ? deck.activeSlideIndex : 0,
      onSlideChange: (idx) => { deck.activeSlideIndex = idx; syncAll(); },
      onExit: () => { presenterClose = null; },
    });
  };

  const exportPptx = async () => {
    const bytes = await writePptxBytes(deck);
    const base = deck.title.replace(/\.(pptx|ppt)$/i, '') || 'presentation';
    const name = `${base}.pptx`;
    const mime = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
    if (detectDesktopPlatform() === 'android' && openOrShareFileOnAndroid(bytes, name, mime, 'share')) {
      showToast({ message: t('hop.status.saved') });
      return;
    }
    downloadBlob(bytes, name, mime);
    showToast({ message: t('hop.status.saved') });
  };

  const exportPng = async () => {
    const rendered = await renderSlideToPngBytes(deck, slide(), 2);
    const name = `slide-${deck.activeSlideIndex + 1}.png`;
    if (detectDesktopPlatform() === 'android' && openOrShareFileOnAndroid(rendered.bytes, name, 'image/png', 'share')) {
      showToast({ message: t('hop.status.saved') });
      return;
    }
    downloadBlob(rendered.bytes, name, 'image/png');
    showToast({ message: t('hop.status.saved') });
  };

  const addElementAndSelect = (el: SlideElement) => {
    beforeMutate();
    const s = slide();
    el.zIndex = s.elements.length ? Math.max(...s.elements.map((item) => item.zIndex)) + 1 : 1;
    s.elements.push(el);
    selectedId = el.id;
    syncAll();
  };

  const ribbon = createSlideRibbon({
    onUndo: () => { const prev = history.undo(deck); if (prev) { deck = prev; selectedId = null; syncAll(); } },
    onRedo: () => { const next = history.redo(deck); if (next) { deck = next; selectedId = null; syncAll(); } },
    onNewSlide: (layout) => {
      beforeMutate();
      deck.slides.splice(deck.activeSlideIndex + 1, 0, createSlideFromLayout(layout, theme(), lang(), deck.slideWidthPt, deck.slideHeightPt));
      deck.activeSlideIndex += 1;
      selectedId = null;
      syncAll();
    },
    onDuplicateSlide: () => { beforeMutate(); duplicateSlide(deck, deck.activeSlideIndex); selectedId = null; syncAll(); },
    onDeleteSlide: () => { beforeMutate(); deleteSlide(deck, deck.activeSlideIndex); selectedId = null; syncAll(); },
    onInsertTextBox: () => addElementAndSelect(createTextElement({ text: lang() === 'ko' ? '새 텍스트 상자' : 'New text box', color: theme().titleColor })),
    onInsertShape: (preset) => addElementAndSelect(createShapeElement(preset, theme())),
    onInsertImageFile: (file) => {
      const reader = new FileReader();
      reader.onload = () => {
        if (typeof reader.result !== 'string') return;
        addElementAndSelect(createImageElement(reader.result, file.type || 'image/png', { alt: file.name }));
      };
      reader.readAsDataURL(file);
    },
    onInsertTable: (r, c) => {
      const rows = Array.from({ length: r }, (_rv, ri) => Array.from({ length: c }, (_cv, ci) => (ri === 0 ? `${t('hop.slides.colHeader')} ${ci + 1}` : '-')));
      addElementAndSelect(createTableElement(rows, theme()));
    },
    onInsertChart: (ct) => addElementAndSelect(createChartElement(ct, theme(), lang())),
    onImportSheetTable: () => {
      const data = options.getActiveSheetTable?.();
      const rows = data && data.headers.length > 0 ? [data.headers, ...data.rows.slice(0, 12)] : [['항목', '값'], ['A', '100'], ['B', '200']];
      addElementAndSelect(createTableElement(rows, theme(), { name: t('hop.slides.sheetTableName') }));
      showToast({ message: t('hop.slides.sheetTableImported') });
    },
    onInsertSlideToDoc: async () => {
      const rendered = await renderSlideToPngBytes(deck, slide(), 2);
      await options.onInsertSlideIntoDocument({
        title: `${deck.title} (${deck.activeSlideIndex + 1})`,
        dataUrl: rendered.dataUrl,
        bytes: rendered.bytes,
        widthPt: deck.slideWidthPt,
        heightPt: deck.slideHeightPt,
      });
    },
    onToggleTextFormat: (prop) => {
      const el = selectedEl();
      if (!el || (el.kind !== 'text' && el.kind !== 'shape')) return;
      beforeMutate();
      const first = el.paragraphs[0]?.runs[0];
      const next = !first?.[prop];
      el.paragraphs.forEach((p) => p.runs.forEach((r) => { r[prop] = next; }));
      syncAll();
    },
    onChangeFontSize: (delta) => {
      const el = selectedEl();
      if (!el || (el.kind !== 'text' && el.kind !== 'shape')) return;
      beforeMutate();
      el.paragraphs.forEach((p) => p.runs.forEach((r) => { r.fontSize = Math.max(8, Math.min(96, (r.fontSize ?? 18) + delta)); }));
      syncAll();
    },
    onSetAlign: (align) => {
      const el = selectedEl();
      if (!el || (el.kind !== 'text' && el.kind !== 'shape')) return;
      beforeMutate();
      el.paragraphs.forEach((p) => { p.align = align; });
      syncAll();
    },
    onToggleBullet: (kind) => {
      const el = selectedEl();
      if (!el || el.kind !== 'text') return;
      beforeMutate();
      const cur = el.paragraphs[0]?.bullet;
      const next = cur === kind ? 'none' : kind;
      el.paragraphs.forEach((p) => { p.bullet = next; });
      syncAll();
    },
    onSetFillColor: (color) => {
      const el = selectedEl();
      if (!el) return;
      beforeMutate();
      if (el.kind === 'shape' || el.kind === 'text') el.fill = color;
      syncAll();
    },
    onSetTextColor: (color) => {
      const el = selectedEl();
      if (!el || (el.kind !== 'text' && el.kind !== 'shape')) return;
      beforeMutate();
      el.paragraphs.forEach((p) => p.runs.forEach((r) => { r.color = color; }));
      syncAll();
    },
    onApplyTheme: (themeId) => { beforeMutate(); applyThemeToDeck(deck, themeId); syncAll(); },
    onSetAspectRatio: (aspect) => { beforeMutate(); setDeckAspect(deck, aspect); syncAll(); },
    onSetSlideBg: (color) => { beforeMutate(); slide().bg = color; delete slide().bgGradient; syncAll(); },
    onSetTransition: (tr) => { beforeMutate(); slide().transition = tr; syncAll(); },
    onApplyTransitionAll: () => {
      beforeMutate();
      const curT = slide().transition;
      deck.slides.forEach((s) => { s.transition = curT; });
      syncAll();
      showToast({ message: t('hop.slides.appliedAll') });
    },
    onSetAnimation: (eff) => {
      const el = selectedEl();
      if (!el) return;
      beforeMutate();
      el.animation = eff;
      syncAll();
    },
    onPresent: launchPresenter,
    onToggleSorter: () => { sorterOpen = !sorterOpen; syncAll(); },
    onToggleGrid: () => { gridOn = !gridOn; syncAll(); },
    onToggleInspector: () => { inspectorOpen = !inspectorOpen; syncAll(); },
    onArrangeZ: (act) => { if (!selectedId) return; beforeMutate(); reorderElementZ(slide(), selectedId, act); syncAll(); },
    onAlignSlide: (align) => { if (!selectedId) return; beforeMutate(); alignElementToSlide(deck, slide(), selectedId, align); syncAll(); },
    onLoadSample: (id) => {
      deck = createSampleDeck(id, lang());
      history.clear();
      selectedId = null;
      syncAll();
    },
    onOpenFile: options.onOpenFilePicker,
    onExportPptx: () => { void exportPptx(); },
    onExportPng: () => { void exportPng(); },
    onExitToDocs: options.onExitToDocuments,
  });

  mainRow.append(filmstrip, centerCol, inspectorCtrl.element);
  root.append(ribbon.element, mainRow, statusBar);
  (options.studioRoot ?? document.getElementById('studio-root'))?.appendChild(root);

  const renderThumbs = (target: HTMLElement, isSorter: boolean) => {
    target.innerHTML = '';
    const thumbScale = (isSorter ? 210 : 128) / deck.slideWidthPt;
    deck.slides.forEach((s, idx) => {
      const card = document.createElement('div');
      card.className = `hop-sl-thumb-card${idx === deck.activeSlideIndex ? ' is-active' : ''}`;
      card.dataset.slideIndex = String(idx);
      const box = document.createElement('div');
      box.className = 'hop-sl-thumb-box';
      box.style.width = `${Math.round(deck.slideWidthPt * thumbScale)}px`;
      box.style.height = `${Math.round(deck.slideHeightPt * thumbScale)}px`;
      const mini = document.createElement('div');
      mini.className = 'hop-sl-stage hop-sl-thumb-stage';
      renderStaticSlideDom(mini, deck, s, `th-${isSorter ? 's' : 'f'}-${idx}`);
      mini.style.transform = `scale(${thumbScale})`;
      box.appendChild(mini);

      const meta = document.createElement('div');
      meta.className = 'hop-sl-thumb-meta';
      const num = document.createElement('span');
      num.textContent = `${idx + 1}. ${s.title}`;
      meta.appendChild(num);

      if (isSorter) {
        const mvL = document.createElement('button');
        mvL.type = 'button'; mvL.className = 'hop-sl-mini-btn'; mvL.textContent = '◀';
        mvL.addEventListener('click', (e) => { e.stopPropagation(); beforeMutate(); moveSlide(deck, idx, idx - 1); syncAll(); });
        const mvR = document.createElement('button');
        mvR.type = 'button'; mvR.className = 'hop-sl-mini-btn'; mvR.textContent = '▶';
        mvR.addEventListener('click', (e) => { e.stopPropagation(); beforeMutate(); moveSlide(deck, idx, idx + 1); syncAll(); });
        meta.append(mvL, mvR);
      }
      card.append(box, meta);
      card.addEventListener('click', () => {
        deck.activeSlideIndex = idx;
        selectedId = null;
        if (isSorter) sorterOpen = false;
        syncAll();
      });
      target.appendChild(card);
    });
  };

  const syncChrome = () => {
    const s = slide();
    const el = selectedEl();
    inspectorCtrl.element.hidden = !inspectorOpen;
    inspectorCtrl.render(deck, s, selectedId);
    ribbon.syncSelection({
      hasSelection: Boolean(el),
      transition: s.transition,
      themeId: deck.themeId,
      aspect: deck.aspectRatio,
      sorterOpen,
      gridOn,
      inspectorOpen,
      fill: el && (el.kind === 'shape' || el.kind === 'text') ? el.fill : undefined,
      textColor: el && (el.kind === 'shape' || el.kind === 'text') ? el.paragraphs[0]?.runs[0]?.color : undefined,
    });
    notesInput.value = s.notes;
    statusLeft.textContent = `${deck.title} · ${t('hop.slides.slideNum', { cur: String(deck.activeSlideIndex + 1), total: String(deck.slides.length) })} · ${deck.aspectRatio}`;
    zoomLbl.textContent = `${Math.round(zoomScale * 100)}%`;
  };

  const syncAll = () => {
    const s = slide();
    renderThumbs(filmList, false);
    sorterPane.hidden = !sorterOpen;
    canvasCtrl.element.hidden = sorterOpen;
    if (sorterOpen) renderThumbs(sorterPane, true);
    else canvasCtrl.render(deck, s, selectedId, gridOn, zoomScale);
    syncChrome();
    options.onStatusMessage?.(`${deck.title} (${deck.slides.length})`);
  };

  const onKeyDown = (e: KeyboardEvent) => {
    if (!visible || presenterClose) return;
    const tEl = e.target as HTMLElement | null;
    if (tEl && (tEl.tagName === 'INPUT' || tEl.tagName === 'TEXTAREA' || tEl.tagName === 'SELECT')) return;
    const mod = e.ctrlKey || e.metaKey;
    if (e.key === 'F5') { e.preventDefault(); launchPresenter(e.shiftKey); }
    else if (mod && e.key.toLowerCase() === 'z') { e.preventDefault(); const prev = history.undo(deck); if (prev) { deck = prev; selectedId = null; syncAll(); } }
    else if (mod && e.key.toLowerCase() === 'y') { e.preventDefault(); const next = history.redo(deck); if (next) { deck = next; selectedId = null; syncAll(); } }
    else if (mod && e.key.toLowerCase() === 'c' && selectedEl()) { clipboardEl = JSON.parse(JSON.stringify(selectedEl())) as SlideElement; }
    else if (mod && e.key.toLowerCase() === 'v' && clipboardEl) {
      e.preventDefault();
      const pasted = JSON.parse(JSON.stringify(clipboardEl)) as SlideElement;
      pasted.id = `${pasted.kind}-${Date.now().toString(36)}`;
      pasted.x += 24;
      pasted.y += 24;
      addElementAndSelect(pasted);
    } else if ((e.key === 'Delete' || e.key === 'Backspace') && selectedId) {
      e.preventDefault();
      beforeMutate();
      slide().elements = slide().elements.filter((item) => item.id !== selectedId);
      selectedId = null;
      syncAll();
    }
  };
  window.addEventListener('keydown', onKeyDown);
  window.addEventListener('resize', () => { if (visible) syncAll(); });

  return {
    element: root,
    isVisible: () => visible,
    show() {
      visible = true;
      root.hidden = false;
      const sr = options.studioRoot ?? document.getElementById('studio-root');
      if (sr) sr.dataset.appMode = 'presentation';
      syncAll();
    },
    hide() {
      visible = false;
      root.hidden = true;
      presenterClose?.();
      const sr = options.studioRoot ?? document.getElementById('studio-root');
      if (sr && sr.dataset.appMode === 'presentation') sr.dataset.appMode = 'document';
    },
    openBlank() { deck = createSampleDeck('blank', lang()); history.clear(); selectedId = null; this.show(); },
    openSample(id) { deck = createSampleDeck(id, lang()); history.clear(); selectedId = null; this.show(); },
    async openFileBytes(bytes, fileName) {
      const ext = presentationExtFromName(fileName);
      deck = ext === 'ppt' || isLegacyPptOleBytes(bytes)
        ? readLegacyPptBytes(bytes, fileName)
        : await readPptxBytes(bytes, fileName);
      history.clear();
      selectedId = null;
      this.show();
      showToast({ message: t('hop.slides.openedFile', { name: fileName }) });
    },
    getDeck: () => deck,
    exportPptxBytes: () => writePptxBytes(deck),
    destroy() {
      window.removeEventListener('keydown', onKeyDown);
      presenterClose?.();
      canvasCtrl.destroy();
      inspectorCtrl.destroy();
      ribbon.destroy();
      root.remove();
    },
  };
}
