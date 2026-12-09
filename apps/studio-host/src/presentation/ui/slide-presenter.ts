import { t } from '../../hop-i18n';
import type { PresentationDeck } from '../model/slide-model';
import { renderStaticSlideDom } from './slide-canvas';

export interface PresenterOptions {
  deck: PresentationDeck;
  startIndex: number;
  onSlideChange?: (idx: number) => void;
  onExit?: () => void;
}

export function openSlidePresenter(opts: PresenterOptions): () => void {
  document.getElementById('hop-slide-presenter')?.remove();

  const overlay = document.createElement('div');
  overlay.id = 'hop-slide-presenter';
  overlay.className = 'hop-sl-presenter';
  overlay.setAttribute('role', 'dialog');
  overlay.setAttribute('aria-modal', 'true');
  overlay.tabIndex = -1;

  let curIdx = Math.max(0, Math.min(opts.startIndex, opts.deck.slides.length - 1));
  let animStep = 0;
  let blackOut = false;
  let notesOpen = false;
  let gridOpen = false;
  let tool: 'none' | 'laser' | 'pen' | 'highlighter' = 'none';
  let seconds = 0;
  let timerPaused = false;

  const viewport = document.createElement('div');
  viewport.className = 'hop-sl-pres-viewport';

  const stageWrap = document.createElement('div');
  stageWrap.className = 'hop-sl-pres-stage-wrap';
  const stage = document.createElement('div');
  stage.className = 'hop-sl-stage hop-sl-pres-stage';

  const inkCanvas = document.createElement('canvas');
  inkCanvas.className = 'hop-sl-pres-ink';
  const laserDot = document.createElement('div');
  laserDot.className = 'hop-sl-pres-laser';
  laserDot.hidden = true;
  const blackCover = document.createElement('div');
  blackCover.className = 'hop-sl-pres-black';
  blackCover.hidden = true;

  stageWrap.append(stage, inkCanvas, laserDot);
  viewport.append(stageWrap, blackCover);

  // Speaker Notes + Next slide sidebar
  const sideNotes = document.createElement('aside');
  sideNotes.className = 'hop-sl-pres-notes';
  sideNotes.hidden = true;
  const nextLabel = document.createElement('div');
  nextLabel.className = 'hop-sl-pres-notes-hdr';
  nextLabel.textContent = t('hop.slides.nextSlidePreview');
  const nextPreview = document.createElement('div');
  nextPreview.className = 'hop-sl-pres-next-box';
  const nextStage = document.createElement('div');
  nextStage.className = 'hop-sl-stage hop-sl-thumb-stage';
  nextPreview.appendChild(nextStage);
  const notesTitle = document.createElement('div');
  notesTitle.className = 'hop-sl-pres-notes-hdr';
  notesTitle.textContent = t('hop.deck.speakerNotes');
  const notesBody = document.createElement('div');
  notesBody.className = 'hop-sl-pres-notes-body';
  sideNotes.append(nextLabel, nextPreview, notesTitle, notesBody);

  // All-slides grid drawer
  const gridDrawer = document.createElement('div');
  gridDrawer.className = 'hop-sl-pres-grid';
  gridDrawer.hidden = true;

  // Bottom HUD bar
  const hud = document.createElement('div');
  hud.className = 'hop-sl-pres-hud';
  const counterEl = document.createElement('span');
  counterEl.className = 'hop-sl-pres-counter';
  const timerEl = document.createElement('button');
  timerEl.type = 'button';
  timerEl.className = 'hop-sl-pres-hud-btn';
  timerEl.addEventListener('click', () => { timerPaused = !timerPaused; });

  const mkHudBtn = (label: string, action: string, fn: () => void) => {
    const b = document.createElement('button');
    b.type = 'button';
    b.className = 'hop-sl-pres-hud-btn';
    b.dataset.presAction = action;
    b.textContent = label;
    b.addEventListener('click', fn);
    return b;
  };

  const renderSlide = (animateTrans = false) => {
    const slide = opts.deck.slides[curIdx];
    const animItems = slide.elements.filter((el) => el.animation !== 'none');
    const hidden = new Set(animItems.slice(animStep).map((el) => el.id));
    renderStaticSlideDom(stage, opts.deck, slide, `pres-${curIdx}`, { hiddenAnimIndices: hidden });

    const fitW = (viewport.clientWidth - (notesOpen ? 290 : 32)) / opts.deck.slideWidthPt;
    const fitH = (viewport.clientHeight - 76) / opts.deck.slideHeightPt;
    const sc = Math.max(0.25, Math.min(fitW, fitH));
    stageWrap.style.width = `${Math.round(opts.deck.slideWidthPt * sc)}px`;
    stageWrap.style.height = `${Math.round(opts.deck.slideHeightPt * sc)}px`;
    stage.style.transform = `scale(${sc})`;
    inkCanvas.width = Math.max(1, Math.round(opts.deck.slideWidthPt * sc));
    inkCanvas.height = Math.max(1, Math.round(opts.deck.slideHeightPt * sc));

    stageWrap.dataset.transition = animateTrans ? slide.transition : 'none';
    if (animateTrans && slide.transition !== 'none') {
      stageWrap.classList.remove('is-trans-anim');
      void stageWrap.offsetWidth;
      stageWrap.classList.add('is-trans-anim');
    }

    counterEl.textContent = `${curIdx + 1} / ${opts.deck.slides.length}`;
    notesBody.textContent = slide.notes.trim() || t('hop.deck.speakerNotesPlaceholder');

    const nextSld = opts.deck.slides[curIdx + 1];
    nextStage.innerHTML = '';
    if (nextSld) {
      renderStaticSlideDom(nextStage, opts.deck, nextSld, `next-${curIdx}`);
      const thumbScale = 230 / opts.deck.slideWidthPt;
      nextStage.style.transform = `scale(${thumbScale})`;
      nextPreview.style.height = `${Math.round(opts.deck.slideHeightPt * thumbScale)}px`;
    } else {
      nextStage.textContent = t('hop.slides.endOfDeck');
    }

    opts.onSlideChange?.(curIdx);
  };

  const stepNext = () => {
    const slide = opts.deck.slides[curIdx];
    const animTotal = slide.elements.filter((el) => el.animation !== 'none').length;
    if (animStep < animTotal) {
      animStep += 1;
      renderSlide(false);
      return;
    }
    if (curIdx < opts.deck.slides.length - 1) {
      curIdx += 1;
      animStep = 0;
      renderSlide(true);
    }
  };

  const stepPrev = () => {
    if (animStep > 0) {
      animStep -= 1;
      renderSlide(false);
      return;
    }
    if (curIdx > 0) {
      curIdx -= 1;
      animStep = 0;
      renderSlide(true);
    }
  };

  const toggleGrid = () => {
    gridOpen = !gridOpen;
    gridDrawer.hidden = !gridOpen;
    if (!gridOpen) return;
    gridDrawer.innerHTML = '';
    opts.deck.slides.forEach((s, idx) => {
      const card = document.createElement('button');
      card.type = 'button';
      card.className = `hop-sl-pres-grid-card${idx === curIdx ? ' is-active' : ''}`;
      const mini = document.createElement('div');
      mini.className = 'hop-sl-stage hop-sl-thumb-stage';
      renderStaticSlideDom(mini, opts.deck, s, `grid-${idx}`);
      const sc = 180 / opts.deck.slideWidthPt;
      mini.style.transform = `scale(${sc})`;
      const cap = document.createElement('div');
      cap.textContent = `${idx + 1}. ${s.title}`;
      card.append(mini, cap);
      card.addEventListener('click', () => {
        curIdx = idx;
        animStep = 0;
        gridOpen = false;
        gridDrawer.hidden = true;
        renderSlide(true);
      });
      gridDrawer.appendChild(card);
    });
  };

  const clearInk = () => {
    inkCanvas.getContext('2d')?.clearRect(0, 0, inkCanvas.width, inkCanvas.height);
  };

  const setTool = (next: typeof tool) => {
    tool = tool === next ? 'none' : next;
    laserDot.hidden = tool !== 'laser';
    hud.querySelectorAll<HTMLButtonElement>('[data-pres-action]').forEach((b) => {
      const act = b.dataset.presAction;
      b.classList.toggle('is-active', act === tool);
    });
  };

  // Drawing + swipe
  let drawing = false;
  let swipeStartX: number | null = null;
  stageWrap.addEventListener('pointerdown', (e) => {
    if (tool === 'pen' || tool === 'highlighter') {
      drawing = true;
      const ctx = inkCanvas.getContext('2d');
      if (!ctx) return;
      const rect = inkCanvas.getBoundingClientRect();
      ctx.beginPath();
      ctx.moveTo(e.clientX - rect.left, e.clientY - rect.top);
      ctx.strokeStyle = tool === 'highlighter' ? 'rgba(250, 204, 21, 0.45)' : '#EF4444';
      ctx.lineWidth = tool === 'highlighter' ? 14 : 3;
      ctx.lineCap = 'round';
      return;
    }
    swipeStartX = e.clientX;
  });
  stageWrap.addEventListener('pointermove', (e) => {
    const rect = inkCanvas.getBoundingClientRect();
    if (tool === 'laser') {
      laserDot.style.left = `${e.clientX - rect.left}px`;
      laserDot.style.top = `${e.clientY - rect.top}px`;
      laserDot.hidden = false;
    }
    if (drawing) {
      const ctx = inkCanvas.getContext('2d');
      if (!ctx) return;
      ctx.lineTo(e.clientX - rect.left, e.clientY - rect.top);
      ctx.stroke();
    }
  });
  stageWrap.addEventListener('pointerup', (e) => {
    drawing = false;
    if (swipeStartX !== null && tool === 'none') {
      const diff = e.clientX - swipeStartX;
      swipeStartX = null;
      if (diff < -50) stepNext();
      else if (diff > 50) stepPrev();
    }
  });

  hud.append(
    mkHudBtn('◀', 'prev', stepPrev),
    counterEl,
    mkHudBtn('▶', 'next', stepNext),
    mkHudBtn('🔴', 'laser', () => setTool('laser')),
    mkHudBtn('✏️', 'pen', () => setTool('pen')),
    mkHudBtn('🖍️', 'highlighter', () => setTool('highlighter')),
    mkHudBtn('🧹', 'clear', clearInk),
    mkHudBtn('⬛', 'black', () => { blackOut = !blackOut; blackCover.hidden = !blackOut; }),
    mkHudBtn('📝', 'notes', () => { notesOpen = !notesOpen; sideNotes.hidden = !notesOpen; renderSlide(false); }),
    mkHudBtn('⊞', 'grid', toggleGrid),
    timerEl,
    mkHudBtn(t('hop.deck.exitShow'), 'exit', () => close()),
  );

  const timerId = window.setInterval(() => {
    if (!timerPaused) seconds += 1;
    const mm = String(Math.floor(seconds / 60)).padStart(2, '0');
    const ss = String(seconds % 60).padStart(2, '0');
    timerEl.textContent = `⏱ ${mm}:${ss}`;
  }, 1000);
  timerEl.textContent = '⏱ 00:00';

  const onKeyDown = (e: KeyboardEvent) => {
    if (e.key === 'Escape') { e.preventDefault(); close(); return; }
    if (['ArrowRight', ' ', 'PageDown', 'Enter'].includes(e.key)) { e.preventDefault(); stepNext(); }
    else if (['ArrowLeft', 'PageUp', 'Backspace'].includes(e.key)) { e.preventDefault(); stepPrev(); }
    else if (e.key === 'Home') { curIdx = 0; animStep = 0; renderSlide(true); }
    else if (e.key === 'End') { curIdx = opts.deck.slides.length - 1; animStep = 0; renderSlide(true); }
    else if (e.key.toLowerCase() === 'l') setTool('laser');
    else if (e.key.toLowerCase() === 'p') setTool('pen');
    else if (e.key.toLowerCase() === 'h') setTool('highlighter');
    else if (e.key.toLowerCase() === 'e') clearInk();
    else if (e.key.toLowerCase() === 'b') { blackOut = !blackOut; blackCover.hidden = !blackOut; }
    else if (e.key.toLowerCase() === 'n') { notesOpen = !notesOpen; sideNotes.hidden = !notesOpen; renderSlide(false); }
    else if (e.key.toLowerCase() === 'g') toggleGrid();
  };

  const mainArea = document.createElement('div');
  mainArea.className = 'hop-sl-pres-body';
  mainArea.append(viewport, sideNotes);
  overlay.append(mainArea, gridDrawer, hud);
  document.body.appendChild(overlay);
  window.addEventListener('keydown', onKeyDown, true);
  const onResize = () => renderSlide(false);
  window.addEventListener('resize', onResize);

  const close = () => {
    window.clearInterval(timerId);
    window.removeEventListener('keydown', onKeyDown, true);
    window.removeEventListener('resize', onResize);
    if (document.fullscreenElement) void document.exitFullscreen?.().catch(() => undefined);
    overlay.remove();
    opts.onExit?.();
  };

  renderSlide(true);
  overlay.focus();
  return close;
}
