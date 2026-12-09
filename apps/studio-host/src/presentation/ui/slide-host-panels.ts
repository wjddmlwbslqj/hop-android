/**
 * Filmstrip, slide sorter and status bar of the slide host (DOM ids/classes are part of the product contract and the e2e smoke).
 */
import { t } from '../../hop-i18n';
import { renderStaticSlideDom } from './slide-canvas';
import type { SlideEdit } from './slide-host-edit';
import type { SlideHostState } from './slide-host-state';

/** UI-only view state (not part of the deck, not undoable). */
export interface SlideViewState {
  sorterOpen: boolean;
  gridOn: boolean;
  inspectorOpen: boolean;
  zoomScale: number;
}

export interface SlidePanelsDeps {
  state: SlideHostState;
  edit: Pick<SlideEdit, 'insertSlide' | 'moveSlideTo'>;
  view: SlideViewState;
  sync: () => void;
}

export interface SlidePanels {
  filmstrip: HTMLElement;
  sorterPane: HTMLElement;
  statusBar: HTMLElement;
  renderFilmstrip(): void;
  renderSorter(): void;
  setStatus(info: string): void;
  destroy(): void;
}

function mkButton(text: string, className: string, onClick: (e: MouseEvent) => void): HTMLButtonElement {
  const b = document.createElement('button');
  b.type = 'button';
  b.className = className;
  b.textContent = text;
  b.addEventListener('click', onClick);
  return b;
}

export function createSlidePanels(deps: SlidePanelsDeps): SlidePanels {
  const { state, edit, view, sync } = deps;

  // Filmstrip (left)
  const filmstrip = document.createElement('aside');
  filmstrip.id = 'hop-sl-filmstrip';
  filmstrip.className = 'hop-sl-filmstrip';
  const filmList = document.createElement('div');
  filmList.className = 'hop-sl-film-list';
  const addSlideBtn = mkButton(`+ ${t('hop.slides.newSlide')}`, 'hop-sl-film-add', () => edit.insertSlide('title-content'));
  filmstrip.append(addSlideBtn, filmList);

  // Sorter grid (replaces the canvas while open)
  const sorterPane = document.createElement('div');
  sorterPane.id = 'hop-sl-sorter-grid';
  sorterPane.className = 'hop-sl-sorter-grid';
  sorterPane.hidden = true;

  // Status bar
  const statusBar = document.createElement('div');
  statusBar.className = 'hop-sl-statusbar';
  const statusLeft = document.createElement('span');
  statusLeft.id = 'hop-sl-status-info';
  const statusRight = document.createElement('div');
  statusRight.className = 'hop-sl-status-right';
  const zoomLbl = document.createElement('span');
  const zoomOutB = mkButton('−', 'hop-sl-btn', () => { view.zoomScale = Math.max(0.5, view.zoomScale - 0.1); sync(); });
  const zoomInB = mkButton('+', 'hop-sl-btn', () => { view.zoomScale = Math.min(2, view.zoomScale + 0.1); sync(); });
  // Glyph-only buttons: name them for screen readers and give a tooltip (jr-10).
  for (const [btn, key] of [[zoomOutB, 'hop.slideA11y.zoomOut'], [zoomInB, 'hop.slideA11y.zoomIn']] as const) {
    btn.setAttribute('aria-label', t(key));
    btn.title = t(key);
  }
  statusRight.append(zoomOutB, zoomLbl, zoomInB);
  statusBar.append(statusLeft, statusRight);

  const renderThumbs = (target: HTMLElement, isSorter: boolean) => {
    target.innerHTML = '';
    const deck = state.getDeck();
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
        const mvL = mkButton('◀', 'hop-sl-mini-btn', (e) => { e.stopPropagation(); edit.moveSlideTo(idx, idx - 1); });
        const mvR = mkButton('▶', 'hop-sl-mini-btn', (e) => { e.stopPropagation(); edit.moveSlideTo(idx, idx + 1); });
        meta.append(mvL, mvR);
      }
      card.append(box, meta);
      card.addEventListener('click', () => {
        state.setActiveSlide(idx);
        if (isSorter) view.sorterOpen = false;
        sync();
      });
      target.appendChild(card);
    });
  };

  return {
    filmstrip,
    sorterPane,
    statusBar,
    renderFilmstrip: () => renderThumbs(filmList, false),
    renderSorter: () => renderThumbs(sorterPane, true),
    setStatus(info) {
      statusLeft.textContent = info;
      zoomLbl.textContent = `${Math.round(view.zoomScale * 100)}%`;
    },
    destroy() {
      filmstrip.remove();
      sorterPane.remove();
      statusBar.remove();
    },
  };
}
