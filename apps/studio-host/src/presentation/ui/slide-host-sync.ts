/**
 * Re-render coordinator of the slide host: `syncAll` redraws filmstrip / sorter / canvas and the chrome, `syncChrome`
 * only refreshes inspector, ribbon state, notes and status bar (used when just the selection changed).
 */
import { t } from '../../hop-i18n';
import type { SlideHostState } from './slide-host-state';
import type { NotesBar } from './slide-host-notes';
import type { SlidePanels, SlideViewState } from './slide-host-panels';
import type { SlideCanvasController } from './slide-canvas';
import type { SlideInspectorController } from './slide-inspector';
import type { SlideRibbonController } from './slide-ribbon';
import { readTextStyle } from '../model/slide-text-style';
import type { SlidePolish } from './slide-host-polish';

export interface SlideSyncDeps {
  state: SlideHostState;
  view: SlideViewState;
  panels: Pick<SlidePanels, 'renderFilmstrip' | 'renderSorter' | 'sorterPane' | 'setStatus'>;
  canvas: Pick<SlideCanvasController, 'element' | 'render'>;
  inspector: Pick<SlideInspectorController, 'element' | 'render'>;
  ribbon: Pick<SlideRibbonController, 'syncSelection'>;
  notes: Pick<NotesBar, 'sync'>;
  onStatusMessage?: (message: string) => void;
  /** text polish: the format painter state the ribbon shows */
  polish?: Pick<SlidePolish, 'painterState'>;
}

export interface SlideSync {
  syncAll(): void;
  syncChrome(): void;
}

export function createSlideSync(deps: SlideSyncDeps): SlideSync {
  const { state, view, panels, canvas, inspector, ribbon, notes } = deps;

  const syncChrome = () => {
    const deck = state.getDeck();
    const slide = state.getSlide();
    const el = state.getSelectedElement();
    const textual = el && (el.kind === 'shape' || el.kind === 'text') ? el : null;
    inspector.element.hidden = !view.inspectorOpen;
    inspector.render(deck, slide, state.getSelectedId());
    ribbon.syncSelection({
      hasSelection: Boolean(el),
      transition: slide.transition,
      themeId: deck.themeId,
      aspect: deck.aspectRatio,
      sorterOpen: view.sorterOpen,
      gridOn: view.gridOn,
      inspectorOpen: view.inspectorOpen,
      fill: textual?.fill,
      textColor: textual?.paragraphs[0]?.runs[0]?.color,
      textStyle: readTextStyle(el),
      painter: deps.polish?.painterState(),
    });
    notes.sync();
    const slideNum = t('hop.slides.slideNum', { cur: String(deck.activeSlideIndex + 1), total: String(deck.slides.length) });
    panels.setStatus(`${deck.title} · ${slideNum} · ${deck.aspectRatio}`);
  };

  const syncAll = () => {
    const deck = state.getDeck();
    panels.renderFilmstrip();
    panels.sorterPane.hidden = !view.sorterOpen;
    canvas.element.hidden = view.sorterOpen;
    if (view.sorterOpen) panels.renderSorter();
    else canvas.render(deck, state.getSlide(), state.getSelectedId(), view.gridOn, view.zoomScale);
    syncChrome();
    deps.onStatusMessage?.(`${deck.title} (${deck.slides.length})`);
    state.settle();
  };

  return { syncAll, syncChrome };
}
