import { t } from '../../hop-i18n';
import {
  paragraphsToPlainText,
  plainTextToParagraphs,
  type PresentationDeck,
  type ShapeElement,
  type Slide,
  type SlideElement,
  type TableElement,
  type TextElement,
  type TextParagraph,
} from '../model/slide-model';
import { getSlideTheme } from '../model/themes';
import { renderChartSvg, renderShapeSvg } from './slide-shapes-svg';
import { beginCellEdit, tableCellAt, type TableCellRef } from './slide-table-cell-edit';

export interface SlideCanvasCallbacks {
  onSelect(elId: string | null): void;
  onBeforeMutate(): void;
  onMutated(structural?: boolean): void;
  /** double-click / F2 on a table or chart: open it in the side sheet (`cell` = the double-clicked table cell) */
  onEditTable?(elId: string, cell?: { row: number; col: number }): void;
  onEditChart?(elId: string): void;
  /** an element was pressed: `true` consumes the press (an armed format painter applied itself) and starts no drag */
  onToolPointer?(elId: string, ev: PointerEvent): boolean;
}

export interface SlideCanvasOptions {
  /** prefix for generated SVG ids; must be unique per canvas instance living in the same document (default 'main') */
  uidPrefix?: string;
}

export interface SlideCanvasController {
  element: HTMLElement;
  render(deck: PresentationDeck, slide: Slide, selectedId: string | null, showGrid: boolean, zoomScale?: number): void;
  /** mark elements of the CURRENT slide as selected and draw the selection box (handles only for a single id) without re-rendering */
  setSelection(ids: readonly string[]): void;
  /** text / shape: inline text editor; table: the last clicked cell in place; chart: opens it in the side sheet */
  startInlineEdit(elId: string): void;
  /**
   * Commit the open inline text editor (its text is saved as one history step) and return a function that re-opens it
   * on the same element with the caret at the end; null when no editor is open. Call it before a mutation re-renders.
   */
  suspendInlineEdit(): (() => void) | null;
  destroy(): void;
}

const HANDLES = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'] as const;

export function renderParagraphElements(container: HTMLElement, paragraphs: TextParagraph[], defaultColor: string): void {
  container.innerHTML = '';
  for (const p of paragraphs) {
    const pEl = document.createElement('div');
    pEl.className = 'hop-sl-p';
    pEl.style.textAlign = p.align ?? 'left';
    pEl.style.lineHeight = String(p.lineHeight ?? 1.25);
    if (p.bullet === 'bullet') {
      const b = document.createElement('span');
      b.className = 'hop-sl-bullet';
      b.textContent = '• ';
      pEl.appendChild(b);
    } else if (p.bullet === 'number') {
      const n = document.createElement('span');
      n.className = 'hop-sl-bullet';
      n.textContent = `${container.children.length + 1}. `;
      pEl.appendChild(n);
    }
    for (const run of p.runs) {
      const sp = document.createElement('span');
      sp.textContent = run.text || '\u00a0';
      if (run.fontSize) sp.style.fontSize = `${run.fontSize}px`;
      if (run.fontFamily) sp.style.fontFamily = run.fontFamily;
      if (run.bold) sp.style.fontWeight = '700';
      if (run.italic) sp.style.fontStyle = 'italic';
      const dec: string[] = [];
      if (run.underline) dec.push('underline');
      if (run.strikethrough) dec.push('line-through');
      if (dec.length) sp.style.textDecoration = dec.join(' ');
      sp.style.color = run.color ?? defaultColor;
      pEl.appendChild(sp);
    }
    container.appendChild(pEl);
  }
}

export function renderStaticSlideDom(
  stage: HTMLElement,
  deck: PresentationDeck,
  slide: Slide,
  uidPrefix: string,
  options?: {
    interactive?: boolean;
    selectedId?: string | null;
    hiddenAnimIndices?: Set<string>;
    onPointerDownEl?: (e: PointerEvent, el: SlideElement) => void;
    onDblClickEl?: (el: SlideElement) => void;
    onCommitTableCell?: (tbl: TableElement, rIdx: number, cIdx: number, nextVal: string) => void;
    /** plain double-click on a cell (Shift+double-click edits the cell in place) */
    onEditTable?: (tbl: TableElement, rIdx: number, cIdx: number) => void;
  },
): void {
  const theme = getSlideTheme(deck.themeId);
  stage.style.width = `${deck.slideWidthPt}px`;
  stage.style.height = `${deck.slideHeightPt}px`;
  stage.style.background = slide.bgGradient
    ? `linear-gradient(${slide.bgGradient.angleDeg}deg, ${slide.bgGradient.from}, ${slide.bgGradient.to})`
    : (slide.bg ?? theme.bg);
  stage.innerHTML = '';

  const sorted = [...slide.elements].sort((a, b) => a.zIndex - b.zIndex);
  for (const el of sorted) {
    if (options?.hiddenAnimIndices?.has(el.id)) continue;
    const node = document.createElement('div');
    node.className = `hop-sl-el hop-sl-el-${el.kind}`;
    node.dataset.slElId = el.id;
    node.style.left = `${el.x}px`;
    node.style.top = `${el.y}px`;
    node.style.width = `${el.w}px`;
    node.style.height = `${el.h}px`;
    node.style.zIndex = String(el.zIndex);
    node.style.opacity = String(el.opacity ?? 1);
    if (el.rotation) node.style.transform = `rotate(${el.rotation}deg)`;

    if (el.kind === 'text') {
      if (el.fill && el.fill !== 'none') node.style.background = el.fill;
      if (el.stroke && el.stroke !== 'none' && (el.strokeWidth ?? 0) > 0) {
        node.style.border = `${el.strokeWidth}px solid ${el.stroke}`;
      }
      const txtWrap = document.createElement('div');
      txtWrap.className = 'hop-sl-txt-body';
      txtWrap.style.justifyContent = el.verticalAlign === 'middle' ? 'center' : el.verticalAlign === 'bottom' ? 'flex-end' : 'flex-start';
      renderParagraphElements(txtWrap, el.paragraphs, theme.bodyColor);
      node.appendChild(txtWrap);
    } else if (el.kind === 'shape') {
      node.appendChild(renderShapeSvg(el, `${uidPrefix}-${el.id}`));
      if (el.shadow) node.style.filter = 'drop-shadow(0 4px 10px rgba(15,23,42,0.22))';
      if (el.paragraphs.length > 0) {
        const txtOverlay = document.createElement('div');
        txtOverlay.className = 'hop-sl-shape-txt';
        renderParagraphElements(txtOverlay, el.paragraphs, '#FFFFFF');
        node.appendChild(txtOverlay);
      }
    } else if (el.kind === 'image') {
      const img = document.createElement('img');
      img.src = el.dataUrl;
      img.alt = el.alt || el.name;
      img.draggable = false;
      img.className = 'hop-sl-img';
      node.appendChild(img);
    } else if (el.kind === 'table') {
      const tbl = document.createElement('table');
      tbl.className = 'hop-sl-table';
      tbl.style.borderColor = el.borderColor || '#CBD5E1';
      el.rows.forEach((row, rIdx) => {
        const tr = document.createElement('tr');
        if (row.height) tr.style.height = `${row.height}px`;
        row.cells.forEach((cell, cIdx) => {
          const td = document.createElement(rIdx === 0 && el.headerRow ? 'th' : 'td');
          td.style.background = cell.fill ?? 'transparent';
          td.style.color = cell.color ?? theme.bodyColor;
          td.style.fontWeight = cell.bold ? '700' : '400';
          td.style.textAlign = cell.align ?? 'center';
          td.style.borderColor = el.borderColor || '#CBD5E1';
          if (el.colWidths[cIdx]) td.style.width = `${el.colWidths[cIdx]}px`;
          td.textContent = cell.text;
          if (options?.interactive) {
            td.addEventListener('dblclick', (ev) => {
              ev.stopPropagation();
              if (!ev.shiftKey && options.onEditTable) {
                options.onEditTable(el, rIdx, cIdx);
                return;
              }
              beginCellEdit(td, cell.text, (value) => options.onCommitTableCell?.(el, rIdx, cIdx, value));
            });
          }
          tr.appendChild(td);
        });
        tbl.appendChild(tr);
      });
      node.appendChild(tbl);
    } else if (el.kind === 'chart') {
      node.appendChild(renderChartSvg(el));
    }

    if (options?.interactive) {
      if (options.selectedId === el.id) node.classList.add('is-selected');
      node.addEventListener('pointerdown', (ev) => options.onPointerDownEl?.(ev, el));
      node.addEventListener('dblclick', (ev) => {
        ev.stopPropagation();
        options.onDblClickEl?.(el);
      });
    }
    stage.appendChild(node);
  }
}

export function createSlideCanvas(cb: SlideCanvasCallbacks, canvasOptions: SlideCanvasOptions = {}): SlideCanvasController {
  const uidPrefix = canvasOptions.uidPrefix ?? 'main';
  const viewport = document.createElement('div');
  viewport.className = 'hop-sl-canvas-viewport';

  const frame = document.createElement('div');
  frame.className = 'hop-sl-stage-frame';

  const stage = document.createElement('div');
  stage.className = 'hop-sl-stage';

  const overlay = document.createElement('div');
  overlay.className = 'hop-sl-stage-overlay';

  const guideV = document.createElement('div');
  guideV.className = 'hop-sl-snap-v';
  guideV.hidden = true;
  const guideH = document.createElement('div');
  guideH.className = 'hop-sl-snap-h';
  guideH.hidden = true;

  frame.append(stage, overlay, guideV, guideH);
  viewport.appendChild(frame);

  let currentDeck: PresentationDeck | null = null;
  let currentSlide: Slide | null = null;
  let selectedIds: string[] = [];
  let currentScale = 1;
  let editingId: string | null = null;
  let commitOpenEditor: (() => void) | null = null;

  const updateScale = (deck: PresentationDeck, userZoom = 1) => {
    const vw = Math.max(280, viewport.clientWidth - 28);
    const vh = Math.max(200, viewport.clientHeight - 28);
    const fit = Math.min(vw / deck.slideWidthPt, vh / deck.slideHeightPt, 1.35);
    currentScale = Math.max(0.25, fit * userZoom);
    frame.style.width = `${Math.round(deck.slideWidthPt * currentScale)}px`;
    frame.style.height = `${Math.round(deck.slideHeightPt * currentScale)}px`;
    stage.style.transform = `scale(${currentScale})`;
    overlay.style.transform = `scale(${currentScale})`;
    overlay.style.width = `${deck.slideWidthPt}px`;
    overlay.style.height = `${deck.slideHeightPt}px`;
    guideV.style.height = '100%';
    guideH.style.width = '100%';
  };

  const renderHandles = () => {
    overlay.innerHTML = '';
    if (!currentSlide || selectedIds.length === 0 || editingId) return;
    for (const id of selectedIds) {
      const el = currentSlide.elements.find((item) => item.id === id);
      if (el) overlay.appendChild(buildSelectionBox(el, selectedIds.length === 1));
    }
  };

  const buildSelectionBox = (el: SlideElement, withHandles: boolean): HTMLElement => {
    const box = document.createElement('div');
    box.className = 'hop-sl-sel-box';
    box.style.left = `${el.x}px`;
    box.style.top = `${el.y}px`;
    box.style.width = `${el.w}px`;
    box.style.height = `${el.h}px`;
    if (el.rotation) box.style.transform = `rotate(${el.rotation}deg)`;
    if (!withHandles) return box;

    for (const dir of HANDLES) {
      const h = document.createElement('div');
      h.className = `hop-sl-handle hop-sl-handle-${dir}`;
      h.dataset.handle = dir;
      h.addEventListener('pointerdown', (e) => startDrag(e, el, 'resize', dir));
      box.appendChild(h);
    }

    const rotH = document.createElement('div');
    rotH.className = 'hop-sl-rot-handle';
    rotH.title = t('hop.slides.rotate');
    rotH.addEventListener('pointerdown', (e) => startDrag(e, el, 'rotate'));
    box.appendChild(rotH);
    return box;
  };

  /** Toggle `.is-selected` on the existing nodes and redraw the overlay; the stage DOM is NOT rebuilt (keeps dblclick/drag alive). */
  const applySelection = (ids: readonly string[]) => {
    selectedIds = [...ids];
    for (const node of Array.from(stage.children)) {
      if (node instanceof HTMLElement && node.dataset.slElId !== undefined) {
        node.classList.toggle('is-selected', selectedIds.includes(node.dataset.slElId));
      }
    }
    renderHandles();
  };

  const startDrag = (
    e: PointerEvent,
    el: SlideElement,
    mode: 'move' | 'resize' | 'rotate',
    dir?: typeof HANDLES[number],
  ) => {
    if (!currentDeck || !currentSlide || el.locked || editingId === el.id) return;
    e.stopPropagation();
    e.preventDefault();
    if (selectedIds.length !== 1 || selectedIds[0] !== el.id) applySelection([el.id]);
    cb.onSelect(el.id);

    const startX = e.clientX;
    const startY = e.clientY;
    const orig = { x: el.x, y: el.y, w: el.w, h: el.h, rotation: el.rotation };
    let pushed = false;

    const onMove = (me: PointerEvent) => {
      const dx = (me.clientX - startX) / currentScale;
      const dy = (me.clientY - startY) / currentScale;
      if (!pushed && (Math.abs(dx) > 2 || Math.abs(dy) > 2)) {
        cb.onBeforeMutate();
        pushed = true;
      }
      if (!pushed) return;

      if (mode === 'move') {
        let nx = Math.round(orig.x + dx);
        let ny = Math.round(orig.y + dy);
        const cx = currentDeck!.slideWidthPt / 2;
        const cy = currentDeck!.slideHeightPt / 2;
        guideV.hidden = true;
        guideH.hidden = true;
        if (Math.abs(nx + el.w / 2 - cx) < 6) {
          nx = Math.round(cx - el.w / 2);
          guideV.style.left = '50%';
          guideV.hidden = false;
        }
        if (Math.abs(ny + el.h / 2 - cy) < 6) {
          ny = Math.round(cy - el.h / 2);
          guideH.style.top = '50%';
          guideH.hidden = false;
        }
        el.x = nx;
        el.y = ny;
      } else if (mode === 'rotate') {
        const rect = frame.getBoundingClientRect();
        const cxPx = rect.left + (orig.x + orig.w / 2) * currentScale;
        const cyPx = rect.top + (orig.y + orig.h / 2) * currentScale;
        const ang = Math.atan2(me.clientY - cyPx, me.clientX - cxPx) * (180 / Math.PI) + 90;
        el.rotation = Math.round((ang % 360 + 360) % 360);
      } else if (dir) {
        let { x, y, w, h } = orig;
        if (dir.includes('e')) w = Math.max(24, Math.round(orig.w + dx));
        if (dir.includes('s')) h = Math.max(18, Math.round(orig.h + dy));
        if (dir.includes('w')) {
          const nw = Math.max(24, Math.round(orig.w - dx));
          x = Math.round(orig.x + (orig.w - nw));
          w = nw;
        }
        if (dir.includes('n')) {
          const nh = Math.max(18, Math.round(orig.h - dy));
          y = Math.round(orig.y + (orig.h - nh));
          h = nh;
        }
        el.x = x; el.y = y; el.w = w; el.h = h;
      }

      const domEl = stage.querySelector<HTMLElement>(`[data-sl-el-id="${el.id}"]`);
      if (domEl) {
        domEl.style.left = `${el.x}px`;
        domEl.style.top = `${el.y}px`;
        domEl.style.width = `${el.w}px`;
        domEl.style.height = `${el.h}px`;
        domEl.style.transform = el.rotation ? `rotate(${el.rotation}deg)` : '';
      }
      renderHandles();
    };

    const onUp = () => {
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
      guideV.hidden = true;
      guideH.hidden = true;
      if (pushed) cb.onMutated(true);
    };
    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp, { once: true });
  };

  const openInlineTextEditor = (el: TextElement | ShapeElement, caretAtEnd = false) => {
    const dom = stage.querySelector<HTMLElement>(`[data-sl-el-id="${el.id}"]`);
    if (!dom) return;
    editingId = el.id;
    renderHandles();
    const ta = document.createElement('textarea');
    ta.className = 'hop-sl-inline-editor';
    ta.value = paragraphsToPlainText(el.paragraphs);
    const sample = el.paragraphs[0]?.runs[0];
    ta.style.fontSize = `${sample?.fontSize ?? 18}px`;
    ta.style.fontFamily = sample?.fontFamily ?? '맑은 고딕';
    ta.style.color = sample?.color ?? (el.kind === 'shape' ? '#FFFFFF' : '#0F172A');
    ta.style.textAlign = el.paragraphs[0]?.align ?? (el.kind === 'shape' ? 'center' : 'left');
    dom.appendChild(ta);
    ta.focus();
    if (caretAtEnd) ta.setSelectionRange(ta.value.length, ta.value.length);
    else ta.select();

    let committed = false;
    const commit = () => {
      if (committed) return;
      committed = true;
      commitOpenEditor = null;
      editingId = null;
      const next = ta.value;
      ta.remove();
      if (next !== paragraphsToPlainText(el.paragraphs)) {
        cb.onBeforeMutate();
        el.paragraphs = plainTextToParagraphs(next, el.paragraphs[0]);
        cb.onMutated(true);
      } else {
        cb.onMutated(false);
      }
    };
    commitOpenEditor = commit;
    ta.addEventListener('blur', commit, { once: true });
    ta.addEventListener('keydown', (e) => {
      if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') ta.blur();
      if (e.key === 'Escape') {
        ta.value = paragraphsToPlainText(el.paragraphs);
        ta.blur();
      }
    });
  };

  /** Cell of the last pointerdown on a table: F2 edits that one in place (first cell when none was clicked). */
  let lastCell: TableCellRef | null = null;
  stage.addEventListener('pointerdown', (e) => {
    const hit = tableCellAt(e.target);
    if (hit) lastCell = hit;
  }, true);

  const editCellInPlace = (tbl: TableElement) => {
    const at = lastCell?.elId === tbl.id ? lastCell : { elId: tbl.id, row: 0, col: 0 };
    const cell = tbl.rows[at.row]?.cells[at.col];
    const dom = stage.querySelector<HTMLElement>(`[data-sl-el-id="${tbl.id}"]`);
    const td = dom?.querySelectorAll('tr')[at.row]?.children[at.col];
    if (!cell || !(td instanceof HTMLElement)) return;
    beginCellEdit(td, cell.text, (value) => commitTableCell(tbl, at.row, at.col, value));
  };

  const commitTableCell = (tbl: TableElement, rIdx: number, cIdx: number, nextVal: string) => {
    if (tbl.rows[rIdx]?.cells[cIdx] && tbl.rows[rIdx].cells[cIdx].text !== nextVal) {
      cb.onBeforeMutate();
      tbl.rows[rIdx].cells[cIdx].text = nextVal;
      cb.onMutated(true);
    } else {
      cb.onMutated(false);
    }
  };

  stage.addEventListener('pointerdown', (e) => {
    if (e.target !== stage) return;
    if (selectedIds.length > 0) applySelection([]);
    cb.onSelect(null);
  });

  return {
    element: viewport,
    render(deck, slide, selectedId, showGrid, zoomScale = 1) {
      currentDeck = deck;
      currentSlide = slide;
      selectedIds = selectedId ? [selectedId] : [];
      updateScale(deck, zoomScale);
      stage.classList.toggle('is-grid-on', showGrid);
      renderStaticSlideDom(stage, deck, slide, uidPrefix, {
        interactive: true,
        selectedId,
        onPointerDownEl: (ev, el) => {
          if (cb.onToolPointer?.(el.id, ev)) {
            ev.preventDefault();
            ev.stopPropagation();
            return;
          }
          startDrag(ev, el, 'move');
        },
        onDblClickEl: (el) => {
          if (el.kind === 'text' || el.kind === 'shape') openInlineTextEditor(el);
          else if (el.kind === 'table') cb.onEditTable?.(el.id);
          else if (el.kind === 'chart') cb.onEditChart?.(el.id);
        },
        onCommitTableCell: commitTableCell,
        onEditTable: (tbl, row, col) => cb.onEditTable?.(tbl.id, { row, col }),
      });
      renderHandles();
    },
    setSelection: applySelection,
    startInlineEdit(elId) {
      const el = currentSlide?.elements.find((x) => x.id === elId);
      if (el && (el.kind === 'text' || el.kind === 'shape')) openInlineTextEditor(el);
      else if (el && el.kind === 'table') editCellInPlace(el);
      else if (el && el.kind === 'chart') cb.onEditChart?.(el.id);
    },
    suspendInlineEdit() {
      const open = commitOpenEditor;
      const id = editingId;
      if (!open || !id) return null;
      open();
      return () => {
        const el = currentSlide?.elements.find((x) => x.id === id);
        if (el && (el.kind === 'text' || el.kind === 'shape')) openInlineTextEditor(el, true);
      };
    },
    destroy() {
      viewport.remove();
    },
  };
}
