/**
 * Formatting / design mutations (text runs, fills, theme, aspect, background, transitions, animation, table rows/cols)
 * of the slide host. Same contract as slide-host-edit.ts: `beforeMutate` first, `sync` last.
 */
import { t } from '../../hop-i18n';
import { showToast } from '@/upstream/ui';
import {
  applyThemeToDeck,
  type ElementAnimationEffect,
  setDeckAspect,
  type SlideAspectRatio,
  type SlideTransitionType,
} from '../model/slide-model';
import { getSlideTheme, type SlideThemeId } from '../model/themes';
import type { SlideHostState } from './slide-host-state';

export type TextFormatProp = 'bold' | 'italic' | 'underline' | 'strikethrough';
export type TableOp = 'addRow' | 'delRow' | 'addCol' | 'delCol';

export interface SlideFormat {
  toggleTextFormat(prop: TextFormatProp): void;
  changeFontSize(delta: number): void;
  setAlign(align: 'left' | 'center' | 'right'): void;
  toggleBullet(kind: 'bullet' | 'number'): void;
  setFillColor(color: string): void;
  setTextColor(color: string): void;
  applyTheme(themeId: SlideThemeId): void;
  setAspectRatio(aspect: SlideAspectRatio): void;
  setSlideBg(color: string): void;
  setTransition(transition: SlideTransitionType): void;
  applyTransitionToAll(): void;
  setAnimation(effect: ElementAnimationEffect): void;
  modifyTable(id: string, op: TableOp): void;
}

export function createSlideFormat(state: SlideHostState, sync: () => void): SlideFormat {
  /** the selected element when it carries text runs (text box or shape) */
  const textual = () => {
    const el = state.getSelectedElement();
    return el && (el.kind === 'text' || el.kind === 'shape') ? el : null;
  };

  return {
    toggleTextFormat(prop) {
      const el = textual();
      if (!el) return;
      state.beforeMutate();
      const first = el.paragraphs[0]?.runs[0];
      const next = !first?.[prop];
      el.paragraphs.forEach((p) => p.runs.forEach((r) => { r[prop] = next; }));
      sync();
    },
    changeFontSize(delta) {
      const el = textual();
      if (!el) return;
      state.beforeMutate();
      el.paragraphs.forEach((p) => p.runs.forEach((r) => { r.fontSize = Math.max(8, Math.min(96, (r.fontSize ?? 18) + delta)); }));
      sync();
    },
    setAlign(align) {
      const el = textual();
      if (!el) return;
      state.beforeMutate();
      el.paragraphs.forEach((p) => { p.align = align; });
      sync();
    },
    toggleBullet(kind) {
      const el = state.getSelectedElement();
      if (!el || el.kind !== 'text') return;
      state.beforeMutate();
      const cur = el.paragraphs[0]?.bullet;
      const next = cur === kind ? 'none' : kind;
      el.paragraphs.forEach((p) => { p.bullet = next; });
      sync();
    },
    setFillColor(color) {
      const el = state.getSelectedElement();
      if (!el) return;
      state.beforeMutate();
      if (el.kind === 'shape' || el.kind === 'text') el.fill = color;
      sync();
    },
    setTextColor(color) {
      const el = textual();
      if (!el) return;
      state.beforeMutate();
      el.paragraphs.forEach((p) => p.runs.forEach((r) => { r.color = color; }));
      sync();
    },
    applyTheme(themeId) {
      state.beforeMutate();
      applyThemeToDeck(state.getDeck(), themeId);
      sync();
    },
    setAspectRatio(aspect) {
      state.beforeMutate();
      setDeckAspect(state.getDeck(), aspect);
      sync();
    },
    setSlideBg(color) {
      state.beforeMutate();
      const slide = state.getSlide();
      slide.bg = color;
      delete slide.bgGradient;
      sync();
    },
    setTransition(transition) {
      state.beforeMutate();
      state.getSlide().transition = transition;
      sync();
    },
    applyTransitionToAll() {
      state.beforeMutate();
      const current = state.getSlide().transition;
      state.getDeck().slides.forEach((s) => { s.transition = current; });
      sync();
      showToast({ message: t('hop.slides.appliedAll') });
    },
    setAnimation(effect) {
      const el = state.getSelectedElement();
      if (!el) return;
      state.beforeMutate();
      el.animation = effect;
      sync();
    },
    modifyTable(id, op) {
      const tbl = state.getSlide().elements.find((e) => e.id === id);
      if (!tbl || tbl.kind !== 'table') return;
      state.beforeMutate();
      const th = getSlideTheme(state.getDeck().themeId);
      if (op === 'addRow') {
        const cols = tbl.rows[0]?.cells.length ?? 2;
        tbl.rows.push({ height: 42, cells: Array.from({ length: cols }, () => ({ text: '', fill: th.surface, color: th.bodyColor, align: 'center' })) });
      } else if (op === 'delRow' && tbl.rows.length > 1) {
        tbl.rows.pop();
      } else if (op === 'addCol') {
        tbl.rows.forEach((r, idx) => r.cells.push({ text: idx === 0 ? t('hop.brandingLeaks.newColumn') : '', fill: idx === 0 ? th.tableHeaderBg : th.surface, color: idx === 0 ? th.tableHeaderText : th.bodyColor, bold: idx === 0, align: 'center' }));
        tbl.colWidths.push(100);
        tbl.w += 100;
      } else if (op === 'delCol' && (tbl.rows[0]?.cells.length ?? 0) > 1) {
        tbl.rows.forEach((r) => r.cells.pop());
        const removed = tbl.colWidths.pop() ?? 80;
        tbl.w = Math.max(80, tbl.w - removed);
      }
      tbl.h = Math.max(60, tbl.rows.reduce((sum, r) => sum + (r.height ?? 42), 0));
      sync();
    },
  };
}
