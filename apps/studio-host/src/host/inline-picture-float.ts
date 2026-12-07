/**
 * Inline (treat-as-char) pictures cannot be moved and the engine grows them away from the line
 * origin, so a touch gesture on Android first turns them into floating pictures pinned to the
 * paper at their current box. Pictures that shared the paragraph line are converted together so
 * that changing one of them no longer pushes or pulls the others.
 */
import { PX_TO_HWP, type BoxPx } from './object-geometry';

export type PictureProps = Record<string, unknown>;

export interface FloatConversionWasm {
  getPageControlLayout?: (page: number) => { controls?: LayoutControl[] };
  getPictureProperties?: (sec: number, ppi: number, ci: number) => PictureProps;
  setPictureProperties?: (sec: number, ppi: number, ci: number, props: PictureProps) => unknown;
  getParagraphLength?: (sec: number, ppi: number) => number;
}

interface LayoutControl extends Partial<BoxPx> {
  type?: string;
  secIdx?: number;
  paraIdx?: number;
  controlIdx?: number;
  cellPath?: unknown[];
  headerFooter?: unknown;
}

export interface FloatConversionTarget {
  ci: number;
  restore: PictureProps;
  floating: PictureProps;
}

export interface FloatConversionPlan {
  sec: number;
  ppi: number;
  targets: FloatConversionTarget[];
}

const RESTORE_KEYS = [
  'treatAsChar', 'vertRelTo', 'horzRelTo', 'vertAlign', 'horzAlign',
  'vertOffset', 'horzOffset', 'textWrap', 'allowOverlap', 'width', 'height',
] as const;

function pickRestoreProps(props: PictureProps): PictureProps {
  const restore: PictureProps = {};
  for (const key of RESTORE_KEYS) {
    if (props[key] !== undefined) restore[key] = props[key];
  }
  return restore;
}

export function buildFloatingProps(box: BoxPx, textWrap: string): PictureProps {
  return {
    treatAsChar: false,
    vertRelTo: 'Paper',
    horzRelTo: 'Paper',
    vertAlign: 'Top',
    horzAlign: 'Left',
    horzOffset: Math.round(box.x * PX_TO_HWP),
    vertOffset: Math.round(box.y * PX_TO_HWP),
    textWrap,
    allowOverlap: true,
  };
}

function isInlineBodyImage(wasm: FloatConversionWasm, ctrl: LayoutControl, sec: number, ppi: number): boolean {
  if (ctrl.type !== 'image' || ctrl.secIdx !== sec || ctrl.paraIdx !== ppi) return false;
  if ((Array.isArray(ctrl.cellPath) && ctrl.cellPath.length > 0) || ctrl.headerFooter) return false;
  if (typeof ctrl.controlIdx !== 'number') return false;
  try {
    return wasm.getPictureProperties?.(sec, ppi, ctrl.controlIdx)?.treatAsChar === true;
  } catch {
    return false;
  }
}

/**
 * Plans the conversion of the inline picture at (sec, ppi, ci) and of the other inline pictures
 * laid out in the same paragraph on `pageIndex`. Returns null when the target is not inline.
 */
export function planInlineToFloating(
  wasm: FloatConversionWasm,
  ref: { sec: number; ppi: number; ci: number },
  pageIndex: number,
): FloatConversionPlan | null {
  const controls = wasm.getPageControlLayout?.(pageIndex)?.controls ?? [];
  const inline = controls.filter((ctrl) => isInlineBodyImage(wasm, ctrl, ref.sec, ref.ppi));
  if (!inline.some((ctrl) => ctrl.controlIdx === ref.ci)) return null;
  const hasText = Number(wasm.getParagraphLength?.(ref.sec, ref.ppi) ?? 0) > 0;
  const textWrap = hasText ? 'Square' : 'TopAndBottom';
  const targets = inline.map((ctrl) => {
    const ci = ctrl.controlIdx as number;
    const props = wasm.getPictureProperties?.(ref.sec, ref.ppi, ci) ?? {};
    const box = { x: ctrl.x ?? 0, y: ctrl.y ?? 0, w: ctrl.w ?? 0, h: ctrl.h ?? 0 };
    return { ci, restore: pickRestoreProps(props), floating: buildFloatingProps(box, textWrap) };
  });
  return { sec: ref.sec, ppi: ref.ppi, targets };
}

export function applyFloatConversion(
  wasm: FloatConversionWasm,
  plan: FloatConversionPlan,
  which: 'floating' | 'restore',
): void {
  for (const target of plan.targets) {
    wasm.setPictureProperties?.(plan.sec, plan.ppi, target.ci, target[which]);
  }
}
