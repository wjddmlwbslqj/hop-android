/**
 * One HOP-owned move/resize gesture on a single picture.
 *
 * Only the dragged picture's properties change. Live previews are coalesced to one engine update
 * per animation frame, and the final state is committed as a single snapshot undo step (including
 * an inline -> floating conversion when one happened during the gesture).
 */
import {
  computePictureMoveOffsets,
  computeSafePictureResize,
  resolveRotatedResizeCursor,
  PX_TO_HWP,
  type PageSizePx,
} from './object-geometry';
import {
  applyFloatConversion,
  planInlineToFloating,
  type FloatConversionPlan,
  type FloatConversionWasm,
} from './inline-picture-float';
import {
  isTopLevelBodyRef,
  type InteractionInputHandler,
  type ObjectPropsLike,
  type PictureBboxLike,
  type PictureObjectRefLike,
} from './object-interaction-types';

export interface DragSpec {
  kind: 'move' | 'resize';
  /** Resize handle direction; ignored for moves. */
  dir: string;
  ref: PictureObjectRefLike;
  bbox: PictureBboxLike;
  props: ObjectPropsLike;
  startX: number;
  startY: number;
}

export interface DragSessionEnv {
  ih: InteractionInputHandler;
  emitChanged: () => void;
  /** Android: convert inline pictures to floating ones on the first movement. */
  allowInlineFloat: boolean;
}

export interface DragSession {
  readonly cursor: string;
  update(clientX: number, clientY: number): void;
  finish(clientX: number, clientY: number): void;
  cancel(): void;
}

type Props = Record<string, unknown>;

export function applyImageProps(wasmObj: Record<string, unknown>, ref: PictureObjectRefLike, props: Props): void {
  const api = wasmObj as {
    setHeaderFooterPictureProperties?: (...args: unknown[]) => unknown;
    setCellPicturePropertiesByPath?: (...args: unknown[]) => unknown;
    setPictureProperties?: (sec: number, ppi: number, ci: number, props: Props) => unknown;
  };
  if (ref.headerFooter && typeof api.setHeaderFooterPictureProperties === 'function') {
    const hf = ref.headerFooter;
    api.setHeaderFooterPictureProperties(ref.sec, hf.outerParaIdx, hf.outerControlIdx, ref.ppi, ref.ci, props);
    return;
  }
  if (ref.cellPath && ref.cellPath.length > 0 && typeof api.setCellPicturePropertiesByPath === 'function') {
    api.setCellPicturePropertiesByPath(ref.sec, ref.ppi, ref.cellPath, ref.ci, props);
    return;
  }
  api.setPictureProperties?.(ref.sec, ref.ppi, ref.ci, props);
}

function readPageSize(ih: InteractionInputHandler, pageIndex: number): PageSizePx | undefined {
  const getPageInfo = ih.wasm.getPageInfo as ((page: number) => { width?: number; height?: number }) | undefined;
  try {
    const info = typeof getPageInfo === 'function' ? getPageInfo.call(ih.wasm, pageIndex) : null;
    if (info && Number(info.width) > 0 && Number(info.height) > 0) {
      return { width: Number(info.width), height: Number(info.height) };
    }
  } catch {
    return undefined;
  }
  return undefined;
}

function baseProps(spec: DragSpec, props: ObjectPropsLike): Props {
  const before: Props = {
    width: Number(props.width ?? Math.round(spec.bbox.w * PX_TO_HWP)),
    height: Number(props.height ?? Math.round(spec.bbox.h * PX_TO_HWP)),
  };
  if (!props.treatAsChar) {
    before.horzOffset = Number(props.horzOffset ?? 0);
    before.vertOffset = Number(props.vertOffset ?? 0);
  }
  return before;
}

interface DragFrame {
  props: Props;
  preview?: { x: number; y: number; width: number; height: number };
}

function computeFrame(spec: DragSpec, props: ObjectPropsLike, base: Props, page: PageSizePx | undefined, zoom: number, x: number, y: number): DragFrame {
  if (spec.kind === 'move') {
    const res = computePictureMoveOffsets({
      bbox: spec.bbox, deltaClientX: x - spec.startX, deltaClientY: y - spec.startY, zoom,
      horzAlign: props.horzAlign, vertAlign: props.vertAlign,
      origHorzOffset: Number(base.horzOffset ?? 0), origVertOffset: Number(base.vertOffset ?? 0), page,
    });
    return { props: { horzOffset: res.horzOffset, vertOffset: res.vertOffset } };
  }
  const res = computeSafePictureResize({
    dir: spec.dir, bbox: spec.bbox, startClientX: spec.startX, startClientY: spec.startY, clientX: x, clientY: y,
    zoom, rotationAngle: Number(props.rotationAngle ?? 0), treatAsChar: props.treatAsChar,
    horzAlign: props.horzAlign, vertAlign: props.vertAlign,
    origWidthHwp: Number(base.width), origHeightHwp: Number(base.height),
    origHorzOffset: Number(base.horzOffset ?? 0), origVertOffset: Number(base.vertOffset ?? 0), page,
  });
  const next: Props = { width: res.widthHwp, height: res.heightHwp };
  if (!props.treatAsChar) {
    next.horzOffset = res.horzOffset;
    next.vertOffset = res.vertOffset;
  }
  return { props: next, preview: res.bbox };
}

function scheduleFrame(fn: () => void): (() => void) | null {
  if (typeof requestAnimationFrame !== 'function') {
    fn();
    return null;
  }
  const id = requestAnimationFrame(fn);
  return () => cancelAnimationFrame(id);
}

export function createImageDragSession(env: DragSessionEnv, spec: DragSpec): DragSession {
  const { ih } = env;
  const zoom = ih.viewportManager?.getZoom?.() ?? 1;
  const page = readPageSize(ih, spec.bbox.pageIndex);
  const rotation = Number(spec.props.rotationAngle ?? 0);
  let props: ObjectPropsLike = spec.props;
  let base = baseProps(spec, props);
  const originalBase = base;
  let conversion: FloatConversionPlan | null = null;
  let moved = false;
  let latest = { x: spec.startX, y: spec.startY };
  let cancelFrame: (() => void) | null = null;

  const maybeConvertInline = () => {
    if (!props.treatAsChar || !env.allowInlineFloat || !isTopLevelBodyRef(spec.ref)) return;
    const wasm = ih.wasm as unknown as FloatConversionWasm;
    conversion = planInlineToFloating(wasm, spec.ref, spec.bbox.pageIndex);
    const target = conversion?.targets.find((t) => t.ci === spec.ref.ci);
    if (!conversion || !target) return;
    applyFloatConversion(wasm, conversion, 'floating');
    props = { ...props, ...(target.floating as ObjectPropsLike) };
    base = baseProps(spec, props);
  };

  const render = (frame: DragFrame) => {
    applyImageProps(ih.wasm, spec.ref, frame.props);
    env.emitChanged();
    if (frame.preview) {
      ih.pictureObjectRenderer?.renderDragPreview?.({ pageIndex: spec.bbox.pageIndex, ...frame.preview }, zoom, rotation);
    } else {
      ih.renderPictureObjectSelection?.();
    }
  };

  const flush = () => {
    cancelFrame = null;
    render(computeFrame(spec, props, base, page, zoom, latest.x, latest.y));
  };

  const restoreOriginal = () => {
    if (conversion) applyFloatConversion(ih.wasm as unknown as FloatConversionWasm, conversion, 'restore');
    else applyImageProps(ih.wasm, spec.ref, originalBase);
  };

  const commit = (finalProps: Props) => {
    restoreOriginal();
    const plan = conversion;
    const apply = (wasm: Record<string, unknown>) => {
      if (plan) applyFloatConversion(wasm as unknown as FloatConversionWasm, plan, 'floating');
      applyImageProps(wasm, spec.ref, finalProps);
    };
    if (typeof ih.executeOperation === 'function') {
      ih.executeOperation({
        kind: 'snapshot',
        operationType: spec.kind === 'move' ? 'movePicture' : 'resizeObject',
        operation: (wasm: Record<string, unknown>) => {
          apply(wasm);
          return ih.cursor?.getPosition?.();
        },
      });
    } else {
      apply(ih.wasm);
      env.emitChanged();
    }
  };

  const stopFrame = () => {
    cancelFrame?.();
    cancelFrame = null;
    ih.pictureObjectRenderer?.clearDragPreview?.();
  };

  return {
    cursor: spec.kind === 'move' ? 'move' : resolveRotatedResizeCursor(spec.dir, rotation),
    update(clientX, clientY) {
      if (!moved && clientX === spec.startX && clientY === spec.startY) return;
      if (!moved) {
        moved = true;
        maybeConvertInline();
      }
      latest = { x: clientX, y: clientY };
      if (!cancelFrame) cancelFrame = scheduleFrame(flush);
    },
    finish(clientX, clientY) {
      stopFrame();
      if (moved) commit(computeFrame(spec, props, base, page, zoom, clientX, clientY).props);
      ih.renderPictureObjectSelection?.();
    },
    cancel() {
      stopFrame();
      if (moved) {
        restoreOriginal();
        env.emitChanged();
      }
      ih.renderPictureObjectSelection?.();
    },
  };
}
