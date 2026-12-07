export interface PictureObjectRefLike {
  sec: number;
  ppi: number;
  ci: number;
  type: string;
  cellPath?: unknown[];
  headerFooter?: { kind: 'header' | 'footer'; outerParaIdx: number; outerControlIdx: number };
  pageIndex?: number;
}

export interface PictureBboxLike {
  pageIndex: number;
  x: number;
  y: number;
  w: number;
  h: number;
}

export interface ObjectPropsLike {
  width?: number;
  height?: number;
  horzOffset?: number;
  vertOffset?: number;
  rotationAngle?: number;
  treatAsChar?: boolean;
  sizeProtect?: boolean;
  horzAlign?: string;
  vertAlign?: string;
}

export interface InteractionInputHandler {
  wasm: Record<string, unknown>;
  cursor?: {
    getPosition?: () => unknown;
    isInPictureObjectSelection?: () => boolean;
    isMultiPictureSelection?: () => boolean;
    getSelectedPictureRef?: () => PictureObjectRefLike | null;
    getSelectedPictureRefs?: () => PictureObjectRefLike[];
    isInTableObjectSelection?: () => boolean;
  };
  viewportManager?: { getZoom?: () => number };
  virtualScroll?: {
    getPageAtPoint?: (x: number, y: number) => number;
    getPageOffset?: (pi: number) => number;
    getPageLeftResolved?: (pi: number, contentWidth: number) => number;
  };
  pictureObjectRenderer?: {
    getHandleAtPoint?: (x: number, y: number) => string | null;
    renderDragPreview?: (
      bbox: { pageIndex: number; x: number; y: number; width: number; height: number },
      zoom: number,
      angleDeg?: number,
    ) => void;
    clearDragPreview?: () => void;
  };
  tableObjectRenderer?: {
    getHandleAtPoint?: (x: number, y: number) => string | null;
  };
  getObjectProperties?: (ref: PictureObjectRefLike) => ObjectPropsLike;
  findPictureBbox?: (ref: PictureObjectRefLike) => PictureBboxLike | null;
  renderPictureObjectSelection?: () => void;
  executeOperation?: (desc: Record<string, unknown>) => void;
}

export interface SafeResizeParams {
  dir: string;
  bbox: { x: number; y: number; w: number; h: number };
  startClientX: number;
  startClientY: number;
  clientX: number;
  clientY: number;
  zoom: number;
  rotationAngle?: number;
  treatAsChar?: boolean;
  horzAlign?: string;
  vertAlign?: string;
  origWidthHwp: number;
  origHeightHwp: number;
  origHorzOffset: number;
  origVertOffset: number;
}

export interface SafeResizeResult {
  bbox: { x: number; y: number; width: number; height: number };
  widthHwp: number;
  heightHwp: number;
  horzOffset: number;
  vertOffset: number;
}

const PX_TO_HWP = 75;
const MIN_BOX_PX = 8;
const MIN_BOX_HWP = 375;
const TOUCH_HANDLE_RADIUS_PX = 22;
const RESIZE_DIRS = new Set(['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w']);

function normalizeAlign(align?: string): string {
  return typeof align === 'string' ? align.trim().toLowerCase() : '';
}

function getAlignSigns(props: ObjectPropsLike): { horzSign: number; vertSign: number } {
  return {
    horzSign: normalizeAlign(props.horzAlign) === 'right' ? -1 : 1,
    vertSign: normalizeAlign(props.vertAlign) === 'bottom' ? -1 : 1,
  };
}

export function resolveRotatedResizeCursor(dir: string, angleDeg: number): string {
  if (dir === 'rotate') return 'grab';
  const dirs = ['n', 'ne', 'e', 'se', 's', 'sw', 'w', 'nw'];
  const idx = dirs.indexOf(dir);
  if (idx === -1) return '';
  const normalized = ((angleDeg % 360) + 360) % 360;
  const shift = Math.round(normalized / 45);
  const rotated = dirs[(idx + shift) % 8];
  const cursorMap: Record<string, string> = {
    n: 'ns-resize',
    s: 'ns-resize',
    e: 'ew-resize',
    w: 'ew-resize',
    nw: 'nwse-resize',
    se: 'nwse-resize',
    ne: 'nesw-resize',
    sw: 'nesw-resize',
  };
  return cursorMap[rotated] ?? '';
}

function getPointerCoords(
  container: HTMLElement,
  ih: InteractionInputHandler,
  clientX: number,
  clientY: number,
) {
  const sc = container.querySelector('#scroll-content') as HTMLElement | null;
  if (!sc) return null;
  const rect = sc.getBoundingClientRect();
  const cx = clientX - rect.left;
  const cy = clientY - rect.top;
  const zoom = ih.viewportManager?.getZoom?.() ?? 1;
  const pageIndex = ih.virtualScroll?.getPageAtPoint?.(cx, cy) ?? 0;
  const pageLeft = ih.virtualScroll?.getPageLeftResolved?.(pageIndex, sc.clientWidth) ?? 0;
  const pageOffset = ih.virtualScroll?.getPageOffset?.(pageIndex) ?? 0;
  return {
    cx,
    cy,
    zoom,
    sc,
    pageIndex,
    px: (cx - pageLeft) / (zoom || 1),
    py: (cy - pageOffset) / (zoom || 1),
  };
}

function isPointInsideBbox(px: number, py: number, bbox: { x: number; y: number; w: number; h: number }, angleDeg = 0): boolean {
  if (angleDeg === 0) {
    return px >= bbox.x && px <= bbox.x + bbox.w && py >= bbox.y && py <= bbox.y + bbox.h;
  }
  const cx = bbox.x + bbox.w / 2;
  const cy = bbox.y + bbox.h / 2;
  const rad = (-angleDeg * Math.PI) / 180;
  const dx = px - cx;
  const dy = py - cy;
  const lx = dx * Math.cos(rad) - dy * Math.sin(rad);
  const ly = dx * Math.sin(rad) + dy * Math.cos(rad);
  return Math.abs(lx) <= bbox.w / 2 && Math.abs(ly) <= bbox.h / 2;
}

function safeGetProps(ih: InteractionInputHandler, ref: PictureObjectRefLike): ObjectPropsLike {
  try {
    return ih.getObjectProperties?.(ref) ?? {};
  } catch {
    return {};
  }
}

export function resolveObjectHoverCursor(
  ih: InteractionInputHandler,
  container: HTMLElement,
  clientX: number,
  clientY: number,
): string {
  const coords = getPointerCoords(container, ih, clientX, clientY);
  if (!coords) return '';
  if (ih.cursor?.isInPictureObjectSelection?.()) {
    const dir = ih.pictureObjectRenderer?.getHandleAtPoint?.(coords.cx, coords.cy) ?? null;
    const isMulti = ih.cursor?.isMultiPictureSelection?.() === true;
    const refs = isMulti ? (ih.cursor?.getSelectedPictureRefs?.() ?? []) : [];
    const ref = ih.cursor?.getSelectedPictureRef?.() ?? null;
    if (dir) {
      if (isMulti) {
        if (refs.some((r) => safeGetProps(ih, r).sizeProtect)) return '';
        return resolveRotatedResizeCursor(dir, 0);
      }
      if (!ref || ref.type === 'equation') return '';
      const props = safeGetProps(ih, ref);
      if (props.sizeProtect) return '';
      if (ref.type === 'line' && (dir === 'sw' || dir === 'ne')) return 'crosshair';
      return resolveRotatedResizeCursor(dir, Number(props.rotationAngle ?? 0));
    }
    if (!isMulti && ref && ref.type !== 'equation') {
      const bbox = ih.findPictureBbox?.(ref);
      const props = safeGetProps(ih, ref);
      if (bbox && coords.pageIndex === bbox.pageIndex && isPointInsideBbox(coords.px, coords.py, bbox, Number(props.rotationAngle ?? 0))) {
        return props.treatAsChar ? '' : 'move';
      }
    } else if (isMulti && refs.length > 0) {
      const boxes = refs.map((r) => ih.findPictureBbox?.(r)).filter((b): b is PictureBboxLike => Boolean(b));
      if (boxes.some((b) => coords.pageIndex === b.pageIndex && isPointInsideBbox(coords.px, coords.py, b))) {
        const movable = refs.some((r) => !safeGetProps(ih, r).treatAsChar);
        return movable ? 'move' : '';
      }
    }
    return '';
  }
  if (ih.cursor?.isInTableObjectSelection?.()) {
    const dir = ih.tableObjectRenderer?.getHandleAtPoint?.(coords.cx, coords.cy) ?? null;
    return dir ? resolveRotatedResizeCursor(dir, 0) : '';
  }
  return '';
}

export function computeSafePictureResize(params: SafeResizeParams): SafeResizeResult {
  const zoom = params.zoom > 0 ? params.zoom : 1;
  const angleDeg = params.rotationAngle ?? 0;
  const rad = (angleDeg * Math.PI) / 180;
  const cosA = Math.cos(rad);
  const sinA = Math.sin(rad);
  const dx = (params.clientX - params.startClientX) / zoom;
  const dy = (params.clientY - params.startClientY) / zoom;
  const localDx = dx * cosA + dy * sinA;
  const localDy = -dx * sinA + dy * cosA;
  const w0 = Math.max(params.bbox.w, MIN_BOX_PX);
  const h0 = Math.max(params.bbox.h, MIN_BOX_PX);

  let valW = w0;
  let valH = h0;
  if (params.dir.includes('e')) valW = w0 + localDx;
  if (params.dir.includes('w')) valW = w0 - localDx;
  if (params.dir.includes('s')) valH = h0 + localDy;
  if (params.dir.includes('n')) valH = h0 - localDy;

  const newW = Math.max(valW, MIN_BOX_PX);
  const newH = Math.max(valH, MIN_BOX_PX);
  const widthHwp = angleDeg === 0 && (params.dir === 'n' || params.dir === 's')
    ? params.origWidthHwp
    : Math.max(Math.round(newW * PX_TO_HWP), MIN_BOX_HWP);
  const heightHwp = angleDeg === 0 && (params.dir === 'e' || params.dir === 'w')
    ? params.origHeightHwp
    : Math.max(Math.round(newH * PX_TO_HWP), MIN_BOX_HWP);

  if (params.treatAsChar) {
    return {
      bbox: { x: params.bbox.x, y: params.bbox.y, width: newW, height: newH },
      widthHwp,
      heightHwp,
      horzOffset: params.origHorzOffset,
      vertOffset: params.origVertOffset,
    };
  }

  const cx0 = params.bbox.x + w0 / 2;
  const cy0 = params.bbox.y + h0 / 2;
  const pivotLocalX = params.dir.includes('e') ? -w0 / 2 : params.dir.includes('w') ? w0 / 2 : 0;
  const pivotLocalY = params.dir.includes('s') ? -h0 / 2 : params.dir.includes('n') ? h0 / 2 : 0;
  const pivotPageX = cx0 + pivotLocalX * cosA - pivotLocalY * sinA;
  const pivotPageY = cy0 + pivotLocalX * sinA + pivotLocalY * cosA;
  const newPivotLocalX = params.dir.includes('e') ? -newW / 2 : params.dir.includes('w') ? newW / 2 : 0;
  const newPivotLocalY = params.dir.includes('s') ? -newH / 2 : params.dir.includes('n') ? newH / 2 : 0;
  const newCx = pivotPageX - (newPivotLocalX * cosA - newPivotLocalY * sinA);
  const newCy = pivotPageY - (newPivotLocalX * sinA + newPivotLocalY * cosA);
  const newX = newCx - newW / 2;
  const newY = newCy - newH / 2;

  const { horzSign, vertSign } = getAlignSigns(params);
  const deltaHorzHwp = Math.round((newX - params.bbox.x) * PX_TO_HWP);
  const deltaVertHwp = Math.round((newY - params.bbox.y) * PX_TO_HWP);

  return {
    bbox: { x: newX, y: newY, width: newW, height: newH },
    widthHwp,
    heightHwp,
    horzOffset: params.origHorzOffset + horzSign * deltaHorzHwp,
    vertOffset: params.origVertOffset + vertSign * deltaVertHwp,
  };
}

function applyImageProps(wasmObj: Record<string, unknown>, ref: PictureObjectRefLike, props: Record<string, unknown>): void {
  const api = wasmObj as {
    setHeaderFooterPictureProperties?: (
      sec: number,
      outerPara: number,
      outerCtrl: number,
      ppi: number,
      ci: number,
      props: Record<string, unknown>,
    ) => unknown;
    setCellPicturePropertiesByPath?: (
      sec: number,
      ppi: number,
      cellPath: unknown[],
      ci: number,
      props: Record<string, unknown>,
    ) => unknown;
    setPictureProperties?: (sec: number, ppi: number, ci: number, props: Record<string, unknown>) => unknown;
  };
  if (ref.headerFooter && typeof api.setHeaderFooterPictureProperties === 'function') {
    api.setHeaderFooterPictureProperties(
      ref.sec,
      ref.headerFooter.outerParaIdx,
      ref.headerFooter.outerControlIdx,
      ref.ppi,
      ref.ci,
      props,
    );
    return;
  }
  if (ref.cellPath && ref.cellPath.length > 0 && typeof api.setCellPicturePropertiesByPath === 'function') {
    api.setCellPicturePropertiesByPath(ref.sec, ref.ppi, ref.cellPath, ref.ci, props);
    return;
  }
  if (typeof api.setPictureProperties === 'function') {
    api.setPictureProperties(ref.sec, ref.ppi, ref.ci, props);
  }
}

function getTouchHandleAtPoint(
  ih: InteractionInputHandler,
  sc: HTMLElement,
  bbox: PictureBboxLike,
  zoom: number,
  angleDeg: number,
  cx: number,
  cy: number,
): string | null {
  const pl = ih.virtualScroll?.getPageLeftResolved?.(bbox.pageIndex, sc.clientWidth) ?? 0;
  const po = ih.virtualScroll?.getPageOffset?.(bbox.pageIndex) ?? 0;
  const left = pl + bbox.x * zoom;
  const top = po + bbox.y * zoom;
  const w = bbox.w * zoom;
  const h = bbox.h * zoom;
  const midX = left + w / 2;
  const midY = top + h / 2;
  const rad = (angleDeg * Math.PI) / 180;
  const cosA = Math.cos(rad);
  const sinA = Math.sin(rad);
  const points: Array<[string, number, number]> = [
    ['nw', -w / 2, -h / 2], ['n', 0, -h / 2], ['ne', w / 2, -h / 2], ['e', w / 2, 0],
    ['se', w / 2, h / 2], ['s', 0, h / 2], ['sw', -w / 2, h / 2], ['w', -w / 2, 0],
  ];
  let bestDir: string | null = null;
  let bestDist = TOUCH_HANDLE_RADIUS_PX;
  for (const [dir, lx, ly] of points) {
    const hx = midX + lx * cosA - ly * sinA;
    const hy = midY + lx * sinA + ly * cosA;
    const dist = Math.hypot(cx - hx, cy - hy);
    if (dist <= bestDist) {
      bestDist = dist;
      bestDir = dir;
    }
  }
  return bestDir;
}

export function mountObjectInteractionController(
  container: HTMLElement,
  ih: InteractionInputHandler,
  eventBus: { emit: (event: string, ...args: unknown[]) => void; on?: (event: string, fn: () => void) => () => void },
): () => void {
  const doc = container.ownerDocument || document;
  let activeDrag: { cancel: () => void } | null = null;
  let lastPointer = { clientX: -1, clientY: -1 };

  const syncHoverCursor = (clientX = lastPointer.clientX, clientY = lastPointer.clientY) => {
    if (activeDrag || clientX < 0 || clientY < 0) return;
    container.style.cursor = resolveObjectHoverCursor(ih, container, clientX, clientY);
  };

  const commitImageOperation = (
    ref: PictureObjectRefLike,
    operationType: string,
    beforeProps: Record<string, unknown>,
    afterProps: Record<string, unknown>,
  ) => {
    applyImageProps(ih.wasm, ref, beforeProps);
    if (typeof ih.executeOperation === 'function') {
      ih.executeOperation({
        kind: 'snapshot',
        operationType,
        operation: (wasm: Record<string, unknown>) => {
          applyImageProps(wasm, ref, afterProps);
          return ih.cursor?.getPosition?.();
        },
      });
    } else {
      applyImageProps(ih.wasm, ref, afterProps);
      eventBus.emit('document-changed');
    }
    ih.renderPictureObjectSelection?.();
  };

  const beginIsolatedResize = (
    ref: PictureObjectRefLike,
    bbox: PictureBboxLike,
    props: ObjectPropsLike,
    dir: string,
    startX: number,
    startY: number,
    isTouch: boolean,
  ) => {
    const zoom = ih.viewportManager?.getZoom?.() ?? 1;
    const rotAngle = Number(props.rotationAngle ?? 0);
    const beforeProps: Record<string, unknown> = {
      width: Number(props.width ?? Math.round(bbox.w * PX_TO_HWP)),
      height: Number(props.height ?? Math.round(bbox.h * PX_TO_HWP)),
    };
    if (!props.treatAsChar) {
      beforeProps.horzOffset = Number(props.horzOffset ?? 0);
      beforeProps.vertOffset = Number(props.vertOffset ?? 0);
    }
    container.style.cursor = resolveRotatedResizeCursor(dir, rotAngle);
    let moved = false;

    const buildResize = (clientX: number, clientY: number) => computeSafePictureResize({
      dir,
      bbox: { x: bbox.x, y: bbox.y, w: bbox.w, h: bbox.h },
      startClientX: startX,
      startClientY: startY,
      clientX,
      clientY,
      zoom,
      rotationAngle: rotAngle,
      treatAsChar: props.treatAsChar,
      horzAlign: props.horzAlign,
      vertAlign: props.vertAlign,
      origWidthHwp: Number(beforeProps.width),
      origHeightHwp: Number(beforeProps.height),
      origHorzOffset: Number(beforeProps.horzOffset ?? 0),
      origVertOffset: Number(beforeProps.vertOffset ?? 0),
    });

    const updateAt = (clientX: number, clientY: number) => {
      if (clientX !== startX || clientY !== startY) moved = true;
      lastPointer = { clientX, clientY };
      const res = buildResize(clientX, clientY);
      ih.pictureObjectRenderer?.renderDragPreview?.({ pageIndex: bbox.pageIndex, ...res.bbox }, zoom, rotAngle);
      const nextProps: Record<string, unknown> = { width: res.widthHwp, height: res.heightHwp };
      if (!props.treatAsChar) {
        nextProps.horzOffset = res.horzOffset;
        nextProps.vertOffset = res.vertOffset;
      }
      applyImageProps(ih.wasm, ref, nextProps);
      eventBus.emit('document-changed');
    };

    const cleanup = () => {
      activeDrag = null;
      ih.pictureObjectRenderer?.clearDragPreview?.();
      if (isTouch) {
        doc.removeEventListener('touchmove', onTouchMove, true);
        doc.removeEventListener('touchend', onTouchEnd, true);
        doc.removeEventListener('touchcancel', onTouchCancel, true);
      } else {
        doc.removeEventListener('mousemove', onMouseMove, true);
        doc.removeEventListener('mouseup', onMouseUp, true);
      }
    };

    const finishAt = (clientX: number, clientY: number) => {
      cleanup();
      if (moved) {
        const res = buildResize(clientX, clientY);
        const finalProps: Record<string, unknown> = { width: res.widthHwp, height: res.heightHwp };
        if (!props.treatAsChar) {
          finalProps.horzOffset = res.horzOffset;
          finalProps.vertOffset = res.vertOffset;
        }
        commitImageOperation(ref, 'resizeObject', beforeProps, finalProps);
      } else {
        ih.renderPictureObjectSelection?.();
      }
      syncHoverCursor(clientX, clientY);
    };

    const onMouseMove = (ev: MouseEvent) => {
      container.style.cursor = resolveRotatedResizeCursor(dir, rotAngle);
      updateAt(ev.clientX, ev.clientY);
    };
    const onMouseUp = (ev: MouseEvent) => finishAt(ev.clientX, ev.clientY);
    const onTouchMove = (ev: TouchEvent) => {
      if (ev.touches.length !== 1) {
        cleanup();
        applyImageProps(ih.wasm, ref, beforeProps);
        eventBus.emit('document-changed');
        ih.renderPictureObjectSelection?.();
        return;
      }
      ev.preventDefault();
      updateAt(ev.touches[0].clientX, ev.touches[0].clientY);
    };
    const onTouchEnd = (ev: TouchEvent) => {
      const pt = ev.changedTouches[0];
      finishAt(pt?.clientX ?? startX, pt?.clientY ?? startY);
    };
    const onTouchCancel = () => {
      cleanup();
      applyImageProps(ih.wasm, ref, beforeProps);
      eventBus.emit('document-changed');
      ih.renderPictureObjectSelection?.();
    };

    activeDrag = { cancel: cleanup };
    if (isTouch) {
      doc.addEventListener('touchmove', onTouchMove, { capture: true, passive: false });
      doc.addEventListener('touchend', onTouchEnd, true);
      doc.addEventListener('touchcancel', onTouchCancel, true);
    } else {
      doc.addEventListener('mousemove', onMouseMove, true);
      doc.addEventListener('mouseup', onMouseUp, true);
    }
  };

  const beginIsolatedMove = (
    ref: PictureObjectRefLike,
    props: ObjectPropsLike,
    startX: number,
    startY: number,
    isTouch: boolean,
  ) => {
    const zoom = ih.viewportManager?.getZoom?.() ?? 1;
    const { horzSign, vertSign } = getAlignSigns(props);
    const beforeProps = {
      horzOffset: Number(props.horzOffset ?? 0),
      vertOffset: Number(props.vertOffset ?? 0),
    };
    container.style.cursor = 'move';
    let moved = false;

    const buildOffsets = (clientX: number, clientY: number) => ({
      horzOffset: beforeProps.horzOffset + horzSign * Math.round(((clientX - startX) / (zoom || 1)) * PX_TO_HWP),
      vertOffset: beforeProps.vertOffset + vertSign * Math.round(((clientY - startY) / (zoom || 1)) * PX_TO_HWP),
    });

    const updateAt = (clientX: number, clientY: number) => {
      if (clientX !== startX || clientY !== startY) moved = true;
      lastPointer = { clientX, clientY };
      applyImageProps(ih.wasm, ref, buildOffsets(clientX, clientY));
      eventBus.emit('document-changed');
      ih.renderPictureObjectSelection?.();
    };

    const cleanup = () => {
      activeDrag = null;
      if (isTouch) {
        doc.removeEventListener('touchmove', onTouchMove, true);
        doc.removeEventListener('touchend', onTouchEnd, true);
        doc.removeEventListener('touchcancel', onTouchCancel, true);
      } else {
        doc.removeEventListener('mousemove', onMouseMove, true);
        doc.removeEventListener('mouseup', onMouseUp, true);
      }
    };

    const finishAt = (clientX: number, clientY: number) => {
      cleanup();
      if (moved) {
        commitImageOperation(ref, 'movePicture', beforeProps, buildOffsets(clientX, clientY));
      }
      syncHoverCursor(clientX, clientY);
    };

    const onMouseMove = (ev: MouseEvent) => {
      container.style.cursor = 'move';
      updateAt(ev.clientX, ev.clientY);
    };
    const onMouseUp = (ev: MouseEvent) => finishAt(ev.clientX, ev.clientY);
    const onTouchMove = (ev: TouchEvent) => {
      if (ev.touches.length !== 1) {
        cleanup();
        applyImageProps(ih.wasm, ref, beforeProps);
        eventBus.emit('document-changed');
        ih.renderPictureObjectSelection?.();
        return;
      }
      ev.preventDefault();
      updateAt(ev.touches[0].clientX, ev.touches[0].clientY);
    };
    const onTouchEnd = (ev: TouchEvent) => {
      const pt = ev.changedTouches[0];
      finishAt(pt?.clientX ?? startX, pt?.clientY ?? startY);
    };
    const onTouchCancel = () => {
      cleanup();
      applyImageProps(ih.wasm, ref, beforeProps);
      eventBus.emit('document-changed');
      ih.renderPictureObjectSelection?.();
    };

    activeDrag = { cancel: cleanup };
    if (isTouch) {
      doc.addEventListener('touchmove', onTouchMove, { capture: true, passive: false });
      doc.addEventListener('touchend', onTouchEnd, true);
      doc.addEventListener('touchcancel', onTouchCancel, true);
    } else {
      doc.addEventListener('mousemove', onMouseMove, true);
      doc.addEventListener('mouseup', onMouseUp, true);
    }
  };

  const onMouseDownCapture = (e: MouseEvent) => {
    if (e.button !== 0) return;
    lastPointer = { clientX: e.clientX, clientY: e.clientY };
    const hoverCursor = resolveObjectHoverCursor(ih, container, e.clientX, e.clientY);
    if (hoverCursor) container.style.cursor = hoverCursor;

    const coords = getPointerCoords(container, ih, e.clientX, e.clientY);
    const isSingleImage =
      ih.cursor?.isInPictureObjectSelection?.() &&
      !ih.cursor?.isMultiPictureSelection?.() &&
      ih.cursor?.getSelectedPictureRef?.()?.type === 'image';

    if (coords && isSingleImage) {
      const ref = ih.cursor!.getSelectedPictureRef!()!;
      const bbox = ih.findPictureBbox?.(ref);
      const props = safeGetProps(ih, ref);
      const dir = ih.pictureObjectRenderer?.getHandleAtPoint?.(coords.cx, coords.cy) ?? null;
      if (bbox && dir && RESIZE_DIRS.has(dir) && !props.sizeProtect) {
        e.preventDefault();
        e.stopImmediatePropagation();
        beginIsolatedResize(ref, bbox, props, dir, e.clientX, e.clientY, false);
        return;
      }
      if (
        bbox &&
        !dir &&
        !e.shiftKey &&
        !props.treatAsChar &&
        coords.pageIndex === bbox.pageIndex &&
        isPointInsideBbox(coords.px, coords.py, bbox, Number(props.rotationAngle ?? 0))
      ) {
        e.preventDefault();
        e.stopImmediatePropagation();
        beginIsolatedMove(ref, props, e.clientX, e.clientY, false);
        return;
      }
    }

    if (hoverCursor) {
      doc.addEventListener('mouseup', (ev) => {
        lastPointer = { clientX: ev.clientX, clientY: ev.clientY };
        queueMicrotask(() => syncHoverCursor(ev.clientX, ev.clientY));
        if (typeof requestAnimationFrame === 'function') {
          requestAnimationFrame(() => syncHoverCursor(lastPointer.clientX, lastPointer.clientY));
        }
      }, { once: true });
    }
  };

  const onContainerMouseMove = (e: MouseEvent) => {
    lastPointer = { clientX: e.clientX, clientY: e.clientY };
    syncHoverCursor(e.clientX, e.clientY);
  };

  const onTouchStartCapture = (e: TouchEvent) => {
    if (e.touches.length !== 1) return;
    if (!ih.cursor?.isInPictureObjectSelection?.() || ih.cursor?.isMultiPictureSelection?.()) return;
    const ref = ih.cursor?.getSelectedPictureRef?.();
    if (!ref || ref.type !== 'image') return;
    const touch = e.touches[0];
    const coords = getPointerCoords(container, ih, touch.clientX, touch.clientY);
    const bbox = ih.findPictureBbox?.(ref);
    if (!coords || !bbox || coords.pageIndex !== bbox.pageIndex) return;
    const props = safeGetProps(ih, ref);
    const rotAngle = Number(props.rotationAngle ?? 0);
    const dir = getTouchHandleAtPoint(ih, coords.sc, bbox, coords.zoom, rotAngle, coords.cx, coords.cy);
    if (dir && !props.sizeProtect) {
      e.preventDefault();
      e.stopImmediatePropagation();
      beginIsolatedResize(ref, bbox, props, dir, touch.clientX, touch.clientY, true);
      return;
    }
    if (!props.treatAsChar && isPointInsideBbox(coords.px, coords.py, bbox, rotAngle)) {
      e.preventDefault();
      e.stopImmediatePropagation();
      beginIsolatedMove(ref, props, touch.clientX, touch.clientY, true);
    }
  };

  container.addEventListener('mousedown', onMouseDownCapture, true);
  container.addEventListener('mousemove', onContainerMouseMove);
  container.addEventListener('touchstart', onTouchStartCapture, { capture: true, passive: false });

  const unsubs = [
    eventBus.on?.('picture-object-selection-changed', () => syncHoverCursor()),
    eventBus.on?.('table-object-selection-changed', () => syncHoverCursor()),
    eventBus.on?.('document-changed', () => syncHoverCursor()),
  ];

  return () => {
    activeDrag?.cancel();
    container.removeEventListener('mousedown', onMouseDownCapture, true);
    container.removeEventListener('mousemove', onContainerMouseMove);
    container.removeEventListener('touchstart', onTouchStartCapture, true);
    for (const unsub of unsubs) unsub?.();
  };
}
