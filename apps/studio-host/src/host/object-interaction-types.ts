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

export function safeGetProps(ih: InteractionInputHandler, ref: PictureObjectRefLike): ObjectPropsLike {
  try {
    return ih.getObjectProperties?.(ref) ?? {};
  } catch {
    return {};
  }
}

export function isTopLevelBodyRef(ref: PictureObjectRefLike): boolean {
  return !ref.headerFooter && !(Array.isArray(ref.cellPath) && ref.cellPath.length > 0);
}
