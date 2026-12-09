/**
 * Re-edit support for pictures that were inserted from the slide / diagram / chart workspaces (D5).
 *
 * The editable spec lives in the picture description (alt text), the only picture property that
 * survives HWP, HWPX and DOCX save/reload (see graphic-spec-codec.ts). This module
 *  - reads the spec of the picture the user currently has selected, and
 *  - swaps the picture's bitmap + spec after the user edited it, in ONE undo step,
 *    keeping the picture box (position, wrap, width) the user already arranged.
 */
import { decodeGraphicSpec, encodeGraphicSpec, stripGraphicCarrier, type GraphicSpec } from '../graphic-spec/graphic-spec-codec';
import { pngDimensions } from './doc-image-geometry';
import type { DocPosition } from './doc-image-insert';

export interface CellPathEntry {
  controlIndex: number;
  cellIndex: number;
  cellParaIndex: number;
}

/** A body picture, or a picture inside a table cell (`cellPath`). */
export interface PicturePosition {
  sec: number;
  ppi: number;
  ci: number;
  cellPath?: CellPathEntry[];
}

interface SelectedPictureRef extends PicturePosition {
  type?: string;
  /** header/footer and footnote pictures live in their own coordinate spaces and are not supported */
  headerFooter?: unknown;
  noteRef?: unknown;
}

interface PictureProps {
  description?: unknown;
  width?: unknown;
  height?: unknown;
}

export interface PictureReadWasm {
  getPictureProperties(sec: number, ppi: number, ci: number): PictureProps;
  getCellPicturePropertiesByPath?(sec: number, ppi: number, cellPath: CellPathEntry[], ci: number): PictureProps;
}

export interface PictureOpWasm {
  assignPictureImage(
    sec: number, ppi: number, cellPathJson: string, ci: number,
    data: Uint8Array, naturalWidthPx: number, naturalHeightPx: number, extension: string,
  ): { ok?: boolean } | unknown;
  setPictureProperties(sec: number, ppi: number, ci: number, props: Record<string, unknown>): { ok?: boolean } | unknown;
  setCellPicturePropertiesByPath?(
    sec: number, ppi: number, cellPath: CellPathEntry[], ci: number, props: Record<string, unknown>,
  ): { ok?: boolean } | unknown;
}

export interface PictureSpecInputHandler {
  getSelectedPictureRef?(): SelectedPictureRef | null;
  getPosition?(): { sectionIndex: number; paragraphIndex: number; charOffset: number };
  executeOperation(desc: {
    kind: 'snapshot';
    operationType: string;
    operation: (wasm: PictureOpWasm) => DocPosition | null;
  }): void;
}

export interface PictureSpecDeps {
  wasm: PictureReadWasm;
  getInputHandler(): PictureSpecInputHandler | null;
}

export interface SelectedPictureSpec {
  spec: GraphicSpec;
  position: PicturePosition;
}

function hasCellPath(position: PicturePosition): position is PicturePosition & { cellPath: CellPathEntry[] } {
  return Array.isArray(position.cellPath) && position.cellPath.length > 0;
}

function isIndex(value: unknown): value is number {
  return typeof value === 'number' && Number.isInteger(value) && value >= 0;
}

function toPosition(ref: SelectedPictureRef): PicturePosition | null {
  if (ref.type !== 'image' || ref.headerFooter || ref.noteRef) return null;
  if (!isIndex(ref.sec) || !isIndex(ref.ppi) || !isIndex(ref.ci)) return null;
  const position: PicturePosition = { sec: ref.sec, ppi: ref.ppi, ci: ref.ci };
  if (Array.isArray(ref.cellPath) && ref.cellPath.length > 0) position.cellPath = ref.cellPath;
  return position;
}

function readProps(wasm: PictureReadWasm, position: PicturePosition): PictureProps | null {
  try {
    if (hasCellPath(position)) {
      return wasm.getCellPicturePropertiesByPath?.(position.sec, position.ppi, position.cellPath, position.ci) ?? null;
    }
    return wasm.getPictureProperties(position.sec, position.ppi, position.ci);
  } catch {
    return null;
  }
}

/** The spec carried by the currently selected picture, or null (nothing selected, plain picture, damaged carrier). */
export function readSelectedPictureSpec(deps: PictureSpecDeps): SelectedPictureSpec | null {
  try {
    const ref = deps.getInputHandler()?.getSelectedPictureRef?.();
    const position = ref ? toPosition(ref) : null;
    if (!position) return null;
    const spec = decodeGraphicSpec(readProps(deps.wasm, position)?.description);
    return spec ? { spec, position } : null;
  } catch {
    return null;
  }
}

/** The spec carried by the picture at `position` (used to notice that a picture changed while it was being edited). */
export function readPictureSpecAt(deps: PictureSpecDeps, position: PicturePosition): GraphicSpec | null {
  try {
    return decodeGraphicSpec(readProps(deps.wasm, position)?.description);
  } catch {
    return null;
  }
}

export type PictureReplaceFailure = 'no-input-handler' | 'invalid-image' | 'not-found' | 'not-editable' | 'engine-error';

export type PictureReplaceResult =
  | { ok: true; position: PicturePosition; specCarried: boolean }
  | { ok: false; reason: PictureReplaceFailure; message?: string };

function numberOr(value: unknown, fallback: number): number {
  return typeof value === 'number' && Number.isFinite(value) && value > 0 ? value : fallback;
}

/** Keeps the width the user arranged, follows the new bitmap's aspect ratio for the height. */
function nextSize(before: PictureProps, pixels: { width: number; height: number }): { width: number; height: number } {
  const width = Math.round(numberOr(before.width, pixels.width * 75));
  return { width, height: Math.max(1, Math.round((width * pixels.height) / pixels.width)) };
}

/**
 * The description after a re-edit. The summary of the NEW content wins (doc-03: the old first line kept describing
 * the previous diagram / chart to screen readers and in the exported alt text); the previous first line is only the
 * fallback for callers that have no summary.
 */
function describeAfter(before: PictureProps, spec: GraphicSpec, summary?: string): { text: string; specCarried: boolean } {
  const previous = typeof before.description === 'string' ? stripGraphicCarrier(before.description) : '';
  const fresh = summary?.trim();
  const first = fresh ? fresh : (previous.split('\n')[0] ?? '');
  const encoded = encodeGraphicSpec(spec, first);
  return encoded ? { text: encoded, specCarried: true } : { text: fresh ? first : previous, specCarried: false };
}

function applyProps(op: PictureOpWasm, position: PicturePosition, props: Record<string, unknown>): void {
  const result = hasCellPath(position)
    ? op.setCellPicturePropertiesByPath?.(position.sec, position.ppi, position.cellPath, position.ci, props)
    : op.setPictureProperties(position.sec, position.ppi, position.ci, props);
  if (result === undefined || (result as { ok?: boolean }).ok === false) throw new Error('setPictureProperties failed');
}

/**
 * Replaces bitmap and spec of an existing picture. One snapshot operation: one Ctrl+Z restores the
 * previous bitmap, size and spec; any failing step rolls everything back.
 */
export function replacePictureWithPng(
  deps: PictureSpecDeps,
  position: PicturePosition,
  png: Uint8Array,
  spec: GraphicSpec,
  summary?: string,
): PictureReplaceResult {
  const ih = deps.getInputHandler();
  if (!ih) return { ok: false, reason: 'no-input-handler' };
  const pixels = pngDimensions(png);
  if (!pixels) return { ok: false, reason: 'invalid-image' };
  const before = readProps(deps.wasm, position);
  if (!before) return { ok: false, reason: 'not-found' };

  const size = nextSize(before, pixels);
  const description = describeAfter(before, spec, summary);
  const cellPathJson = hasCellPath(position) ? JSON.stringify(position.cellPath) : '';
  const state = { done: false };

  const operation = (op: PictureOpWasm): DocPosition => {
    const assigned = op.assignPictureImage(
      position.sec, position.ppi, cellPathJson, position.ci, png, pixels.width, pixels.height, 'png',
    );
    if ((assigned as { ok?: boolean } | null)?.ok === false) throw new Error('assignPictureImage failed');
    applyProps(op, position, { ...size, description: description.text, cropLeft: 0, cropTop: 0, cropRight: 0, cropBottom: 0 });
    state.done = true;
    return ih.getPosition?.() ?? { sectionIndex: position.sec, paragraphIndex: position.ppi, charOffset: 0 };
  };

  try {
    ih.executeOperation({ kind: 'snapshot', operationType: 'assignPictureImage', operation });
  } catch (error) {
    return { ok: false, reason: 'engine-error', message: error instanceof Error ? error.message : String(error) };
  }
  return state.done ? { ok: true, position, specCarried: description.specCarried } : { ok: false, reason: 'not-editable' };
}
