/**
 * Insert a rendered PNG (slide image, side-canvas diagram, chart) at the REAL document cursor.
 *
 * Replaces the old anti-pattern in main.ts (raw `insertPicture` on section 0, no undo, manual dirty and
 * reload). The whole edit runs inside ONE `inputHandler.executeOperation({kind:'snapshot'})`, so
 *  - one Ctrl+Z removes the picture (and any paragraph split made for it),
 *  - the document-changed event is emitted by the editor itself (HOP's dirty tracking listens to it),
 *  - a failing step rolls the whole snapshot back.
 * Works for Hangul and Word flavours alike (same engine). For DOCX, `own-paragraph` placement makes the
 * picture the only content of its paragraph, because the DOCX exporter writes images at the END of their
 * paragraph.
 */
import { encodeGraphicSpec, type GraphicSpec } from '../graphic-spec/graphic-spec-codec';
import { bodyAreaFromPageDef, fitImageToBody, looksLikePng, mmToHu } from './doc-image-geometry';
import {
  prepareOwnParagraph,
  resolveInsertAnchor,
  type AnchorKind,
  type InsertCursorPos,
  type ParagraphSplitter,
  type PictureTarget,
} from './doc-image-anchor';

export type PngPlacement = 'inline' | 'own-paragraph';

export interface PngInsertRequest {
  png: Uint8Array;
  widthPx: number;
  heightPx: number;
  /** extra cap on the picture width (the page text width always applies) */
  maxWidthMm?: number;
  /** re-edit carrier (decision D5); stored in the picture description */
  spec?: GraphicSpec;
  /** human readable first line of the description / alt text */
  altText?: string;
  /** default: 'own-paragraph' for DOCX documents, 'inline' otherwise */
  placement?: PngPlacement;
}

export interface InsertedPicture {
  sec: number;
  ppi: number;
  ci: number;
}

export type PngInsertFailure = 'no-document' | 'no-input-handler' | 'invalid-image' | 'not-editable' | 'engine-error';

export type PngInsertResult =
  | {
      ok: true;
      picture: InsertedPicture;
      anchor: AnchorKind;
      /** null when no spec was requested, false when it could not be embedded (too large / invalid) */
      specCarried: boolean | null;
    }
  | { ok: false; reason: PngInsertFailure; message?: string };

export interface PictureInsertResult {
  ok?: boolean;
  paraIdx?: number;
  controlIdx?: number;
  logicalOffset?: number;
}

/** What the snapshot operation may call. The editor passes its real WasmBridge here. */
export interface PngOpWasm extends ParagraphSplitter {
  insertPicture(
    sec: number, para: number, charOffset: number, cellPathJson: string, data: Uint8Array,
    width: number, height: number, naturalWidthPx: number, naturalHeightPx: number,
    extension: string, description: string,
  ): PictureInsertResult;
  setPictureProperties(sec: number, para: number, ci: number, props: Record<string, unknown>): unknown;
}

export interface PngReadWasm {
  pageCount: number;
  getSectionCount?(): number;
  getParagraphCount(sec: number): number;
  getParagraphLength(sec: number, para: number): number;
  /** the editor caret is LOGICAL (inline controls count one); these two let the anchor convert it */
  getLogicalLength?(sec: number, para: number): number;
  logicalToTextOffset?(sec: number, para: number, logicalOffset: number): number;
  getPageDef?(sec: number): unknown;
}

export interface DocPosition {
  sectionIndex: number;
  paragraphIndex: number;
  charOffset: number;
}

export interface PngInsertInputHandler {
  getCursorPosition?(): InsertCursorPos;
  getPosition?(): InsertCursorPos;
  isInSeparateCaretSpace?(): boolean;
  executeOperation(desc: {
    kind: 'snapshot';
    operationType: string;
    operation: (wasm: PngOpWasm) => DocPosition | null;
  }): void;
}

export interface PngInsertDeps {
  wasm: PngReadWasm;
  getInputHandler(): PngInsertInputHandler | null;
  /** 'docx' selects own-paragraph placement by default */
  getDocumentFormat?(): string | null | undefined;
}

function readCursor(ih: PngInsertInputHandler): InsertCursorPos | null {
  try {
    return ih.getCursorPosition?.() ?? ih.getPosition?.() ?? null;
  } catch {
    return null;
  }
}

function describePicture(req: PngInsertRequest): { text: string; specCarried: boolean | null } {
  const summary = req.altText?.trim() ?? '';
  if (!req.spec) return { text: summary, specCarried: null };
  const encoded = encodeGraphicSpec(req.spec, summary);
  return encoded ? { text: encoded, specCarried: true } : { text: summary, specCarried: false };
}

function validate(req: PngInsertRequest): boolean {
  return (
    req.png instanceof Uint8Array && looksLikePng(req.png) &&
    Number.isFinite(req.widthPx) && req.widthPx > 0 && Number.isFinite(req.heightPx) && req.heightPx > 0
  );
}

function sizeFor(deps: PngInsertDeps, sec: number, req: PngInsertRequest): { widthHu: number; heightHu: number } {
  let pageDef: unknown;
  try {
    pageDef = deps.wasm.getPageDef?.(sec);
  } catch {
    pageDef = undefined;
  }
  const maxWidthHu = req.maxWidthMm && req.maxWidthMm > 0 ? mmToHu(req.maxWidthMm) : undefined;
  return fitImageToBody(req.widthPx, req.heightPx, { body: bodyAreaFromPageDef(pageDef), maxWidthHu });
}

/**
 * Where the caret goes: the LOGICAL offset right behind the new picture, exactly what the editor's own picture
 * insert returns. Behind a picture-only paragraph (DOCX own-paragraph placement) that is logical 1, so the next
 * insert resolves to "after it" instead of being clamped in front of it (doc-01 / jr-03).
 *
 * Known limit (doc-04, upstream): with text after an inline picture in the same line, the editor's typing path
 * (InsertTextCommand) addresses TEXT offsets, so characters typed at that caret land one position too far. Every
 * caret behind an inline picture has this property (arrow keys, mouse), not only the one produced here; a caret in
 * front of the picture would avoid it but make consecutive inserts reverse their order, which is worse.
 */
function caretAfterInsert(target: PictureTarget, res: PictureInsertResult): number {
  return typeof res.logicalOffset === 'number' ? res.logicalOffset : target.logical + 1;
}

export function insertPngAtCursor(deps: PngInsertDeps, req: PngInsertRequest): PngInsertResult {
  const ih = deps.getInputHandler();
  if (!ih) return { ok: false, reason: 'no-input-handler' };
  if (deps.wasm.pageCount <= 0) return { ok: false, reason: 'no-document' };
  if (!validate(req)) return { ok: false, reason: 'invalid-image' };

  const anchor = resolveInsertAnchor(deps.wasm, readCursor(ih), ih.isInSeparateCaretSpace?.() === true);
  if (!anchor) return { ok: false, reason: 'no-document' };

  const placement: PngPlacement = req.placement ?? (deps.getDocumentFormat?.() === 'docx' ? 'own-paragraph' : 'inline');
  const size = sizeFor(deps, anchor.sec, req);
  const description = describePicture(req);
  const naturalW = Math.max(1, Math.round(req.widthPx));
  const naturalH = Math.max(1, Math.round(req.heightPx));
  const state: { picture: InsertedPicture | null } = { picture: null };

  const operation = (op: PngOpWasm): DocPosition => {
    const target: PictureTarget = prepareOwnParagraph(op, anchor, placement);
    const res = op.insertPicture(
      anchor.sec, target.para, target.offset, '', req.png, size.widthHu, size.heightHu,
      naturalW, naturalH, 'png', description.text,
    );
    if (!res?.ok || typeof res.controlIdx !== 'number') throw new Error('insertPicture failed');
    const ppi = res.paraIdx ?? target.para;
    op.setPictureProperties(anchor.sec, ppi, res.controlIdx, { treatAsChar: true });
    state.picture = { sec: anchor.sec, ppi, ci: res.controlIdx };
    return { sectionIndex: anchor.sec, paragraphIndex: ppi, charOffset: caretAfterInsert(target, res) };
  };

  try {
    ih.executeOperation({ kind: 'snapshot', operationType: 'insertPicture', operation });
  } catch (error) {
    return { ok: false, reason: 'engine-error', message: error instanceof Error ? error.message : String(error) };
  }
  // The editor refuses operations outside the current edit mode without running them.
  if (!state.picture) return { ok: false, reason: 'not-editable' };
  return { ok: true, picture: state.picture, anchor: anchor.kind, specCarried: description.specCarried };
}
