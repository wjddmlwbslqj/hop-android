/**
 * Single mount point for the cross-workspace bridges (document <-> sheet <-> slides).
 *
 * main.ts calls `mountAppBridges` ONCE with lazy getters (the editor, the wasm bridge and the
 * document format all change over the app's lifetime, so nothing is captured at mount time) and
 * keeps no other bridge logic. Later workers extend `AppBridges` here instead of growing main.ts.
 * Anything that needs a bridge reads it with `getAppBridges()`.
 */
import { startAppModeObserver, getAppMode, onAppModeChange, type AppMode, type AppModeChange } from './app-mode';
import { insertPngAtCursor, type PngInsertDeps, type PngInsertRequest, type PngInsertResult } from './doc-image-insert';
import {
  readPictureSpecAt,
  readSelectedPictureSpec,
  replacePictureWithPng,
  type PictureReplaceResult,
  type PictureSpecDeps,
  type PicturePosition,
  type SelectedPictureSpec,
} from './doc-picture-spec';
import type { GraphicSpec } from '../graphic-spec/graphic-spec-codec';
import { mountSlideBridge, type SlideBridge, type SlideBridgeHost } from './slide-bridge';
import { trackWorkspaceVisits, type WorkspaceVisits } from './workspace-visits';
import { workspaceTransferHub, type WorkspaceTransferHub } from '../workspace-transfer';
import { t } from '../../hop-i18n';
import { CHART_CANVAS } from '../../presentation/side-canvas/canvas-chart-spec';
import { choosePngScale } from '../../presentation/side-canvas/canvas-raster';
// static: the slide renderer is in the initial bundle anyway (slide canvas, side canvas), a dynamic import only made
// the bundler warn (INEFFECTIVE_DYNAMIC_IMPORT) without splitting anything (wire-11)
import { renderChartSpecToPngBytes } from '../../presentation/ui/slide-shapes-svg';
import { createDocCanvasBridge, type DocCanvasBridge, type DocCanvasBridgeDeps } from './doc-canvas-bridge';
import { documentTokenOf } from './document-token';
import { showToastLater } from './toast-later';

export interface AppBridgeHostDeps {
  /** the upstream WasmBridge (document may not be loaded yet) */
  getWasm(): unknown;
  /** the editor's InputHandler, or null before the first document opens */
  getInputHandler(): unknown;
  /** Id of the open document that survives switching away and back (the active tab); null when unknown */
  getDocumentIdentity?(): string | null;
  /** 'hwp' | 'hwpx' | 'docx'; defaults to `#studio-root[data-doc-format]` */
  getDocumentFormat?(): string | null | undefined;
  /** the slide workspace host (lazy: assigned after the bridges are wired); enables the slide receivers */
  getSlideHost?(): SlideBridgeHost | null;
  /** switch the UI to the slides workspace */
  showSlides?(): void;
}

export interface DocGraphicsBridge {
  /** Insert a rendered PNG at the real caret (one undo step). */
  insertPng(request: PngInsertRequest): PngInsertResult;
  /** The re-edit spec of the selected picture, if it carries one. */
  readSelectedPictureSpec(): SelectedPictureSpec | null;
  /** The spec carried by the picture at `position` (null when it has none or the picture is gone). */
  readPictureSpecAt(position: PicturePosition): GraphicSpec | null;
  /** Swap bitmap + spec (+ the alt-text summary of the new content) of an existing picture (one undo step). */
  replacePicture(position: PicturePosition, png: Uint8Array, spec: GraphicSpec, summary?: string): PictureReplaceResult;
  /**
   * Names the open document so a pane can tell it from another one (doc-07): the tab it lives in, which
   * outlasts switching away and back, else the engine's document generation; null when unknown.
   */
  documentToken(): string | null;
  /** Give the keyboard focus back to the page without moving the caret (doc-02). */
  focusEditor(): void;
}

export interface AppBridges {
  readonly docGraphics: DocGraphicsBridge;
  /** Diagram / chart pictures: insert, re-edit in place, and the `doc.chart` / `doc.graphic` hub receivers. */
  readonly docCanvas: DocCanvasBridge;
  readonly transfer: WorkspaceTransferHub;
  readonly appMode: {
    get(): AppMode;
    onChange(callback: (change: AppModeChange) => void): () => void;
  };
  /** which workspaces the user has been in (the sheet boots with a sample workbook they never "opened") */
  readonly visits: WorkspaceVisits;
}

function formatFromDom(): string | null {
  if (typeof document === 'undefined') return null;
  return document.getElementById('studio-root')?.dataset.docFormat ?? null;
}

/** The structural types of this folder are narrower than the upstream classes; the casts live here only. */
function docGraphicsBridge(host: AppBridgeHostDeps): DocGraphicsBridge {
  const insertDeps = (): PngInsertDeps | null => {
    const wasm = host.getWasm() as PngInsertDeps['wasm'] | null;
    if (!wasm) return null;
    return {
      wasm,
      getInputHandler: () => (host.getInputHandler() ?? null) as ReturnType<PngInsertDeps['getInputHandler']>,
      getDocumentFormat: () => (host.getDocumentFormat ? host.getDocumentFormat() : formatFromDom()),
    };
  };
  const pictureDeps = (): PictureSpecDeps | null => {
    const wasm = host.getWasm() as PictureSpecDeps['wasm'] | null;
    if (!wasm) return null;
    return {
      wasm,
      getInputHandler: () => (host.getInputHandler() ?? null) as ReturnType<PictureSpecDeps['getInputHandler']>,
    };
  };
  return {
    insertPng(request) {
      const deps = insertDeps();
      return deps ? insertPngAtCursor(deps, request) : { ok: false, reason: 'no-document' };
    },
    readSelectedPictureSpec() {
      const deps = pictureDeps();
      return deps ? readSelectedPictureSpec(deps) : null;
    },
    readPictureSpecAt(position) {
      const deps = pictureDeps();
      return deps ? readPictureSpecAt(deps, position) : null;
    },
    replacePicture(position, png, spec, summary) {
      const deps = pictureDeps();
      return deps ? replacePictureWithPng(deps, position, png, spec, summary) : { ok: false, reason: 'no-input-handler' };
    },
    documentToken() {
      const generation = (host.getWasm() as { documentGeneration?: unknown } | null)?.documentGeneration;
      return documentTokenOf(host.getDocumentIdentity?.(), generation);
    },
    focusEditor() {
      try {
        (host.getInputHandler() as { focus?: () => void } | null)?.focus?.();
      } catch {
        // focus is a courtesy; a failing editor must not turn a finished insert into an error
      }
    },
  };
}

let mounted: AppBridges | null = null;
let slideBridge: SlideBridge | null = null;

function disposeMounted(): void {
  slideBridge?.dispose();
  slideBridge = null;
  mounted?.docCanvas.dispose();
  mounted?.visits.dispose();
}

async function renderChartPng(spec: Parameters<DocCanvasBridgeDeps['renderChartPng']>[0]) {
  const size = { width: CHART_CANVAS.w, height: CHART_CANVAS.h };
  const result = await renderChartSpecToPngBytes(spec, { ...size, scale: choosePngScale(CHART_CANVAS), frame: true });
  return { bytes: result.bytes, logicalWidth: size.width, logicalHeight: size.height };
}

export function mountAppBridges(host: AppBridgeHostDeps): AppBridges {
  disposeMounted();
  startAppModeObserver();
  const docGraphics = docGraphicsBridge(host);
  const { getSlideHost, showSlides } = host;
  if (getSlideHost && showSlides) slideBridge = mountSlideBridge({ getSlideHost, showSlides });
  mounted = {
    docGraphics,
    docCanvas: createDocCanvasBridge({
      graphics: docGraphics,
      hub: workspaceTransferHub,
      hasDocument: () => ((host.getWasm() as { pageCount?: number } | null)?.pageCount ?? 0) > 0,
      notify: showToastLater,
      t,
      renderChartPng,
    }),
    transfer: workspaceTransferHub,
    appMode: { get: () => getAppMode(), onChange: onAppModeChange },
    visits: trackWorkspaceVisits(),
  };
  return mounted;
}

/** The mounted bridges, or null before `mountAppBridges` ran (e.g. in unit tests). */
export function getAppBridges(): AppBridges | null {
  return mounted;
}

/** Test helper: forget the mounted bridges. */
export function resetAppBridgesForTests(): void {
  disposeMounted();
  mounted = null;
}
