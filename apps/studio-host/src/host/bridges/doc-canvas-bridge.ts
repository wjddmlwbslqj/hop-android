/**
 * Document side of the side canvas (diagram / chart pictures).
 *
 * Everything that touches the document goes through the injected `graphics` port (insert, read, replace), so this file
 * is plain logic: choose carrier or no carrier, insert or replace in place, tell the user what happened. It also
 * registers the hub receivers `doc.chart` and `doc.graphic`, so other workspaces can drop a chart or a finished graphic
 * at the document cursor without knowing anything about the document engine.
 *
 * It never imports `@upstream/*`: the editor objects stay behind the port.
 */
import type { ChartSpec } from '../../charts/chart-spec';
import { chartSummary } from '../../presentation/side-canvas/canvas-alt-text';
import { chartLikeToSpec, chartToGraphicSpec, hasChartData } from '../../presentation/side-canvas/canvas-chart-spec';
import { decideCarrier } from '../../presentation/side-canvas/canvas-spec';
import type { GraphicSpec } from '../graphic-spec/graphic-spec-codec';
import type { WorkspaceTransferHub } from '../workspace-transfer';
import type { PngInsertRequest, PngInsertResult } from './doc-image-insert';
import type { PictureReplaceResult, PicturePosition, SelectedPictureSpec } from './doc-picture-spec';

/** What the bridge needs from the document engine. `DocGraphicsBridge` satisfies it. */
export interface DocGraphicsPort {
  insertPng(request: PngInsertRequest): PngInsertResult;
  readSelectedPictureSpec(): SelectedPictureSpec | null;
  readPictureSpecAt(position: PicturePosition): GraphicSpec | null;
  replacePicture(position: PicturePosition, png: Uint8Array, spec: GraphicSpec, summary?: string): PictureReplaceResult;
  documentToken?(): string | null;
  focusEditor?(): void;
}

export interface GraphicEditTarget {
  spec: GraphicSpec;
  position: PicturePosition;
  /** identifies the spec the picture carried when editing began; a changed picture is not overwritten blindly */
  fingerprint: string;
}

export interface GraphicCommit {
  /** the graphic, rendered */
  png: Uint8Array;
  /** logical size: the picture is placed at 75 HU per unit and scaled down to the text width */
  widthPx: number;
  heightPx: number;
  /** re-edit carrier; omitted for graphics that cannot be re-edited */
  spec?: GraphicSpec;
  summary?: string;
  /** set when an existing picture is being edited */
  target?: GraphicEditTarget | null;
}

export type CommitFailure = 'no-document' | 'not-editable' | 'failed';
export type CommitOutcome =
  | { ok: true; mode: 'inserted' | 'updated'; reeditable: boolean | null }
  | { ok: false; reason: CommitFailure };

export interface RenderedChart {
  bytes: Uint8Array;
  logicalWidth: number;
  logicalHeight: number;
}

export interface DocCanvasBridgeDeps {
  graphics: DocGraphicsPort;
  hub: WorkspaceTransferHub;
  hasDocument(): boolean;
  /** toast; the bridge only passes already translated text */
  notify(message: string): void;
  t(key: string, params?: Record<string, string | number>): string;
  renderChartPng(spec: ChartSpec): Promise<RenderedChart>;
}

export interface DocCanvasBridge {
  hasDocument(): boolean;
  /** The selected picture's re-edit spec with its position, or null. */
  readEditTarget(): GraphicEditTarget | null;
  /** Identity of the open document: differs once another document is opened or switched to (doc-07). */
  documentToken(): string | null;
  /** Give the keyboard focus back to the page after the pane closed (doc-02). */
  focusEditor(): void;
  /** Insert a new graphic at the caret, or replace the target picture in place. Shows the toasts. */
  commitGraphic(commit: GraphicCommit): CommitOutcome;
  /** Render a chart and commit it as a chart picture. */
  commitChart(chart: ChartSpec, target?: GraphicEditTarget | null): Promise<CommitOutcome>;
  dispose(): void;
}

/** FNV-1a over the spec JSON: cheap, deterministic, enough to notice that a picture was changed meanwhile. */
export function fingerprintSpec(spec: GraphicSpec): string {
  const json = JSON.stringify(spec);
  let hash = 0x811c9dc5;
  for (let i = 0; i < json.length; i += 1) {
    hash ^= json.charCodeAt(i);
    hash = Math.imul(hash, 0x01000193) >>> 0;
  }
  return hash.toString(16).padStart(8, '0');
}

export function toEditTarget(selected: SelectedPictureSpec): GraphicEditTarget {
  return { spec: selected.spec, position: selected.position, fingerprint: fingerprintSpec(selected.spec) };
}

type Mode = 'inserted' | 'updated';

export function createDocCanvasBridge(deps: DocCanvasBridgeDeps): DocCanvasBridge {
  const { graphics, notify, t } = deps;
  const kindOf = (spec: GraphicSpec | undefined): 'diagram' | 'chart' => (spec?.kind === 'chart' ? 'chart' : 'diagram');

  const successText = (mode: Mode, kind: 'diagram' | 'chart'): string => {
    if (mode === 'updated') return t(kind === 'chart' ? 'hop.docCanvas.toast.updatedChart' : 'hop.docCanvas.toast.updated');
    return t(kind === 'chart' ? 'hop.docCanvas.toast.insertedChart' : 'hop.docCanvas.toast.inserted');
  };

  const failure = (reason: CommitFailure): CommitOutcome => {
    const key = reason === 'no-document'
      ? 'hop.docCanvas.toast.noDocument'
      : reason === 'not-editable' ? 'hop.docCanvas.toast.notEditable' : 'hop.docCanvas.toast.insertFailed';
    notify(t(key));
    return { ok: false, reason };
  };

  /** The spec only travels with the picture when it fits the carrier caps; otherwise a plain picture is inserted. */
  const carrierFor = (commit: GraphicCommit): { spec: GraphicSpec | undefined; lost: boolean } => {
    if (!commit.spec) return { spec: undefined, lost: false };
    const decision = decideCarrier(commit.spec, commit.summary);
    return decision.carrier ? { spec: commit.spec, lost: false } : { spec: undefined, lost: true };
  };

  const insertNew = (commit: GraphicCommit, fallback: boolean): CommitOutcome => {
    const carrier = carrierFor(commit);
    const result = graphics.insertPng({
      png: commit.png,
      widthPx: commit.widthPx,
      heightPx: commit.heightPx,
      altText: commit.summary,
      ...(carrier.spec ? { spec: carrier.spec } : {}),
    });
    if (!result.ok) return failure(result.reason === 'no-document' ? 'no-document' : result.reason === 'not-editable' ? 'not-editable' : 'failed');
    const kind = kindOf(commit.spec);
    const lost = carrier.lost || result.specCarried === false;
    // "inserted as a plain picture, not editable again" already says that it was inserted
    if (fallback) notify(t('hop.docCanvas.toast.editTargetGone'));
    else if (result.anchor === 'below-table') notify(t('hop.docCanvas.toast.insertedBelowTable'));
    // doc-08: no usable caret in the body (header / footer / footnote / nothing) -> say where it went
    else if (result.anchor === 'document-end') notify(t('hop.docInsertNotices.atEnd'));
    else if (!lost) notify(successText('inserted', kind));
    if (lost) notify(t('hop.docCanvas.toast.notReeditable'));
    return { ok: true, mode: 'inserted', reeditable: commit.spec ? !lost : null };
  };

  const replaceExisting = (commit: GraphicCommit, target: GraphicEditTarget, spec: GraphicSpec): CommitOutcome | null => {
    const current = graphics.readPictureSpecAt(target.position);
    if (!current || fingerprintSpec(current) !== target.fingerprint) return null;
    const result = graphics.replacePicture(target.position, commit.png, spec, commit.summary);
    if (!result.ok) return result.reason === 'not-found' ? null : failure(result.reason === 'not-editable' ? 'not-editable' : 'failed');
    notify(successText('updated', kindOf(spec)));
    if (!result.specCarried) notify(t('hop.docCanvas.toast.notReeditable'));
    return { ok: true, mode: 'updated', reeditable: result.specCarried };
  };

  const commitGraphic = (commit: GraphicCommit): CommitOutcome => {
    if (!deps.hasDocument()) return failure('no-document');
    if (commit.target && commit.spec) {
      const replaced = replaceExisting(commit, commit.target, commit.spec);
      return replaced ?? insertNew(commit, true);
    }
    return insertNew(commit, false);
  };

  const commitChart = async (chart: ChartSpec, target?: GraphicEditTarget | null): Promise<CommitOutcome> => {
    if (!deps.hasDocument()) return failure('no-document');
    if (!hasChartData(chart)) {
      notify(t('hop.docCanvas.toast.chartEmpty'));
      return { ok: false, reason: 'failed' };
    }
    let rendered: RenderedChart;
    try {
      rendered = await deps.renderChartPng(chart);
    } catch {
      notify(t('hop.docCanvas.toast.renderFailed'));
      return { ok: false, reason: 'failed' };
    }
    return commitGraphic({
      png: rendered.bytes,
      widthPx: rendered.logicalWidth,
      heightPx: rendered.logicalHeight,
      spec: chartToGraphicSpec(chart),
      summary: chartSummary(t('hop.docCanvas.alt.chart'), chart),
      target,
    });
  };

  const unregister = [
    deps.hub.registerReceiver('doc.chart', async (payload) => {
      const chart = chartLikeToSpec(payload.spec);
      if (!chart) {
        notify(t('hop.docCanvas.toast.chartEmpty'));
        return false;
      }
      const outcome = await commitChart(chart);
      return outcome.ok;
    }),
    deps.hub.registerReceiver('doc.graphic', (payload) => {
      const outcome = commitGraphic({
        png: payload.png,
        widthPx: payload.widthPx,
        heightPx: payload.heightPx,
        spec: payload.spec,
        summary: payload.altText,
      });
      return outcome.ok;
    }),
  ];

  return {
    hasDocument: () => deps.hasDocument(),
    documentToken: () => graphics.documentToken?.() ?? null,
    focusEditor: () => graphics.focusEditor?.(),
    readEditTarget() {
      const selected = graphics.readSelectedPictureSpec();
      return selected ? toEditTarget(selected) : null;
    },
    commitGraphic,
    commitChart,
    dispose() {
      for (const off of unregister) off();
    },
  };
}
