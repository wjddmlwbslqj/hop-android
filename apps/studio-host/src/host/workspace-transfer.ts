/**
 * Cross-workspace hand-over types and a tiny registry (`WorkspaceTransferHub`).
 *
 * Workspaces (document, sheet, slides) never import each other. A sender calls
 * `hub.send(kind, payload)`; whichever workspace owns the kind registered a receiver for it.
 * Read-only questions ("what is selected in the sheet?") use `hub.query(kind)`.
 *
 * The hub is deliberately dumb: no queueing, no persistence, no logging of payloads
 * (they can contain document text).
 */
import type { DocxDocument } from '../core/docx/docx-model';
import type { PresentationDeck } from '../presentation/model/slide-model';
import type { GraphicSpec } from './graphic-spec/graphic-spec-codec';

export type TableCellAlign = 'left' | 'center' | 'right';

/** The VISIBLE (formatted) text of a sheet range plus the few styles slide/doc tables can keep. */
export interface TableSnapshotCell {
  text: string;
  bg?: string;
  color?: string;
  bold?: boolean;
  align?: TableCellAlign;
}

export interface TableSnapshot {
  rows: number;
  cols: number;
  cells: TableSnapshotCell[][];
}

export type TransferChartKind = 'column' | 'bar' | 'line' | 'area' | 'pie' | 'doughnut';

export interface TransferChartSeries {
  name: string;
  values: number[];
  color?: string;
}

/**
 * Minimal local chart description (plain JSON, no model imports). A later worker adds an adapter to
 * `src/charts/chart-spec.ts`; until then this is the contract between sheet, slides and document.
 */
export interface ChartSpecLike {
  kind: TransferChartKind;
  title?: string;
  categories: string[];
  series: TransferChartSeries[];
  showLegend?: boolean;
}

export interface ChartTransfer {
  spec: ChartSpecLike;
  /** where the data came from, for toasts only (e.g. sheet name) */
  sourceLabel?: string;
  /** the sender capped the data (categories / series kept); receivers show a notice (jr-05) */
  truncated?: { categories?: number; series?: number };
}

/** A rendered graphic ready to land at the document cursor (side canvas / chart instance). */
export interface DocGraphicTransfer {
  png: Uint8Array;
  widthPx: number;
  heightPx: number;
  /** re-edit carrier; omitted when the graphic cannot be re-edited */
  spec?: GraphicSpec;
  /** human readable summary line for the picture description */
  altText?: string;
}

export interface DeckOpenTransfer {
  deck: PresentationDeck;
  /** File name the new deck should carry (e.g. "Plan.pptx"); receivers fall back to `deck.title`. */
  name?: string;
}

/** A generated Word document (e.g. the slide handout) to open as a NEW document in the document workspace. */
export interface DocxOpenTransfer {
  document: DocxDocument;
  /** suggested file name, ends with `.docx` */
  fileName: string;
}

export interface SheetSelectionQuery {
  maxRows?: number;
  maxCols?: number;
}

export interface TransferPayloadMap {
  'slide.table': TableSnapshot;
  'slide.chart': ChartTransfer;
  'doc.chart': ChartTransfer;
  'doc.graphic': DocGraphicTransfer;
  'deck.open': DeckOpenTransfer;
  'doc.open-docx': DocxOpenTransfer;
}

export interface QueryMap {
  'sheet.requestSelection': { args: SheetSelectionQuery | undefined; result: TableSnapshot | null };
  /** The chart the sheet would send now (selected chart, else the selection as an ad-hoc chart). */
  'sheet.requestChart': { args: undefined; result: ChartTransfer | null };
}

export type WorkspaceTransferKind = keyof TransferPayloadMap;
export type WorkspaceQueryKind = keyof QueryMap;

export const WORKSPACE_TRANSFER_KINDS: readonly WorkspaceTransferKind[] = [
  'slide.table',
  'slide.chart',
  'doc.chart',
  'doc.graphic',
  'deck.open',
  'doc.open-docx',
];

export type TransferFailure = 'no-receiver' | 'rejected' | 'receiver-error';
export type TransferResult = { ok: true } | { ok: false; reason: TransferFailure };

/** A receiver returns `false` (or resolves to `false`) to refuse the payload; anything else accepts. */
export type TransferReceiver<K extends WorkspaceTransferKind> = (
  payload: TransferPayloadMap[K],
) => void | boolean | Promise<void | boolean>;

export type QueryHandler<K extends WorkspaceQueryKind> = (args: QueryMap[K]['args']) => QueryMap[K]['result'];

export interface WorkspaceTransferHub {
  /** The most recent registration for a kind wins; the returned function removes only that registration. */
  registerReceiver<K extends WorkspaceTransferKind>(kind: K, receiver: TransferReceiver<K>): () => void;
  hasReceiver(kind: WorkspaceTransferKind): boolean;
  send<K extends WorkspaceTransferKind>(kind: K, payload: TransferPayloadMap[K]): Promise<TransferResult>;
  registerQuery<K extends WorkspaceQueryKind>(kind: K, handler: QueryHandler<K>): () => void;
  hasQuery(kind: WorkspaceQueryKind): boolean;
  /** Returns null when nobody answers or the handler throws. */
  query<K extends WorkspaceQueryKind>(kind: K, args?: QueryMap[K]['args']): QueryMap[K]['result'];
  clear(): void;
}

interface Entry<F> {
  fn: F;
}

function register<F>(stacks: Map<string, Entry<F>[]>, kind: string, fn: F): () => void {
  const entry: Entry<F> = { fn };
  const stack = stacks.get(kind) ?? [];
  stack.push(entry);
  stacks.set(kind, stack);
  return () => {
    const current = stacks.get(kind);
    if (!current) return;
    const index = current.indexOf(entry);
    if (index >= 0) current.splice(index, 1);
    if (current.length === 0) stacks.delete(kind);
  };
}

function top<F>(stacks: Map<string, Entry<F>[]>, kind: string): F | null {
  const stack = stacks.get(kind);
  return stack && stack.length > 0 ? stack[stack.length - 1].fn : null;
}

export function createWorkspaceTransferHub(): WorkspaceTransferHub {
  const receivers = new Map<string, Entry<(payload: never) => unknown>[]>();
  const queries = new Map<string, Entry<(args: never) => unknown>[]>();

  return {
    registerReceiver: (kind, receiver) => register(receivers, kind, receiver as (payload: never) => unknown),
    hasReceiver: (kind) => top(receivers, kind) !== null,
    async send(kind, payload) {
      const receiver = top(receivers, kind) as ((p: typeof payload) => unknown) | null;
      if (!receiver) return { ok: false, reason: 'no-receiver' };
      try {
        const outcome = await receiver(payload);
        return outcome === false ? { ok: false, reason: 'rejected' } : { ok: true };
      } catch {
        return { ok: false, reason: 'receiver-error' };
      }
    },
    registerQuery: (kind, handler) => register(queries, kind, handler as (args: never) => unknown),
    hasQuery: (kind) => top(queries, kind) !== null,
    query(kind, args) {
      const handler = top(queries, kind) as ((a: typeof args) => unknown) | null;
      if (!handler) return null as never;
      try {
        return handler(args) as never;
      } catch {
        return null as never;
      }
    },
    clear() {
      receivers.clear();
      queries.clear();
    },
  };
}

/** Process-wide hub used by main.ts glue; tests create their own with `createWorkspaceTransferHub()`. */
export const workspaceTransferHub: WorkspaceTransferHub = createWorkspaceTransferHub();

const MAX_TABLE_ROWS = 500;
const MAX_TABLE_COLS = 52;

/** Structural sanity check (rectangular, within grid limits, string text). Never throws. */
export function isTableSnapshot(value: unknown): value is TableSnapshot {
  if (typeof value !== 'object' || value === null) return false;
  const snap = value as Partial<TableSnapshot>;
  if (!Number.isInteger(snap.rows) || !Number.isInteger(snap.cols)) return false;
  const rows = snap.rows as number;
  const cols = snap.cols as number;
  if (rows < 1 || cols < 1 || rows > MAX_TABLE_ROWS || cols > MAX_TABLE_COLS) return false;
  if (!Array.isArray(snap.cells) || snap.cells.length !== rows) return false;
  return snap.cells.every(
    (row) => Array.isArray(row) && row.length === cols && row.every((cell) => typeof cell?.text === 'string'),
  );
}

/** Crops a snapshot to at most `maxRows` x `maxCols` (keeps the top-left block). */
export function clampTableSnapshot(
  snapshot: TableSnapshot,
  limits: { maxRows?: number; maxCols?: number } = {},
): TableSnapshot {
  const rows = Math.max(1, Math.min(snapshot.rows, limits.maxRows ?? snapshot.rows));
  const cols = Math.max(1, Math.min(snapshot.cols, limits.maxCols ?? snapshot.cols));
  if (rows === snapshot.rows && cols === snapshot.cols) return snapshot;
  return { rows, cols, cells: snapshot.cells.slice(0, rows).map((row) => row.slice(0, cols)) };
}

/** Structural view of the sheet engine's `SheetTableSnapshot` (kept structural to avoid coupling). */
export interface SheetSnapshotLike {
  rows: number;
  cols: number;
  cells: Array<Array<{
    text: string;
    bold?: boolean;
    color?: string;
    bg?: string;
    hAlign?: TableCellAlign;
  }>>;
}

/** Drops everything a slide/doc table cannot keep (formulas, merges, italics, font sizes). */
export function tableSnapshotFromSheet(snapshot: SheetSnapshotLike): TableSnapshot {
  return {
    rows: snapshot.rows,
    cols: snapshot.cols,
    cells: snapshot.cells.map((row) =>
      row.map((cell) => {
        const out: TableSnapshotCell = { text: cell.text };
        if (cell.bg) out.bg = cell.bg;
        if (cell.color) out.color = cell.color;
        if (cell.bold) out.bold = true;
        if (cell.hAlign) out.align = cell.hAlign;
        return out;
      }),
    ),
  };
}
