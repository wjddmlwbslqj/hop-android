/**
 * Mixed picture/shape/table arrange commands (front, forward, backward, back) on top of the
 * rhwp engine. Planning lives in z-order-plan.ts; this module reads the page, executes the plan
 * and checks the resulting paint order. Text wrap is never changed to fake an order.
 */
import {
  comparePaint,
  desiredOrder,
  paintsAtPageLevel,
  planClassReorder,
  planLevels,
  sameOrder,
  type ArrangeItem,
  type ArrangeKind,
  type ArrangeOperation,
} from './z-order-plan';

export type { ArrangeOperation } from './z-order-plan';

export interface ArrangeTargetRef {
  sec: number;
  ppi: number;
  ci: number;
  type: string;
  cellPath?: unknown[];
  headerFooter?: unknown;
  pageIndex?: number;
}

export interface ControlLayoutOrderEntry {
  type: string;
  secIdx?: number;
  paraIdx?: number;
  controlIdx?: number;
  plane?: number;
  zOrder?: number;
  stableIndex?: number[];
  cellPath?: unknown[];
  headerFooter?: unknown;
}

type Props = Record<string, unknown>;

export interface ZOrderWasm {
  pageCount: number;
  getParagraphCount?: (sec: number) => number;
  getPageControlLayout: (pageNum: number) => { controls: ControlLayoutOrderEntry[] };
  getControlTextPositions?: (sec: number, para: number) => number[];
  getPictureProperties?: (sec: number, ppi: number, ci: number) => Props;
  setPictureProperties?: (sec: number, ppi: number, ci: number, props: Props) => unknown;
  getShapeProperties?: (sec: number, ppi: number, ci: number) => Props;
  setShapeProperties?: (sec: number, ppi: number, ci: number, props: Props) => unknown;
  getTableProperties?: (sec: number, ppi: number, ci: number) => Props;
  setTableProperties?: (sec: number, ppi: number, ci: number, props: Props) => unknown;
  applyShapeZOrderPairs?: (sec: number, pairsJson: string) => unknown;
  relocateFloatingPicture?: (
    srcSec: number, srcPara: number, srcCellPathJson: string, srcControl: number,
    dstSec: number, dstPara: number, dstCharOffset: number, dstCellPathJson: string,
    horzOffset: number, vertOffset: number,
  ) => { ok?: boolean; paraIdx?: number; controlIdx?: number };
  doc?: { setControlZOrderAt?: (paraInList: number, controlIndex: number, mode: string) => string };
}

/** Why an arrange command did not (fully) apply; shown to the user by the command layer. */
export type ArrangeReason = 'already' | 'plane' | 'flow' | 'inline' | 'tied' | 'unsupported' | 'mismatch';

export interface ArrangeResult {
  ok: boolean;
  moved: boolean;
  reason?: ArrangeReason;
  /** Where the target lives afterwards (pictures may be re-anchored). */
  ref?: { ppi: number; ci: number };
}

const SHAPE_FAMILY = new Set(['shape', 'group', 'line', 'ole']);

function kindOf(type: string): ArrangeKind | null {
  if (SHAPE_FAMILY.has(type)) return 'shape';
  if (type === 'image') return 'picture';
  return type === 'table' ? 'table' : null;
}

const keyOf = (para: number, ci: number) => `${para}:${ci}`;

export function computeParaInList(wasm: Pick<ZOrderWasm, 'getParagraphCount'>, sec: number, ppi: number): number {
  let offset = 0;
  for (let s = 0; s < sec; s += 1) offset += Number(wasm.getParagraphCount?.(s) ?? 0);
  return offset + ppi;
}

function readProps(wasm: ZOrderWasm, kind: ArrangeKind, sec: number, para: number, ci: number): Props {
  try {
    if (kind === 'shape') return wasm.getShapeProperties?.(sec, para, ci) ?? {};
    if (kind === 'picture') return wasm.getPictureProperties?.(sec, para, ci) ?? {};
    return wasm.getTableProperties?.(sec, para, ci) ?? {};
  } catch {
    return {};
  }
}

/**
 * Floating, top-level objects of one section that the engine stacks at page level, in paint
 * order. Inline objects and objects painted in the body text flow are left out.
 */
export function readArrangeItems(wasm: ZOrderWasm, sec: number, pageIdx: number): ArrangeItem[] {
  const controls = wasm.getPageControlLayout(pageIdx)?.controls ?? [];
  const positions = new Map<number, number[]>();
  const items: ArrangeItem[] = [];
  for (const ctrl of controls) {
    const kind = kindOf(ctrl.type);
    if (!kind || ctrl.secIdx !== sec || ctrl.headerFooter) continue;
    if (Array.isArray(ctrl.cellPath) && ctrl.cellPath.length > 0) continue;
    const para = ctrl.paraIdx ?? -1;
    const ci = ctrl.controlIdx ?? -1;
    if (para < 0 || ci < 0 || items.some((it) => it.para === para && it.ci === ci)) continue;
    const props = readProps(wasm, kind, sec, para, ci);
    if (props.treatAsChar === true || !paintsAtPageLevel(kind, props)) continue;
    if (!positions.has(para)) positions.set(para, wasm.getControlTextPositions?.(sec, para) ?? []);
    items.push({
      key: keyOf(para, ci), kind, para, ci,
      pos: Number(positions.get(para)?.[ci] ?? 0),
      z: Number(ctrl.zOrder ?? 0), plane: Number(ctrl.plane ?? 2),
      paperRelative: kind === 'picture',
    });
  }
  return items.sort(comparePaint);
}

function locateTarget(wasm: ZOrderWasm, ref: ArrangeTargetRef): { pageIdx: number; items: ArrangeItem[] } | null {
  const pages: number[] = [];
  if (typeof ref.pageIndex === 'number' && ref.pageIndex >= 0 && ref.pageIndex < wasm.pageCount) pages.push(ref.pageIndex);
  for (let p = 0; p < wasm.pageCount; p += 1) if (!pages.includes(p)) pages.push(p);
  for (const pageIdx of pages) {
    const items = readArrangeItems(wasm, ref.sec, pageIdx);
    if (items.some((it) => it.para === ref.ppi && it.ci === ref.ci)) return { pageIdx, items };
  }
  return null;
}

/** Why the target is not among the page-level stacked objects. */
function whyNotStacked(wasm: ZOrderWasm, ref: ArrangeTargetRef): ArrangeReason {
  const kind = kindOf(ref.type);
  if (!kind) return 'unsupported';
  const props = readProps(wasm, kind, ref.sec, ref.ppi, ref.ci);
  if (props.treatAsChar === true) return 'inline';
  return Object.keys(props).length > 0 && !paintsAtPageLevel(kind, props) ? 'flow' : 'unsupported';
}

function isPlaneBlocked(items: ArrangeItem[], target: ArrangeItem, op: ArrangeOperation): boolean {
  const up = op === 'front' || op === 'forward';
  return items.some((it) => (up ? it.plane > target.plane : it.plane < target.plane));
}

export interface ArrangePreparation {
  pageIdx: number;
  target: ArrangeItem;
  current: ArrangeItem[];
  desired: ArrangeItem[];
}

/** Read-only check: what the command would do, or why it would do nothing. */
export function prepareArrange(
  wasm: ZOrderWasm,
  ref: ArrangeTargetRef,
  op: ArrangeOperation,
): ArrangePreparation | ArrangeResult {
  if ((ref.cellPath && ref.cellPath.length > 0) || ref.headerFooter) {
    return { ok: false, moved: false, reason: 'unsupported' };
  }
  const located = locateTarget(wasm, ref);
  const target = located?.items.find((it) => it.para === ref.ppi && it.ci === ref.ci);
  if (!located || !target) return { ok: false, moved: false, reason: whyNotStacked(wasm, ref) };
  const current = located.items.filter((it) => it.plane === target.plane);
  const desired = desiredOrder(current, target.key, op) ?? current;
  if (sameOrder(desired, current)) {
    const reason = isPlaneBlocked(located.items, target, op) ? 'plane' : 'already';
    return { ok: true, moved: false, reason };
  }
  return { pageIdx: located.pageIdx, target, current, desired };
}

class AnchorTracker {
  private readonly locations = new Map<string, { para: number; ci: number }>();

  constructor(items: ArrangeItem[]) {
    for (const it of items) this.locations.set(it.key, { para: it.para, ci: it.ci });
  }

  get(key: string): { para: number; ci: number } {
    return { ...(this.locations.get(key) ?? { para: -1, ci: -1 }) };
  }

  keyAt(para: number, ci: number): string | null {
    for (const [key, loc] of this.locations) if (loc.para === para && loc.ci === ci) return key;
    return null;
  }

  moved(key: string, to: { para: number; ci: number }): void {
    const from = this.get(key);
    for (const [k, loc] of this.locations) {
      if (k === key) continue;
      if (loc.para === from.para && loc.ci > from.ci) loc.ci -= 1;
      if (loc.para === to.para && loc.ci >= to.ci) loc.ci += 1;
    }
    this.locations.set(key, { ...to });
  }
}

function runClassCalls(wasm: ZOrderWasm, sec: number, prep: ArrangePreparation, tracker: AnchorTracker): boolean {
  const calls = planClassReorder(prep.desired);
  if (!calls) return false;
  for (const call of calls) {
    const loc = tracker.get(call.key);
    wasm.doc?.setControlZOrderAt?.(computeParaInList(wasm, sec, loc.para), loc.ci, call.mode);
  }
  if (calls.length > 0) touchLayout(wasm, sec, prep.target, tracker);
  return true;
}

/** setControlZOrderAt does not recompose; an empty property write on the target does. */
function touchLayout(wasm: ZOrderWasm, sec: number, target: ArrangeItem, tracker: AnchorTracker): void {
  const loc = tracker.get(target.key);
  try {
    if (target.kind === 'shape') wasm.setShapeProperties?.(sec, loc.para, loc.ci, {});
    else if (target.kind === 'picture') wasm.setPictureProperties?.(sec, loc.para, loc.ci, {});
    else wasm.setTableProperties?.(sec, loc.para, loc.ci, {});
  } catch {
    // Layout refresh is best effort; verification below reports a mismatch if it did not happen.
  }
}

function withFreshZ(wasm: ZOrderWasm, sec: number, pageIdx: number, order: ArrangeItem[]): ArrangeItem[] {
  const fresh = new Map(readArrangeItems(wasm, sec, pageIdx).map((it) => [it.key, it.z]));
  return order.map((it) => ({ ...it, z: fresh.get(it.key) ?? it.z }));
}

function relocatePicture(wasm: ZOrderWasm, sec: number, tracker: AnchorTracker, step: { key: string; para: number; pos: number }): boolean {
  const loc = tracker.get(step.key);
  const props = wasm.getPictureProperties?.(sec, loc.para, loc.ci) ?? {};
  try {
    const res = wasm.relocateFloatingPicture?.(
      sec, loc.para, '[]', loc.ci, sec, step.para, step.pos, '[]',
      Number(props.horzOffset ?? 0), Number(props.vertOffset ?? 0),
    );
    if (!res?.ok || typeof res.controlIdx !== 'number') return false;
    tracker.moved(step.key, { para: res.paraIdx ?? step.para, ci: res.controlIdx });
    return true;
  } catch {
    return false;
  }
}

function finalOrderMatches(wasm: ZOrderWasm, sec: number, prep: ArrangePreparation, tracker: AnchorTracker): boolean {
  const plane = prep.target.plane;
  const keys = readArrangeItems(wasm, sec, prep.pageIdx)
    .filter((it) => it.plane === plane)
    .map((it) => tracker.keyAt(it.para, it.ci));
  return keys.length === prep.desired.length && keys.every((k, i) => k === prep.desired[i].key);
}

export function applyMixedObjectZOrder(wasm: ZOrderWasm, ref: ArrangeTargetRef, op: ArrangeOperation): ArrangeResult {
  const prep = prepareArrange(wasm, ref, op);
  if (!('desired' in prep)) return prep;
  const tracker = new AnchorTracker(prep.current);
  const where = () => {
    const loc = tracker.get(prep.target.key);
    return { ppi: loc.para, ci: loc.ci };
  };
  if (!runClassCalls(wasm, ref.sec, prep, tracker)) return { ok: false, moved: false, reason: 'tied', ref: where() };
  const plan = planLevels(withFreshZ(wasm, ref.sec, prep.pageIdx, prep.desired));
  if (!plan) return { ok: false, moved: true, reason: 'tied', ref: where() };
  if (plan.shapeZ.length > 0) {
    const pairs = plan.shapeZ.map(({ key, z }) => ({ ppi: tracker.get(key).para, ci: tracker.get(key).ci, z }));
    try {
      wasm.applyShapeZOrderPairs?.(ref.sec, JSON.stringify(pairs));
    } catch {
      return { ok: false, moved: true, reason: 'mismatch', ref: where() };
    }
  }
  for (const step of plan.relocations) {
    if (!relocatePicture(wasm, ref.sec, tracker, step)) return { ok: false, moved: true, reason: 'mismatch', ref: where() };
  }
  const ok = finalOrderMatches(wasm, ref.sec, prep, tracker);
  return { ok, moved: true, reason: ok ? undefined : 'mismatch', ref: where() };
}
