/**
 * Pure planning for "bring to front / send to back" across pictures, shapes and tables.
 *
 * The engine paints floating objects of one page by (plane, zOrder, document path). What HOP can
 * change differs per kind:
 * - shapes: any zOrder (applyShapeZOrderPairs);
 * - pictures and tables: zOrder only through setControlZOrderAt, which renumbers by value, so
 *   objects that share a zOrder ("a class", e.g. every picture inserted by HOP) always move
 *   together;
 * - floating pictures: their document path, by re-anchoring them (relocateFloatingPicture).
 *
 * The plan therefore (1) reorders whole classes when needed, (2) gives shapes a zOrder level that
 * fits between or inside classes, and (3) orders objects that end up on the same level through
 * their anchors. Text wrap (plane) is never changed.
 */

export type ArrangeOperation = 'front' | 'forward' | 'backward' | 'back';
export type ArrangeKind = 'shape' | 'picture' | 'table';

export interface ArrangeItem {
  key: string;
  kind: ArrangeKind;
  para: number;
  ci: number;
  /** Text position of the control inside its paragraph. */
  pos: number;
  z: number;
  plane: number;
  /** Pictures positioned against the paper/page keep their place when re-anchored elsewhere. */
  paperRelative: boolean;
}

const PAPER_ANCHORS = new Set(['paper', 'page']);
const LAYERED_TABLE_WRAPS = new Set(['behindtext', 'infrontoftext']);

/**
 * Whether the engine paints the object in the page-level layer list, the only place where
 * (plane, zOrder, path) decides the stacking. Everything else is painted inside the body column
 * in text-flow order, where zOrder has no reliable effect (verified against the real engine):
 * - pictures: horizontal AND vertical position relative to the paper/page;
 * - shapes: horizontal OR vertical position relative to the paper/page;
 * - tables: "behind text" or "in front of text" wrap.
 */
export function paintsAtPageLevel(kind: ArrangeKind, props: Record<string, unknown>): boolean {
  const lower = (v: unknown) => String(v ?? '').toLowerCase();
  const vert = PAPER_ANCHORS.has(lower(props.vertRelTo));
  const horz = PAPER_ANCHORS.has(lower(props.horzRelTo));
  if (kind === 'picture') return vert && horz;
  if (kind === 'shape') return vert || horz;
  return LAYERED_TABLE_WRAPS.has(lower(props.textWrap));
}

export interface ClassCall {
  key: string;
  mode: 'front' | 'back';
}

export interface RelocationStep {
  key: string;
  para: number;
  pos: number;
}

export interface LevelPlan {
  shapeZ: Array<{ key: string; z: number }>;
  relocations: RelocationStep[];
}

export function comparePath(a: Pick<ArrangeItem, 'para' | 'ci'>, b: Pick<ArrangeItem, 'para' | 'ci'>): number {
  return a.para - b.para || a.ci - b.ci;
}

export function comparePaint(a: ArrangeItem, b: ArrangeItem): number {
  return a.plane - b.plane || a.z - b.z || comparePath(a, b);
}

export function sameOrder(a: ArrangeItem[], b: ArrangeItem[]): boolean {
  return a.length === b.length && a.every((item, i) => item.key === b[i].key);
}

export function desiredOrder(group: ArrangeItem[], targetKey: string, op: ArrangeOperation): ArrangeItem[] | null {
  const idx = group.findIndex((item) => item.key === targetKey);
  if (idx === -1) return null;
  const target = group[idx];
  const rest = group.filter((_, i) => i !== idx);
  if (op === 'front') return [...rest, target];
  if (op === 'back') return [target, ...rest];
  const swapWith = op === 'forward' ? idx + 1 : idx - 1;
  const out = group.slice();
  if (swapWith < 0 || swapWith >= out.length) return out;
  [out[idx], out[swapWith]] = [out[swapWith], out[idx]];
  return out;
}

/**
 * Order in which the zOrder classes of non-shape objects must appear, or null when the desired
 * order would need to split a class (impossible: its members share one zOrder).
 */
function desiredClassOrder(order: ArrangeItem[]): Array<{ z: number; key: string }> | null {
  const classes: Array<{ z: number; key: string }> = [];
  const closed = new Set<number>();
  for (const item of order) {
    if (item.kind === 'shape') continue;
    const last = classes[classes.length - 1];
    if (last && last.z === item.z) continue;
    if (closed.has(item.z)) return null;
    if (last) closed.add(last.z);
    classes.push({ z: item.z, key: item.key });
  }
  return classes;
}

function ascendingPrefixLength(values: number[]): number {
  let n = values.length > 0 ? 1 : 0;
  while (n < values.length && values[n] > values[n - 1]) n += 1;
  return n;
}

/** Minimal setControlZOrderAt calls that put the non-shape classes into the desired order. */
export function planClassReorder(order: ArrangeItem[]): ClassCall[] | null {
  const classes = desiredClassOrder(order);
  if (!classes) return null;
  const zs = classes.map((c) => c.z);
  const prefix = ascendingPrefixLength(zs);
  const suffix = ascendingPrefixLength(zs.slice().reverse().map((z) => -z));
  if (prefix === zs.length) return [];
  const frontCalls = classes.slice(prefix).map((c) => ({ key: c.key, mode: 'front' as const }));
  const backCalls = classes.slice(0, zs.length - suffix).reverse().map((c) => ({ key: c.key, mode: 'back' as const }));
  return backCalls.length < frontCalls.length ? backCalls : frontCalls;
}

function classSpans(order: ArrangeItem[]): Map<number, { first: number; last: number }> {
  const spans = new Map<number, { first: number; last: number }>();
  order.forEach((item, i) => {
    if (item.kind === 'shape') return;
    const span = spans.get(item.z);
    if (span) span.last = i;
    else spans.set(item.z, { first: i, last: i });
  });
  return spans;
}

/**
 * Candidate zOrder levels for shapes lying between two classes (or outside all of them). When
 * there is no integer room the shapes have to share a level with a neighbouring class; every
 * split (first m shapes join the class below, the rest the class above) is a candidate because
 * only some of them can be ordered by re-anchoring pictures.
 */
function gapOptions(shapes: ArrangeItem[], below: number | null, above: number | null): number[][] {
  const k = shapes.length;
  const lo = below ?? Number.NEGATIVE_INFINITY;
  const hi = above ?? Number.POSITIVE_INFINITY;
  const current = shapes.map((s) => s.z);
  const keeps = current.every((z, i) => z > lo && z < hi && (i === 0 || z > current[i - 1]));
  if (keeps) return [current];
  if (hi - lo - 1 >= k) {
    if (below !== null) return [shapes.map((_, i) => below + 1 + i)];
    if (above !== null) return [shapes.map((_, i) => above - k + i)];
    return [shapes.map((_, i) => i)];
  }
  if (below === null || above === null) return [shapes.map(() => (below ?? (above as number)))];
  const options: number[][] = [];
  for (let m = k; m >= 0; m -= 1) options.push(shapes.map((_, i) => (i < m ? below : above)));
  return options;
}

const MAX_LEVEL_CANDIDATES = 256;

/** Candidate levels (zOrder) each object can end up on, in desired order; best guess first. */
export function assignLevelOptions(order: ArrangeItem[]): number[][] {
  const spans = classSpans(order);
  const base = order.map((item) => (item.kind === 'shape' ? Number.NaN : item.z));
  order.forEach((item, i) => {
    if (item.kind !== 'shape') return;
    for (const [z, span] of spans) if (span.first < i && i < span.last) base[i] = z;
  });
  let candidates: number[][] = [base];
  let i = 0;
  while (i < order.length) {
    if (!Number.isNaN(base[i])) { i += 1; continue; }
    let j = i;
    while (j < order.length && Number.isNaN(base[j])) j += 1;
    const below = i > 0 ? base[i - 1] : null;
    const above = j < order.length ? base[j] : null;
    const options = gapOptions(order.slice(i, j), below, above);
    const [from, to] = [i, j];
    candidates = candidates
      .flatMap((levels) => options.map((opt) => levels.map((z, x) => (x >= from && x < to ? opt[x - from] : z))))
      .slice(0, MAX_LEVEL_CANDIDATES);
    i = j;
  }
  return candidates;
}

function isFixed(item: ArrangeItem): boolean {
  return item.kind !== 'picture';
}

function maxAnchor(block: ArrangeItem[]): { para: number; pos: number } {
  return block.reduce(
    (best, it) => (it.para > best.para || (it.para === best.para && it.pos > best.pos) ? { para: it.para, pos: it.pos } : best),
    { para: -1, pos: -1 },
  );
}

/**
 * Re-anchoring steps that make document order inside one level match the desired order.
 * Pictures are moved right after the previous object (control_insert_index semantics: a picture
 * inserted at text position p lands after every control already at a position <= p).
 */
export function planBlockRelocations(block: ArrangeItem[]): RelocationStep[] | null {
  const sorted = block.slice().sort(comparePath);
  if (sameOrder(sorted, block)) return [];
  const steps: RelocationStep[] = [];
  let cursor: { para: number; pos: number } | null = null;
  let lastFixed: ArrangeItem | null = null;
  let placedSinceCursor = false;
  for (let i = 0; i < block.length; i += 1) {
    const item = block[i];
    if (isFixed(item)) {
      const afterPlaced = !placedSinceCursor || !cursor
        || item.para > cursor.para || (item.para === cursor.para && item.pos > cursor.pos);
      if (!afterPlaced || (lastFixed && comparePath(lastFixed, item) > 0)) return null;
      cursor = { para: item.para, pos: item.pos };
      lastFixed = item;
      placedSinceCursor = false;
      continue;
    }
    if (!cursor) {
      const firstFixed = block.slice(i + 1).find(isFixed);
      if (firstFixed && firstFixed.pos < 1) return null;
      cursor = firstFixed ? { para: firstFixed.para, pos: firstFixed.pos - 1 } : maxAnchor(block);
    }
    if (cursor.para !== item.para && !item.paperRelative) return null;
    steps.push({ key: item.key, para: cursor.para, pos: cursor.pos });
    placedSinceCursor = true;
  }
  return steps;
}

/** Shape zOrder changes and re-anchoring steps that realise `order` (classes already in order). */
export function planLevels(order: ArrangeItem[]): LevelPlan | null {
  for (const levels of assignLevelOptions(order)) {
    const plan = planWithLevels(order, levels);
    if (plan) return plan;
  }
  return null;
}

function planWithLevels(order: ArrangeItem[], levels: number[]): LevelPlan | null {
  const shapeZ = order
    .map((item, i) => ({ item, z: levels[i] }))
    .filter(({ item, z }) => item.kind === 'shape' && item.z !== z)
    .map(({ item, z }) => ({ key: item.key, z }));
  const relocations: RelocationStep[] = [];
  let start = 0;
  while (start < order.length) {
    let end = start;
    while (end < order.length && levels[end] === levels[start]) end += 1;
    const steps = planBlockRelocations(order.slice(start, end));
    if (!steps) return null;
    relocations.push(...steps);
    start = end;
  }
  return { shapeZ, relocations };
}
