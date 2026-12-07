export type ArrangeOperation = 'front' | 'forward' | 'backward' | 'back';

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
  wrap?: string;
  cellPath?: unknown[];
  headerFooter?: unknown;
}

export interface ZOrderWasm {
  pageCount: number;
  getParagraphCount?: (sec: number) => number;
  getPageControlLayout: (pageNum: number) => { controls: ControlLayoutOrderEntry[] };
  getPictureProperties?: (sec: number, ppi: number, ci: number) => Record<string, unknown>;
  setPictureProperties?: (sec: number, ppi: number, ci: number, props: Record<string, unknown>) => unknown;
  getShapeProperties?: (sec: number, ppi: number, ci: number) => Record<string, unknown>;
  setShapeProperties?: (sec: number, ppi: number, ci: number, props: Record<string, unknown>) => unknown;
  setTableProperties?: (sec: number, ppi: number, ci: number, props: Record<string, unknown>) => unknown;
  applyShapeZOrderPairs?: (sec: number, pairsJson: string) => { ok: boolean; applied?: number };
  refreshLayout?: () => void;
  doc?: {
    setControlZOrderAt?: (paraInList: number, controlIndex: number, mode: string) => string;
  };
}

const ARRANGEABLE_TYPES = new Set(['shape', 'image', 'group', 'line', 'ole', 'table']);
const SHAPE_FAMILY = new Set(['shape', 'group', 'line', 'ole']);

function controlKey(ctrl: { secIdx?: number; paraIdx?: number; controlIdx?: number }): string {
  return `${ctrl.secIdx ?? -1}:${ctrl.paraIdx ?? -1}:${ctrl.controlIdx ?? -1}`;
}

function refKey(ref: Pick<ArrangeTargetRef, 'sec' | 'ppi' | 'ci'>): string {
  return `${ref.sec}:${ref.ppi}:${ref.ci}`;
}

function isTopLevelArrangeControl(ctrl: ControlLayoutOrderEntry, sec: number): boolean {
  if (!ARRANGEABLE_TYPES.has(ctrl.type)) return false;
  if (ctrl.secIdx !== sec) return false;
  if (Array.isArray(ctrl.cellPath) && ctrl.cellPath.length > 0) return false;
  return !ctrl.headerFooter;
}

function matchesTargetControl(ctrl: ControlLayoutOrderEntry, ref: ArrangeTargetRef): boolean {
  if (!isTopLevelArrangeControl(ctrl, ref.sec)) return false;
  if (ctrl.paraIdx !== ref.ppi || ctrl.controlIdx !== ref.ci) return false;
  if (ctrl.type === ref.type) return true;
  return SHAPE_FAMILY.has(ref.type) && SHAPE_FAMILY.has(ctrl.type);
}

export function computeParaInList(wasm: ZOrderWasm, sec: number, ppi: number): number {
  let offset = 0;
  for (let s = 0; s < sec; s += 1) {
    offset += Number(wasm.getParagraphCount?.(s) ?? 0);
  }
  return offset + ppi;
}

export function compareRenderOrder(a: ControlLayoutOrderEntry, b: ControlLayoutOrderEntry): number {
  const planeDiff = (a.plane ?? 2) - (b.plane ?? 2);
  if (planeDiff !== 0) return planeDiff;
  const zDiff = (a.zOrder ?? 0) - (b.zOrder ?? 0);
  if (zDiff !== 0) return zDiff;
  const sa = a.stableIndex ?? [];
  const sb = b.stableIndex ?? [];
  const len = Math.min(sa.length, sb.length);
  for (let i = 0; i < len; i += 1) {
    if (sa[i] !== sb[i]) return sa[i] - sb[i];
  }
  return sa.length - sb.length;
}

function readSortedSiblings(wasm: ZOrderWasm, pageIdx: number, sec: number): ControlLayoutOrderEntry[] {
  const controls = wasm.getPageControlLayout(pageIdx)?.controls ?? [];
  return controls.filter((c) => isTopLevelArrangeControl(c, sec)).sort(compareRenderOrder);
}

function findTargetPageAndSiblings(
  wasm: ZOrderWasm,
  ref: ArrangeTargetRef,
): { pageIdx: number; siblings: ControlLayoutOrderEntry[] } | null {
  const pages: number[] = [];
  if (typeof ref.pageIndex === 'number' && ref.pageIndex >= 0 && ref.pageIndex < wasm.pageCount) {
    pages.push(ref.pageIndex);
  }
  for (let p = 0; p < wasm.pageCount; p += 1) {
    if (!pages.includes(p)) pages.push(p);
  }
  for (const pageIdx of pages) {
    const siblings = readSortedSiblings(wasm, pageIdx, ref.sec);
    if (siblings.some((ctrl) => matchesTargetControl(ctrl, ref))) {
      return { pageIdx, siblings };
    }
  }
  return null;
}

function isTreatAsChar(wasm: ZOrderWasm, ref: ArrangeTargetRef): boolean {
  try {
    const props = SHAPE_FAMILY.has(ref.type)
      ? wasm.getShapeProperties?.(ref.sec, ref.ppi, ref.ci)
      : ref.type === 'image'
        ? wasm.getPictureProperties?.(ref.sec, ref.ppi, ref.ci)
        : undefined;
    return props?.treatAsChar === true;
  } catch {
    return false;
  }
}

function setControlProps(
  wasm: ZOrderWasm,
  ref: Pick<ArrangeTargetRef, 'sec' | 'ppi' | 'ci' | 'type'>,
  props: Record<string, unknown>,
): void {
  if (SHAPE_FAMILY.has(ref.type)) {
    wasm.setShapeProperties?.(ref.sec, ref.ppi, ref.ci, props);
  } else if (ref.type === 'image') {
    wasm.setPictureProperties?.(ref.sec, ref.ppi, ref.ci, props);
  } else if (ref.type === 'table') {
    wasm.setTableProperties?.(ref.sec, ref.ppi, ref.ci, props);
  }
}

function touchControlLayout(wasm: ZOrderWasm, ref: ArrangeTargetRef): void {
  try {
    setControlProps(wasm, ref, {});
  } catch {
    wasm.refreshLayout?.();
    return;
  }
  wasm.refreshLayout?.();
}

function desiredWrapForPlane(plane: number): 'BehindText' | 'InFrontOfText' | 'Square' {
  if (plane <= 0) return 'BehindText';
  if (plane >= 4) return 'InFrontOfText';
  return 'Square';
}

function isOrderedAfterOp(
  siblings: ControlLayoutOrderEntry[],
  ref: ArrangeTargetRef,
  neighborIdentity: string,
  operation: ArrangeOperation,
): boolean {
  const nextIdx = siblings.findIndex((c) => matchesTargetControl(c, ref));
  if (nextIdx === -1) return false;
  if (operation === 'front') return nextIdx === siblings.length - 1;
  if (operation === 'back') return nextIdx === 0;
  const neighIdx = siblings.findIndex((c) => controlKey(c) === neighborIdentity);
  if (neighIdx === -1) return false;
  return operation === 'forward' ? nextIdx > neighIdx : nextIdx < neighIdx;
}

function buildShapeZOrderPairs(
  siblings: ControlLayoutOrderEntry[],
  ref: ArrangeTargetRef,
  neighbor: ControlLayoutOrderEntry,
  operation: ArrangeOperation,
): Array<{ ppi: number; ci: number; z: number }> {
  const target = siblings.find((c) => matchesTargetControl(c, ref));
  if (!target) return [];
  const plane = target.plane ?? 2;
  const inPlane = siblings.filter((c) => (c.plane ?? 2) === plane);

  if (SHAPE_FAMILY.has(ref.type)) {
    const maxZ = inPlane.reduce((max, c) => Math.max(max, c.zOrder ?? 0), 0);
    if (operation === 'front') {
      return [{ ppi: ref.ppi, ci: ref.ci, z: Math.max((target.zOrder ?? 0) + 1, maxZ + 1) }];
    }
    if (operation === 'forward') {
      return [{ ppi: ref.ppi, ci: ref.ci, z: Math.max((target.zOrder ?? 0) + 1, (neighbor.zOrder ?? 0) + 1) }];
    }
    const minNonTargetZ = neighbor.zOrder ?? 0;
    if (minNonTargetZ > 0) {
      return [{ ppi: ref.ppi, ci: ref.ci, z: minNonTargetZ - 1 }];
    }
    const bumpShapes = inPlane.filter(
      (c) => SHAPE_FAMILY.has(c.type) && !matchesTargetControl(c, ref),
    );
    if (bumpShapes.length > 0 && SHAPE_FAMILY.has(neighbor.type)) {
      return [
        { ppi: ref.ppi, ci: ref.ci, z: 0 },
        ...bumpShapes.map((s) => ({
          ppi: s.paraIdx ?? 0,
          ci: s.controlIdx ?? 0,
          z: Math.max((s.zOrder ?? 0) + 1, 1),
        })),
      ];
    }
    return [];
  }

  if (operation === 'back' || operation === 'backward') {
    const shapesBehind = inPlane.filter((c) => SHAPE_FAMILY.has(c.type));
    const targetZ = target.zOrder ?? 0;
    if (shapesBehind.length > 0) {
      return shapesBehind.map((s) => ({
        ppi: s.paraIdx ?? 0,
        ci: s.controlIdx ?? 0,
        z: Math.max(targetZ + 1, (s.zOrder ?? 0) + 1),
      }));
    }
  } else if (SHAPE_FAMILY.has(neighbor.type)) {
    const targetZ = target.zOrder ?? 0;
    if (targetZ > 0) {
      return [{
        ppi: neighbor.paraIdx ?? 0,
        ci: neighbor.controlIdx ?? 0,
        z: Math.max(0, targetZ - 1),
      }];
    }
  }
  return [];
}

function resolveFallbackWrap(
  curPlane: number,
  neighPlane: number,
  operation: ArrangeOperation,
): 'BehindText' | 'Square' | 'InFrontOfText' | null {
  if (operation === 'front' || operation === 'forward') {
    if (curPlane <= 0) return neighPlane >= 4 ? 'InFrontOfText' : 'Square';
    if (curPlane < 4) return 'InFrontOfText';
    return null;
  }
  if (curPlane >= 4) return neighPlane <= 0 ? 'BehindText' : 'Square';
  if (curPlane > 0) return 'BehindText';
  return null;
}

export function applyMixedObjectZOrder(
  wasm: ZOrderWasm,
  ref: ArrangeTargetRef,
  operation: ArrangeOperation,
): { ok: boolean; moved: boolean } {
  if ((ref.cellPath && ref.cellPath.length > 0) || ref.headerFooter) {
    return { ok: true, moved: false };
  }
  const located = findTargetPageAndSiblings(wasm, ref);
  if (!located || located.siblings.length <= 1) return { ok: true, moved: false };

  const { pageIdx, siblings } = located;
  const idx = siblings.findIndex((c) => matchesTargetControl(c, ref));
  if (idx === -1) return { ok: true, moved: false };
  if ((operation === 'front' || operation === 'forward') && idx === siblings.length - 1) {
    return { ok: true, moved: false };
  }
  if ((operation === 'back' || operation === 'backward') && idx === 0) {
    return { ok: true, moved: false };
  }

  const target = siblings[idx];
  const neighbor = operation === 'front'
    ? siblings[siblings.length - 1]
    : operation === 'forward'
      ? siblings[idx + 1]
      : operation === 'backward'
        ? siblings[idx - 1]
        : siblings[0];
  const neighborIdentity = controlKey(neighbor);
  const canAdjustWrap = ref.type !== 'table' && !isTreatAsChar(wasm, ref);

  if (canAdjustWrap && (target.plane ?? 2) !== (neighbor.plane ?? 2)) {
    setControlProps(wasm, ref, { textWrap: desiredWrapForPlane(neighbor.plane ?? 2) });
  }

  const paraInList = computeParaInList(wasm, ref.sec, ref.ppi);
  wasm.doc?.setControlZOrderAt?.(paraInList, ref.ci, operation);
  touchControlLayout(wasm, ref);

  let updated = readSortedSiblings(wasm, pageIdx, ref.sec);
  if (isOrderedAfterOp(updated, ref, neighborIdentity, operation)) {
    return { ok: true, moved: true };
  }

  if (typeof wasm.applyShapeZOrderPairs === 'function') {
    const currentNeighbor = updated.find((c) => controlKey(c) === neighborIdentity) ?? neighbor;
    const pairs = buildShapeZOrderPairs(updated, ref, currentNeighbor, operation);
    if (pairs.length > 0) {
      wasm.applyShapeZOrderPairs(ref.sec, JSON.stringify(pairs));
      touchControlLayout(wasm, ref);
      updated = readSortedSiblings(wasm, pageIdx, ref.sec);
      if (isOrderedAfterOp(updated, ref, neighborIdentity, operation)) {
        return { ok: true, moved: true };
      }
    }
  }

  if (canAdjustWrap) {
    const currentTarget = updated.find((c) => matchesTargetControl(c, ref)) ?? target;
    const currentNeighbor = updated.find((c) => controlKey(c) === neighborIdentity) ?? neighbor;
    const nextWrap = resolveFallbackWrap(
      currentTarget.plane ?? 2,
      currentNeighbor.plane ?? 2,
      operation,
    );
    if (nextWrap) {
      setControlProps(wasm, ref, { textWrap: nextWrap });
      touchControlLayout(wasm, ref);
      updated = readSortedSiblings(wasm, pageIdx, ref.sec);
      return {
        ok: true,
        moved: controlKey(currentTarget) === refKey(ref) &&
          isOrderedAfterOp(updated, ref, neighborIdentity, operation),
      };
    }
  }

  return { ok: true, moved: false };
}
