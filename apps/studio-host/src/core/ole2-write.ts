const SECTOR = 512;
const MINI_SECTOR = 64;
const MINI_CUTOFF = 4096;
const IDS_PER_SECTOR = SECTOR / 4;
const HEADER_DIFAT = 109;
const FREE = 0xffffffff;
const END_OF_CHAIN = 0xfffffffe;
const FAT_SECT = 0xfffffffd;
const DIFAT_SECT = 0xfffffffc;
const NO_STREAM = 0xffffffff;
const DIR_ENTRY = 128;

export interface Ole2Stream {
  name: string;
  data: Uint8Array;
}

interface Layout {
  fatCount: number;
  difatCount: number;
  dirCount: number;
  miniFatCount: number;
  miniStreamCount: number;
  bigCounts: number[];
  total: number;
}

const sectorsFor = (bytes: number, unit: number): number => Math.ceil(bytes / unit);

function compareNames(a: string, b: string): number {
  if (a.length !== b.length) return a.length - b.length;
  const ua = a.toUpperCase();
  const ub = b.toUpperCase();
  return ua < ub ? -1 : ua > ub ? 1 : 0;
}

function planLayout(streams: Ole2Stream[]): Layout {
  const minis = streams.filter((s) => s.data.byteLength < MINI_CUTOFF);
  const miniSectors = minis.reduce((sum, s) => sum + sectorsFor(s.data.byteLength, MINI_SECTOR), 0);
  const bigCounts = streams.map((s) => (s.data.byteLength >= MINI_CUTOFF ? sectorsFor(s.data.byteLength, SECTOR) : 0));
  const dirCount = sectorsFor((streams.length + 1) * DIR_ENTRY, SECTOR);
  const miniFatCount = sectorsFor(miniSectors * 4, SECTOR);
  const miniStreamCount = sectorsFor(miniSectors * MINI_SECTOR, SECTOR);
  const content = dirCount + miniFatCount + miniStreamCount + bigCounts.reduce((a, b) => a + b, 0);
  let fatCount = 1;
  let difatCount = 0;
  for (;;) {
    difatCount = Math.max(0, sectorsFor(fatCount - HEADER_DIFAT, IDS_PER_SECTOR - 1));
    const needed = sectorsFor(content + fatCount + difatCount, IDS_PER_SECTOR);
    if (needed <= fatCount) break;
    fatCount = needed;
  }
  return { fatCount, difatCount, dirCount, miniFatCount, miniStreamCount, bigCounts, total: content + fatCount + difatCount };
}

function chain(table: Uint32Array, start: number, count: number): number {
  for (let i = 0; i < count; i += 1) table[start + i] = i === count - 1 ? END_OF_CHAIN : start + i + 1;
  return count > 0 ? start : END_OF_CHAIN;
}

interface DirSlot {
  name: string;
  type: number;
  start: number;
  size: number;
  left: number;
  right: number;
  child: number;
}

/** Balanced binary tree over entries sorted by CFB name order; returns the subtree root id. */
function linkTree(slots: DirSlot[], ids: number[], lo: number, hi: number): number {
  if (lo > hi) return NO_STREAM;
  const mid = (lo + hi) >> 1;
  const slot = slots[ids[mid]];
  slot.left = linkTree(slots, ids, lo, mid - 1);
  slot.right = linkTree(slots, ids, mid + 1, hi);
  return ids[mid];
}

function writeDirEntry(view: DataView, bytes: Uint8Array, off: number, slot: DirSlot): void {
  const name = slot.name.slice(0, 31);
  for (let i = 0; i < name.length; i += 1) view.setUint16(off + i * 2, name.charCodeAt(i), true);
  view.setUint16(off + 64, (name.length + 1) * 2, true);
  bytes[off + 66] = slot.type;
  bytes[off + 67] = 1;
  view.setUint32(off + 68, slot.left, true);
  view.setUint32(off + 72, slot.right, true);
  view.setUint32(off + 76, slot.child, true);
  view.setUint32(off + 116, slot.start, true);
  view.setUint32(off + 120, slot.size, true);
}

/** Unused directory slots still carry NOSTREAM sibling/child ids (MS-CFB 2.6.3). */
function markUnusedDirEntries(view: DataView, dirOffset: number, used: number, dirSectors: number): void {
  for (let i = used; i < (dirSectors * SECTOR) / DIR_ENTRY; i += 1) {
    const off = dirOffset + i * DIR_ENTRY;
    view.setUint32(off + 68, NO_STREAM, true);
    view.setUint32(off + 72, NO_STREAM, true);
    view.setUint32(off + 76, NO_STREAM, true);
  }
}

function writeHeader(view: DataView, layout: Layout, dirStart: number, miniFatStart: number, difatStart: number): void {
  [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1].forEach((b, i) => view.setUint8(i, b));
  view.setUint16(24, 0x3e, true);
  view.setUint16(26, 3, true);
  view.setUint16(28, 0xfffe, true);
  view.setUint16(30, 9, true);
  view.setUint16(32, 6, true);
  view.setUint32(44, layout.fatCount, true);
  view.setUint32(48, dirStart, true);
  view.setUint32(56, MINI_CUTOFF, true);
  view.setUint32(60, miniFatStart, true);
  view.setUint32(64, layout.miniFatCount, true);
  view.setUint32(68, difatStart, true);
  view.setUint32(72, layout.difatCount, true);
}

interface Placement {
  out: Uint8Array;
  fat: Uint32Array;
  miniFat: Uint32Array;
  next: number;
  miniNext: number;
  miniStreamStart: number;
}

function placeStream(p: Placement, data: Uint8Array, bigCount: number): number {
  const size = data.byteLength;
  if (size === 0) return END_OF_CHAIN;
  if (size < MINI_CUTOFF) {
    const count = sectorsFor(size, MINI_SECTOR);
    const start = chain(p.miniFat, p.miniNext, count);
    p.out.set(data, (p.miniStreamStart + 1) * SECTOR + p.miniNext * MINI_SECTOR);
    p.miniNext += count;
    return start;
  }
  const start = chain(p.fat, p.next, bigCount);
  p.out.set(data, (p.next + 1) * SECTOR);
  p.next += bigCount;
  return start;
}

function buildDirectory(streams: Ole2Stream[], starts: number[], miniStreamStart: number, miniBytes: number): DirSlot[] {
  const root: DirSlot = {
    name: 'Root Entry',
    type: 5,
    start: miniBytes > 0 ? miniStreamStart : END_OF_CHAIN,
    size: miniBytes,
    left: NO_STREAM,
    right: NO_STREAM,
    child: NO_STREAM,
  };
  const slots: DirSlot[] = [root];
  streams.forEach((stream, i) => {
    slots.push({ name: stream.name, type: 2, start: starts[i], size: stream.data.byteLength, left: NO_STREAM, right: NO_STREAM, child: NO_STREAM });
  });
  const order = slots.map((_, i) => i).slice(1).sort((a, b) => compareNames(slots[a].name, slots[b].name));
  root.child = linkTree(slots, order, 0, order.length - 1);
  return slots;
}

/** Writes a compound file (CFB v3, 512-byte sectors, mini stream below 4096 bytes) holding the streams under the root storage. */
export function writeOle2(streams: Ole2Stream[]): Uint8Array {
  const layout = planLayout(streams);
  const out = new Uint8Array((layout.total + 1) * SECTOR);
  const view = new DataView(out.buffer);
  const fat = new Uint32Array(layout.fatCount * IDS_PER_SECTOR).fill(FREE);
  const fatStart = 0;
  fat.fill(FAT_SECT, 0, layout.fatCount);
  let next = layout.fatCount;
  const difatStart = layout.difatCount > 0 ? next : END_OF_CHAIN;
  fat.fill(DIFAT_SECT, next, next + layout.difatCount);
  next += layout.difatCount;
  const dirStart = chain(fat, next, layout.dirCount);
  next += layout.dirCount;
  const miniFatStart = chain(fat, next, layout.miniFatCount);
  next += layout.miniFatCount;
  const miniStreamStart = chain(fat, next, layout.miniStreamCount);
  next += layout.miniStreamCount;
  const miniFat = new Uint32Array(layout.miniFatCount * IDS_PER_SECTOR).fill(FREE);
  const placement: Placement = { out, fat, miniFat, next, miniNext: 0, miniStreamStart };
  const starts = streams.map((stream, i) => placeStream(placement, stream.data, layout.bigCounts[i]));
  const slots = buildDirectory(streams, starts, miniStreamStart, placement.miniNext * MINI_SECTOR);

  writeHeader(view, layout, dirStart, miniFatStart, difatStart);
  slots.forEach((slot, i) => writeDirEntry(view, out, (dirStart + 1) * SECTOR + i * DIR_ENTRY, slot));
  markUnusedDirEntries(view, (dirStart + 1) * SECTOR, slots.length, layout.dirCount);
  writeFatLocations(view, layout, fatStart, difatStart);
  fat.forEach((v, i) => view.setUint32((fatStart + 1) * SECTOR + i * 4, v, true));
  miniFat.forEach((v, i) => view.setUint32((miniFatStart + 1) * SECTOR + i * 4, v, true));
  return out;
}

function writeFatLocations(view: DataView, layout: Layout, fatStart: number, difatStart: number): void {
  for (let i = 0; i < HEADER_DIFAT; i += 1) {
    view.setUint32(76 + i * 4, i < layout.fatCount ? fatStart + i : FREE, true);
  }
  const perDifat = IDS_PER_SECTOR - 1;
  for (let d = 0; d < layout.difatCount; d += 1) {
    const base = (difatStart + d + 1) * SECTOR;
    for (let i = 0; i < perDifat; i += 1) {
      const fatIndex = HEADER_DIFAT + d * perDifat + i;
      view.setUint32(base + i * 4, fatIndex < layout.fatCount ? fatStart + fatIndex : FREE, true);
    }
    view.setUint32(base + perDifat * 4, d === layout.difatCount - 1 ? END_OF_CHAIN : difatStart + d + 1, true);
  }
}
