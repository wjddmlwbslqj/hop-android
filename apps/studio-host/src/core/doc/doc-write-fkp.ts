import type { DocRun } from './doc-model';

export const FKP_SIZE = 512;
const CHPX_RUNS_PER_PAGE = 80;
const PAPX_PARAGRAPHS_PER_PAGE = 25;
const PAPX_BX_SIZE = 13;
const PAPX_DEFAULT_OFFSET = 506;
const SPRM_C_F_BOLD = 0x0835;
const SPRM_C_F_ITALIC = 0x0836;
const SPRM_C_KUL = 0x2a3e;

/** Byte range in the WordDocument stream with one set of character flags. */
export interface FcRun {
  fcStart: number;
  fcEnd: number;
  props: Omit<DocRun, 'text'>;
}

/** FKP pages plus the PlcBte (FC boundaries and page numbers) that indexes them. */
export interface FkpBlock {
  pages: Uint8Array[];
  plcBte: Uint8Array;
}

function chpxGrpprl(props: FcRun['props']): number[] {
  const out: number[] = [];
  const toggle = (sprm: number, on: boolean | undefined) => {
    if (on) out.push(sprm & 0xff, sprm >> 8, 1);
  };
  toggle(SPRM_C_F_BOLD, props.bold);
  toggle(SPRM_C_F_ITALIC, props.italic);
  toggle(SPRM_C_KUL, props.underline);
  return out;
}

function chunk<T>(items: T[], size: number): T[][] {
  const out: T[][] = [];
  for (let i = 0; i < items.length; i += size) out.push(items.slice(i, i + size));
  return out;
}

function buildChpxPage(runs: FcRun[]): Uint8Array {
  const page = new Uint8Array(FKP_SIZE);
  const view = new DataView(page.buffer);
  runs.forEach((run, i) => view.setUint32(i * 4, run.fcStart, true));
  view.setUint32(runs.length * 4, runs[runs.length - 1]!.fcEnd, true);
  const rgbStart = (runs.length + 1) * 4;
  const placed = new Map<string, number>();
  let free = FKP_SIZE - 1;
  runs.forEach((run, i) => {
    const grpprl = chpxGrpprl(run.props);
    if (grpprl.length === 0) return;
    const key = grpprl.join(',');
    let offset = placed.get(key);
    if (offset === undefined) {
      offset = (free - (grpprl.length + 1)) & ~1;
      page[offset] = grpprl.length;
      page.set(grpprl, offset + 1);
      placed.set(key, offset);
      free = offset;
    }
    page[rgbStart + i] = offset / 2;
  });
  page[FKP_SIZE - 1] = runs.length;
  return page;
}

function buildPapxPage(ranges: [number, number][]): Uint8Array {
  const page = new Uint8Array(FKP_SIZE);
  const view = new DataView(page.buffer);
  ranges.forEach(([start], i) => view.setUint32(i * 4, start, true));
  view.setUint32(ranges.length * 4, ranges[ranges.length - 1]![1], true);
  const rgbxStart = (ranges.length + 1) * 4;
  for (let i = 0; i < ranges.length; i += 1) page[rgbxStart + i * PAPX_BX_SIZE] = PAPX_DEFAULT_OFFSET / 2;
  page[PAPX_DEFAULT_OFFSET] = 0;
  page[PAPX_DEFAULT_OFFSET + 1] = 1;
  page[FKP_SIZE - 1] = ranges.length;
  return page;
}

function buildPlcBte(bounds: [number, number][], firstPageNumber: number): Uint8Array {
  const out = new Uint8Array(bounds.length * 8 + 4);
  const view = new DataView(out.buffer);
  bounds.forEach(([start], i) => view.setUint32(i * 4, start, true));
  view.setUint32(bounds.length * 4, bounds[bounds.length - 1]![1], true);
  bounds.forEach((_, i) => view.setUint32((bounds.length + 1) * 4 + i * 4, firstPageNumber + i, true));
  return out;
}

/** Character-property FKPs; `firstPageNumber` is the 512-byte page index of the first FKP in WordDocument. */
export function buildChpxFkps(runs: FcRun[], firstPageNumber: number): FkpBlock {
  const groups = chunk(runs, CHPX_RUNS_PER_PAGE);
  const bounds = groups.map((g): [number, number] => [g[0]!.fcStart, g[g.length - 1]!.fcEnd]);
  return { pages: groups.map(buildChpxPage), plcBte: buildPlcBte(bounds, firstPageNumber) };
}

/** Paragraph-property FKPs, every paragraph using the Normal style with no direct formatting. */
export function buildPapxFkps(paragraphRanges: [number, number][], firstPageNumber: number): FkpBlock {
  const groups = chunk(paragraphRanges, PAPX_PARAGRAPHS_PER_PAGE);
  const bounds = groups.map((g): [number, number] => [g[0]![0], g[g.length - 1]![1]]);
  return { pages: groups.map(buildPapxPage), plcBte: buildPlcBte(bounds, firstPageNumber) };
}
