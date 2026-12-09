import type { ParsedChart, ParsedChartSeries } from '../../core/ooxml/chart-types';
import { formatRangeRef, type RangeCoord } from '../engine/cell-ref';
import { parseQualifiedRef, refKey } from '../engine/chart-refs';
import { CHART_SOURCE_COLORS, resolveChartSource } from '../engine/chart-source';
import type { ChartSeriesSource, ChartSpec, Workbook } from '../engine/workbook-model';
import type { ChartBox } from './xlsx-chart-geometry';

/**
 * Parsed `c:chartSpace` -> `ChartSpec`.
 *
 * Charts whose series follow the sheet layout rules (`engine/chart-layout.ts`) are stored as a plain
 * `dataRange`. The mapping is verified by re-resolving the candidate range and comparing every
 * formula with the file's; anything else keeps its explicit series (`ChartSpec.series`) so the
 * chart survives a re-save with its original references and caches.
 */

type Ref = NonNullable<ReturnType<typeof parseQualifiedRef>>;

function singleColumn(ref: Ref | null): ref is Ref {
  return ref !== null && ref.range.startCol === ref.range.endCol;
}

function sameSheet(ref: Ref, hostName: string): boolean {
  return ref.sheetName.toLowerCase() === hostName.toLowerCase();
}

/** Candidate `A1:C9` range covering the header, category column and series columns, or null. */
function candidateRange(parsed: ParsedChart, hostName: string): RangeCoord | null {
  if (parsed.series.length === 0) return null;
  const valRefs = parsed.series.map((s) => (s.valRef ? parseQualifiedRef(s.valRef) : null));
  if (!valRefs.every((ref): ref is Ref => singleColumn(ref) && sameSheet(ref, hostName))) return null;
  const { startRow: firstRow, endRow: lastRow } = valRefs[0].range;
  if (valRefs.some((ref) => ref.range.startRow !== firstRow || ref.range.endRow !== lastRow)) return null;

  const nameRef = parsed.series[0].nameRef ? parseQualifiedRef(parsed.series[0].nameRef) : null;
  const headerRow = nameRef && sameSheet(nameRef, hostName) ? nameRef.range.startRow : null;
  const catText = parsed.series.find((s) => s.catRef)?.catRef;
  const catRef = catText ? parseQualifiedRef(catText) : null;
  if (catText && !(singleColumn(catRef) && sameSheet(catRef, hostName))) return null;

  const cols = valRefs.map((ref) => ref.range.startCol);
  const startCol = Math.min(...cols, ...(catRef ? [catRef.range.startCol] : []));
  return {
    startRow: headerRow !== null && headerRow < firstRow ? headerRow : firstRow,
    startCol,
    endRow: lastRow,
    endCol: Math.max(...cols),
  };
}

function refMatches(parsedText: string | undefined, resolvedRef: { sheetIndex: number; range: RangeCoord } | undefined, wb: Workbook): boolean {
  if (!parsedText) return resolvedRef === undefined;
  const parsed = parseQualifiedRef(parsedText);
  if (!parsed || !resolvedRef) return false;
  const target = { sheetName: wb.sheets[resolvedRef.sheetIndex]?.name ?? '', range: resolvedRef.range };
  return refKey(parsed) === refKey(target);
}

function seriesMatch(parsed: ParsedChartSeries, resolved: ReturnType<typeof resolveChartSource>['series'][number], wb: Workbook): boolean {
  if (!parsed.nameRef && parsed.name.trim() !== '') return false;
  return refMatches(parsed.nameRef, resolved.nameRef, wb) && refMatches(parsed.valRef, resolved.valueRef, wb);
}

function isDerivable(parsed: ParsedChart, spec: ChartSpec, hostIndex: number, wb: Workbook): boolean {
  const resolved = resolveChartSource(wb, hostIndex, spec);
  if (resolved.series.length !== parsed.series.length) return false;
  const parsedCat = parsed.series.find((s) => s.catRef)?.catRef;
  if (!refMatches(parsedCat, resolved.categories?.ref, wb)) return false;
  if (!parsedCat && parsed.series.some((s) => s.categories.length > 0)) return false;
  return parsed.series.every((s, i) => seriesMatch(s, resolved.series[i], wb));
}

function explicitSeries(parsed: ParsedChart): ChartSeriesSource[] {
  return parsed.series.map((s) => ({
    ...(s.name ? { name: s.name } : {}),
    ...(s.nameRef ? { nameRef: s.nameRef } : {}),
    ...(s.catRef ? { catRef: s.catRef } : {}),
    ...(s.valRef ? { valRef: s.valRef } : {}),
    categories: s.categories,
    ...(s.categoriesNumeric ? { categoriesNumeric: true } : {}),
    values: s.values,
    ...(s.color ? { color: s.color } : {}),
  }));
}

/** Bounding range of all host-sheet refs, so the sheet renderer still has something to show. */
function boundingRange(parsed: ParsedChart, hostName: string): string {
  const refs = parsed.series
    .flatMap((s) => [s.valRef, s.catRef])
    .map((text) => (text ? parseQualifiedRef(text) : null))
    .filter((ref): ref is Ref => ref !== null && sameSheet(ref, hostName));
  if (refs.length === 0) return '';
  const box = {
    startRow: Math.min(...refs.map((r) => r.range.startRow)),
    startCol: Math.min(...refs.map((r) => r.range.startCol)),
    endRow: Math.max(...refs.map((r) => r.range.endRow)),
    endCol: Math.max(...refs.map((r) => r.range.endCol)),
  };
  return formatRangeRef(box.startRow, box.startCol, box.endRow, box.endCol);
}

function customColors(parsed: ParsedChart): string[] | undefined {
  const colors = parsed.series.map((s, i) => s.color ?? CHART_SOURCE_COLORS[i % CHART_SOURCE_COLORS.length]);
  const differs = colors.some((color, i) => color !== CHART_SOURCE_COLORS[i % CHART_SOURCE_COLORS.length]);
  return differs ? colors : undefined;
}

/** Builds the sheet chart for a parsed chart part. `parsed.kind` must be non-null. */
export function importChartSpec(wb: Workbook, hostIndex: number, parsed: ParsedChart, box: ChartBox, id: string): ChartSpec | null {
  if (parsed.kind === null) return null;
  const host = wb.sheets[hostIndex];
  const range = candidateRange(parsed, host.name);
  const base: ChartSpec = {
    id,
    type: parsed.kind,
    title: parsed.title,
    dataRange: range ? formatRangeRef(range.startRow, range.startCol, range.endRow, range.endCol) : '',
    ...box,
    ...(parsed.hasLegend ? {} : { showLegend: false }),
  };
  if (range && isDerivable(parsed, base, hostIndex, wb)) {
    const colors = customColors(parsed);
    return colors ? { ...base, colors } : base;
  }
  return { ...base, dataRange: boundingRange(parsed, host.name), series: explicitSeries(parsed) };
}
