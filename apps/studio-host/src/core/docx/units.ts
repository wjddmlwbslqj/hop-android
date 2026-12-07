// Unit conversions between OOXML (WordprocessingML/DrawingML) and HWPX.
// HWPUNIT is 1/7200 inch; the intermediate model stores every length in it.

export const HWPUNIT_PER_INCH = 7200;
export const HWPUNIT_PER_POINT = 100;

/** 1 twip = 1/1440 inch = 5 HWPUNIT. */
export function twipsToHwp(twips: number): number {
  return Math.round(twips * 5);
}

export function hwpToTwips(hwp: number): number {
  return Math.round(hwp / 5);
}

/** 1 EMU = 1/914400 inch = 1/127 HWPUNIT. */
export function emuToHwp(emu: number): number {
  return Math.round(emu / 127);
}

export function hwpToEmu(hwp: number): number {
  return Math.round(hwp * 127);
}

export function pointsToHwp(points: number): number {
  return Math.round(points * HWPUNIT_PER_POINT);
}

/** `w:sz` half-points -> points. 24 -> 12pt. */
export function halfPointsToPoints(halfPoints: number): number {
  return halfPoints / 2;
}

/** HWPX `charPr@height` is points * 100 (= half-points * 50). */
export function pointsToCharHeight(points: number): number {
  return Math.round(points * 100);
}

/** `w:spacing@line` with lineRule=auto is 240ths of a line: 240 -> 100%. */
export function autoLineToPercent(line: number): number {
  return Math.round((line / 240) * 100);
}

export function percentToAutoLine(percent: number): number {
  return Math.round((percent / 100) * 240);
}

/** Border width in eighths of a point (`w:sz` of borders) -> millimetres. */
export function eighthPointsToMm(eighths: number): number {
  return ((eighths / 8) * 25.4) / 72;
}

export function hwpToMm(hwp: number): number {
  return (hwp / HWPUNIT_PER_INCH) * 25.4;
}

/** Parses an OOXML integer measurement; returns undefined for missing/invalid values. */
export function parseMeasure(value: string | undefined): number | undefined {
  if (value === undefined || value === '') return undefined;
  const parsed = Number.parseFloat(value);
  return Number.isFinite(parsed) ? parsed : undefined;
}

/** Parses universal measures such as "12pt", "1in", "2.5cm" (VML/strict OOXML) into HWPUNIT. */
export function universalMeasureToHwp(value: string | undefined): number | undefined {
  if (!value) return undefined;
  const match = /^\s*(-?\d+(?:\.\d+)?)\s*(pt|in|cm|mm|pc|pi|px)?\s*$/i.exec(value);
  if (!match) return undefined;
  const amount = Number.parseFloat(match[1]);
  switch ((match[2] ?? 'px').toLowerCase()) {
    case 'pt': return Math.round(amount * 100);
    case 'in': return Math.round(amount * HWPUNIT_PER_INCH);
    case 'cm': return Math.round((amount / 2.54) * HWPUNIT_PER_INCH);
    case 'mm': return Math.round((amount / 25.4) * HWPUNIT_PER_INCH);
    case 'pc':
    case 'pi': return Math.round(amount * 1200);
    default: return Math.round(amount * 75);
  }
}
