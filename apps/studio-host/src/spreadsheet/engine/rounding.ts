export type RoundMode = 'nearest' | 'up' | 'down';

/** Moves the decimal point by `digits` places through the exponent, so no binary multiplication error appears. */
function shiftDecimal(value: number, digits: number): number {
  const [mantissa, exponent] = value.toExponential().split('e');
  return Number(`${mantissa}e${Number(exponent) + digits}`);
}

/**
 * ROUND / ROUNDUP / ROUNDDOWN like a spreadsheet: the magnitude is rounded and the sign kept, so
 * `ROUND(-2.5, 0)` is -3 (half away from zero), `ROUNDUP` goes away from zero and `ROUNDDOWN`
 * towards it. `digits` may be negative (`ROUND(1234, -2)` = 1200). The value is first reduced to
 * the 15 significant digits a spreadsheet keeps, so `ROUND(1.005, 2)` is 1.01 and not 1.
 */
export function roundDecimal(value: number, digits: number, mode: RoundMode): number {
  if (!Number.isFinite(value) || value === 0) return value;
  const places = Math.trunc(digits);
  if (places > 308) return value;
  if (places < -308) return 0;
  const magnitude = Number(Math.abs(value).toPrecision(15));
  const scaled = shiftDecimal(magnitude, places);
  if (!Number.isFinite(scaled)) return value;
  const whole = mode === 'nearest' ? Math.round(scaled) : mode === 'up' ? Math.ceil(scaled) : Math.floor(scaled);
  const result = whole === 0 ? 0 : shiftDecimal(whole, -places);
  return value < 0 ? -result || 0 : result;
}
