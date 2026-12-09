/**
 * Pure mapping used to paint find matches inside the rendered slide: a match is an offset range of the paragraph text
 * (all runs concatenated); the DOM draws one span per run, so the range has to be expressed as (run, offset) pairs.
 */
export interface RunRange {
  startRun: number;
  startOffset: number;
  endRun: number;
  endOffset: number;
}

/**
 * Converts [start, end) of the concatenated run texts into run-relative boundaries. Zero-length runs are skipped
 * (they render as a no-break space but own no characters). Returns null for empty / out-of-range input.
 */
export function runRangeFor(runTexts: readonly string[], start: number, end: number): RunRange | null {
  if (!(end > start) || start < 0) return null;
  let pos = 0;
  let startRun = -1;
  let startOffset = 0;
  let endRun = -1;
  let endOffset = 0;
  for (let i = 0; i < runTexts.length; i += 1) {
    const len = runTexts[i].length;
    if (len === 0) continue;
    const runStart = pos;
    const runEnd = pos + len;
    pos = runEnd;
    if (startRun < 0 && start < runEnd) {
      startRun = i;
      startOffset = start - runStart;
    }
    if (startRun >= 0 && end > runStart) {
      endRun = i;
      endOffset = Math.min(end, runEnd) - runStart;
    }
    if (end <= runEnd) break;
  }
  if (startRun < 0 || endRun < 0) return null;
  return { startRun, startOffset, endRun, endOffset };
}
