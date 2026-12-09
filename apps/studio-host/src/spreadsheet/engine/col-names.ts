/** Column letters <-> zero-based indexes (`A` = 0, `AA` = 26). Pure and dependency free, so every formula module can share it. */
export function colIndexToName(col: number): string {
  if (!Number.isFinite(col) || col < 0) return 'A';
  let n = Math.floor(col) + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

export function colNameToIndex(name: string): number {
  const upper = name.trim().toUpperCase();
  if (!/^[A-Z]{1,3}$/.test(upper)) return -1;
  let col = 0;
  for (let i = 0; i < upper.length; i += 1) {
    col = col * 26 + (upper.charCodeAt(i) - 64);
  }
  return col - 1;
}
