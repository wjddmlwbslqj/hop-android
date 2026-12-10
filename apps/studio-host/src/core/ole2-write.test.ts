import { describe, expect, it } from 'vitest';
import { findOleStream, parseOleDirectory } from './ole2';
import { writeOle2 } from './ole2-write';

function filled(size: number, seed: number): Uint8Array {
  const out = new Uint8Array(size);
  for (let i = 0; i < size; i += 1) out[i] = (i * 31 + seed) & 0xff;
  return out;
}

describe('writeOle2', () => {
  it('round-trips mini and regular streams through the OLE2 reader', () => {
    const streams = [
      { name: 'Workbook', data: filled(10_000, 1) },
      { name: '\u0005SummaryInformation', data: filled(200, 2) },
      { name: 'Tiny', data: filled(1, 3) },
      { name: 'Exact', data: filled(4096, 4) },
      { name: 'Empty', data: new Uint8Array() },
    ];
    const bytes = writeOle2(streams);
    expect(bytes.byteLength % 512).toBe(0);
    const ole = parseOleDirectory(bytes);
    expect(ole).not.toBeNull();
    for (const stream of streams) {
      expect(findOleStream(ole!, stream.name)).toEqual(stream.data);
    }
  });

  it('spills the FAT locations into DIFAT sectors for large files', () => {
    const big = filled(7_500_000, 5);
    const ole = parseOleDirectory(writeOle2([{ name: 'Big', data: big }]));
    const read = findOleStream(ole!, 'Big')!;
    expect(read.byteLength).toBe(big.byteLength);
    expect(read.every((b, i) => b === big[i])).toBe(true);
  });
});
