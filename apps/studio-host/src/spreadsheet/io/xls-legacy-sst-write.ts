import { MAX_RECORD_BODY, REC } from './biff-records';
import { ByteWriter, body } from './biff-writer';

const MAX_EXTSST_BUCKETS = 128;

/** Shared string table: assigns indexes and writes SST (+CONTINUE) and EXTSST. */
export class SstWriter {
  private readonly index = new Map<string, number>();
  readonly strings: string[] = [];
  total = 0;

  add(text: string): number {
    this.total += 1;
    const known = this.index.get(text);
    if (known !== undefined) return known;
    const id = this.strings.length;
    this.index.set(text, id);
    this.strings.push(text);
    return id;
  }

  /** Appends SST, its CONTINUE records and EXTSST to `out` (positions are taken from `out.length`). */
  write(out: ByteWriter): void {
    const sstStart = out.length;
    const bucketSize = Math.max(8, Math.ceil(this.strings.length / MAX_EXTSST_BUCKETS));
    const { bodies, marks } = splitStrings(this.strings, this.total, bucketSize);
    const recordStarts: number[] = [];
    bodies.forEach((b, i) => {
      recordStarts.push(out.length - sstStart);
      out.record(i === 0 ? REC.SST : REC.CONTINUE, b);
    });
    const ext = body().u16(bucketSize);
    for (const mark of marks) {
      ext.u32(sstStart + recordStarts[mark.record] + 4 + mark.offset).u16(4 + mark.offset).u16(0);
    }
    out.record(REC.EXTSST, ext);
  }
}

interface BucketMark {
  record: number;
  offset: number;
}

function splitStrings(strings: string[], total: number, bucketSize: number): { bodies: ByteWriter[]; marks: BucketMark[] } {
  const bodies: ByteWriter[] = [body().u32(total).u32(strings.length)];
  const marks: BucketMark[] = [];
  const current = (): ByteWriter => bodies[bodies.length - 1];
  strings.forEach((text, i) => {
    if (current().length + 3 + Math.min(2, text.length * 2) > MAX_RECORD_BODY) bodies.push(body());
    if (i % bucketSize === 0) marks.push({ record: bodies.length - 1, offset: current().length });
    current().u16(text.length).u8(1);
    let pos = 0;
    while (pos < text.length) {
      const room = Math.floor((MAX_RECORD_BODY - current().length) / 2);
      if (room === 0) {
        bodies.push(body().u8(1));
        continue;
      }
      const take = Math.min(room, text.length - pos);
      current().utf16(text.slice(pos, pos + take));
      pos += take;
    }
  });
  return { bodies, marks };
}
