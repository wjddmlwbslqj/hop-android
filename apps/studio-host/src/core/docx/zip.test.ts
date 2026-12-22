import { describe, expect, it } from 'vitest';
import { MAX_ENTRY_UNCOMPRESSED_BYTES, readZipEntries, writeZipEntries, ZipLimitError } from './zip';

const encode = (text: string) => new TextEncoder().encode(text);
const decode = (bytes: Uint8Array | undefined) => new TextDecoder().decode(bytes);

function withComment(zip: Uint8Array, comment: Uint8Array): Uint8Array {
  const out = new Uint8Array(zip.length + comment.length);
  out.set(zip);
  out.set(comment, zip.length);
  new DataView(out.buffer).setUint16(zip.length - 2, comment.length, true);
  return out;
}

function fakeEocd(): Uint8Array {
  const eocd = new Uint8Array(22);
  const view = new DataView(eocd.buffer);
  view.setUint32(0, 0x06054b50, true);
  view.setUint16(8, 1, true);
  view.setUint16(10, 1, true);
  view.setUint32(12, 46, true);
  view.setUint32(16, 0, true);
  return eocd;
}

function eocdOffset(zip: Uint8Array): number {
  return zip.length - 22;
}

describe('zip', () => {
  it('round-trips many entries in order, deflated and stored', async () => {
    const entries = Array.from({ length: 20 }, (_, i) => ({ name: `part/${i}.xml`, data: encode(i % 2 ? 'x'.repeat(5000 + i) : `s${i}`) }));
    const read = await readZipEntries(await writeZipEntries(entries));
    expect([...read.keys()]).toEqual(entries.map((entry) => entry.name));
    entries.forEach((entry) => expect(decode(read.get(entry.name))).toBe(decode(entry.data)));
  });

  it('skips a fake end-of-central-directory record inside the archive comment', async () => {
    const zip = await writeZipEntries([{ name: 'a.txt', data: encode('hello') }]);
    const read = await readZipEntries(withComment(zip, fakeEocd()));
    expect(decode(read.get('a.txt'))).toBe('hello');
  });

  it('rejects a central directory that points outside the archive', async () => {
    const zip = await writeZipEntries([{ name: 'a.txt', data: encode('hello') }]);
    new DataView(zip.buffer).setUint32(eocdOffset(zip) + 16, zip.length + 100, true);
    await expect(readZipEntries(zip)).rejects.toThrow(/end of central directory not found/);
  });

  it('rejects entry data that runs past the central directory', async () => {
    const zip = await writeZipEntries([{ name: 'a.txt', data: encode('hello') }]);
    const view = new DataView(zip.buffer);
    const cdOffset = view.getUint32(eocdOffset(zip) + 16, true);
    view.setUint32(cdOffset + 20, 0x7fffffff, true);
    await expect(readZipEntries(zip)).rejects.toThrow(/overruns the archive/);
  });

  it('rejects a local header offset past the data area', async () => {
    const zip = await writeZipEntries([{ name: 'a.txt', data: encode('hello') }]);
    const view = new DataView(zip.buffer);
    const cdOffset = view.getUint32(eocdOffset(zip) + 16, true);
    view.setUint32(cdOffset + 42, cdOffset, true);
    await expect(readZipEntries(zip)).rejects.toThrow(/corrupt local header/);
  });

  it('refuses an entry that declares more than 64 MB', async () => {
    const zip = await writeZipEntries([{ name: 'bomb.xml', data: encode('y'.repeat(1000)) }]);
    const view = new DataView(zip.buffer);
    const cdOffset = view.getUint32(eocdOffset(zip) + 16, true);
    view.setUint32(cdOffset + 24, MAX_ENTRY_UNCOMPRESSED_BYTES + 1, true);
    await expect(readZipEntries(zip)).rejects.toBeInstanceOf(ZipLimitError);
  });

  it('refuses archives whose entries together declare more than 128 MB', async () => {
    const zip = await writeZipEntries(['a', 'b', 'c'].map((name) => ({ name, data: encode(name) })));
    const view = new DataView(zip.buffer);
    let cursor = view.getUint32(eocdOffset(zip) + 16, true);
    for (let i = 0; i < 3; i += 1) {
      view.setUint32(cursor + 24, 50 * 1024 * 1024, true);
      cursor += 46 + view.getUint16(cursor + 28, true);
    }
    await expect(readZipEntries(zip)).rejects.toBeInstanceOf(ZipLimitError);
  });

  it('stops inflating an entry that lies about its size and expands past 64 MB', async () => {
    const zip = await writeZipEntries([{ name: 'bomb.xml', data: new Uint8Array(MAX_ENTRY_UNCOMPRESSED_BYTES + 1024) }]);
    const view = new DataView(zip.buffer);
    const cdOffset = view.getUint32(eocdOffset(zip) + 16, true);
    expect(view.getUint16(cdOffset + 10, true)).toBe(8);
    view.setUint32(cdOffset + 24, 1024, true);
    await expect(readZipEntries(zip)).rejects.toBeInstanceOf(ZipLimitError);
  }, 30_000);
});
