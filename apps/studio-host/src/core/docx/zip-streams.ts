export const MAX_ENTRY_UNCOMPRESSED_BYTES = 64 * 1024 * 1024;
export const MAX_TOTAL_UNCOMPRESSED_BYTES = 128 * 1024 * 1024;

export class ZipLimitError extends Error {
  constructor(name: string) {
    super(`ZIP entry ${name} exceeds the decompression limit`);
    this.name = 'ZipLimitError';
  }
}

/** Uncompressed bytes still allowed across every entry of one archive. */
export class InflateBudget {
  private remaining = MAX_TOTAL_UNCOMPRESSED_BYTES;

  take(name: string, bytes: number): void {
    if (bytes > this.remaining) throw new ZipLimitError(name);
    this.remaining -= bytes;
  }
}

function blobStream(input: Uint8Array) {
  const copy = new Uint8Array(input.byteLength);
  copy.set(input);
  return new Blob([copy]).stream();
}

export function concatChunks(chunks: Uint8Array[], totalLength: number): Uint8Array {
  const out = new Uint8Array(totalLength);
  let offset = 0;
  for (const chunk of chunks) {
    out.set(chunk, offset);
    offset += chunk.byteLength;
  }
  return out;
}

export async function compressDeflateRaw(data: Uint8Array): Promise<Uint8Array | null> {
  if (data.byteLength <= 64 || typeof CompressionStream !== 'function') return null;
  try {
    const stream = blobStream(data).pipeThrough(new CompressionStream('deflate-raw'));
    const compressed = new Uint8Array(await new Response(stream).arrayBuffer());
    return compressed.byteLength < data.byteLength ? compressed : null;
  } catch {
    return null;
  }
}

/** Inflates `data`, stopping as soon as the output passes the per-entry limit or the archive budget. */
export async function inflateRawBounded(data: Uint8Array, name: string, budget: InflateBudget): Promise<Uint8Array> {
  if (typeof DecompressionStream !== 'function') {
    throw new Error('DecompressionStream is not available to read deflated ZIP entries');
  }
  const reader = blobStream(data).pipeThrough(new DecompressionStream('deflate-raw')).getReader();
  const chunks: Uint8Array[] = [];
  let produced = 0;
  try {
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      if (produced + value.byteLength > MAX_ENTRY_UNCOMPRESSED_BYTES) throw new ZipLimitError(name);
      budget.take(name, value.byteLength);
      produced += value.byteLength;
      chunks.push(value);
    }
  } catch (error) {
    await reader.cancel().catch(() => undefined);
    throw error;
  }
  return concatChunks(chunks, produced);
}
