import type { Block, ListDefinition } from '../model';
import type { XmlElement } from '../xml';
import type { HeaderRefs } from './header-refs';
import type { PictureRef } from './picture';

export interface BlockWriteOptions {
  /** Only body text may carry paragraph page breaks (not cells, headers or footers). */
  allowPageBreaks: boolean;
}

/** Shared state while serializing one document's sections. */
export interface WriterContext {
  refs: HeaderRefs;
  lists: ReadonlyMap<string, ListDefinition>;
  pictures: ReadonlyMap<string, PictureRef>;
  nextParagraphId(): number;
  nextInstanceId(): number;
  writeBlocks(blocks: Block[], options: BlockWriteOptions): XmlElement[];
}

export function createCounter(start = 0): () => number {
  let next = start;
  return () => {
    const value = next;
    next += 1;
    return value;
  };
}
