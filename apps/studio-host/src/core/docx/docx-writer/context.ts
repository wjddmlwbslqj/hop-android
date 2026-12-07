import type { Block, CharFormat, ImageAsset } from '../model';
import type { WarningSink } from '../warnings';
import { el, type XmlElement } from '../xml';
import { PACKAGE_RELS_NS } from './namespaces';

interface RelationshipEntry {
  id: string;
  type: string;
  target: string;
}

/** Relationships of one package part (`word/_rels/document.xml.rels`, ...). Ids are unique per part. */
export class Relationships {
  private readonly entries: RelationshipEntry[] = [];

  add(type: string, target: string): string {
    const existing = this.entries.find((entry) => entry.type === type && entry.target === target);
    if (existing) return existing.id;
    const id = `rId${this.entries.length + 1}`;
    this.entries.push({ id, type, target });
    return id;
  }

  get size(): number {
    return this.entries.length;
  }

  /** Targets of this part's relationships (relative to the part's folder). */
  targets(): string[] {
    return this.entries.map((entry) => entry.target);
  }

  toXml(): XmlElement {
    return el('Relationships', { xmlns: PACKAGE_RELS_NS }, this.entries.map((entry) => el('Relationship', {
      Id: entry.id, Type: entry.type, Target: entry.target,
    })));
  }
}

/** Which story a block belongs to; notes can only be referenced from the main body. */
export type Story = 'body' | 'header' | 'note';

/** Where blocks are being written: the owning part's relationships and the container kind. */
export interface BlockScope {
  rels: Relationships;
  story: Story;
  /** Inside a table cell, where page breaks do not apply. */
  inCell: boolean;
}

export interface MediaEntry {
  asset: ImageAsset;
  /** Archive path, e.g. `word/media/image1.png`. */
  path: string;
}

export interface NoteSink {
  /** Registers a foot/endnote body and returns its id for the reference run. */
  add(kind: 'footnote' | 'endnote', blocks: Block[]): number;
}

/** Shared state while serializing one document. */
export interface DocxWriterContext {
  /** Character formatting written in `w:docDefaults`; runs only carry differences. */
  baseChar: CharFormat;
  media: ReadonlyMap<string, MediaEntry>;
  /** Model list id -> `w:numId`. */
  numIds: ReadonlyMap<string, number>;
  notes: NoteSink;
  warnings: WarningSink;
  nextDrawingId(): number;
  writeBlocks(blocks: Block[], scope: BlockScope): XmlElement[];
}

export function createCounter(start: number): () => number {
  let next = start;
  return () => {
    const value = next;
    next += 1;
    return value;
  };
}
