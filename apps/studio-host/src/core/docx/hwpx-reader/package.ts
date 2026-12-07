import { attr, childElements, firstChild, parseXml, type XmlElement } from '../xml';
import { decodeXmlBytes, readZip, type ZipEntries } from '../zip';
import { HWPX_CANONICAL_PREFIXES } from './namespaces';

const CONTENT_HPF = 'Contents/content.hpf';
const HEADER_XML = 'Contents/header.xml';
const SECTION_PATH = /^Contents\/section(\d+)\.xml$/;

export interface BinaryItem {
  path: string;
  mediaType: string;
}

/** Read-only view of an HWPX (OWPML) package as written by `wasm.exportHwpx()`. */
export class HwpxPackage {
  readonly sectionPaths: string[];
  readonly headerPath: string;
  private readonly binaryItems = new Map<string, BinaryItem>();

  constructor(private readonly entries: ZipEntries) {
    const manifest = this.readManifest();
    this.headerPath = manifest.headerPath ?? HEADER_XML;
    this.sectionPaths = manifest.sections.length > 0 ? manifest.sections : this.sectionsByName();
    if (!this.entries.has(this.headerPath) || this.sectionPaths.length === 0) throw new Error('HWPX_INVALID');
  }

  static open(bytes: Uint8Array): HwpxPackage {
    return new HwpxPackage(readZip(bytes));
  }

  bytes(path: string): Uint8Array | null {
    return this.entries.get(path) ?? null;
  }

  xml(path: string): XmlElement {
    const bytes = this.entries.get(path);
    if (!bytes) throw new Error('HWPX_INVALID');
    return parseXml(decodeXmlBytes(bytes), { canonicalPrefixes: HWPX_CANONICAL_PREFIXES });
  }

  /** `hc:img@binaryItemIDRef` -> archive entry of the embedded binary. */
  binaryItem(id: string): BinaryItem | null {
    const declared = this.binaryItems.get(id);
    if (declared) return declared;
    const guessed = [...this.entries.keys()].find((path) => path.startsWith(`BinData/${id}.`));
    return guessed ? { path: guessed, mediaType: '' } : null;
  }

  private readManifest(): { headerPath: string | null; sections: string[] } {
    const root = this.entries.has(CONTENT_HPF) ? this.xml(CONTENT_HPF) : null;
    const items = new Map<string, string>();
    let headerPath: string | null = null;
    for (const item of childElements(firstChild(root, 'opf:manifest') ?? emptyElement(), 'opf:item')) {
      const id = attr(item, 'id');
      const path = this.resolveHref(attr(item, 'href'));
      if (!id || !path) continue;
      items.set(id, path);
      if (path === HEADER_XML || id === 'header') headerPath = path;
      if (path.startsWith('BinData/')) this.binaryItems.set(id, { path, mediaType: attr(item, 'media-type') ?? '' });
    }
    const sections: string[] = [];
    for (const ref of childElements(firstChild(root, 'opf:spine') ?? emptyElement(), 'opf:itemref')) {
      const path = items.get(attr(ref, 'idref') ?? '');
      if (path && SECTION_PATH.test(path)) sections.push(path);
    }
    return { headerPath, sections };
  }

  /** Manifest hrefs are package-relative; some producers write them relative to `Contents/`. */
  private resolveHref(href: string | undefined): string | null {
    if (!href) return null;
    const clean = href.replace(/^\/+/, '');
    if (this.entries.has(clean)) return clean;
    const nested = `Contents/${clean}`;
    return this.entries.has(nested) ? nested : null;
  }

  private sectionsByName(): string[] {
    return [...this.entries.keys()]
      .map((path) => ({ path, match: SECTION_PATH.exec(path) }))
      .filter((entry): entry is { path: string; match: RegExpExecArray } => entry.match !== null)
      .sort((a, b) => Number(a.match[1]) - Number(b.match[1]))
      .map((entry) => entry.path);
  }
}

function emptyElement(): XmlElement {
  return { name: '#empty', attrs: {}, children: [] };
}
