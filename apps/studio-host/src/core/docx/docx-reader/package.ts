import { attr, childElements, parseXml, type XmlElement } from '../xml';
import { decodeXmlBytes, readZip, type ZipEntries } from '../zip';
import { OOXML_CANONICAL_PREFIXES } from './namespaces';

const OFFICE_DOCUMENT_REL = /\/officeDocument$/;
const DEFAULT_DOCUMENT_PATH = 'word/document.xml';

export interface Relationship {
  id: string;
  type: string;
  /** Absolute archive path for internal targets, raw URI for external ones. */
  target: string;
  external: boolean;
}

/** Read-only view of an OPC (DOCX) package with lazy XML parsing. */
export class DocxPackage {
  private readonly xmlCache = new Map<string, XmlElement | null>();
  private readonly relsCache = new Map<string, Map<string, Relationship>>();
  readonly documentPath: string;

  constructor(private readonly entries: ZipEntries) {
    this.documentPath = this.findDocumentPath();
  }

  static open(bytes: Uint8Array): DocxPackage {
    return new DocxPackage(readZip(bytes));
  }

  has(path: string): boolean {
    return this.entries.has(path);
  }

  bytes(path: string): Uint8Array | null {
    return this.entries.get(path) ?? null;
  }

  xml(path: string): XmlElement | null {
    if (this.xmlCache.has(path)) return this.xmlCache.get(path) ?? null;
    const bytes = this.entries.get(path);
    let parsed: XmlElement | null = null;
    if (bytes) {
      try {
        parsed = parseXml(decodeXmlBytes(bytes), { canonicalPrefixes: OOXML_CANONICAL_PREFIXES });
      } catch {
        parsed = null;
      }
    }
    this.xmlCache.set(path, parsed);
    return parsed;
  }

  relationships(partPath: string): Map<string, Relationship> {
    const cached = this.relsCache.get(partPath);
    if (cached) return cached;
    const rels = new Map<string, Relationship>();
    const root = this.xml(relsPathFor(partPath));
    for (const rel of root ? childElements(root, 'Relationship') : []) {
      const id = attr(rel, 'Id');
      const target = attr(rel, 'Target');
      if (!id || target === undefined) continue;
      const external = attr(rel, 'TargetMode') === 'External';
      rels.set(id, {
        id,
        type: attr(rel, 'Type') ?? '',
        target: external ? target : resolvePartPath(partPath, target),
        external,
      });
    }
    this.relsCache.set(partPath, rels);
    return rels;
  }

  /** First internal relationship target of a type suffix, e.g. '/styles'. */
  relatedPart(partPath: string, typeSuffix: string): string | null {
    for (const rel of this.relationships(partPath).values()) {
      if (!rel.external && rel.type.endsWith(typeSuffix)) return rel.target;
    }
    return null;
  }

  private findDocumentPath(): string {
    const root = this.xml('_rels/.rels');
    for (const rel of root ? childElements(root, 'Relationship') : []) {
      const target = attr(rel, 'Target');
      if (target && OFFICE_DOCUMENT_REL.test(attr(rel, 'Type') ?? '')) {
        const path = resolvePartPath('', target);
        if (this.entries.has(path)) return path;
      }
    }
    return DEFAULT_DOCUMENT_PATH;
  }
}

export function relsPathFor(partPath: string): string {
  const slash = partPath.lastIndexOf('/');
  const dir = slash >= 0 ? partPath.slice(0, slash + 1) : '';
  return `${dir}_rels/${partPath.slice(slash + 1)}.rels`;
}

/** Resolves a relationship target against the source part's directory. */
export function resolvePartPath(sourcePart: string, target: string): string {
  const cleanTarget = target.split(/[?#]/, 1)[0] ?? '';
  const baseSegments = cleanTarget.startsWith('/') ? [] : sourcePart.split('/').slice(0, -1);
  const segments = [...baseSegments];
  for (const segment of cleanTarget.split('/')) {
    if (segment === '' || segment === '.') continue;
    if (segment === '..') segments.pop();
    else segments.push(decodeSegment(segment));
  }
  return segments.join('/');
}

function decodeSegment(segment: string): string {
  try {
    return decodeURIComponent(segment);
  } catch {
    return segment;
  }
}
