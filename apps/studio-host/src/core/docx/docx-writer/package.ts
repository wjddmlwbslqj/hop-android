import type { ImageAsset, ImageFormat } from '../model';
import { el, type XmlElement } from '../xml';
import { serializeXml } from '../xml-writer';
import { encodeUtf8, writeZip, type ZipEntryInput } from '../zip';
import { Relationships, type MediaEntry } from './context';
import { CONTENT_TYPES, CONTENT_TYPES_NS, REL_TYPES } from './namespaces';

export interface PackagePart {
  /** Archive path without a leading slash, e.g. `word/document.xml`. */
  path: string;
  contentType: string;
  root: XmlElement;
  rels?: Relationships;
}

const MEDIA_TYPES: Record<ImageFormat, { ext: string; mime: string }> = {
  png: { ext: 'png', mime: 'image/png' },
  jpeg: { ext: 'jpeg', mime: 'image/jpeg' },
  gif: { ext: 'gif', mime: 'image/gif' },
  bmp: { ext: 'bmp', mime: 'image/bmp' },
  emf: { ext: 'emf', mime: 'image/x-emf' },
  wmf: { ext: 'wmf', mime: 'image/x-wmf' },
  tiff: { ext: 'tiff', mime: 'image/tiff' },
};

/** Image id -> archive path (`word/media/imageN.ext`). */
export function mediaEntries(images: ImageAsset[]): Map<string, MediaEntry> {
  const entries = new Map<string, MediaEntry>();
  images.forEach((asset, index) => {
    entries.set(asset.id, { asset, path: `word/media/image${index + 1}.${MEDIA_TYPES[asset.format].ext}` });
  });
  return entries;
}

/** Zips the parts with their relationships, docProps, content types and the referenced media. */
export function buildPackage(parts: PackagePart[], media: ReadonlyMap<string, MediaEntry>): Uint8Array {
  const allParts = [...parts, ...propertyParts()];
  const usedMedia = referencedMedia(allParts, media);
  const entries: ZipEntryInput[] = [
    xmlEntry('[Content_Types].xml', contentTypes(allParts, usedMedia)),
    xmlEntry('_rels/.rels', packageRelationships().toXml()),
  ];
  for (const part of allParts) {
    entries.push(xmlEntry(part.path, part.root));
    if (part.rels && part.rels.size > 0) entries.push(xmlEntry(relsPath(part.path), part.rels.toXml()));
  }
  for (const entry of usedMedia) entries.push({ path: entry.path, data: entry.asset.bytes, store: true });
  return writeZip(entries);
}

function xmlEntry(path: string, root: XmlElement): ZipEntryInput {
  return { path, data: encodeUtf8(serializeXml(root)) };
}

/** `word/document.xml` -> `word/_rels/document.xml.rels`. */
export function relsPath(partPath: string): string {
  const slash = partPath.lastIndexOf('/');
  return `${partPath.slice(0, slash + 1)}_rels/${partPath.slice(slash + 1)}.rels`;
}

/** Media targeted by some part (targets are relative to `word/`). */
function referencedMedia(parts: PackagePart[], media: ReadonlyMap<string, MediaEntry>): MediaEntry[] {
  const targets = new Set(parts.flatMap((part) => part.rels?.targets() ?? []).map((target) => `word/${target}`));
  return [...media.values()].filter((entry) => targets.has(entry.path));
}

function contentTypes(parts: PackagePart[], media: MediaEntry[]): XmlElement {
  const defaults = new Map<string, string>([['rels', CONTENT_TYPES.relationships], ['xml', CONTENT_TYPES.xml]]);
  for (const entry of media) defaults.set(MEDIA_TYPES[entry.asset.format].ext, MEDIA_TYPES[entry.asset.format].mime);
  return el('Types', { xmlns: CONTENT_TYPES_NS }, [
    ...[...defaults].map(([extension, type]) => el('Default', { Extension: extension, ContentType: type })),
    ...parts.map((part) => el('Override', { PartName: `/${part.path}`, ContentType: part.contentType })),
  ]);
}

function packageRelationships(): Relationships {
  const rels = new Relationships();
  rels.add(REL_TYPES.officeDocument, 'word/document.xml');
  rels.add(REL_TYPES.coreProperties, 'docProps/core.xml');
  rels.add(REL_TYPES.extendedProperties, 'docProps/app.xml');
  return rels;
}

/** Core/extended properties without any personal data (no author, no timestamps). */
function propertyParts(): PackagePart[] {
  const core = el('cp:coreProperties', {
    'xmlns:cp': 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties',
    'xmlns:dc': 'http://purl.org/dc/elements/1.1/',
    'xmlns:dcterms': 'http://purl.org/dc/terms/',
    'xmlns:dcmitype': 'http://purl.org/dc/dcmitype/',
    'xmlns:xsi': 'http://www.w3.org/2001/XMLSchema-instance',
  });
  const app = el('Properties', {
    xmlns: 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties',
    'xmlns:vt': 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes',
  }, [el('Application', {}, ['HOP'])]);
  return [
    { path: 'docProps/core.xml', contentType: CONTENT_TYPES.coreProperties, root: core },
    { path: 'docProps/app.xml', contentType: CONTENT_TYPES.extendedProperties, root: app },
  ];
}
