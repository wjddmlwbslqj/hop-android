import type { ImageAsset, ImageFormat } from '../model';
import { attr, childElements, el, firstChild, parseXml, type XmlElement } from '../xml';
import { serializeXml } from '../xml-writer';
import { decodeXmlBytes, encodeUtf8, writeZip, type ZipEntries, type ZipEntryInput } from '../zip';

const MEDIA_TYPES: Record<ImageFormat, { ext: string; mime: string }> = {
  png: { ext: 'png', mime: 'image/png' },
  jpeg: { ext: 'jpg', mime: 'image/jpeg' },
  gif: { ext: 'gif', mime: 'image/gif' },
  bmp: { ext: 'bmp', mime: 'image/bmp' },
  emf: { ext: 'emf', mime: 'image/x-emf' },
  wmf: { ext: 'wmf', mime: 'image/x-wmf' },
  tiff: { ext: 'tif', mime: 'image/tiff' },
};

/** rhwp marks HWPX converted from HWP5 with this entry; a DOCX import is not HWP5-derived. */
const HWP5_ORIGIN_MARKER = 'META-INF/rhwp-hwp5-origin';
const RDF_PKG = 'http://www.hancom.co.kr/hwpml/2016/meta/pkg#';

export function binDataPath(asset: ImageAsset): string {
  return `BinData/${asset.id}.${MEDIA_TYPES[asset.format].ext}`;
}

export function sectionPath(index: number): string {
  return `Contents/section${index}.xml`;
}

export function templateXml(entries: ZipEntries, path: string): XmlElement {
  const bytes = entries.get(path);
  if (!bytes) throw new Error('HWPX_TEMPLATE_INVALID');
  return parseXml(decodeXmlBytes(bytes));
}

/** Rewrites the OPF manifest/spine for the generated sections and images. */
export function buildContentHpf(template: XmlElement, sectionCount: number, images: ImageAsset[]): XmlElement {
  const manifest = firstChild(template, 'opf:manifest');
  const spine = firstChild(template, 'opf:spine');
  if (!manifest || !spine) throw new Error('HWPX_TEMPLATE_INVALID');
  const isSection = (item: XmlElement): boolean => /^section\d+$/.test(attr(item, 'id') ?? attr(item, 'idref') ?? '');
  const sectionItems = Array.from({ length: sectionCount }, (_unused, index) => el('opf:item', {
    id: `section${index}`, href: sectionPath(index), 'media-type': 'application/xml',
  }));
  const imageItems = images.map((asset) => el('opf:item', {
    id: asset.id, href: binDataPath(asset), 'media-type': MEDIA_TYPES[asset.format].mime, isEmbeded: 1,
  }));
  const kept = childElements(manifest, 'opf:item').filter((item) => !isSection(item));
  const headerIndex = kept.findIndex((item) => attr(item, 'id') === 'header');
  kept.splice(headerIndex + 1, 0, ...sectionItems);
  manifest.children = [...kept, ...imageItems];
  const spineKept = childElements(spine, 'opf:itemref').filter((item) => !isSection(item));
  spine.children = [...spineKept, ...sectionItems.map((item) => el('opf:itemref', { idref: item.attrs.id, linear: 'yes' }))];
  return template;
}

/** Lists every section in `META-INF/container.rdf` like the engine does for section0. */
export function buildContainerRdf(template: XmlElement, sectionCount: number): XmlElement {
  const isSectionDescription = (node: XmlElement): boolean => /section\d+\.xml$/.test(
    attr(node, 'rdf:about') || attr(firstChild(node, 'ns0:hasPart'), 'rdf:resource') || '',
  );
  const kept = childElements(template).filter((node) => !isSectionDescription(node));
  const additions: XmlElement[] = [];
  for (let index = 0; index < sectionCount; index += 1) {
    additions.push(
      el('rdf:Description', { 'rdf:about': '' }, [el('ns0:hasPart', { 'xmlns:ns0': RDF_PKG, 'rdf:resource': sectionPath(index) })]),
      el('rdf:Description', { 'rdf:about': sectionPath(index) }, [el('rdf:type', { 'rdf:resource': `${RDF_PKG}SectionFile` })]),
    );
  }
  const documentType = kept.findIndex((node) => attr(firstChild(node, 'rdf:type'), 'rdf:resource') === `${RDF_PKG}Document`);
  if (documentType >= 0) kept.splice(documentType, 0, ...additions);
  else kept.push(...additions);
  template.children = kept;
  return template;
}

export interface PackageParts {
  header: XmlElement;
  sections: XmlElement[];
  contentHpf: XmlElement;
  containerRdf: XmlElement;
  images: ImageAsset[];
}

/** Writes the final archive: template entries in order, generated parts substituted, mimetype stored first. */
export function assemblePackage(template: ZipEntries, parts: PackageParts): Uint8Array {
  const xml = (element: XmlElement): Uint8Array => encodeUtf8(serializeXml(element));
  const replaced = new Map<string, Uint8Array>([
    ['Contents/header.xml', xml(parts.header)],
    ['Contents/content.hpf', xml(parts.contentHpf)],
    ['META-INF/container.rdf', xml(parts.containerRdf)],
  ]);
  const entries: ZipEntryInput[] = [{ path: 'mimetype', data: template.get('mimetype') ?? encodeUtf8('application/hwp+zip'), store: true }];
  for (const [path, data] of template) {
    if (path === 'mimetype' || path === HWP5_ORIGIN_MARKER || /^Contents\/section\d+\.xml$/.test(path) || path.startsWith('BinData/')) continue;
    entries.push({ path, data: replaced.get(path) ?? data });
    if (path === 'Contents/header.xml') {
      parts.sections.forEach((section, index) => entries.push({ path: sectionPath(index), data: xml(section) }));
      for (const asset of parts.images) entries.push({ path: binDataPath(asset), data: asset.bytes });
    }
  }
  return writeZip(entries);
}
