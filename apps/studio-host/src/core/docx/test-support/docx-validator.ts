// Test-only structural validator for DOCX packages produced by the writer:
// package integrity (content types, relationships) and the WordprocessingML
// rules Word enforces when opening a file.

import { attr, childElements, isElement, parseXml, textContent, type XmlElement } from '../xml';
import { decodeXmlBytes, readZip, type ZipEntries } from '../zip';
import { rankTable } from './docx-schema-order';

const BLOCKS = new Set(['w:p', 'w:tbl', 'w:sdt', 'w:bookmarkStart', 'w:bookmarkEnd']);
const PG_MAR_ATTRS = ['w:top', 'w:right', 'w:bottom', 'w:left', 'w:header', 'w:footer', 'w:gutter'];
const ANCHOR_ATTRS = ['relativeHeight', 'behindDoc', 'locked', 'layoutInCell', 'allowOverlap'];

export class DocxPackageView {
  readonly entries: ZipEntries;
  private readonly cache = new Map<string, XmlElement>();

  constructor(bytes: Uint8Array) {
    this.entries = readZip(bytes);
  }

  has(path: string): boolean {
    return this.entries.has(path);
  }

  xml(path: string): XmlElement {
    const cached = this.cache.get(path);
    if (cached) return cached;
    const bytes = this.entries.get(path);
    if (!bytes) throw new Error(`missing part ${path}`);
    const root = parseXml(decodeXmlBytes(bytes));
    this.cache.set(path, root);
    return root;
  }

  /** Relationship id -> resolved archive path for a part. */
  relationships(partPath: string): Map<string, string> {
    const slash = partPath.lastIndexOf('/');
    const relsPath = `${partPath.slice(0, slash + 1)}_rels/${partPath.slice(slash + 1)}.rels`;
    const map = new Map<string, string>();
    if (!this.has(relsPath)) return map;
    for (const rel of childElements(this.xml(relsPath), 'Relationship')) {
      map.set(attr(rel, 'Id') ?? '', resolvePath(partPath.slice(0, slash + 1), attr(rel, 'Target') ?? ''));
    }
    return map;
  }

  xmlParts(): string[] {
    return [...this.entries.keys()].filter((path) => path.endsWith('.xml') || path.endsWith('.rels'));
  }
}

function resolvePath(base: string, target: string): string {
  const segments = (target.startsWith('/') ? target.slice(1) : base + target).split('/');
  const out: string[] = [];
  for (const segment of segments) {
    if (segment === '..') out.pop();
    else if (segment !== '.' && segment !== '') out.push(segment);
  }
  return out.join('/');
}

/** Returns human-readable problems; an empty array means the package passed every check. */
export function validateDocx(bytes: Uint8Array): string[] {
  const view = new DocxPackageView(bytes);
  const problems: string[] = [];
  checkContentTypes(view, problems);
  checkRelationships(view, problems);
  const docPrIds = new Set<string>();
  for (const path of view.xmlParts().filter((part) => part.startsWith('word/') && part.endsWith('.xml'))) {
    walk(view.xml(path), path, problems, docPrIds);
    checkReferences(view, path, problems);
  }
  checkBody(view, problems);
  return problems;
}

function checkContentTypes(view: DocxPackageView, problems: string[]): void {
  const types = view.xml('[Content_Types].xml');
  const defaults = new Set(childElements(types, 'Default').map((entry) => (attr(entry, 'Extension') ?? '').toLowerCase()));
  const overrides = new Set(childElements(types, 'Override').map((entry) => attr(entry, 'PartName') ?? ''));
  for (const override of overrides) if (!view.has(override.slice(1))) problems.push(`override without part ${override}`);
  for (const path of view.entries.keys()) {
    if (path === '[Content_Types].xml') continue;
    const extension = path.slice(path.lastIndexOf('.') + 1).toLowerCase();
    if (!overrides.has(`/${path}`) && !defaults.has(extension)) problems.push(`no content type for ${path}`);
  }
}

function checkRelationships(view: DocxPackageView, problems: string[]): void {
  for (const path of [...view.entries.keys()].filter((entry) => entry.endsWith('.rels'))) {
    const ids = new Set<string>();
    for (const rel of childElements(view.xml(path), 'Relationship')) {
      const id = attr(rel, 'Id') ?? '';
      if (ids.has(id)) problems.push(`duplicate relationship id ${id} in ${path}`);
      ids.add(id);
    }
    const owner = path.replace('_rels/', '').replace(/\.rels$/, '');
    for (const [id, target] of view.relationships(owner)) {
      if (!view.has(target)) problems.push(`relationship ${id} in ${path} targets missing ${target}`);
    }
  }
}

/** Every r:id / r:embed in a part must name one of the part's relationships. */
function checkReferences(view: DocxPackageView, path: string, problems: string[]): void {
  const rels = view.relationships(path);
  const visit = (element: XmlElement): void => {
    for (const name of ['r:id', 'r:embed']) {
      const id = attr(element, name);
      if (id !== undefined && !rels.has(id)) problems.push(`${path}: ${element.name} ${name}=${id} has no relationship`);
    }
    for (const child of element.children) if (isElement(child)) visit(child);
  };
  visit(view.xml(path));
}

function checkBody(view: DocxPackageView, problems: string[]): void {
  const body = childElements(view.xml('word/document.xml'), 'w:body')[0];
  const children = body ? childElements(body) : [];
  if (children[children.length - 1]?.name !== 'w:sectPr') problems.push('w:sectPr is not the last child of w:body');
  if (children.filter((child) => child.name === 'w:sectPr').length !== 1) problems.push('w:body must have one w:sectPr');
}

function walk(element: XmlElement, path: string, problems: string[], docPrIds: Set<string>): void {
  checkOrder(element, path, problems);
  checkElement(element, path, problems, docPrIds);
  for (const child of element.children) if (isElement(child)) walk(child, path, problems, docPrIds);
}

function checkOrder(element: XmlElement, path: string, problems: string[]): void {
  const ranks = rankTable(element.name);
  if (!ranks) return;
  let previous = -1;
  for (const child of childElements(element)) {
    const rank = ranks.get(child.name);
    if (rank === undefined) problems.push(`${path}: unexpected ${child.name} in ${element.name}`);
    else if (rank < previous) problems.push(`${path}: ${child.name} out of order in ${element.name}`);
    else previous = rank;
  }
}

function checkElement(element: XmlElement, path: string, problems: string[], docPrIds: Set<string>): void {
  const children = childElements(element);
  const firstOnly = (name: string): void => {
    if (children.slice(1).some((child) => child.name === name)) problems.push(`${path}: ${name} must be the first child of ${element.name}`);
  };
  switch (element.name) {
    case 'w:p': firstOnly('w:pPr'); break;
    case 'w:r': firstOnly('w:rPr'); break;
    case 'w:tc': {
      firstOnly('w:tcPr');
      const blocks = children.filter((child) => BLOCKS.has(child.name));
      if (blocks[blocks.length - 1]?.name !== 'w:p') problems.push(`${path}: w:tc must end with w:p`);
      break;
    }
    case 'w:tr':
      if (!children.some((child) => child.name === 'w:tc')) problems.push(`${path}: w:tr without w:tc`);
      break;
    case 'w:t': {
      const text = textContent(element);
      if (/^\s|\s$/.test(text) && attr(element, 'xml:space') !== 'preserve') problems.push(`${path}: w:t needs xml:space`);
      break;
    }
    case 'w:pgMar':
      for (const name of PG_MAR_ATTRS) if (attr(element, name) === undefined) problems.push(`${path}: w:pgMar lacks ${name}`);
      break;
    case 'wp:anchor':
      for (const name of ANCHOR_ATTRS) if (attr(element, name) === undefined) problems.push(`${path}: wp:anchor lacks ${name}`);
      break;
    case 'wp:wrapTight':
    case 'wp:wrapThrough':
      if (!children.some((child) => child.name === 'wp:wrapPolygon')) problems.push(`${path}: ${element.name} lacks wp:wrapPolygon`);
      break;
    case 'wp:docPr': {
      const id = attr(element, 'id') ?? '';
      if (docPrIds.has(id)) problems.push(`duplicate wp:docPr id ${id}`);
      docPrIds.add(id);
      break;
    }
    default:
  }
}
