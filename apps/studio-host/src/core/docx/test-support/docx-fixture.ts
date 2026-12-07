// Test-only helpers that build DOCX packages from XML strings, so tests never
// need committed binary fixtures.

import { zipSync } from 'fflate';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const NAMESPACES = [
  `xmlns:w="${W_NS}"`,
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
  'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"',
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"',
  'xmlns:v="urn:schemas-microsoft-com:vml"',
].join(' ');
const REL_BASE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

export interface DocxFixture {
  /** Children of `w:body` (paragraphs, tables, final `w:sectPr`). */
  body: string;
  /** Children of `w:styles`. */
  styles?: string;
  /** Children of `w:numbering`. */
  numbering?: string;
  /** Children of `w:footnotes`. */
  footnotes?: string;
  /** Header/footer parts: relationship id -> children of `w:hdr` / `w:ftr`. */
  headers?: Record<string, string>;
  footers?: Record<string, string>;
  /** Media: relationship id -> file name + bytes (stored under word/media/). */
  media?: Record<string, { name: string; bytes: Uint8Array }>;
  theme?: string;
}

const encoder = new TextEncoder();

export function buildDocx(fixture: DocxFixture): Uint8Array {
  const files: Record<string, Uint8Array> = {};
  const rels: string[] = [];
  const add = (path: string, xml: string): void => {
    files[path] = encoder.encode(DECL + xml);
  };
  add('[Content_Types].xml', contentTypes());
  add('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL_BASE}/officeDocument" Target="word/document.xml"/></Relationships>`);
  add('word/document.xml', `<w:document ${NAMESPACES}><w:body>${fixture.body}</w:body></w:document>`);
  const part = (relId: string, type: string, target: string, xml: string): void => {
    rels.push(`<Relationship Id="${relId}" Type="${REL_BASE}/${type}" Target="${target}"/>`);
    add(`word/${target}`, xml);
  };
  if (fixture.styles !== undefined) part('rIdStyles', 'styles', 'styles.xml', `<w:styles ${NAMESPACES}>${fixture.styles}</w:styles>`);
  if (fixture.numbering !== undefined) part('rIdNumbering', 'numbering', 'numbering.xml', `<w:numbering ${NAMESPACES}>${fixture.numbering}</w:numbering>`);
  if (fixture.footnotes !== undefined) part('rIdFootnotes', 'footnotes', 'footnotes.xml', `<w:footnotes ${NAMESPACES}>${fixture.footnotes}</w:footnotes>`);
  if (fixture.theme !== undefined) part('rIdTheme', 'theme', 'theme/theme1.xml', fixture.theme);
  for (const [relId, xml] of Object.entries(fixture.headers ?? {})) part(relId, 'header', `${relId}.xml`, `<w:hdr ${NAMESPACES}>${xml}</w:hdr>`);
  for (const [relId, xml] of Object.entries(fixture.footers ?? {})) part(relId, 'footer', `${relId}.xml`, `<w:ftr ${NAMESPACES}>${xml}</w:ftr>`);
  for (const [relId, media] of Object.entries(fixture.media ?? {})) {
    rels.push(`<Relationship Id="${relId}" Type="${REL_BASE}/image" Target="media/${media.name}"/>`);
    files[`word/media/${media.name}`] = media.bytes;
  }
  add('word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`);
  return zipSync(files);
}

function contentTypes(): string {
  return '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    + '<Default Extension="xml" ContentType="application/xml"/>'
    + '<Default Extension="png" ContentType="image/png"/>'
    + '<Default Extension="emf" ContentType="image/x-emf"/>'
    + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    + '</Types>';
}

/** `<w:p>` with optional paragraph properties and runs. */
export function paragraph(runs: string, pPr = ''): string {
  return `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
}

/** `<w:r>` with optional run properties; text keeps spaces. */
export function run(text: string, rPr = ''): string {
  return `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${escape(text)}</w:t></w:r>`;
}

export function escape(text: string): string {
  return text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

/** Inline picture (`wp:inline`) of the given size in EMU. */
export function inlineImage(relId: string, cx: number, cy: number): string {
  return `<w:r><w:drawing><wp:inline><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="1" name="Picture 1"/>`
    + `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>`
    + `<pic:blipFill><a:blip r:embed="${relId}"/></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm></pic:spPr>`
    + '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
}

/** Floating picture (`wp:anchor`) positioned relative to the page. */
export function anchoredImage(relId: string, cx: number, cy: number, x: number, y: number): string {
  return `<w:r><w:drawing><wp:anchor behindDoc="0" simplePos="0" relativeHeight="1" locked="0" layoutInCell="1" allowOverlap="1">`
    + `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>${x}</wp:posOffset></wp:positionH>`
    + `<wp:positionV relativeFrom="page"><wp:posOffset>${y}</wp:posOffset></wp:positionV>`
    + `<wp:extent cx="${cx}" cy="${cy}"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="2" name="Picture 2"/>`
    + `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>`
    + `<pic:blipFill><a:blip r:embed="${relId}"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
}

/** 2x1 PNG (red, blue). */
export const TINY_PNG = Uint8Array.from(atob(
  'iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAIAAAB7QOjdAAAADUlEQVR42mP4zwAE/wEHAAH/PX2MSQAAAABJRU5ErkJggg==',
), (char) => char.charCodeAt(0));
