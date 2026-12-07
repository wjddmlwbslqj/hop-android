// OPC/WordprocessingML namespaces, relationship types and content types used by the DOCX writer.

export const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const OFFICE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WORD_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml';

/** Namespace declarations for WordprocessingML part roots (document, header, footer, notes). */
export const WORD_PART_NAMESPACES: Readonly<Record<string, string>> = Object.freeze({
  'xmlns:w': W_NS,
  'xmlns:r': R_NS,
  'xmlns:wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  'xmlns:a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
  'xmlns:pic': 'http://schemas.openxmlformats.org/drawingml/2006/picture',
});

export const PACKAGE_RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
export const CONTENT_TYPES_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
export const PICTURE_URI = 'http://schemas.openxmlformats.org/drawingml/2006/picture';

export const REL_TYPES = Object.freeze({
  officeDocument: `${OFFICE_REL}/officeDocument`,
  coreProperties: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
  extendedProperties: `${OFFICE_REL}/extended-properties`,
  styles: `${OFFICE_REL}/styles`,
  settings: `${OFFICE_REL}/settings`,
  numbering: `${OFFICE_REL}/numbering`,
  header: `${OFFICE_REL}/header`,
  footer: `${OFFICE_REL}/footer`,
  footnotes: `${OFFICE_REL}/footnotes`,
  endnotes: `${OFFICE_REL}/endnotes`,
  image: `${OFFICE_REL}/image`,
});

export const CONTENT_TYPES = Object.freeze({
  relationships: 'application/vnd.openxmlformats-package.relationships+xml',
  xml: 'application/xml',
  document: `${WORD_TYPE}.document.main+xml`,
  styles: `${WORD_TYPE}.styles+xml`,
  settings: `${WORD_TYPE}.settings+xml`,
  numbering: `${WORD_TYPE}.numbering+xml`,
  header: `${WORD_TYPE}.header+xml`,
  footer: `${WORD_TYPE}.footer+xml`,
  footnotes: `${WORD_TYPE}.footnotes+xml`,
  endnotes: `${WORD_TYPE}.endnotes+xml`,
  coreProperties: 'application/vnd.openxmlformats-package.core-properties+xml',
  extendedProperties: 'application/vnd.openxmlformats-officedocument.extended-properties+xml',
});
