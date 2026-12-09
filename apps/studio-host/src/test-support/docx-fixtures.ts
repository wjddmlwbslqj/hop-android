/**
 * Test-only DOCX helpers: a DocxWasmTarget over the real rhwp engine and a tiny OOXML package builder, so
 * import/export fidelity tests can state their document as plain WordprocessingML (the shape python-docx and
 * LibreOffice write) instead of binary fixtures.
 */
import type { HwpDocument } from '@wasm/rhwp.js';
import type { DocumentInfo } from '@/upstream/core';
import type { DocxWasmTarget } from '../core/docx';
import { writeZipEntries } from '../core/docx';

const enc = new TextEncoder();
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';

export function makeDocxTarget(doc: HwpDocument): DocxWasmTarget & { pageCount: number } {
  return {
    fileName: 'untitled.docx',
    doc: doc as unknown as DocxWasmTarget['doc'],
    createNewDocument() {
      doc.createBlankDocument();
      return JSON.parse(doc.getDocumentInfo()) as DocumentInfo;
    },
    getDocumentInfo() {
      return JSON.parse(doc.getDocumentInfo()) as DocumentInfo;
    },
    get pageCount() {
      return doc.pageCount();
    },
  };
}

export interface MiniDocxOptions {
  /** content of `<w:body>` before the trailing sectPr */
  body: string;
  /** inner XML of `<w:styles>` (docDefaults + styles) */
  styles?: string;
  /** inner XML of `<w:numbering>` */
  numbering?: string;
  /** media files keyed by file name; relationship ids are `rIdImg<1-based index>` */
  media?: Array<{ name: string; bytes: Uint8Array }>;
}

/** A minimal but valid WordprocessingML package. */
export async function buildMiniDocx(options: MiniDocxOptions): Promise<Uint8Array> {
  const media = options.media ?? [];
  const rels = [
    options.styles ? `<Relationship Id="rIdStyles" Type="${R_NS}/styles" Target="styles.xml"/>` : '',
    options.numbering ? `<Relationship Id="rIdNum" Type="${R_NS}/numbering" Target="numbering.xml"/>` : '',
    ...media.map((m, i) => `<Relationship Id="rIdImg${i + 1}" Type="${R_NS}/image" Target="media/${m.name}"/>`),
  ].join('');
  const doc =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}" ` +
    `xmlns:wp="${WP_NS}"><w:body>${options.body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>` +
    '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>' +
    '</w:sectPr></w:body></w:document>';
  const types =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>';
  const rootRels =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    `<Relationship Id="rId1" Type="${R_NS}/officeDocument" Target="word/document.xml"/></Relationships>`;
  const docRels =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`;
  const part = (inner: string, tag: string) =>
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:${tag} xmlns:w="${W_NS}">${inner}</w:${tag}>`);
  return writeZipEntries([
    { name: '[Content_Types].xml', data: enc.encode(types) },
    { name: '_rels/.rels', data: enc.encode(rootRels) },
    { name: 'word/document.xml', data: enc.encode(doc) },
    { name: 'word/_rels/document.xml.rels', data: enc.encode(docRels) },
    ...(options.styles ? [{ name: 'word/styles.xml', data: part(options.styles, 'styles') }] : []),
    ...(options.numbering ? [{ name: 'word/numbering.xml', data: part(options.numbering, 'numbering') }] : []),
    ...media.map((m) => ({ name: `word/media/${m.name}`, data: m.bytes })),
  ]);
}

/** `<w:p>` with plain text runs; each run is `[text, rPrInnerXml?]`. */
export function paragraphXml(runs: Array<string | [string, string]>, pPrInner = ''): string {
  const body = runs
    .map((run) => {
      const [text, rPr = ''] = typeof run === 'string' ? [run, ''] : run;
      return `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
    })
    .join('');
  return `<w:p>${pPrInner ? `<w:pPr>${pPrInner}</w:pPr>` : ''}${body}</w:p>`;
}

/** Word-style styles.xml body: Heading 1 is bold, blue and 16pt; Normal has no run properties. */
export const WORD_LIKE_STYLES =
  '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="맑은 고딕" w:hAnsi="Calibri"/>' +
  '<w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>' +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/>' +
  '<w:pPr><w:keepNext/><w:spacing w:before="480"/><w:outlineLvl w:val="0"/></w:pPr>' +
  '<w:rPr><w:b/><w:bCs/><w:color w:val="365F91"/><w:sz w:val="32"/></w:rPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="ListBullet"><w:name w:val="List Bullet"/><w:basedOn w:val="Normal"/>' +
  '<w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>';

export const BULLET_NUMBERING =
  '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/>' +
  '<w:lvlText w:val="•"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
