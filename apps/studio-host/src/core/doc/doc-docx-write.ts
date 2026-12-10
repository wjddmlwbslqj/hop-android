import { escapeXml, stripIllegalXmlChars } from '../docx/xml';
import { writeZipEntries } from '../docx/zip';
import type { DocParagraph, DocRun } from './doc-model';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

const CONTENT_TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`;

const PACKAGE_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

function runXml(run: DocRun): string {
  const props = [run.bold ? '<w:b/>' : '', run.italic ? '<w:i/>' : '', run.underline ? '<w:u w:val="single"/>' : ''].join('');
  const segments = stripIllegalXmlChars(run.text).split('\t');
  const body = segments
    .map((segment, i) => `${i > 0 ? '<w:tab/>' : ''}${segment ? `<w:t xml:space="preserve">${escapeXml(segment)}</w:t>` : ''}`)
    .join('');
  return `<w:r>${props ? `<w:rPr>${props}</w:rPr>` : ''}${body}</w:r>`;
}

function paragraphXml(paragraph: DocParagraph): string {
  const pPr = paragraph.pageBreakBefore ? '<w:pPr><w:pageBreakBefore/></w:pPr>' : '';
  return `<w:p>${pPr}${paragraph.runs.map(runXml).join('')}</w:p>`;
}

function documentXml(paragraphs: DocParagraph[]): string {
  const body = (paragraphs.length > 0 ? paragraphs : [{ runs: [] }]).map(paragraphXml).join('');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document xmlns:w="${W_NS}"><w:body>${body}`
    + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'
    + '</w:body></w:document>';
}

/** Minimal Office Open XML package (.docx) holding paragraphs with bold / italic / underline runs. */
export async function writeDocParagraphsAsDocx(paragraphs: DocParagraph[]): Promise<Uint8Array> {
  const encoder = new TextEncoder();
  return writeZipEntries([
    { name: '[Content_Types].xml', data: encoder.encode(CONTENT_TYPES) },
    { name: '_rels/.rels', data: encoder.encode(PACKAGE_RELS) },
    { name: 'word/document.xml', data: encoder.encode(documentXml(paragraphs)) },
  ]);
}
