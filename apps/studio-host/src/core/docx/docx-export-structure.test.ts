import { describe, expect, it } from 'vitest';
import { writeDocx } from './docx-writer';
import type { DocModel, ImageAnchor, ImageAsset, Inline } from './model';
import { TINY_PNG } from './test-support/docx-fixture';
import {
  allDescendants, attrs, bodyParagraphs, childElements, firstChild, paragraphText, textContent,
} from './test-support/docx-query';
import { DocxPackageView, validateDocx } from './test-support/docx-validator';
import { cell, char, docModel, para, row, section, table, text } from './test-support/model-fixture';
import { WarningSink } from './warnings';

function write(model: DocModel): { bytes: Uint8Array; view: DocxPackageView; warnings: string[] } {
  const warnings = new WarningSink();
  const bytes = writeDocx(model, warnings);
  return { bytes, view: new DocxPackageView(bytes), warnings: warnings.list() };
}

const names = (element: Parameters<typeof childElements>[0] | null): string[] => (element ? childElements(element).map((child) => child.name) : []);

const IMAGES: ImageAsset[] = [
  { id: 'png', format: 'png', bytes: TINY_PNG },
  { id: 'jpg', format: 'jpeg', bytes: Uint8Array.of(0xff, 0xd8, 0xff, 0xd9) },
  { id: 'emf', format: 'emf', bytes: Uint8Array.of(1, 0, 0, 0) },
  { id: 'unused', format: 'gif', bytes: Uint8Array.of(0x47, 0x49, 0x46) },
];

const image = (imageId: string, anchor: ImageAnchor | null = null): Inline => ({ kind: 'image', imageId, width: 7200, height: 3600, anchor, char: char() });
const anchor = (overrides: Partial<ImageAnchor>): ImageAnchor => ({
  horzRelTo: 'column', vertRelTo: 'paragraph', horzAlign: null, vertAlign: null, horzOffset: 1000, vertOffset: -500, wrap: 'square', ...overrides,
});

describe('DOCX writer structure', () => {
  it('orders paragraph and run properties as the schema requires', () => {
    const rich = char({
      fontLatin: 'Arial', fontEastAsian: '바탕', sizePt: 13.5, bold: true, italic: true, strike: 'double', color: '#123456',
      highlight: '#ABCDEF', underline: 'wave', underlineColor: '#FF0000', verticalPosition: 'superscript',
    });
    const paragraph = para([text('x', rich)], {
      para: {
        align: 'distribute', indentLeft: 1000, indentRight: 500, firstLine: -400, spaceBefore: 600, spaceAfter: 300,
        lineSpacing: { kind: 'atLeast', value: 1500 }, keepWithNext: true, keepLines: true, widowControl: true,
        tabStops: [{ position: 4000, kind: 'right', leader: 'dot' }],
      },
      pageBreakBefore: true, list: { listId: 'n', level: 2 }, outlineLevel: 1, markChar: rich,
    });
    const model = docModel([section([para('first'), paragraph])], {
      lists: [{ id: 'n', levels: [0, 1, 2].map(() => ({ kind: 'number' as const, format: 'decimal' as const, template: '%1.', start: 1, labelChar: null })) }],
    });
    const { bytes, view } = write(model);
    expect(validateDocx(bytes)).toEqual([]);
    const target = bodyParagraphs(view.xml('word/document.xml'))[1];
    expect(names(firstChild(target, 'w:pPr'))).toEqual([
      'w:keepNext', 'w:keepLines', 'w:pageBreakBefore', 'w:widowControl', 'w:numPr', 'w:tabs', 'w:spacing', 'w:ind', 'w:jc',
      'w:outlineLvl', 'w:rPr',
    ]);
    expect(attrs(allDescendants(target, 'w:ind')[0])).toEqual({ 'w:left': '200', 'w:right': '100', 'w:hanging': '80' });
    expect(attrs(allDescendants(target, 'w:spacing')[0])).toEqual({ 'w:before': '120', 'w:after': '60', 'w:line': '300', 'w:lineRule': 'atLeast' });
    expect(names(firstChild(childElements(target, 'w:r')[0], 'w:rPr'))).toEqual([
      'w:rFonts', 'w:b', 'w:bCs', 'w:i', 'w:iCs', 'w:strike', 'w:dstrike', 'w:color', 'w:sz', 'w:szCs', 'w:u', 'w:shd', 'w:vertAlign',
    ]);
    expect(attrs(allDescendants(target, 'w:sz')[0])).toEqual({ 'w:val': '27' });
  });

  it('references every part, relationship and media type it writes', () => {
    const note: Inline = { kind: 'note', note: 'footnote', blocks: [para([text('note '), image('jpg')])], char: char() };
    const model = docModel([
      section([para([text('body '), image('png'), note, { kind: 'note', note: 'endnote', blocks: [para('end')], char: char() }])], {
        header: [para([image('emf'), { kind: 'field', field: 'page', char: char() }])],
        footer: [para([{ kind: 'field', field: 'numPages', char: char() }])],
      }),
      section([para('no header here')]),
    ], { images: IMAGES });
    const { bytes, view, warnings } = write(model);
    expect(warnings).toEqual([]);
    expect(validateDocx(bytes)).toEqual([]);
    const media = [...view.entries.keys()].filter((path) => path.startsWith('word/media/')).sort();
    expect(media).toEqual(['word/media/image1.png', 'word/media/image2.jpeg', 'word/media/image3.emf']);
    const defaults = childElements(view.xml('[Content_Types].xml'), 'Default').map((entry) => attrs(entry).Extension);
    expect(defaults).toEqual(expect.arrayContaining(['png', 'jpeg', 'emf']));
    expect(defaults).not.toContain('gif');
    expect(view.relationships('word/footnotes.xml').size).toBe(1);
    expect(view.relationships('word/header1.xml').size).toBe(1);
    const [, second] = allDescendants(view.xml('word/document.xml'), 'w:sectPr');
    const emptyHeader = view.relationships('word/document.xml').get(attrs(firstChild(second, 'w:headerReference'))['r:id']);
    expect(emptyHeader).toBe('word/header2.xml');
    expect(allDescendants(view.xml(emptyHeader!), 'w:p').map(paragraphText)).toEqual(['']);
    expect(allDescendants(view.xml('word/footer1.xml'), 'w:fldSimple').map((field) => attrs(field)['w:instr'])).toEqual([' NUMPAGES ']);
    expect(childElements(view.xml('word/endnotes.xml'), 'w:endnote').map((entry) => attrs(entry)['w:id'])).toEqual(['-1', '0', '1']);
    const docPrIds = allDescendants(view.xml('word/document.xml'), 'wp:docPr').concat(
      allDescendants(view.xml('word/header1.xml'), 'wp:docPr'), allDescendants(view.xml('word/footnotes.xml'), 'wp:docPr'),
    ).map((element) => attrs(element).id);
    expect(new Set(docPrIds).size).toBe(3);
  });

  it('keeps Word structure rules around tables and sections', () => {
    const inner = table([row([cell(0, [para('inner')])])], [3000]);
    const merged = table([
      row([cell(0, [para('tall')], { rowSpan: 3 }), cell(1, [para('a')])]),
      row([]),
      row([cell(1, [inner])]),
    ], [3000, 3000]);
    const model = docModel([
      section([para('one'), merged]),
      section([table([row([cell(0, [])])], [4000]), table([row([cell(0, [para('second')])])], [4000])]),
    ]);
    const { bytes, view } = write(model);
    expect(validateDocx(bytes)).toEqual([]);
    const body = firstChild(view.xml('word/document.xml'), 'w:body')!;
    expect(names(body)).toEqual(['w:p', 'w:tbl', 'w:p', 'w:tbl', 'w:p', 'w:tbl', 'w:p', 'w:sectPr']);
    const sectionEnd = childElements(body, 'w:p')[1];
    expect(names(firstChild(sectionEnd, 'w:pPr'))).toEqual(['w:sectPr']);
    const rows = childElements(childElements(body, 'w:tbl')[0], 'w:tr');
    const merges = rows.map((tr) => attrs(firstChild(firstChild(childElements(tr, 'w:tc')[0], 'w:tcPr'), 'w:vMerge')));
    expect(merges).toEqual([{ 'w:val': 'restart' }, {}, {}]);
    expect(childElements(rows[1], 'w:tc')).toHaveLength(2);
    expect(names(childElements(rows[2], 'w:tc')[1]).slice(1)).toEqual(['w:tbl', 'w:p']);
  });

  it('lets a section continue the previous header like HWP does', () => {
    const shared = [para('shared header')];
    const model = docModel([
      section([para('one')], { header: shared }),
      section([para('two')], { header: shared }),
      section([para('three')], { header: [para('own header')] }),
    ]);
    const { bytes, view } = write(model);
    expect(validateDocx(bytes)).toEqual([]);
    const references = allDescendants(view.xml('word/document.xml'), 'w:sectPr')
      .map((sectPr) => view.relationships('word/document.xml').get(attrs(firstChild(sectPr, 'w:headerReference'))['r:id'] ?? ''));
    expect(references).toEqual(['word/header1.xml', undefined, 'word/header2.xml']);
  });

  it('writes page breaks only where Word honours them', () => {
    const broken = (value: string) => para(value, { pageBreakBefore: true });
    const model = docModel([
      section([broken('first'), broken('second'), table([row([cell(0, [broken('in cell')])])], [4000])], { header: [broken('header')] }),
      section([broken('next section')]),
    ]);
    const { view } = write(model);
    const withBreak = (root: Parameters<typeof allDescendants>[0]) => allDescendants(root, 'w:p')
      .filter((paragraph) => firstChild(firstChild(paragraph, 'w:pPr'), 'w:pageBreakBefore')).map(paragraphText);
    expect(withBreak(view.xml('word/document.xml'))).toEqual(['second']);
    expect(withBreak(view.xml('word/header1.xml'))).toEqual([]);
  });

  it('escapes text, preserves spaces and drops XML-invalid characters', () => {
    const model = docModel([section([
      para([text('  <a & b> "q" \u0001 '), { kind: 'tab', char: char() }, text('line1\nline2', { fontLatin: 'A&B "Font"' })]),
    ])]);
    const { bytes, view } = write(model);
    expect(validateDocx(bytes)).toEqual([]);
    const paragraph = bodyParagraphs(view.xml('word/document.xml'))[0];
    expect(paragraphText(paragraph)).toBe('  <a & b> "q"  \tline1\nline2');
    const [leading] = allDescendants(paragraph, 'w:t');
    expect(attrs(leading)['xml:space']).toBe('preserve');
    expect(textContent(leading)).toBe('  <a & b> "q"  ');
    expect(attrs(allDescendants(paragraph, 'w:rFonts')[0])['w:ascii']).toBe('A&B "Font"');
  });

  it('maps floating pictures to anchors with alignment, offsets and wraps', () => {
    const model = docModel([section([para([
      image('png', anchor({ horzRelTo: 'paper', vertRelTo: 'page', horzAlign: 'center', wrap: 'tight' })),
      image('png', anchor({ wrap: 'behindText' })),
      image('png', anchor({ horzRelTo: 'paragraph', wrap: 'topAndBottom' })),
    ])])], { images: IMAGES });
    const { bytes, view } = write(model);
    expect(validateDocx(bytes)).toEqual([]);
    const anchors = allDescendants(view.xml('word/document.xml'), 'wp:anchor');
    const position = (index: number, name: string) => {
      const element = firstChild(anchors[index], name)!;
      return { from: attrs(element).relativeFrom, ...Object.fromEntries(childElements(element).map((child) => [child.name, textContent(child)])) };
    };
    expect(position(0, 'wp:positionH')).toEqual({ from: 'page', 'wp:align': 'center' });
    expect(position(0, 'wp:positionV')).toEqual({ from: 'margin', 'wp:posOffset': String(-500 * 127) });
    expect(names(firstChild(anchors[0], 'wp:wrapTight'))).toEqual(['wp:wrapPolygon']);
    expect(attrs(anchors[1]).behindDoc).toBe('1');
    expect(firstChild(anchors[1], 'wp:wrapNone')).not.toBeNull();
    expect(position(2, 'wp:positionH')).toEqual({ from: 'column', 'wp:posOffset': String(1000 * 127) });
    expect(firstChild(anchors[2], 'wp:wrapTopAndBottom')).not.toBeNull();
  });

  it('skips pictures whose media is missing', () => {
    const { warnings, view } = write(docModel([section([para([text('a'), image('absent')])])]));
    expect(warnings).toEqual(['docx:missing-image-skipped']);
    expect(allDescendants(view.xml('word/document.xml'), 'w:drawing')).toHaveLength(0);
  });
});
