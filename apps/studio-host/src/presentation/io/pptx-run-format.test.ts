import { describe, expect, it } from 'vitest';
import { readZipEntries } from '../../core/docx/zip';
import { applyElementStyle, pickElementStyle } from '../model/format-copy';
import { createBlankDeck, createTextElement, type PresentationDeck, type TextElement, type TextParagraph } from '../model/slide-model';
import { readPptxBytes } from './pptx-read';
import { writePptxBytes } from './pptx-write';

const decode = (bytes: Uint8Array): string => new TextDecoder().decode(bytes);

function deckWith(paragraphs: TextParagraph[]): PresentationDeck {
  const deck = createBlankDeck('ko', '서식.pptx');
  deck.slides[0].elements = [createTextElement({ id: 'box', name: '본문', paragraphs })];
  return deck;
}

async function roundTrip(deck: PresentationDeck): Promise<{ deck: PresentationDeck; slideXml: string }> {
  const bytes = await writePptxBytes(deck);
  const entries = await readZipEntries(bytes);
  const slide = entries.get('ppt/slides/slide1.xml');
  return { deck: await readPptxBytes(bytes, '서식.pptx'), slideXml: slide ? decode(slide) : '' };
}

const firstText = (deck: PresentationDeck): TextElement => deck.slides[0].elements.find((e) => e.kind === 'text') as TextElement;

describe('PPTX run and paragraph formatting round trip', () => {
  it('keeps font family, size, bold, italic, underline, strikethrough and colour of every run', async () => {
    const runs = [
      { text: '굵게', fontFamily: 'Pretendard', fontSize: 24, bold: true, color: '#7C3AED' },
      { text: ' 기울임', fontFamily: 'Times New Roman', fontSize: 14, italic: true, color: '#112233' },
      { text: ' 밑줄·취소선', fontFamily: '함초롬바탕', fontSize: 18, underline: true, strikethrough: true, color: '#D24726' },
    ];
    const { deck, slideXml } = await roundTrip(deckWith([{ align: 'left', bullet: 'none', runs }]));
    const out = firstText(deck).paragraphs[0].runs;
    expect(out.map((r) => r.text)).toEqual(['굵게', ' 기울임', ' 밑줄·취소선']);
    expect(out.map((r) => r.fontFamily)).toEqual(['Pretendard', 'Times New Roman', '함초롬바탕']);
    expect(out.map((r) => r.fontSize)).toEqual([24, 14, 18]);
    expect(out.map((r) => Boolean(r.bold))).toEqual([true, false, false]);
    expect(out.map((r) => Boolean(r.italic))).toEqual([false, true, false]);
    expect(out.map((r) => Boolean(r.underline))).toEqual([false, false, true]);
    expect(out.map((r) => Boolean(r.strikethrough))).toEqual([false, false, true]);
    expect(out.map((r) => r.color)).toEqual(['#7C3AED', '#112233', '#D24726']);
    expect(slideXml).toContain('strike="sngStrike"');
    expect(slideXml).toContain('<a:latin typeface="Pretendard"/><a:ea typeface="Pretendard"/>');
    expect(slideXml).toContain('<a:latin typeface="함초롬바탕"/><a:ea typeface="함초롬바탕"/>');
  });

  it('writes schema-ordered run properties (fill before latin/ea) and escapes family names', async () => {
    const { slideXml } = await roundTrip(deckWith([{ runs: [{ text: 'x', fontFamily: 'A&B "Sans"', fontSize: 12, strikethrough: true, color: '#000000' }] }]));
    const rPr = /<a:rPr [^>]*>(.*?)<\/a:rPr>/.exec(slideXml)?.[1] ?? '';
    expect(rPr.indexOf('<a:solidFill>')).toBeGreaterThanOrEqual(0);
    expect(rPr.indexOf('<a:solidFill>')).toBeLessThan(rPr.indexOf('<a:latin'));
    expect(rPr.indexOf('<a:latin')).toBeLessThan(rPr.indexOf('<a:ea'));
    expect(slideXml).toContain('typeface="A&amp;B &quot;Sans&quot;"');
  });

  it('keeps paragraph indent levels (0..8) and writes lvl/marL; hanging indent only for bullets', async () => {
    const mk = (text: string, extra: Partial<TextParagraph>): TextParagraph => ({ align: 'left', lineHeight: 1.25, runs: [{ text, fontSize: 18 }], ...extra });
    const { deck, slideXml } = await roundTrip(deckWith([
      mk('최상위', { bullet: 'bullet' }),
      mk('둘째 수준', { bullet: 'bullet', level: 1 }),
      mk('셋째 수준', { bullet: 'number', level: 2 }),
      mk('번호 없는 들여쓰기', { bullet: 'none', level: 3 }),
      mk('너무 깊음', { bullet: 'bullet', level: 99 }),
    ]));
    expect(firstText(deck).paragraphs.map((p) => p.level ?? 0)).toEqual([0, 1, 2, 3, 8]);
    expect(firstText(deck).paragraphs.map((p) => p.bullet)).toEqual(['bullet', 'bullet', 'number', 'none', 'bullet']);
    expect(slideXml).toContain('marL="457200" indent="-228600" lvl="1"');
    expect(slideXml).toContain('marL="1371600" indent="0" lvl="3"');
    expect(slideXml).not.toContain('lvl="0"');
    expect(slideXml).not.toContain('lvl="99"');
  });

  it('a format-copied element survives save and reload', async () => {
    const source = createTextElement({
      id: 'src', paragraphs: [{ align: 'center', bullet: 'bullet', level: 1, runs: [{ text: '원본', fontFamily: 'Pretendard', fontSize: 28, bold: true, strikethrough: true, color: '#7C3AED' }] }],
    });
    const target = createTextElement({ id: 'dst', name: '대상', paragraphs: [{ runs: [{ text: '고칠 글' }, { text: ' 둘째', italic: true }] }, { runs: [{ text: '둘째 문단' }] }] });
    const painted = applyElementStyle(target, pickElementStyle(source)) as TextElement;
    const deck = createBlankDeck('ko', '서식.pptx');
    deck.slides[0].elements = [painted];
    const back = firstText((await roundTrip(deck)).deck);
    for (const p of back.paragraphs) {
      expect(p).toMatchObject({ align: 'center', bullet: 'bullet', level: 1 });
      expect(p.runs.every((r) => r.fontFamily === 'Pretendard' && r.fontSize === 28 && r.bold && r.strikethrough && !r.italic && r.color === '#7C3AED')).toBe(true);
    }
    expect(back.paragraphs.map((p) => p.runs.map((r) => r.text).join(''))).toEqual(['고칠 글 둘째', '둘째 문단']);
  });
});
