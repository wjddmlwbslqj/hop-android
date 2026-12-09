import { describe, expect, it } from 'vitest';
import { parseXml } from '../../core/docx/xml';
import { buildForeignPptx, textShape, xfrmAt } from '../test-support/pptx-fixtures';
import { buildScheme, parseThemeColors, readColorMap, resolveColor } from './pptx-read-color';
import { readPptxBytes } from './pptx-read';

const gradient = (from: string, to: string, ang: number): string =>
  `<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="${from}"/></a:gs><a:gs pos="100000"><a:srgbClr val="${to}"/></a:gs></a:gsLst><a:lin ang="${ang}" scaled="0"/></a:gradFill>`;
const ownBackground = (fill: string): string => `<p:bg><p:bgPr>${fill}<a:effectLst/></p:bgPr></p:bg>`;
const firstSlide = async (deck: Parameters<typeof buildForeignPptx>[0]) => (await readPptxBytes(await buildForeignPptx(deck), 'f.pptx')).slides[0];

describe('slide backgrounds of files from other applications (slide-01)', () => {
  it('keeps a gradient background the slide itself sets, with the CSS angle', async () => {
    const slide = await firstSlide({ slideBg: ownBackground(gradient('102030', 'A0B0C0', 5400000)) });
    // DrawingML 90deg = top to bottom = CSS 180deg
    expect(slide.bgGradient).toEqual({ from: '#102030', to: '#A0B0C0', angleDeg: 180 });
    expect(slide.bg).toBe('#102030');
  });

  it('inherits a gradient background from the slide master', async () => {
    const slide = await firstSlide({ masterBg: ownBackground(gradient('000000', '1F2937', 0)) });
    expect(slide.bgGradient).toEqual({ from: '#000000', to: '#1F2937', angleDeg: 90 });
  });

  it('prefers the layout background over the master background', async () => {
    const slide = await firstSlide({
      masterBg: ownBackground('<a:solidFill><a:srgbClr val="111111"/></a:solidFill>'),
      layoutBg: ownBackground('<a:solidFill><a:srgbClr val="222222"/></a:solidFill>'),
    });
    expect(slide.bg).toBe('#222222');
  });

  it('resolves a master background style reference (p:bgRef) through the theme, tinted with the reference colour', async () => {
    const styles = `${'<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'}${'<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'}` +
      '<a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"/></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:lumMod val="50000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>';
    const slide = await firstSlide({
      bgFillStyles: styles,
      masterBg: '<p:bg><p:bgRef idx="1003"><a:srgbClr val="FF8000"/></p:bgRef></p:bg>',
    });
    expect(slide.bgGradient?.from).toBe('#FF8000');
    expect(slide.bgGradient?.to).toBe('#804000');
    expect(slide.bgGradient?.angleDeg).toBe(180);
  });

  it('keeps a dark master dark and gives its text the light colour the colour map assigns (no white on white)', async () => {
    const slide = await firstSlide({
      masterBg: '<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>',
      clrMapAttrs: 'bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"',
      themeColors: { dk1: '0B1220', lt1: 'F5F5F5' },
      slideShapes: textShape(2, 'Hello', { xfrm: xfrmAt(10, 10, 200, 40) }),
    });
    expect(slide.bg).toBe('#0B1220');
    const text = slide.elements[0];
    expect(text.kind === 'text' && text.paragraphs[0].runs[0].color).toBe('#F5F5F5');
  });

  it('does not store a background that is the theme own colour (the slide keeps following the theme)', async () => {
    const slide = await firstSlide({ masterBg: '<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>' });
    expect(slide.bg).toBeUndefined();
    expect(slide.bgGradient).toBeUndefined();
  });
});

describe('slide layout of files from other applications (slide-01)', () => {
  const kinds: Array<[string | undefined, string]> = [
    ['title', 'title'], ['secHead', 'section'], ['twoObj', 'two-column'], ['twoTxTwoObj', 'two-column'],
    ['blank', 'blank'], ['obj', 'title-content'], ['picTx', 'title-content'], [undefined, 'title-content'],
  ];
  for (const [type, layout] of kinds) {
    it(`maps the slide layout type ${type ?? '(none)'} to ${layout}`, async () => {
      expect((await firstSlide({ layoutType: type })).layout).toBe(layout);
    });
  }

  it('derives the HOP theme only from an exact match of the theme colours, otherwise the default theme', async () => {
    const foreign = await readPptxBytes(await buildForeignPptx({}), 'f.pptx');
    expect(foreign.themeId).toBe('clean');
  });
});

describe('scheme colour lookup never walks the object prototype (wire-05)', () => {
  const NAMES = ['constructor', '__proto__', 'toString', 'hasOwnProperty', 'valueOf', 'prototype'];

  it('resolves a prototype member name as "no colour" instead of a function', () => {
    const scheme = buildScheme(parseThemeColors(undefined), readColorMap(null));
    for (const name of NAMES) {
      const node = parseXml(`<a:solidFill xmlns:a="x"><a:schemeClr val="${name}"/></a:solidFill>`);
      expect(resolveColor(node, scheme), name).toBeUndefined();
    }
    expect(resolveColor(parseXml('<a:solidFill xmlns:a="x"><a:schemeClr val="accent1"/></a:solidFill>'), scheme)?.hex).toMatch(/^#[0-9A-F]{6}$/);
  });

  it('ignores a theme colour entry or colour map attribute named like a prototype member', () => {
    const theme = parseThemeColors('<a:theme xmlns:a="x"><a:clrScheme><a:constructor><a:srgbClr val="FF0000"/></a:constructor><a:dk1><a:srgbClr val="010203"/></a:dk1></a:clrScheme></a:theme>');
    expect(theme.get('dk1')).toBe('#010203');
    expect(theme.has('constructor')).toBe(false);
    const map = readColorMap(parseXml('<p:clrMap xmlns:p="x" bg1="constructor" tx1="lt1"/>'));
    expect(map.get('bg1')).toBe('lt1');
    expect(map.get('tx1')).toBe('lt1');
  });

  it('imports a slide whose colours are named after prototype members without throwing or leaking functions', async () => {
    const runs = NAMES.map((name, i) => textShape(i + 2, `t${i}`, {
      xfrm: xfrmAt(10, 10 + i * 30, 100, 20),
      props: `<a:solidFill><a:schemeClr val="${name}"/></a:solidFill>`,
      rPr: `<a:rPr><a:solidFill><a:schemeClr val="${name}"/></a:solidFill></a:rPr>`,
    })).join('');
    const slide = await firstSlide({ slideShapes: runs });
    expect(slide.elements).toHaveLength(NAMES.length);
    for (const el of slide.elements) {
      const run = el.kind === 'text' || el.kind === 'shape' ? el.paragraphs[0].runs[0] : undefined;
      expect(run?.color, el.name).toMatch(/^#[0-9A-F]{6}$/);
      if (el.kind === 'text') expect(el.fill, el.name).toBeUndefined();
    }
  });
});

describe('colour transforms', () => {
  const scheme = buildScheme(parseThemeColors(undefined), readColorMap(null));
  const colorOf = (inner: string) => resolveColor(parseXml(`<a:solidFill xmlns:a="x">${inner}</a:solidFill>`), scheme);

  it('applies lumMod / lumOff / tint / shade / alpha', () => {
    expect(colorOf('<a:srgbClr val="FFFFFF"><a:lumMod val="50000"/></a:srgbClr>')?.hex).toBe('#808080');
    expect(colorOf('<a:srgbClr val="000000"><a:tint val="50000"/></a:srgbClr>')?.hex).toBe('#808080');
    expect(colorOf('<a:srgbClr val="FFFFFF"><a:shade val="50000"/></a:srgbClr>')?.hex).toBe('#808080');
    expect(colorOf('<a:srgbClr val="FF0000"><a:alpha val="25000"/></a:srgbClr>')).toEqual({ hex: '#FF0000', alpha: 0.25 });
  });

  it('rejects malformed colour values', () => {
    expect(colorOf('<a:srgbClr val="GGGGGG"/>')).toBeUndefined();
    expect(colorOf('<a:srgbClr val="FFF"/>')).toBeUndefined();
  });
});
