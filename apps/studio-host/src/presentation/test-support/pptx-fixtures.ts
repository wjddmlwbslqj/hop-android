/** TEST ONLY: a minimal PPTX package "from another application" (master, layout, theme, one slide) built from XML snippets. */
import { writeZipEntries } from '../../core/docx/zip';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS = `xmlns:a="${A}" xmlns:r="${R}" xmlns:p="${P}"`;
const HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const EMPTY_TREE = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>';

export interface ForeignDeck {
  /** `dk1`/`lt1`/... -> `RRGGBB` of the theme colour scheme. */
  themeColors?: Record<string, string>;
  /** Inner XML of `a:bgFillStyleLst` of the theme. */
  bgFillStyles?: string;
  /** Attributes of the master's `p:clrMap` (default: the identity map). */
  clrMapAttrs?: string;
  masterBg?: string;
  masterShapes?: string;
  masterTxStyles?: string;
  layoutType?: string;
  layoutBg?: string;
  layoutShapes?: string;
  slideBg?: string;
  slideShapes?: string;
  /** Elements after `p:clrMapOvr` (transition, ...). */
  slideTail?: string;
  /** Extra `Relationship` elements of the slide. */
  slideRels?: string;
  /** Extra parts: path -> text or bytes. */
  parts?: Record<string, string | Uint8Array>;
}

const DEFAULT_COLORS: Record<string, string> = {
  dk1: '000000', lt1: 'FFFFFF', dk2: '1F497D', lt2: 'EEECE1', accent1: '4F81BD', accent2: 'C0504D', accent3: '9BBB59',
  accent4: '8064A2', accent5: '4BACC6', accent6: 'F79646', hlink: '0000FF', folHlink: '800080',
};
const IDENTITY_MAP = 'bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"';
const SOLID_STYLE = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';

function rels(items: Array<[string, string, string]>, extra = ''): string {
  const body = items.map(([id, type, target]) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`).join('');
  return `${HEADER}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${body}${extra}</Relationships>`;
}

function themeXml(deck: ForeignDeck): string {
  const colors = { ...DEFAULT_COLORS, ...deck.themeColors };
  const scheme = Object.entries(colors).map(([key, val]) => `<a:${key}><a:srgbClr val="${val}"/></a:${key}>`).join('');
  const bg = deck.bgFillStyles ?? `${SOLID_STYLE}${SOLID_STYLE}${SOLID_STYLE}`;
  return `${HEADER}<a:theme xmlns:a="${A}" name="Foreign"><a:themeElements><a:clrScheme name="F">${scheme}</a:clrScheme>` +
    `<a:fmtScheme name="F"><a:fillStyleLst>${SOLID_STYLE}${SOLID_STYLE}${SOLID_STYLE}</a:fillStyleLst><a:lnStyleLst/><a:effectStyleLst/><a:bgFillStyleLst>${bg}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`;
}

function part(root: string, attrs: string, body: string): string {
  return `${HEADER}<p:${root} ${NS}${attrs}>${body}</p:${root}>`;
}

export async function buildForeignPptx(deck: ForeignDeck = {}): Promise<Uint8Array> {
  const enc = new TextEncoder();
  const files: Record<string, string | Uint8Array> = {
    '[Content_Types].xml': `${HEADER}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>`,
    '_rels/.rels': rels([['rId1', 'officeDocument', 'ppt/presentation.xml']]),
    'ppt/presentation.xml': part('presentation', '', '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/>'),
    'ppt/_rels/presentation.xml.rels': rels([['rId1', 'slideMaster', 'slideMasters/slideMaster1.xml'], ['rId2', 'slide', 'slides/slide1.xml']]),
    'ppt/theme/theme1.xml': themeXml(deck),
    'ppt/slideMasters/slideMaster1.xml': part('sldMaster', '', `<p:cSld>${deck.masterBg ?? ''}<p:spTree>${EMPTY_TREE}${deck.masterShapes ?? ''}</p:spTree></p:cSld><p:clrMap ${deck.clrMapAttrs ?? IDENTITY_MAP}/>${deck.masterTxStyles ?? ''}`),
    'ppt/slideMasters/_rels/slideMaster1.xml.rels': rels([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'], ['rId2', 'theme', '../theme/theme1.xml']]),
    'ppt/slideLayouts/slideLayout1.xml': part('sldLayout', deck.layoutType ? ` type="${deck.layoutType}"` : '', `<p:cSld>${deck.layoutBg ?? ''}<p:spTree>${EMPTY_TREE}${deck.layoutShapes ?? ''}</p:spTree></p:cSld>`),
    'ppt/slideLayouts/_rels/slideLayout1.xml.rels': rels([['rId1', 'slideMaster', '../slideMasters/slideMaster1.xml']]),
    'ppt/slides/slide1.xml': part('sld', '', `<p:cSld name="Foreign slide">${deck.slideBg ?? ''}<p:spTree>${EMPTY_TREE}${deck.slideShapes ?? ''}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>${deck.slideTail ?? ''}`),
    'ppt/slides/_rels/slide1.xml.rels': rels([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml']], deck.slideRels),
    ...deck.parts,
  };
  return writeZipEntries(Object.entries(files).map(([name, data]) => ({ name, data: typeof data === 'string' ? enc.encode(data) : data })));
}

/** An `p:sp` with a text body, for the slide tree (`ph` is the placeholder element's attributes, e.g. `type="title"`). */
export function textShape(id: number, text: string, opts: { ph?: string; xfrm?: string; props?: string; rPr?: string } = {}): string {
  const ph = opts.ph ? `<p:ph ${opts.ph}/>` : '';
  const xfrm = opts.xfrm ?? '';
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Shape ${id}"/><p:cNvSpPr/><p:nvPr>${ph}</p:nvPr></p:nvSpPr><p:spPr>${xfrm}${opts.props ?? ''}</p:spPr>` +
    `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r>${opts.rPr ?? '<a:rPr/>'}<a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`;
}

export const xfrmAt = (x: number, y: number, w: number, h: number): string =>
  `<a:xfrm><a:off x="${x * 12700}" y="${y * 12700}"/><a:ext cx="${w * 12700}" cy="${h * 12700}"/></a:xfrm>`;
