import type { CharFormat, ListDefinition, ParaFormat, TabStop } from '../model';
import { attr, childElements, el, firstChild, type XmlElement } from '../xml';
import { borderFillKey, buildBorderFill, type BorderFillSpec } from './border-fill';
import { buildCharPr, type FontIds } from './char-pr';
import { buildBullet, buildNumbering, buildTabPr } from './numbering-xml';
import { buildParaPr, type ParaHeading } from './para-pr';

/** Fallback when the source names no font for a script (Word's Korean UI default). */
export const DEFAULT_FONT = '맑은 고딕';

const REF_LIST_ORDER = [
  'hh:fontfaces', 'hh:borderFills', 'hh:charProperties', 'hh:tabProperties',
  'hh:numberings', 'hh:bullets', 'hh:paraProperties', 'hh:styles',
];

/** One `refList` collection with key-based de-duplication and sequential ids. */
class RefCollection {
  private readonly keys = new Map<string, number>();
  private nextId: number;

  constructor(readonly container: XmlElement, firstId: number) {
    const ids = childElements(container).map((child) => Number(attr(child, 'id') ?? -1));
    this.nextId = Math.max(firstId, ...ids.map((id) => id + 1));
  }

  add(key: string, build: (id: number) => XmlElement): number {
    const existing = this.keys.get(key);
    if (existing !== undefined) return existing;
    const id = this.nextId;
    this.nextId += 1;
    this.container.children.push(build(id));
    this.keys.set(key, id);
    return id;
  }

  syncCount(attribute = 'itemCnt'): void {
    this.container.attrs[attribute] = String(childElements(this.container).length);
  }
}

/** Appends converted formatting to the template `header.xml` and hands out reference ids. */
export class HeaderRefs {
  private readonly refList: XmlElement;
  private readonly fontFaces: Array<{ face: XmlElement; names: Map<string, number> }> = [];
  private readonly borderFills: RefCollection;
  private readonly charPrs: RefCollection;
  private readonly tabPrs: RefCollection;
  private readonly numberings: RefCollection;
  private readonly bullets: RefCollection;
  private readonly paraPrs: RefCollection;

  constructor(private readonly head: XmlElement) {
    const refList = firstChild(head, 'hh:refList');
    if (!refList) throw new Error('HWPX_TEMPLATE_INVALID');
    this.refList = refList;
    for (const face of childElements(this.container('hh:fontfaces'), 'hh:fontface')) {
      const names = new Map<string, number>();
      for (const font of childElements(face, 'hh:font')) names.set(attr(font, 'face') ?? '', Number(attr(font, 'id') ?? 0));
      this.fontFaces.push({ face, names });
    }
    this.borderFills = new RefCollection(this.container('hh:borderFills'), 1);
    this.charPrs = new RefCollection(this.container('hh:charProperties'), 0);
    this.tabPrs = new RefCollection(this.container('hh:tabProperties'), 0);
    this.numberings = new RefCollection(this.container('hh:numberings'), 1);
    this.bullets = new RefCollection(this.container('hh:bullets'), 1);
    this.paraPrs = new RefCollection(this.container('hh:paraProperties'), 0);
  }

  charPr(format: CharFormat): number {
    const fonts = this.fontIds(format);
    return this.charPrs.add(JSON.stringify([format, fonts]), (id) => buildCharPr(id, format, fonts));
  }

  paraPr(format: ParaFormat, heading: ParaHeading): number {
    const tabPrId = this.tabPr(format.tabStops);
    return this.paraPrs.add(JSON.stringify([format, heading, tabPrId]), (id) => buildParaPr(id, { format, heading, tabPrId }));
  }

  borderFill(spec: BorderFillSpec): number {
    return this.borderFills.add(borderFillKey(spec), (id) => buildBorderFill(id, spec));
  }

  numbering(list: ListDefinition): number {
    return this.numberings.add(`list:${list.id}`, (id) => buildNumbering(id, list));
  }

  bullet(char: string): number {
    return this.bullets.add(char, (id) => buildBullet(id, char));
  }

  /** Writes collection counts and the section count back into the header. */
  finalize(sectionCount: number): void {
    for (const { face } of this.fontFaces) face.attrs.fontCnt = String(childElements(face, 'hh:font').length);
    for (const collection of [this.borderFills, this.charPrs, this.tabPrs, this.numberings, this.bullets, this.paraPrs]) {
      collection.syncCount();
    }
    this.refList.children = this.refList.children.filter(
      (child) => typeof child === 'string' || !['hh:numberings', 'hh:bullets'].includes(child.name) || child.children.length > 0,
    );
    this.head.attrs.secCnt = String(sectionCount);
  }

  private tabPr(stops: TabStop[]): number {
    if (stops.length === 0) return 0;
    return this.tabPrs.add(JSON.stringify(stops), (id) => buildTabPr(id, stops));
  }

  private fontIds(format: CharFormat): FontIds {
    const eastAsianName = format.fontEastAsian ?? DEFAULT_FONT;
    const latinName = format.fontLatin ?? format.fontEastAsian ?? DEFAULT_FONT;
    return { latin: this.fontId(latinName), eastAsian: this.fontId(eastAsianName) };
  }

  /** Registers the font in every language table so ids stay aligned across scripts. */
  private fontId(name: string): number {
    let resolved = -1;
    for (const table of this.fontFaces) {
      let id = table.names.get(name);
      if (id === undefined) {
        id = childElements(table.face, 'hh:font').length;
        table.face.children.push(el('hh:font', { id, face: name, type: 'TTF', isEmbedded: 0 }));
        table.names.set(name, id);
      }
      if (resolved < 0) resolved = id;
    }
    return Math.max(0, resolved);
  }

  private container(name: string): XmlElement {
    const existing = firstChild(this.refList, name);
    if (existing) return existing;
    const created = el(name, { itemCnt: 0 });
    const order = REF_LIST_ORDER.indexOf(name);
    const index = this.refList.children.findIndex(
      (child) => typeof child !== 'string' && REF_LIST_ORDER.indexOf(child.name) > order,
    );
    if (index < 0) this.refList.children.push(created);
    else this.refList.children.splice(index, 0, created);
    return created;
  }
}
