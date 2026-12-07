import type { Block, ImageAsset, ListDefinition } from '../model';
import type { WarningSink } from '../warnings';
import { firstChild, type XmlElement } from '../xml';
import { BorderFills } from './border-fills';
import { CharShapes } from './char-shapes';
import { ListShapes } from './list-shapes';
import type { HwpxPackage } from './package';
import { ParaShapes } from './para-shapes';
import { detectImageFormat } from './values';

/** Maximum table/text-box nesting followed before content is flattened. */
export const MAX_NESTING = 12;

/** `header.xml` reference tables. */
export class HeaderTables {
  readonly chars: CharShapes;
  readonly paras: ParaShapes;
  readonly borderFills: BorderFills;
  readonly lists: ListShapes;

  constructor(head: XmlElement) {
    const refList = firstChild(head, 'hh:refList');
    this.chars = new CharShapes(refList);
    this.paras = new ParaShapes(refList);
    this.borderFills = new BorderFills(refList);
    this.lists = new ListShapes(refList);
  }
}

/** Where paragraphs are being read: nesting depth and whether page breaks apply (body text only). */
export interface ParagraphScope {
  depth: number;
  body: boolean;
}

export interface HwpxReaderContext {
  pkg: HwpxPackage;
  header: HeaderTables;
  warnings: WarningSink;
  images: BinaryImages;
  /** List definitions referenced so far, keyed by model list id. */
  lists: Map<string, ListDefinition>;
  /** `hp:secPr@outlineShapeIDRef` of the section being read. */
  outlineNumberingId: number;
  /** Columns of the section being read (a column break in a 1-column section starts a page). */
  columns: number;
  /** Reads the `hp:p` children of a container (`hp:subList`, `hs:sec`). */
  readParagraphs(container: XmlElement, scope: ParagraphScope): Block[];
}

/** Embedded binaries referenced by pictures, loaded once per `binaryItemIDRef`. */
export class BinaryImages {
  private readonly byId = new Map<string, ImageAsset | null>();
  readonly assets: ImageAsset[] = [];

  constructor(private readonly pkg: HwpxPackage, private readonly warnings: WarningSink) {}

  get(itemId: string | undefined): ImageAsset | null {
    if (!itemId) return null;
    if (this.byId.has(itemId)) return this.byId.get(itemId) ?? null;
    const asset = this.load(itemId);
    this.byId.set(itemId, asset);
    return asset;
  }

  private load(itemId: string): ImageAsset | null {
    const item = this.pkg.binaryItem(itemId);
    const bytes = item ? this.pkg.bytes(item.path) : null;
    if (!item || !bytes || bytes.length === 0) {
      this.warnings.add('docx:missing-image-skipped');
      return null;
    }
    const format = detectImageFormat(bytes, item.mediaType, item.path);
    if (!format) {
      this.warnings.add('docx:unsupported-image-skipped');
      return null;
    }
    const asset: ImageAsset = { id: `image${this.assets.length + 1}`, format, bytes };
    this.assets.push(asset);
    return asset;
  }
}
