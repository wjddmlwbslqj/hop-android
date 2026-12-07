import type { Block, ImageAsset, ImageFormat, ListDefinition } from '../model';
import type { WarningSink } from '../warnings';
import type { XmlElement } from '../xml';
import type { NumberingDefinitions } from './numbering';
import type { DocxPackage } from './package';
import type { StyleSheet, TableStyleLayer } from './styles';
import type { ThemeFonts } from './theme';

/** Maximum table/text-box nesting followed before content is flattened. */
export const MAX_NESTING = 12;

export interface NoteCollector {
  /** Returns the display number for a note reference and records its body once. */
  reference(kind: 'footnote' | 'endnote', id: string): number;
}

export interface ReaderContext {
  pkg: DocxPackage;
  styles: StyleSheet;
  numbering: NumberingDefinitions;
  theme: ThemeFonts;
  warnings: WarningSink;
  images: ImageCollector;
  lists: Map<string, ListDefinition>;
  notes: NoteCollector;
  /** Open complex fields (`w:fldChar`), innermost last. Fields may span paragraphs. */
  fieldStack: Array<'instruction' | 'result'>;
  /** Reads block content (paragraphs/tables) of a container such as a cell or text box. */
  readBlocks(container: XmlElement, scope: BlockScope): Block[];
}

/** Where blocks are being read from: which part (for relationships) and which table style. */
export interface BlockScope {
  partPath: string;
  table: TableStyleLayer | null;
  depth: number;
  /** Blocks that must follow the current paragraph (flattened text boxes). */
  trailing: Block[];
}

export function detectImageFormat(bytes: Uint8Array): ImageFormat | null {
  if (bytes.length >= 8 && bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47) return 'png';
  if (bytes.length >= 3 && bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) return 'jpeg';
  if (bytes.length >= 6 && bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46) return 'gif';
  if (bytes.length >= 2 && bytes[0] === 0x42 && bytes[1] === 0x4d) return 'bmp';
  return null;
}

/** Collects embedded images once per archive path. */
export class ImageCollector {
  private readonly byPath = new Map<string, ImageAsset | null>();
  readonly assets: ImageAsset[] = [];

  constructor(private readonly pkg: DocxPackage, private readonly warnings: WarningSink) {}

  fromRelationship(partPath: string, relId: string | undefined): ImageAsset | null {
    if (!relId) return null;
    const rel = this.pkg.relationships(partPath).get(relId);
    if (!rel || rel.external) {
      this.warnings.add('docx:missing-image-skipped');
      return null;
    }
    if (this.byPath.has(rel.target)) return this.byPath.get(rel.target) ?? null;
    const asset = this.load(rel.target);
    this.byPath.set(rel.target, asset);
    return asset;
  }

  private load(path: string): ImageAsset | null {
    const bytes = this.pkg.bytes(path);
    if (!bytes) {
      this.warnings.add('docx:missing-image-skipped');
      return null;
    }
    const format = detectImageFormat(bytes);
    if (!format) {
      this.warnings.add('docx:unsupported-image-skipped');
      return null;
    }
    const asset: ImageAsset = { id: `image${this.assets.length + 1}`, format, bytes };
    this.assets.push(asset);
    return asset;
  }
}
