import { attr, childElements, childPath, firstChild, type XmlElement } from '../xml';
import { isTrueFlag, valAttr } from './ooxml-values';
import { mergeParaProps, parseParagraphProps, type ParaProps } from './para-props';
import { mergeRunProps, parseRunProps, type RunProps } from './run-props';

type StyleType = 'paragraph' | 'character' | 'table' | 'numbering';

interface StyleDef {
  id: string;
  type: StyleType;
  name: string;
  basedOn: string | null;
  para: ParaProps;
  run: RunProps;
  tblPr: XmlElement | null;
  tcPr: XmlElement | null;
}

export interface StyleLayer {
  para: ParaProps;
  run: RunProps;
}

export interface TableStyleLayer extends StyleLayer {
  /** `w:tblPr` / `w:tcPr` elements from the root base style to the style itself. */
  tblPrChain: XmlElement[];
  tcPrChain: XmlElement[];
}

const MAX_CHAIN = 32;
const HEADING_NAME = /^heading\s*([1-9])$/i;

/** `word/styles.xml`: document defaults plus styles with basedOn inheritance. */
export class StyleSheet {
  readonly defaults: StyleLayer;
  readonly defaultParagraphStyleId: string | null;
  readonly defaultTableStyleId: string | null;
  private readonly styles = new Map<string, StyleDef>();
  private readonly paragraphCache = new Map<string, StyleLayer>();

  constructor(root: XmlElement | null) {
    const docDefaults = root ? firstChild(root, 'w:docDefaults') : null;
    this.defaults = {
      para: parseParagraphProps(childPath(docDefaults, 'w:pPrDefault', 'w:pPr')),
      run: parseRunProps(childPath(docDefaults, 'w:rPrDefault', 'w:rPr')),
    };
    let defaultParagraph: string | null = null;
    let defaultTable: string | null = null;
    for (const node of root ? childElements(root, 'w:style') : []) {
      const style = readStyle(node);
      if (!style) continue;
      this.styles.set(style.id, style);
      if (isTrueFlag(attr(node, 'w:default'))) {
        if (style.type === 'paragraph') defaultParagraph ??= style.id;
        if (style.type === 'table') defaultTable ??= style.id;
      }
    }
    this.defaultParagraphStyleId = defaultParagraph;
    this.defaultTableStyleId = defaultTable;
  }

  /** Merged paragraph style chain (without document defaults). Unknown ids use the default style. */
  paragraphStyle(styleId: string | undefined): StyleLayer {
    const id = styleId && this.styles.get(styleId)?.type === 'paragraph' ? styleId : this.defaultParagraphStyleId;
    if (!id) return { para: {}, run: {} };
    const cached = this.paragraphCache.get(id);
    if (cached) return cached;
    let para: ParaProps = {};
    let run: RunProps = {};
    for (const style of this.chain(id)) {
      para = mergeParaProps(para, style.para);
      run = mergeRunProps(run, style.run);
    }
    const layer = { para, run };
    this.paragraphCache.set(id, layer);
    return layer;
  }

  /** True when the id resolves to the document's default paragraph style. */
  isDefaultParagraphStyle(styleId: string | undefined): boolean {
    const id = styleId && this.styles.get(styleId)?.type === 'paragraph' ? styleId : this.defaultParagraphStyleId;
    return id === this.defaultParagraphStyleId;
  }

  characterStyle(styleId: string | undefined): RunProps {
    if (!styleId || this.styles.get(styleId)?.type !== 'character') return {};
    let run: RunProps = {};
    for (const style of this.chain(styleId)) run = mergeRunProps(run, style.run);
    return run;
  }

  tableStyle(styleId: string | undefined): TableStyleLayer {
    const id = styleId && this.styles.get(styleId)?.type === 'table' ? styleId : this.defaultTableStyleId;
    const layer: TableStyleLayer = { para: {}, run: {}, tblPrChain: [], tcPrChain: [] };
    if (!id) return layer;
    for (const style of this.chain(id)) {
      layer.para = mergeParaProps(layer.para, style.para);
      layer.run = mergeRunProps(layer.run, style.run);
      if (style.tblPr) layer.tblPrChain.push(style.tblPr);
      if (style.tcPr) layer.tcPrChain.push(style.tcPr);
    }
    return layer;
  }

  /** numId carried by a numbering (list) style, used by `w:numStyleLink`. */
  numberingStyleNumId(styleId: string): string | undefined {
    const style = this.styles.get(styleId);
    return style?.type === 'numbering' ? style.para.numPr?.numId : undefined;
  }

  /** Heading level (0-based) derived from the style's outline level or its name ("heading 2"). */
  headingLevel(styleId: string | undefined): number | null {
    const id = styleId && this.styles.has(styleId) ? styleId : null;
    if (!id) return null;
    for (const style of this.chain(id).reverse()) {
      if (style.para.outlineLevel !== undefined) return style.para.outlineLevel <= 8 ? style.para.outlineLevel : null;
      const match = HEADING_NAME.exec(style.name);
      if (match) return Number(match[1]) - 1;
    }
    return null;
  }

  /** Style chain ordered root-first. Cycles and runaway chains are cut. */
  private chain(id: string): StyleDef[] {
    const chain: StyleDef[] = [];
    const seen = new Set<string>();
    let current = this.styles.get(id);
    while (current && !seen.has(current.id) && chain.length < MAX_CHAIN) {
      seen.add(current.id);
      chain.unshift(current);
      current = current.basedOn ? this.styles.get(current.basedOn) : undefined;
    }
    return chain;
  }
}

function readStyle(node: XmlElement): StyleDef | null {
  const id = attr(node, 'w:styleId');
  const type = attr(node, 'w:type') as StyleType | undefined;
  if (!id || !type || !['paragraph', 'character', 'table', 'numbering'].includes(type)) return null;
  return {
    id,
    type,
    name: valAttr(firstChild(node, 'w:name')) ?? id,
    basedOn: valAttr(firstChild(node, 'w:basedOn')) ?? null,
    para: parseParagraphProps(firstChild(node, 'w:pPr')),
    run: parseRunProps(firstChild(node, 'w:rPr')),
    tblPr: firstChild(node, 'w:tblPr'),
    tcPr: firstChild(node, 'w:tcPr'),
  };
}
