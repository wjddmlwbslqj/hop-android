import type { CharFormat, Inline } from '../model';
import { attr, childElements, firstChild, isElement, textContent, type XmlElement } from '../xml';
import type { BlockScope, ReaderContext } from './context';
import { readDrawing, readVmlPicture } from './drawing';
import { resolveCharFormat } from './format-resolver';
import { normalizeSymbolChar, valAttr } from './ooxml-values';
import { mergeRunProps, parseRunProps, type RunProps } from './run-props';

/** Requirements of `mc:Choice` branches this reader understands (DrawingML shapes). */
const UNDERSTOOD_CHOICES = new Set(['wps', 'wpg', 'wp14', 'w14', 'w15', 'a14', 'pic14']);

const TRANSPARENT_CONTAINERS = new Set([
  'w:hyperlink', 'w:ins', 'w:moveTo', 'w:smartTag', 'w:customXml', 'w:dir', 'w:bdo', 'w:fldSimple',
]);

/** Collects a paragraph's inline content; page breaks start a new segment. */
export class InlineCollector {
  readonly segments: Inline[][] = [[]];

  constructor(
    private readonly ctx: ReaderContext,
    private readonly scope: BlockScope,
    private readonly baseRun: RunProps,
  ) {}

  collect(container: XmlElement): void {
    for (const child of childElements(container)) this.collectChild(child);
  }

  private collectChild(child: XmlElement): void {
    const { name } = child;
    if (name === 'w:r') this.readRun(child);
    else if (TRANSPARENT_CONTAINERS.has(name)) {
      if (name === 'w:fldSimple') this.ctx.warnings.add('docx:fields-flattened');
      this.collect(child);
    } else if (name === 'w:sdt') {
      const content = firstChild(child, 'w:sdtContent');
      if (content) this.collect(content);
    } else if (name === 'w:del' || name === 'w:moveFrom') this.ctx.warnings.add('docx:tracked-deletions-dropped');
    else if (name === 'mc:AlternateContent') {
      const branch = chooseAlternate(child);
      if (branch) this.collect(branch);
    } else if (name === 'm:oMath' || name === 'm:oMathPara') this.readMath(child);
  }

  private readRun(run: XmlElement): void {
    const rPr = firstChild(run, 'w:rPr');
    const direct = parseRunProps(rPr);
    const charStyle = this.ctx.styles.characterStyle(valAttr(firstChild(rPr, 'w:rStyle')));
    const props = mergeRunProps(mergeRunProps(this.baseRun, charStyle), direct);
    const char = resolveCharFormat(props, this.ctx.theme);
    for (const child of childElements(run)) {
      if (child.name === 'w:fldChar') this.updateField(child);
      else if (!this.insideFieldInstruction()) this.readRunChild(child, char, props);
    }
  }

  private readRunChild(child: XmlElement, char: CharFormat, props: RunProps): void {
    switch (child.name) {
      case 'w:t':
        if (!props.hidden) this.pushText(textContent(child), char, props.caps === true);
        break;
      case 'w:tab':
      case 'w:ptab':
        this.push({ kind: 'tab', char });
        break;
      case 'w:br':
      case 'w:cr':
        this.readBreak(child, char);
        break;
      case 'w:noBreakHyphen':
        this.pushText('-', char, false);
        break;
      case 'w:sym':
        this.pushText(symbolText(child), char, false);
        break;
      case 'w:footnoteReference':
      case 'w:endnoteReference':
        this.readNoteReference(child, char);
        break;
      case 'w:commentReference':
        this.ctx.warnings.add('docx:comments-dropped');
        break;
      case 'w:drawing':
        this.pushAll(readDrawing(child, char, this.ctx, this.scope));
        break;
      case 'w:pict':
      case 'w:object':
        this.pushAll(readVmlPicture(child, char, this.ctx, this.scope));
        break;
      case 'mc:AlternateContent': {
        const branch = chooseAlternate(child);
        for (const inner of branch ? childElements(branch) : []) this.readRunChild(inner, char, props);
        break;
      }
      default:
        break;
    }
  }

  private readBreak(br: XmlElement, char: CharFormat): void {
    const type = attr(br, 'w:type');
    if (br.name === 'w:br' && (type === 'page' || type === 'column')) this.segments.push([]);
    else this.push({ kind: 'lineBreak', char });
  }

  private readNoteReference(reference: XmlElement, char: CharFormat): void {
    const kind = reference.name === 'w:footnoteReference' ? 'footnote' : 'endnote';
    const id = attr(reference, 'w:id');
    if (id === undefined) return;
    const number = this.ctx.notes.reference(kind, id);
    this.pushText(String(number), { ...char, verticalPosition: 'superscript' }, false);
  }

  private readMath(math: XmlElement): void {
    this.ctx.warnings.add('docx:equations-flattened');
    const text = findMathText(math);
    if (text) this.pushText(text, resolveCharFormat(this.baseRun, this.ctx.theme), false);
  }

  private updateField(fldChar: XmlElement): void {
    this.ctx.warnings.add('docx:fields-flattened');
    const type = attr(fldChar, 'w:fldCharType');
    const stack = this.ctx.fieldStack;
    if (type === 'begin') stack.push('instruction');
    else if (type === 'separate' && stack.length > 0) stack[stack.length - 1] = 'result';
    else if (type === 'end') stack.pop();
  }

  private insideFieldInstruction(): boolean {
    return this.ctx.fieldStack.includes('instruction');
  }

  private pushText(raw: string, char: CharFormat, caps: boolean): void {
    const text = (caps ? raw.toUpperCase() : raw).replace(/\r\n?|\n/g, ' ');
    const pieces = text.split('\t');
    pieces.forEach((piece, index) => {
      if (index > 0) this.push({ kind: 'tab', char });
      if (piece) this.push({ kind: 'text', text: piece, char });
    });
  }

  private pushAll(inlines: Inline[]): void {
    for (const inline of inlines) this.push(inline);
  }

  private push(inline: Inline): void {
    this.segments[this.segments.length - 1].push(inline);
  }
}

function symbolText(sym: XmlElement): string {
  const code = Number.parseInt(attr(sym, 'w:char') ?? '', 16);
  if (!Number.isFinite(code) || code <= 0) return '';
  return normalizeSymbolChar(String.fromCodePoint(code), attr(sym, 'w:font'));
}

function findMathText(math: XmlElement): string {
  let text = '';
  const visit = (node: XmlElement): void => {
    for (const child of node.children) {
      if (!isElement(child)) continue;
      if (child.name === 'm:t') text += textContent(child);
      else visit(child);
    }
  };
  visit(math);
  return text;
}

/** Picks the understood `mc:Choice`, otherwise `mc:Fallback`. */
export function chooseAlternate(alternate: XmlElement): XmlElement | null {
  for (const choice of childElements(alternate, 'mc:Choice')) {
    const requires = (attr(choice, 'Requires') ?? '').split(/\s+/).filter(Boolean);
    if (requires.every((prefix) => UNDERSTOOD_CHOICES.has(prefix))) return choice;
  }
  return firstChild(alternate, 'mc:Fallback');
}
