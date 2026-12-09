/**
 * `p:sp` / `p:cxnSp` -> text box, shape or line element for the PPTX reader (pure).
 *
 * Reads back everything the writer emits: vertical anchor, gradient fill (with its CSS angle), `noFill`, shadow, the
 * colour alpha that carries the opacity, line colour / width and the arrow head. Foreign files add placeholders (the
 * position comes from the layout) and shape styles (`p:style`), which are resolved here too.
 */
import { attr, firstChild, type XmlElement } from '../../core/docx/xml';
import { t } from '../../hop-i18n';
import {
  createShapeElement,
  createTextElement,
  type ShapeElement,
  type ShapePreset,
  type SlideElement,
  type TextElement,
  type VerticalAlign,
} from '../model/slide-model';
import { readElementMarker, withElementMarker } from './pptx-hop-ext';
import { readBox, type BoxTransform, type ElementBox, type ReadContext } from './pptx-read-context';
import { readFill, readLine, readStyleRef, type ReadFill } from './pptx-read-fill';
import { hasVisibleText, isOn, readParagraphs } from './pptx-read-text';

const OOXML_TO_PRESET: ReadonlyMap<string, ShapePreset> = new Map([
  ['rect', 'rect'], ['roundRect', 'roundRect'], ['ellipse', 'ellipse'], ['triangle', 'triangle'], ['diamond', 'diamond'],
  ['rightArrow', 'rightArrow'], ['leftArrow', 'leftArrow'], ['upArrow', 'upArrow'], ['downArrow', 'downArrow'],
  ['star5', 'star5'], ['wedgeRoundRectCallout', 'callout'], ['line', 'line'], ['straightConnector1', 'line'],
]);
const ANCHORS: ReadonlyMap<string, VerticalAlign> = new Map([['t', 'top'], ['ctr', 'middle'], ['b', 'bottom']]);
const FALLBACK_TEXT_COLOR = '#1E293B';

interface ShapeBase {
  name: string | undefined;
  box: ElementBox;
  /** The `p:ph` when the node is a placeholder (its text, position and look may come from the layout). */
  placeholder: XmlElement | null;
}

interface Appearance {
  fill: ReadFill | undefined;
  stroke: string;
  strokeWidth: number;
  strokeAlpha?: number;
  arrow: boolean;
}

/** Explicit fill / line of `spPr`, then the colours the shape style (`p:style`) names. */
function appearanceOf(spPr: XmlElement | null, style: XmlElement | null, ctx: ReadContext): Appearance {
  const styleFill = readStyleRef(style, 'fillRef', ctx.scheme);
  const fill = readFill(spPr, ctx.scheme) ?? (styleFill ? ({ kind: 'solid', color: styleFill } as const) : undefined);
  const ln = readLine(firstChild(spPr, 'ln'), ctx.scheme);
  const styleLine = readStyleRef(style, 'lnRef', ctx.scheme);
  const color = ln ? (ln.color === '' ? styleLine ?? 'none' : ln.color) : styleLine ?? 'none';
  const visible = color !== 'none';
  return {
    fill,
    stroke: color,
    strokeWidth: visible ? ln?.widthPt || 1 : 0,
    ...(visible && ln?.alpha !== undefined ? { strokeAlpha: ln.alpha } : {}),
    arrow: ln?.arrow ?? false,
  };
}

const fillAlpha = (fill: ReadFill | undefined): number | undefined => (fill && fill.kind !== 'none' ? fill.alpha : undefined);

function anchorOf(txBody: XmlElement | null, fallback: VerticalAlign): VerticalAlign {
  const anchor = attr(firstChild(txBody, 'bodyPr'), 'anchor');
  return (anchor ? ANCHORS.get(anchor) : undefined) ?? fallback;
}

/**
 * A text box: `txBox="1"`, or (a file from another application) a plain rectangle that only shows text. A rectangle
 * with nothing to show is a shape, so an invisible HOP shape is not turned into an empty text box.
 */
function isTextBox(node: XmlElement, nv: XmlElement | null, prst: string, look: Appearance, ctx: ReadContext): boolean {
  if (isOn(attr(firstChild(nv, 'cNvSpPr'), 'txBox'))) return true;
  const filled = look.fill !== undefined && look.fill.kind !== 'none';
  if (node.local === 'cxnSp' || prst !== 'rect' || filled || look.stroke !== 'none') return false;
  return hasVisibleText(readParagraphs(firstChild(node, 'txBody'), { scheme: ctx.scheme, defaultColor: '' }).paragraphs);
}

function textBox(node: XmlElement, ctx: ReadContext, look: Appearance, base: ShapeBase, zIndex: number): TextElement | null {
  const txBody = firstChild(node, 'txBody');
  const parsed = readParagraphs(txBody, {
    scheme: ctx.scheme,
    defaultColor: ctx.scheme.get('tx1') ?? FALLBACK_TEXT_COLOR,
    placeholder: base.placeholder,
    inherit: ctx.placeholderText,
  });
  // an empty placeholder shows nothing in a slide show, so it is not worth an element
  if (parsed.paragraphs.length === 0 || (base.placeholder && !hasVisibleText(parsed.paragraphs))) return null;
  const fill = look.fill?.kind === 'solid' ? look.fill.color : look.fill?.kind === 'gradient' ? look.fill.gradient.from : undefined;
  const el = createTextElement({
    ...base.box,
    zIndex,
    name: base.name || t('hop.brandingLeaks.importedText'),
    verticalAlign: anchorOf(txBody, 'top'),
    ...(fill ? { fill } : {}),
    ...(look.stroke !== 'none' ? { stroke: look.stroke, strokeWidth: look.strokeWidth } : {}),
    paragraphs: parsed.paragraphs,
  });
  const cNvPr = firstChild(firstChild(node, 'nvSpPr'), 'cNvPr');
  return withElementMarker(el, cNvPr, fillAlpha(look.fill) ?? look.strokeAlpha ?? parsed.alpha);
}

function presetOf(isConnector: boolean, prst: string, look: Appearance, ctx: ReadContext): ShapePreset {
  if (isConnector || prst === 'line' || prst === 'straightConnector1') return look.arrow ? 'arrowLine' : 'line';
  const known = OOXML_TO_PRESET.get(prst);
  if (!known) ctx.report.approximatedShapes += 1;
  return known ?? 'rect';
}

function shapeElement(node: XmlElement, ctx: ReadContext, look: Appearance, preset: ShapePreset, base: ShapeBase, zIndex: number): ShapeElement | null {
  const style = firstChild(node, 'style');
  const txBody = firstChild(node, 'txBody');
  const fontColor = readStyleRef(style, 'fontRef', ctx.scheme) ?? ctx.scheme.get('tx1') ?? FALLBACK_TEXT_COLOR;
  const parsed = readParagraphs(txBody, { scheme: ctx.scheme, defaultColor: fontColor, placeholder: base.placeholder, inherit: ctx.placeholderText });
  // an empty body (the writer's `<a:p/>`) is "no text", exactly like a shape created without text
  const paragraphs = hasVisibleText(parsed.paragraphs) ? parsed.paragraphs : [];
  if (base.placeholder && paragraphs.length === 0 && !look.fill && look.stroke === 'none') return null;
  const isLine = preset === 'line' || preset === 'arrowLine';
  const cNvPr = firstChild(firstChild(node, 'nvSpPr') ?? firstChild(node, 'nvCxnSpPr'), 'cNvPr');
  const gradient = look.fill?.kind === 'gradient' ? look.fill.gradient : undefined;
  // next to a gradient the model keeps a solid colour too: the HOP marker has it, a foreign file's first stop stands in
  const fill = look.fill?.kind === 'solid' ? look.fill.color : gradient ? readElementMarker(cNvPr).fill ?? gradient.from : 'none';
  const el = createShapeElement(preset, ctx.theme, {
    ...base.box,
    zIndex,
    name: base.name || preset,
    fill: isLine ? 'none' : fill,
    ...(gradient && !isLine ? { fillGradient: gradient } : {}),
    stroke: look.stroke,
    strokeWidth: look.strokeWidth,
    shadow: Boolean(firstChild(firstChild(node, 'spPr'), 'effectLst') && firstChild(firstChild(firstChild(node, 'spPr'), 'effectLst'), 'outerShdw')),
    verticalAlign: anchorOf(txBody, 'middle'),
    paragraphs,
  });
  return withElementMarker(el, cNvPr, fillAlpha(look.fill) ?? look.strokeAlpha);
}

/**
 * A text box, shape or line element for an `sp` / `cxnSp` node; null for what shows nothing (an empty placeholder, a
 * text box without a body).
 */
export function readShapeNode(node: XmlElement, ctx: ReadContext, tf: BoxTransform, zIndex: number): SlideElement | null {
  const isConnector = node.local === 'cxnSp';
  const nv = firstChild(node, 'nvSpPr') ?? firstChild(node, 'nvCxnSpPr');
  const cNvPr = firstChild(nv, 'cNvPr');
  const spPr = firstChild(node, 'spPr');
  const ph = firstChild(firstChild(nv, 'nvPr'), 'ph');
  const prst = attr(firstChild(spPr, 'prstGeom'), 'prst') ?? (firstChild(spPr, 'custGeom') ? 'custGeom' : 'rect');
  const look = appearanceOf(spPr, firstChild(node, 'style'), ctx);
  const base: ShapeBase = { name: attr(cNvPr, 'name'), box: readBox(firstChild(spPr, 'xfrm') ?? ctx.placeholderXfrm(ph), tf), placeholder: ph };

  if (isTextBox(node, nv, prst, look, ctx)) return textBox(node, ctx, look, base, zIndex);
  return shapeElement(node, ctx, look, presetOf(isConnector, prst, look, ctx), base, zIndex);
}
