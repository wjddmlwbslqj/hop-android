import type { SlideElement, TextParagraph } from '../model/slide-model';
import { Bytes, OFFICE_ART, RT, atom, container } from './ppt-legacy-records';

/** PowerPoint master units per point (576 per inch / 72 points per inch). */
export const MASTER_UNITS_PER_PT = 8;
export const SHAPE_IDS_PER_DRAWING = 1024;

const SHAPE_TYPE_TEXT_BOX = 202;
const FSP_GROUP = 0x0001;
const FSP_PATRIARCH = 0x0004;
const FSP_HAVE_ANCHOR = 0x0200;
const FSP_HAVE_SPT = 0x0800;
const PROP_FILL_STYLE_BOOLEANS = 0x01bf;
const PROP_LINE_STYLE_BOOLEANS = 0x01ff;
const FILL_USE_FILLED_OFF = 0x00100000;
const LINE_USE_LINE_OFF = 0x00080000;
const TEXT_TYPE_OTHER = 4;

export interface PlainTextBox {
  x: number;
  y: number;
  w: number;
  h: number;
  text: string;
}

const toUnits = (pt: number) => Math.max(-32768, Math.min(32767, Math.round(pt * MASTER_UNITS_PER_PT)));

function paragraphText(paragraph: TextParagraph): string {
  return paragraph.runs.map((run) => run.text).join('').replace(/[\r\n]+/g, '\u000b');
}

/** The plain-text boxes this writer can store for a slide: text and shape elements that carry text, in z-order. */
export function plainTextBoxes(elements: SlideElement[]): PlainTextBox[] {
  return [...elements]
    .sort((a, b) => a.zIndex - b.zIndex)
    .flatMap((el) => {
      if (el.kind !== 'text' && el.kind !== 'shape') return [];
      const text = el.paragraphs.map(paragraphText).join('\r');
      return text.trim() ? [{ x: el.x, y: el.y, w: el.w, h: el.h, text }] : [];
    });
}

function shapeHeader(shapeType: number, spid: number, flags: number): Uint8Array {
  return atom(OFFICE_ART.fsp, new Bytes().u32(spid).u32(flags).done(), { version: 2, instance: shapeType });
}

function textBoxOptions(): Uint8Array {
  const body = new Bytes()
    .u16(PROP_FILL_STYLE_BOOLEANS).u32(FILL_USE_FILLED_OFF)
    .u16(PROP_LINE_STYLE_BOOLEANS).u32(LINE_USE_LINE_OFF)
    .done();
  return atom(OFFICE_ART.fopt, body, { version: 3, instance: 2 });
}

function clientTextbox(text: string): Uint8Array {
  const charCount = text.length + 1;
  const style = new Bytes().u32(charCount).u16(0).u32(0).u32(charCount).u32(0).done();
  return container(OFFICE_ART.clientTextbox, [
    atom(RT.textHeaderAtom, new Bytes().u32(TEXT_TYPE_OTHER).done()),
    atom(RT.textCharsAtom, new Bytes().utf16(text).done()),
    atom(RT.styleTextPropAtom, style),
  ]);
}

function textBoxShape(box: PlainTextBox, spid: number): Uint8Array {
  const anchor = new Bytes()
    .i16(toUnits(box.y)).i16(toUnits(box.x)).i16(toUnits(box.x + box.w)).i16(toUnits(box.y + box.h))
    .done();
  return container(OFFICE_ART.spContainer, [
    shapeHeader(SHAPE_TYPE_TEXT_BOX, spid, FSP_HAVE_ANCHOR | FSP_HAVE_SPT),
    textBoxOptions(),
    atom(OFFICE_ART.clientAnchor, anchor),
    clientTextbox(box.text),
  ]);
}

/** PPDrawing record of one slide (or master): a patriarch group holding one text-box shape per box. */
export function buildPpDrawing(drawingId: number, boxes: PlainTextBox[]): Uint8Array {
  const baseSpid = drawingId * SHAPE_IDS_PER_DRAWING;
  const group = container(OFFICE_ART.spContainer, [
    atom(OFFICE_ART.fspgr, new Bytes().zeros(16).done(), { version: 1 }),
    shapeHeader(0, baseSpid, FSP_GROUP | FSP_PATRIARCH),
  ]);
  const shapes = boxes.map((box, i) => textBoxShape(box, baseSpid + 1 + i));
  const fdg = atom(OFFICE_ART.fdg, new Bytes().u32(boxes.length + 1).u32(baseSpid + boxes.length).done(), { instance: drawingId });
  const dg = container(OFFICE_ART.dgContainer, [fdg, container(OFFICE_ART.spgrContainer, [group, ...shapes])]);
  return container(RT.drawing, [dg]);
}

/** DrawingGroupContainer: shape-id clusters for every drawing (`shapeCounts[i]` shapes in drawing `i + 1`). */
export function buildDrawingGroup(shapeCounts: number[]): Uint8Array {
  const totalShapes = shapeCounts.reduce((sum, n) => sum + n + 1, 0);
  const body = new Bytes()
    .u32((shapeCounts.length + 1) * SHAPE_IDS_PER_DRAWING)
    .u32(shapeCounts.length + 1)
    .u32(totalShapes)
    .u32(shapeCounts.length);
  shapeCounts.forEach((count, i) => body.u32(i + 1).u32(count + 1));
  const dgg = container(OFFICE_ART.dggContainer, [atom(OFFICE_ART.fdggBlock, body.done())]);
  return container(RT.drawingGroup, [dgg]);
}
