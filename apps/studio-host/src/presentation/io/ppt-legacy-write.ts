import { writeOle2 } from '../../core/ole2-write';
import type { PresentationDeck } from '../model/slide-model';
import { MASTER_UNITS_PER_PT, buildDrawingGroup, buildPpDrawing, plainTextBoxes, type PlainTextBox } from './ppt-legacy-drawing';
import { Bytes, RT, atom, concatBytes, container } from './ppt-legacy-records';

const DOCUMENT_PERSIST_ID = 1;
const MASTER_PERSIST_ID = 2;
const FIRST_SLIDE_PERSIST_ID = 3;
const MASTER_SLIDE_ID = 0x80000000;
const FIRST_SLIDE_ID = 0x100;
const SLIDE_SIZE_CUSTOM = 6;
const LAYOUT_BLANK = 16;
const FOLLOW_MASTER_ALL = 0x07;
const SLIDE_PERSIST_NON_OUTLINE = 0x04;
const CURRENT_USER_TOKEN = 0xe391c05f;
const DOC_FILE_VERSION = 0x03f4;
const MAJOR_VERSION = 3;
const LAST_VIEW_SLIDE = 1;
const USER_NAME = 'HOP';
const DEFAULT_FONT = 'Arial';
const SCHEME_COLORS = [0xffffff, 0x000000, 0x808080, 0x000000, 0xbbe0e3, 0x333399, 0x009999, 0x99cc00];

const units = (pt: number) => Math.round(pt * MASTER_UNITS_PER_PT);

function documentAtom(deck: PresentationDeck): Uint8Array {
  const body = new Bytes()
    .u32(units(deck.slideWidthPt)).u32(units(deck.slideHeightPt))
    .u32(units(540)).u32(units(720))
    .u32(1).u32(2)
    .u32(0).u32(0)
    .u16(1).u16(SLIDE_SIZE_CUSTOM)
    .u8(0).u8(0).u8(0).u8(1)
    .done();
  return atom(RT.documentAtom, body, { version: 1 });
}

function fontCollection(): Uint8Array {
  const face = new Bytes().utf16(DEFAULT_FONT).zeros(64 - DEFAULT_FONT.length * 2).u8(0).u8(0).u8(4).u8(0x22).done();
  return container(RT.fontCollection, [atom(RT.fontEntityAtom, face)]);
}

function slidePersist(persistId: number, slideId: number): Uint8Array {
  const body = new Bytes().u32(persistId).u32(SLIDE_PERSIST_NON_OUTLINE).u32(0).u32(slideId).u32(0).done();
  return atom(RT.slidePersistAtom, body);
}

function documentContainer(deck: PresentationDeck, drawingGroup: Uint8Array): Uint8Array {
  const slides = deck.slides.map((_, i) => slidePersist(FIRST_SLIDE_PERSIST_ID + i, FIRST_SLIDE_ID + i));
  return container(RT.document, [
    documentAtom(deck),
    container(RT.environment, [fontCollection()]),
    drawingGroup,
    container(RT.slideListWithText, [slidePersist(MASTER_PERSIST_ID, MASTER_SLIDE_ID)], 1),
    container(RT.slideListWithText, slides, 0),
    atom(RT.endDocument, new Uint8Array()),
  ]);
}

function slideAtom(geom: number, masterIdRef: number, flags: number): Uint8Array {
  const body = new Bytes().u32(geom).zeros(8).u32(masterIdRef).u32(0).u16(flags).u16(0).done();
  return atom(RT.slideAtom, body, { version: 2 });
}

function colorScheme(): Uint8Array {
  const body = new Bytes();
  for (const rgb of SCHEME_COLORS) body.u8(rgb >>> 16).u8(rgb >>> 8).u8(rgb).u8(0);
  return atom(RT.colorScheme, body.done(), { instance: 1 });
}

function mainMaster(): Uint8Array {
  return container(RT.mainMaster, [slideAtom(0, 0, 0), colorScheme(), buildPpDrawing(1, [])]);
}

function slideContainer(drawingId: number, boxes: PlainTextBox[]): Uint8Array {
  return container(RT.slide, [slideAtom(LAYOUT_BLANK, MASTER_SLIDE_ID, FOLLOW_MASTER_ALL), buildPpDrawing(drawingId, boxes)]);
}

function persistDirectory(offsets: number[]): Uint8Array {
  const body = new Bytes().u32(DOCUMENT_PERSIST_ID | (offsets.length << 20));
  for (const offset of offsets) body.u32(offset);
  return atom(RT.persistDirectoryAtom, body.done());
}

function userEdit(persistDirOffset: number, persistIdSeed: number): Uint8Array {
  const body = new Bytes()
    .u32(FIRST_SLIDE_ID).u16(0).u8(0).u8(MAJOR_VERSION)
    .u32(0).u32(persistDirOffset).u32(DOCUMENT_PERSIST_ID).u32(persistIdSeed)
    .u16(LAST_VIEW_SLIDE).u16(0)
    .done();
  return atom(RT.userEditAtom, body);
}

function currentUser(offsetToCurrentEdit: number): Uint8Array {
  const body = new Bytes()
    .u32(0x14).u32(CURRENT_USER_TOKEN).u32(offsetToCurrentEdit)
    .u16(USER_NAME.length).u16(DOC_FILE_VERSION).u8(MAJOR_VERSION).u8(0).u16(0);
  for (const ch of USER_NAME) body.u8(ch.charCodeAt(0));
  return atom(RT.currentUserAtom, body.u32(8).done());
}

/** Builds the 'PowerPoint Document' stream and the offset of its UserEditAtom. */
function powerPointDocumentStream(deck: PresentationDeck): { stream: Uint8Array; userEditOffset: number } {
  const slideBoxes = deck.slides.map((slide) => plainTextBoxes(slide.elements));
  const drawingGroup = buildDrawingGroup([0, ...slideBoxes.map((boxes) => boxes.length)]);
  const objects = [
    documentContainer(deck, drawingGroup),
    mainMaster(),
    ...slideBoxes.map((boxes, i) => slideContainer(i + 2, boxes)),
  ];
  const offsets: number[] = [];
  let cursor = 0;
  for (const obj of objects) {
    offsets.push(cursor);
    cursor += obj.byteLength;
  }
  const directory = persistDirectory(offsets);
  // persistIdSeed must exceed every persist id in the file; ids run 1..objects.length (MS-PPT 2.3.3).
  const edit = userEdit(cursor, objects.length + 1);
  return { stream: concatBytes([...objects, directory, edit]), userEditOffset: cursor + directory.byteLength };
}

/**
 * A minimal binary PowerPoint (.ppt) file: slide size, one slide per deck slide, and each text / shape element's
 * plain text in a text box at the element's position. Everything else is not written; see `pptExportLosses`.
 */
export function writeLegacyPptBytes(deck: PresentationDeck): Uint8Array {
  const { stream, userEditOffset } = powerPointDocumentStream(deck);
  return writeOle2([
    { name: 'Current User', data: currentUser(userEditOffset) },
    { name: 'PowerPoint Document', data: stream },
  ]);
}
