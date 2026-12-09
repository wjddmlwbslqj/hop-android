import { childElements, escapeXml, firstChild, parseXml, type XmlElement } from '../../core/docx/xml';
import type { ZipEntryInput } from '../../core/docx/zip';
import { formatCellRef, parseCellRef } from '../engine/cell-ref';
import { cellKey, parseCellKey, type Worksheet } from '../engine/workbook-model';
import { readPartRelationships } from './xlsx-opc';

/**
 * Cell notes <-> legacy comments (`xl/commentsN.xml` + the VML drawing Excel needs to display them).
 * HOP notes are plain text without an author.
 */

const encoder = new TextEncoder();
const decoder = new TextDecoder('utf-8');
const MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const CT_COMMENTS = 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml';
const CT_VML = 'application/vnd.openxmlformats-officedocument.vmlDrawing';
const AUTHOR = 'HOP';

export interface CommentCounters {
  comments: number;
  vml: number;
}

export interface SheetCommentParts {
  /** `<legacyDrawing r:id="..."/>` for the worksheet (empty when the sheet has no notes). */
  legacyElement: string;
  /** Relationships to add to the worksheet's rels part. */
  rels: Array<{ id: string; type: string; target: string }>;
  entries: ZipEntryInput[];
  overrides: string[];
  /** `[Content_Types].xml` `Default` elements (the `vml` extension). */
  defaults: string[];
}

const NO_COMMENTS: SheetCommentParts = { legacyElement: '', rels: [], entries: [], overrides: [], defaults: [] };

function notesOf(sheet: Worksheet): Array<{ row: number; col: number; note: string }> {
  const out: Array<{ row: number; col: number; note: string }> = [];
  for (const [key, cell] of Object.entries(sheet.cells)) {
    const pos = parseCellKey(key);
    if (pos && cell.note) out.push({ ...pos, note: cell.note });
  }
  return out.sort((a, b) => a.row - b.row || a.col - b.col);
}

function commentsXml(notes: ReturnType<typeof notesOf>): string {
  const list = notes
    .map((n) => `<comment ref="${formatCellRef(n.row, n.col)}" authorId="0"><text><r><t xml:space="preserve">${escapeXml(n.note)}</t></r></text></comment>`)
    .join('');
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><comments xmlns="${MAIN_NS}">` +
    `<authors><author>${AUTHOR}</author></authors><commentList>${list}</commentList></comments>`
  );
}

function vmlShape(note: { row: number; col: number }, shapeId: number): string {
  const { row, col } = note;
  return (
    `<v:shape id="_x0000_s${shapeId}" type="#_x0000_t202" style="position:absolute;margin-left:80pt;margin-top:5pt;width:140pt;height:70pt;z-index:${shapeId % 1024};visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">` +
    `<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/>` +
    `<v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>` +
    `<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/>` +
    `<x:Anchor>${col + 1}, 15, ${Math.max(0, row - 1)}, 10, ${col + 3}, 15, ${row + 3}, 4</x:Anchor>` +
    `<x:AutoFill>False</x:AutoFill><x:Row>${row}</x:Row><x:Column>${col}</x:Column></x:ClientData></v:shape>`
  );
}

function vmlXml(notes: ReturnType<typeof notesOf>, drawingIndex: number): string {
  const idBase = drawingIndex * 1024;
  return (
    `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">` +
    `<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${drawingIndex}"/></o:shapelayout>` +
    `<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>` +
    `${notes.map((n, i) => vmlShape(n, idBase + 1 + i)).join('')}</xml>`
  );
}

/** Comment parts of one worksheet. `firstRelId` is the first free relationship number of the worksheet's rels. */
export function buildSheetCommentParts(sheet: Worksheet, counters: CommentCounters, firstRelId: number): SheetCommentParts {
  const notes = notesOf(sheet);
  if (notes.length === 0) return NO_COMMENTS;
  counters.comments += 1;
  counters.vml += 1;
  const commentsFile = `xl/comments${counters.comments}.xml`;
  const vmlFile = `xl/drawings/vmlDrawing${counters.vml}.vml`;
  const vmlRel = `rId${firstRelId + 1}`;
  return {
    legacyElement: `<legacyDrawing r:id="${vmlRel}"/>`,
    rels: [
      { id: `rId${firstRelId}`, type: 'comments', target: `../comments${counters.comments}.xml` },
      { id: vmlRel, type: 'vmlDrawing', target: `../drawings/vmlDrawing${counters.vml}.vml` },
    ],
    entries: [
      { name: commentsFile, data: encoder.encode(commentsXml(notes)) },
      { name: vmlFile, data: encoder.encode(vmlXml(notes, counters.vml)) },
    ],
    overrides: [`<Override PartName="/${commentsFile}" ContentType="${CT_COMMENTS}"/>`],
    defaults: [`<Default Extension="vml" ContentType="${CT_VML}"/>`],
  };
}

// ----------------------------------------------------------------------------------------------- read

/** Plain text of a `<comment>` / `<si>` text body: run texts only (phonetic guides `<rPh>` are skipped). */
function bodyText(text: XmlElement | null): string {
  if (!text) return '';
  const parts: string[] = [];
  for (const child of text.children) {
    if (typeof child === 'string') continue;
    if (child.local === 't') parts.push(child.children.filter((c): c is string => typeof c === 'string').join(''));
    else if (child.local === 'r') parts.push(bodyText(child));
  }
  return parts.join('');
}

/** Copies the legacy comments of a worksheet part into `cell.note`. Returns how many notes were read. */
export function readSheetComments(entries: Map<string, Uint8Array>, sheetPath: string, sheet: Worksheet): number {
  let count = 0;
  for (const rel of readPartRelationships(entries, sheetPath).values()) {
    if (rel.external || !rel.type.endsWith('/comments')) continue;
    const bytes = entries.get(rel.target);
    if (!bytes) continue;
    try {
      const root = parseXml(decoder.decode(bytes));
      for (const comment of childElements(firstChild(root, 'commentList'), 'comment')) {
        const coord = comment.attrs.ref ? parseCellRef(comment.attrs.ref) : null;
        const note = bodyText(firstChild(comment, 'text')).trim();
        if (!coord || !note) continue;
        const key = cellKey(coord.row, coord.col);
        sheet.cells[key] = { ...(sheet.cells[key] ?? { raw: '', value: null }), note };
        count += 1;
      }
    } catch {
      // an unreadable comments part only loses its notes
    }
  }
  return count;
}
