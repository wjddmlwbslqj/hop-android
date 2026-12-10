/** Run of a Word 97-2003 paragraph; only the character flags HOP carries across. */
export interface DocRun {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
}

export interface DocParagraph {
  runs: DocRun[];
  pageBreakBefore?: boolean;
}

/** Content the plain-text .doc reader recognised but could not carry over. */
export interface DocReadStats {
  tableCells: number;
  pictures: number;
  fields: number;
  noteReferences: number;
  hasHeadersOrNotes: boolean;
}

export const FIB = {
  ident: 0xa5ec,
  nFib: 0x00c1,
  nFibBack: 0x00bf,
  flagsOffset: 0x0a,
  whichTableStream: 0x0200,
  encrypted: 0x0100,
  extChar: 0x1000,
  cswOffset: 0x20,
  cslwOffset: 0x3e,
  ccpTextOffset: 0x4c,
  ccpFtnOffset: 0x50,
  ccpHddOffset: 0x54,
  ccpAtnOffset: 0x5c,
  ccpEdnOffset: 0x60,
  cbRgFcLcbOffset: 0x98,
  rgFcLcbOffset: 0x9a,
  rgFcLcbCount: 0x5d,
} as const;

/** Index of each FibRgFcLcb97 pair this module reads or writes. */
export const FC_LCB = {
  stshf: 1,
  plcfBteChpx: 12,
  plcfBtePapx: 13,
  sttbfFfn: 15,
  clx: 33,
} as const;

export function fcLcbOffset(index: number): number {
  return FIB.rgFcLcbOffset + index * 8;
}
