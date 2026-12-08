import { escapeXml } from '../../core/docx/xml';
import { writeZipEntries } from '../../core/docx/zip';
import { formatCellRef, formatRangeRef } from '../engine/cell-ref';
import { isCellError, parseCellKey, type CellStyle, type Workbook } from '../engine/workbook-model';

const encoder = new TextEncoder();

const BUILTIN_FMT_IDS: Record<string, number> = {
  General: 0,
  '0': 1,
  '0.00': 2,
  '#,##0': 3,
  '#,##0.00': 4,
  '0%': 9,
  '0.00%': 10,
  '0.00E+00': 11,
  'yyyy-mm-dd': 14,
  'hh:mm': 20,
};

function toArgb(hex?: string): string | null {
  if (!hex) return null;
  const clean = hex.trim().replace(/^#/, '').toUpperCase();
  if (clean.length === 6) return `FF${clean}`;
  if (clean.length === 8) return clean;
  return null;
}

function serializeStyleParts(wb: Workbook): {
  stylesXml: string;
  cellStyleIndex: Map<string, number>;
} {
  const customFmts = new Map<string, number>();
  let nextFmtId = 164;

  const fontKeys = new Map<string, number>();
  const fontsXml: string[] = [
    '<font><sz val="11"/><name val="맑은 고딕"/></font>',
  ];
  fontKeys.set('default', 0);

  const fillKeys = new Map<string, number>();
  const fillsXml: string[] = [
    '<fill><patternFill patternType="none"/></fill>',
    '<fill><patternFill patternType="gray125"/></fill>',
  ];
  fillKeys.set('none', 0);

  const borderKeys = new Map<string, number>();
  const bordersXml: string[] = [
    '<border><left/><right/><top/><bottom/><diagonal/></border>',
  ];
  borderKeys.set('none', 0);

  const xfKeys = new Map<string, number>();
  const xfsXml: string[] = [
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>',
  ];
  xfKeys.set('default', 0);

  const cellStyleIndex = new Map<string, number>();

  const registerStyle = (style: CellStyle | undefined): number => {
    if (!style || Object.keys(style).length === 0) return 0;

    let numFmtId = 0;
    if (style.numFmt && style.numFmt !== 'General') {
      if (BUILTIN_FMT_IDS[style.numFmt] !== undefined) {
        numFmtId = BUILTIN_FMT_IDS[style.numFmt];
      } else {
        const existing = customFmts.get(style.numFmt);
        if (existing !== undefined) {
          numFmtId = existing;
        } else {
          numFmtId = nextFmtId;
          nextFmtId += 1;
          customFmts.set(style.numFmt, numFmtId);
        }
      }
    }

    const fontSig = JSON.stringify([
      style.fontFamily ?? '맑은 고딕',
      style.fontSizePt ?? 11,
      Boolean(style.bold),
      Boolean(style.italic),
      Boolean(style.underline),
      Boolean(style.strikethrough),
      style.color ?? '',
    ]);
    let fontId = fontKeys.get(fontSig);
    if (fontId === undefined) {
      fontId = fontsXml.length;
      fontKeys.set(fontSig, fontId);
      const argb = toArgb(style.color);
      fontsXml.push(
        `<font>` +
          `${style.bold ? '<b/>' : ''}` +
          `${style.italic ? '<i/>' : ''}` +
          `${style.underline ? '<u/>' : ''}` +
          `${style.strikethrough ? '<strike/>' : ''}` +
          `<sz val="${style.fontSizePt ?? 11}"/>` +
          `${argb ? `<color rgb="${argb}"/>` : ''}` +
          `<name val="${escapeXml(style.fontFamily ?? '맑은 고딕')}"/>` +
        `</font>`,
      );
    }

    const bgArgb = toArgb(style.bg);
    let fillId = 0;
    if (bgArgb) {
      const existingFill = fillKeys.get(bgArgb);
      if (existingFill !== undefined) {
        fillId = existingFill;
      } else {
        fillId = fillsXml.length;
        fillKeys.set(bgArgb, fillId);
        fillsXml.push(`<fill><patternFill patternType="solid"><fgColor rgb="${bgArgb}"/><bgColor indexed="64"/></patternFill></fill>`);
      }
    }

    let borderId = 0;
    if (style.borders && Object.keys(style.borders).length > 0) {
      const bSig = JSON.stringify(style.borders);
      const existingBorder = borderKeys.get(bSig);
      if (existingBorder !== undefined) {
        borderId = existingBorder;
      } else {
        borderId = bordersXml.length;
        borderKeys.set(bSig, borderId);
        const renderSide = (side: 'left' | 'right' | 'top' | 'bottom') => {
          const def = style.borders?.[side];
          if (!def) return `<${side}/>`;
          const col = toArgb(def.color);
          return `<${side} style="${def.style}">${col ? `<color rgb="${col}"/>` : '<color auto="1"/>'}</${side}>`;
        };
        bordersXml.push(
          `<border>${renderSide('left')}${renderSide('right')}${renderSide('top')}${renderSide('bottom')}<diagonal/></border>`,
        );
      }
    }

    const xfSig = `${numFmtId}|${fontId}|${fillId}|${borderId}|${style.hAlign ?? ''}|${Boolean(style.wrap)}`;
    let xfId = xfKeys.get(xfSig);
    if (xfId === undefined) {
      xfId = xfsXml.length;
      xfKeys.set(xfSig, xfId);
      const alignAttr = [
        style.hAlign ? `horizontal="${style.hAlign}"` : '',
        style.wrap ? 'wrapText="1"' : '',
      ]
        .filter(Boolean)
        .join(' ');
      const alignXml = alignAttr ? `<alignment ${alignAttr}/>` : '';
      xfsXml.push(
        `<xf numFmtId="${numFmtId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="0"` +
          `${numFmtId ? ' applyNumberFormat="1"' : ''}` +
          `${fontId ? ' applyFont="1"' : ''}` +
          `${fillId ? ' applyFill="1"' : ''}` +
          `${borderId ? ' applyBorder="1"' : ''}` +
          `${alignXml ? ` applyAlignment="1">${alignXml}</xf>` : '/>'}`,
      );
    }
    return xfId;
  };

  wb.sheets.forEach((sheet, sIdx) => {
    for (const [k, cell] of Object.entries(sheet.cells)) {
      if (cell.style) {
        cellStyleIndex.set(`${sIdx}:${k}`, registerStyle(cell.style));
      }
    }
  });

  const numFmtsBlock = customFmts.size > 0
    ? `<numFmts count="${customFmts.size}">${[...customFmts.entries()]
        .map(([code, id]) => `<numFmt numFmtId="${id}" formatCode="${escapeXml(code)}"/>`)
        .join('')}</numFmts>`
    : '';

  const stylesXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
    `${numFmtsBlock}` +
    `<fonts count="${fontsXml.length}">${fontsXml.join('')}</fonts>` +
    `<fills count="${fillsXml.length}">${fillsXml.join('')}</fills>` +
    `<borders count="${bordersXml.length}">${bordersXml.join('')}</borders>` +
    `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
    `<cellXfs count="${xfsXml.length}">${xfsXml.join('')}</cellXfs>` +
    `</styleSheet>`;

  return { stylesXml, cellStyleIndex };
}

function sanitizeExcelSheetName(raw: string, fallbackIndex: number, usedLower: Set<string>): string {
  const stripped = raw
    .replace(/[\[\]:*?\/\\]/g, ' ')
    .replace(/^'+|'+$/g, '')
    .trim();
  const base = (stripped || `Sheet${fallbackIndex}`).slice(0, 31).trim() || `Sheet${fallbackIndex}`;
  let candidate = base;
  let seq = 2;
  while (usedLower.has(candidate.toLowerCase())) {
    const suffix = `_${seq++}`;
    candidate = `${base.slice(0, Math.max(1, 31 - suffix.length))}${suffix}`;
  }
  usedLower.add(candidate.toLowerCase());
  return candidate;
}

function buildXlsxCorePropsXml(): string {
  const nowIso = '2026-01-01T00:00:00Z';
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
    'xmlns:dc="http://purl.org/dc/elements/1.1/" ' +
    'xmlns:dcterms="http://purl.org/dc/terms/" ' +
    'xmlns:dcmitype="http://purl.org/dc/dcmitype/" ' +
    'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    '<dc:title>Workbook</dc:title>' +
    '<dc:creator>HOP</dc:creator>' +
    '<cp:lastModifiedBy>HOP</cp:lastModifiedBy>' +
    `<dcterms:created xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:created>` +
    `<dcterms:modified xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:modified>` +
    '</cp:coreProperties>'
  );
}

function buildXlsxAppPropsXml(): string {
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">' +
    '<Application>HOP</Application>' +
    '</Properties>'
  );
}

export async function writeXlsxBytes(wb: Workbook): Promise<Uint8Array> {
  const sharedStrings: string[] = [];
  const ssIndex = new Map<string, number>();
  const internString = (text: string): number => {
    const existing = ssIndex.get(text);
    if (existing !== undefined) return existing;
    const idx = sharedStrings.length;
    ssIndex.set(text, idx);
    sharedStrings.push(text);
    return idx;
  };

  const { stylesXml, cellStyleIndex } = serializeStyleParts(wb);
  const sheetEntries: Array<{ name: string; data: Uint8Array }> = [];
  const sheetRefs: string[] = [];
  const relEntries: string[] = [];
  const ctOverrides: string[] = [
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
    '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>',
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
    '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>',
  ];
  const usedSheetNamesLower = new Set<string>();

  wb.sheets.forEach((sheet, sIdx) => {
    const sheetNum = sIdx + 1;
    const safeName = sanitizeExcelSheetName(sheet.name, sheetNum, usedSheetNamesLower);
    const sheetFile = `worksheets/sheet${sheetNum}.xml`;
    sheetRefs.push(`<sheet name="${escapeXml(safeName)}" sheetId="${sheetNum}" r:id="rIdSheet${sheetNum}"/>`);
    relEntries.push(
      `<Relationship Id="rIdSheet${sheetNum}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="${sheetFile}"/>`,
    );
    ctOverrides.push(
      `<Override PartName="/xl/${sheetFile}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`,
    );

    const rowMap = new Map<number, Array<{ col: number; key: string }>>();
    for (const key of Object.keys(sheet.cells)) {
      const pos = parseCellKey(key);
      if (!pos) continue;
      const list = rowMap.get(pos.row) ?? [];
      list.push({ col: pos.col, key });
      rowMap.set(pos.row, list);
    }

    const sortedRows = [...rowMap.entries()].sort((a, b) => a[0] - b[0]);
    const rowsXml = sortedRows
      .map(([rowIdx, cols]) => {
        cols.sort((a, b) => a.col - b.col);
        const cellsXml = cols
          .map(({ col, key }) => {
            const cell = sheet.cells[key];
            const ref = formatCellRef(rowIdx, col);
            const sAttr = cellStyleIndex.has(`${sIdx}:${key}`) ? ` s="${cellStyleIndex.get(`${sIdx}:${key}`)}"` : '';

            if (cell.raw.startsWith('=')) {
              const fBody = escapeXml(cell.raw.slice(1));
              let vPart = '';
              let tAttr = '';
              if (typeof cell.value === 'number' && Number.isFinite(cell.value)) {
                vPart = `<v>${cell.value}</v>`;
              } else if (typeof cell.value === 'boolean') {
                tAttr = ' t="b"';
                vPart = `<v>${cell.value ? 1 : 0}</v>`;
              } else if (typeof cell.value === 'string') {
                tAttr = ' t="str"';
                vPart = `<v>${escapeXml(cell.value)}</v>`;
              } else if (isCellError(cell.value)) {
                tAttr = ' t="e"';
                vPart = `<v>${escapeXml(cell.value.error)}</v>`;
              }
              return `<c r="${ref}"${sAttr}${tAttr}><f>${fBody}</f>${vPart}</c>`;
            }

            if (typeof cell.value === 'boolean') {
              return `<c r="${ref}"${sAttr} t="b"><v>${cell.value ? 1 : 0}</v></c>`;
            }
            if (typeof cell.value === 'number' && Number.isFinite(cell.value)) {
              return `<c r="${ref}"${sAttr}><v>${cell.value}</v></c>`;
            }
            if (cell.raw === '' && cell.value === null) {
              return `<c r="${ref}"${sAttr}/>`;
            }
            const strVal = typeof cell.value === 'string' ? cell.value : cell.raw;
            return `<c r="${ref}"${sAttr} t="s"><v>${internString(strVal)}</v></c>`;
          })
          .join('');
        const ht = sheet.rowHeights[rowIdx];
        const htAttr = ht ? ` ht="${((ht * 72) / 96).toFixed(1)}" customHeight="1"` : '';
        return `<row r="${rowIdx + 1}"${htAttr}>${cellsXml}</row>`;
      })
      .join('');

    const colEntries = Object.entries(sheet.colWidths)
      .map(([colStr, px]) => ({ col: Number(colStr) + 1, width: Math.max(4, px / 8).toFixed(2) }))
      .filter((entry) => Number.isFinite(entry.col) && entry.col >= 1);
    const colsXml = colEntries.length > 0
      ? `<cols>${colEntries.map((c) => `<col min="${c.col}" max="${c.col}" width="${c.width}" customWidth="1"/>`).join('')}</cols>`
      : '';

    let freezeXml = '';
    if (sheet.freeze && (sheet.freeze.row > 0 || sheet.freeze.col > 0)) {
      const activePane =
        sheet.freeze.row > 0 && sheet.freeze.col > 0
          ? 'bottomRight'
          : sheet.freeze.row > 0
            ? 'bottomLeft'
            : 'topRight';
      freezeXml =
        `<pane ${sheet.freeze.col > 0 ? `xSplit="${sheet.freeze.col}" ` : ''}` +
        `${sheet.freeze.row > 0 ? `ySplit="${sheet.freeze.row}" ` : ''}` +
        `topLeftCell="${formatCellRef(sheet.freeze.row, sheet.freeze.col)}" activePane="${activePane}" state="frozen"/>`;
    }
    const sheetViewsXml = `<sheetViews><sheetView workbookViewId="0"${sheet.showGridlines === false ? ' showGridLines="0"' : ''}>${freezeXml}</sheetView></sheetViews>`;

    const mergesXml = sheet.merges.length > 0
      ? `<mergeCells count="${sheet.merges.length}">${sheet.merges
          .map((m) => `<mergeCell ref="${formatRangeRef(m.startRow, m.startCol, m.endRow, m.endCol)}"/>`)
          .join('')}</mergeCells>`
      : '';
    const afXml = sheet.filter
      ? `<autoFilter ref="${formatRangeRef(sheet.filter.range.startRow, sheet.filter.range.startCol, sheet.filter.range.endRow, sheet.filter.range.endCol)}"/>`
      : '';

    const wsXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
      `${sheetViewsXml}${colsXml}<sheetData>${rowsXml}</sheetData>${afXml}${mergesXml}` +
      `</worksheet>`;

    sheetEntries.push({ name: `xl/${sheetFile}`, data: encoder.encode(wsXml) });
  });

  const sharedStringsXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${sharedStrings.length}" uniqueCount="${sharedStrings.length}">` +
    sharedStrings.map((s) => `<si><t xml:space="preserve">${escapeXml(s)}</t></si>`).join('') +
    `</sst>`;

  const workbookXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
    `<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="24000" windowHeight="14400"/></bookViews>` +
    `<sheets>${sheetRefs.join('')}</sheets>` +
    `</workbook>`;

  const wbRelsXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    relEntries.join('') +
    `<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
    `<Relationship Id="rIdSst" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>` +
    `</Relationships>`;

  const rootRelsXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>` +
    `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>` +
    `<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>` +
    `</Relationships>`;

  const contentTypesXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
    `<Default Extension="xml" ContentType="application/xml"/>` +
    ctOverrides.join('') +
    `</Types>`;

  return writeZipEntries([
    { name: '[Content_Types].xml', data: encoder.encode(contentTypesXml) },
    { name: '_rels/.rels', data: encoder.encode(rootRelsXml) },
    { name: 'xl/workbook.xml', data: encoder.encode(workbookXml) },
    { name: 'xl/_rels/workbook.xml.rels', data: encoder.encode(wbRelsXml) },
    { name: 'xl/styles.xml', data: encoder.encode(stylesXml) },
    { name: 'xl/sharedStrings.xml', data: encoder.encode(sharedStringsXml) },
    { name: 'docProps/core.xml', data: encoder.encode(buildXlsxCorePropsXml()) },
    { name: 'docProps/app.xml', data: encoder.encode(buildXlsxAppPropsXml()) },
    ...sheetEntries,
  ]);
}
