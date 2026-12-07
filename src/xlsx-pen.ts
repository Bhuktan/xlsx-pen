import { zipArchive } from './zip-archive.js';

export interface CellStyle {
  bold?: boolean;
  /** Font size in points, 1 to 409. The default font is Calibri 11. */
  fontSize?: number;
  /** Solid background as six hex digits RGB, for example `E5E7EB`. */
  fill?: string;
  /** An Excel number format, for example `#,##0.00`. */
  numberFormat?: string;
  borderTop?: 'thin' | 'medium';
}

/** Text, a finite number, or nothing. There is no formula type: text is always stored as text. */
export type CellValue = string | number | null | undefined;

export interface Cell {
  value?: CellValue;
  style?: CellStyle;
}

export type Row = Array<CellValue | Cell>;

export interface Sheet {
  /** 1 to 31 characters, none of `[ ] : * ? / \`, not starting or ending with `'`, unique (any case). */
  name: string;
  /** Column widths in characters, from column A. A missing entry keeps the default width. */
  columnWidths?: Array<number | null | undefined>;
  /** Rows kept in view while scrolling, counted from the top. */
  frozenRows?: number;
  rows: Row[];
}

export interface Workbook {
  /** Written as the author and "last modified by" in the file properties. */
  creator?: string;
  /** Created and modified time in the file properties and the zip. Default: now. */
  created?: Date;
  sheets: Sheet[];
}

export const MAX_ROWS = 1_048_576;
export const MAX_COLUMNS = 16_384;
/** Excel keeps at most this many characters in one cell; longer text is cut. */
export const MAX_CELL_TEXT = 32_767;
/** Excel's largest number; JavaScript goes higher (1.79e308). */
export const MAX_NUMBER = 9.99999999999999e307;
const MAX_FONTS = 1_024;
const MAX_CELL_FORMATS = 64_000; // Excel allows about 65,490 cell formats

const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const REL_OFFICE = `${NS_REL}/officeDocument`;
const REL_WORKSHEET = `${NS_REL}/worksheet`;
const REL_CORE = `${NS_PKG_REL}/metadata/core-properties`;
const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

// Characters XML 1.0 does not allow: C0 controls except tab, line feed and carriage return,
// U+FFFE and U+FFFF, and (with the u flag) surrogates that are not part of a pair.
// eslint-disable-next-line no-control-regex -- matching control characters is the point
const INVALID_XML = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\u{FFFE}\u{FFFF}\uD800-\uDFFF]/gu;
// eslint-disable-next-line no-control-regex -- control characters are refused in sheet names
const BAD_SHEET_NAME = /[[\]:*?/\\\u0000-\u001F]/;

/** Removes what XML cannot hold, then escapes & < > and the double quote (safe in text and attributes). */
function escapeXml(text: string): string {
  return text
    .replace(INVALID_XML, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/** Cell text: valid XML, cut to Excel's limit, and read back exactly as given. */
function escapeCellText(text: string): string {
  let clean = text.replace(INVALID_XML, '');
  if (clean.length > MAX_CELL_TEXT) {
    clean = clean.slice(0, MAX_CELL_TEXT);
    // Do not leave half of a surrogate pair at the cut.
    if (/[\uD800-\uDBFF]$/.test(clean)) clean = clean.slice(0, -1);
  }
  return (
    escapeXml(clean)
      // Excel reads _xHHHH_ as an escaped character; _x005F_ keeps a literal one as typed. A
      // look-ahead, so two escapes that share an underscore (_x0041_x0042_) are both protected.
      .replace(/_(?=x[0-9A-Fa-f]{4}_)/g, '_x005F_')
      // An XML reader turns a raw carriage return into a line feed; a character reference survives.
      .replace(/\r/g, '&#13;')
  );
}

/** A `{ ... }` literal or Object.create(null), not a Date, array, class instance or money object. */
function isPlainObject(value: unknown): value is Record<string, unknown> {
  if (typeof value !== 'object' || value === null) return false;
  const proto: unknown = Object.getPrototypeOf(value);
  return proto === Object.prototype || proto === null;
}

function columnName(index: number): string {
  let name = '';
  for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26)) {
    name = String.fromCharCode(65 + ((n - 1) % 26)) + name;
  }
  return name;
}

/** Created and modified time in the W3CDTF form Excel writes: UTC, whole seconds. */
const w3cdtf = (date: Date): string => date.toISOString().replace(/\.\d{3}Z$/, 'Z');

function checkSheetName(name: unknown, seen: Set<string>): string {
  if (typeof name !== 'string' || name.length === 0)
    throw new RangeError('xlsx: a sheet name is empty');
  if (name.length > 31)
    throw new RangeError(`xlsx: sheet name "${name}" is longer than 31 characters`);
  // replace, not test: INVALID_XML has the g flag, and test() would keep its position between calls.
  if (name.replace(INVALID_XML, '') !== name) {
    throw new RangeError(`xlsx: sheet name "${name}" contains a character XML cannot hold`);
  }
  if (BAD_SHEET_NAME.test(name)) {
    throw new RangeError(
      `xlsx: sheet name "${name}" contains one of [ ] : * ? / \\ or a control character`,
    );
  }
  if (name.startsWith("'") || name.endsWith("'")) {
    throw new RangeError(`xlsx: sheet name "${name}" starts or ends with an apostrophe`);
  }
  const key = name.toLowerCase();
  if (key === 'history') throw new RangeError(`xlsx: sheet name "${name}" is reserved by Excel`);
  if (seen.has(key)) throw new RangeError(`xlsx: sheet name "${name}" is used twice`);
  seen.add(key);
  return name;
}

/** Collects the distinct fonts, fills, borders, number formats and cell formats of a workbook. */
class Styles {
  private readonly fonts = new Map<string, number>([['0|11', 0]]);
  private readonly fills = new Map<string, number>(); // ids from 2: 0 is none and 1 is gray125
  private readonly borders = new Map<string, number>([['', 0]]);
  private readonly numFmts = new Map<string, number>(); // custom ids start at 164
  private readonly xfs = new Map<string, number>([['0|0|0|0', 0]]);
  private readonly xfList: Array<[numFmt: number, font: number, fill: number, border: number]> = [
    [0, 0, 0, 0],
  ];
  private readonly byObject = new WeakMap<CellStyle, number>();

  /** The cellXfs index of a style; the same style object is checked once. */
  index(style: CellStyle | undefined): number {
    if (style === undefined || style === null) return 0;
    if (!isPlainObject(style)) throw new TypeError('xlsx: a style must be an object');
    const known = this.byObject.get(style);
    if (known !== undefined) return known;
    const { bold, fontSize = 11, fill, numberFormat, borderTop } = style;
    if (
      typeof fontSize !== 'number' ||
      !Number.isFinite(fontSize) ||
      fontSize < 1 ||
      fontSize > 409
    ) {
      throw new RangeError(`xlsx: font size ${String(fontSize)} is not between 1 and 409`);
    }
    if (fill !== undefined && !(typeof fill === 'string' && /^[0-9A-Fa-f]{6}$/.test(fill))) {
      throw new RangeError(`xlsx: fill "${String(fill)}" is not six hex digits`);
    }
    if (
      numberFormat !== undefined &&
      !(
        typeof numberFormat === 'string' &&
        numberFormat.length > 0 &&
        numberFormat.length <= 255 &&
        numberFormat.replace(INVALID_XML, '') === numberFormat &&
        !/[\t\n\r]/.test(numberFormat) // an XML reader turns these into spaces in an attribute
      )
    ) {
      throw new RangeError(
        'xlsx: a number format must be 1 to 255 characters, without control characters',
      );
    }
    if (borderTop !== undefined && borderTop !== 'thin' && borderTop !== 'medium') {
      throw new RangeError(`xlsx: border "${String(borderTop)}" is not thin or medium`);
    }
    const font = this.id(this.fonts, `${bold ? 1 : 0}|${fontSize}`, 0);
    if (this.fonts.size > MAX_FONTS) throw new RangeError(`xlsx: more than ${MAX_FONTS} fonts`);
    const fillId = fill ? this.id(this.fills, fill.toUpperCase(), 2) : 0;
    const border = borderTop ? this.id(this.borders, borderTop, 0) : 0;
    const numFmt = numberFormat ? this.id(this.numFmts, numberFormat, 164) : 0;
    const key = `${numFmt}|${font}|${fillId}|${border}`;
    let xf = this.xfs.get(key);
    if (xf === undefined) {
      if (this.xfList.length >= MAX_CELL_FORMATS) {
        throw new RangeError(`xlsx: more than ${MAX_CELL_FORMATS} distinct cell styles`);
      }
      xf = this.xfList.length;
      this.xfs.set(key, xf);
      this.xfList.push([numFmt, font, fillId, border]);
    }
    this.byObject.set(style, xf);
    return xf;
  }

  private id(map: Map<string, number>, key: string, first: number): number {
    let id = map.get(key);
    if (id === undefined) {
      id = first + map.size;
      map.set(key, id);
    }
    return id;
  }

  xml(): string {
    const numFmts = [...this.numFmts].map(
      ([code, id]) => `<numFmt numFmtId="${id}" formatCode="${escapeXml(code)}"/>`,
    );
    const fonts = [...this.fonts.keys()].map((key) => {
      const [bold, size] = key.split('|');
      return `<font>${bold === '1' ? '<b/>' : ''}<sz val="${size}"/><name val="Calibri"/><family val="2"/></font>`;
    });
    const fills = [
      '<fill><patternFill patternType="none"/></fill>',
      '<fill><patternFill patternType="gray125"/></fill>',
      ...[...this.fills.keys()].map(
        (rgb) =>
          `<fill><patternFill patternType="solid"><fgColor rgb="FF${rgb}"/><bgColor indexed="64"/></patternFill></fill>`,
      ),
    ];
    const borders = [...this.borders.keys()].map(
      (top) =>
        `<border><left/><right/>${top ? `<top style="${top}"/>` : '<top/>'}<bottom/><diagonal/></border>`,
    );
    const xfs = this.xfList.map(([numFmt, font, fill, border]) => {
      const apply = [
        numFmt ? ' applyNumberFormat="1"' : '',
        font ? ' applyFont="1"' : '',
        fill ? ' applyFill="1"' : '',
        border ? ' applyBorder="1"' : '',
      ].join('');
      return `<xf numFmtId="${numFmt}" fontId="${font}" fillId="${fill}" borderId="${border}" xfId="0"${apply}/>`;
    });
    return (
      `${XML_HEAD}<styleSheet xmlns="${NS_MAIN}">` +
      (numFmts.length ? `<numFmts count="${numFmts.length}">${numFmts.join('')}</numFmts>` : '') +
      `<fonts count="${fonts.length}">${fonts.join('')}</fonts>` +
      `<fills count="${fills.length}">${fills.join('')}</fills>` +
      `<borders count="${borders.length}">${borders.join('')}</borders>` +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      `<cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs>` +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
      '</styleSheet>'
    );
  }
}

/** Each distinct text is stored once and cells point at it. A Map, so no text can match a built-in name. */
class SharedStrings {
  private readonly ids = new Map<string, number>();
  private count = 0;

  index(text: string): number {
    this.count += 1;
    let id = this.ids.get(text);
    if (id === undefined) {
      id = this.ids.size;
      this.ids.set(text, id);
    }
    return id;
  }

  get empty(): boolean {
    return this.ids.size === 0;
  }

  xml(): string {
    const items = [...this.ids.keys()].map(
      (text) => `<si><t xml:space="preserve">${escapeCellText(text)}</t></si>`,
    );
    return `${XML_HEAD}<sst xmlns="${NS_MAIN}" count="${this.count}" uniqueCount="${this.ids.size}">${items.join('')}</sst>`;
  }
}

function sheetXml(sheet: Sheet, first: boolean, styles: Styles, strings: SharedStrings): string {
  const { rows, frozenRows = 0 } = sheet;
  const columnWidths = sheet.columnWidths ?? [];
  if (!Array.isArray(rows)) throw new TypeError(`xlsx: sheet "${sheet.name}" has no rows list`);
  if (!Array.isArray(columnWidths)) {
    throw new TypeError(`xlsx: sheet "${sheet.name}" column widths must be a list`);
  }
  if (rows.length > MAX_ROWS)
    throw new RangeError(`xlsx: sheet "${sheet.name}" has more than ${MAX_ROWS} rows`);
  if (columnWidths.length > MAX_COLUMNS) {
    throw new RangeError(`xlsx: sheet "${sheet.name}" has more than ${MAX_COLUMNS} column widths`);
  }
  if (!Number.isInteger(frozenRows) || frozenRows < 0 || frozenRows >= MAX_ROWS) {
    throw new RangeError(`xlsx: frozen rows ${String(frozenRows)} is not a whole number of rows`);
  }

  const body: string[] = [];
  let lastRow = 0;
  let lastColumn = 0;
  rows.forEach((row, r) => {
    if (!Array.isArray(row)) throw new TypeError(`xlsx: row ${r + 1} is not a list of cells`);
    if (row.length > MAX_COLUMNS)
      throw new RangeError(`xlsx: row ${r + 1} has more than ${MAX_COLUMNS} cells`);
    const cells: string[] = [];
    for (let c = 0; c < row.length; c += 1) {
      const item = row[c];
      const ref = `${columnName(c)}${r + 1}`;
      let cell: Cell;
      if (typeof item === 'object' && item !== null) {
        // A bare Date, array or money object would otherwise become an empty cell, silently.
        if (!isPlainObject(item)) {
          throw new TypeError(`xlsx: cell ${ref} holds an object that is not { value, style }`);
        }
        cell = item;
      } else {
        cell = { value: item };
      }
      const { value } = cell;
      const s = styles.index(cell.style);
      const sAttr = s ? ` s="${s}"` : '';
      if (typeof value === 'number') {
        if (!Number.isFinite(value))
          throw new RangeError(`xlsx: cell ${ref} is ${value}, not a finite number`);
        if (Math.abs(value) > MAX_NUMBER)
          throw new RangeError(`xlsx: cell ${ref} is ${value}, larger than Excel can hold`);
        cells.push(`<c r="${ref}"${sAttr}><v>${value}</v></c>`);
      } else if (typeof value === 'string' && value !== '') {
        cells.push(`<c r="${ref}"${sAttr} t="s"><v>${strings.index(value)}</v></c>`);
      } else if (value === undefined || value === null || value === '') {
        if (!s) continue; // nothing to write
        cells.push(`<c r="${ref}"${sAttr}/>`); // empty but styled, so a border or fill still shows
      } else {
        throw new TypeError(
          `xlsx: cell ${ref} holds a ${typeof value}; only text and numbers are allowed`,
        );
      }
      lastColumn = Math.max(lastColumn, c + 1);
    }
    if (cells.length) {
      body.push(`<row r="${r + 1}">${cells.join('')}</row>`);
      lastRow = r + 1;
    }
  });

  const cols: string[] = [];
  columnWidths.forEach((width, c) => {
    if (width === undefined || width === null) return;
    if (typeof width !== 'number' || !Number.isFinite(width) || width < 0 || width > 255) {
      throw new RangeError(
        `xlsx: column ${columnName(c)} width ${String(width)} is not between 0 and 255`,
      );
    }
    cols.push(`<col min="${c + 1}" max="${c + 1}" width="${width}" customWidth="1"/>`);
  });

  const pane = frozenRows
    ? `<pane ySplit="${frozenRows}" topLeftCell="A${frozenRows + 1}" activePane="bottomLeft" state="frozen"/>` +
      '<selection pane="bottomLeft"/>'
    : '';
  const dimension = lastRow ? `A1:${columnName(lastColumn - 1)}${lastRow}` : 'A1';
  return (
    `${XML_HEAD}<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_REL}">` +
    `<dimension ref="${dimension}"/>` +
    `<sheetViews><sheetView${first ? ' tabSelected="1"' : ''} workbookViewId="0">${pane}</sheetView></sheetViews>` +
    '<sheetFormatPr defaultRowHeight="15"/>' +
    (cols.length ? `<cols>${cols.join('')}</cols>` : '') +
    (body.length ? `<sheetData>${body.join('')}</sheetData>` : '<sheetData/>') +
    '</worksheet>'
  );
}

/**
 * Writes an xlsx file: text, numbers, a few cell styles, column widths and frozen rows. Throws on
 * anything Excel would refuse or repair, instead of writing a broken file.
 */
export function writeXlsx(workbook: Workbook): Buffer {
  // shortcut: the whole file is built in memory (fine to about 100,000 rows); add a row-streaming variant on zlib.createDeflateRaw when an export goes beyond that
  const { sheets, creator, created = new Date() } = workbook;
  if (!Array.isArray(sheets) || sheets.length === 0)
    throw new RangeError('xlsx: a workbook needs at least one sheet');
  if (!(created instanceof Date) || Number.isNaN(created.getTime())) {
    throw new RangeError('xlsx: created is not a valid date');
  }
  if (creator !== undefined && typeof creator !== 'string')
    throw new TypeError('xlsx: creator must be text');

  const names = new Set<string>();
  sheets.forEach((sheet) => checkSheetName(sheet?.name, names));
  const styles = new Styles();
  const strings = new SharedStrings();
  const sheetParts = sheets.map((sheet, i) => sheetXml(sheet, i === 0, styles, strings));
  const withStrings = !strings.empty;
  const n = sheets.length;

  const contentTypes =
    `${XML_HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    `<Override PartName="/xl/workbook.xml" ContentType="${CT}.sheet.main+xml"/>` +
    sheets
      .map(
        (_, i) =>
          `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="${CT}.worksheet+xml"/>`,
      )
      .join('') +
    `<Override PartName="/xl/styles.xml" ContentType="${CT}.styles+xml"/>` +
    (withStrings
      ? `<Override PartName="/xl/sharedStrings.xml" ContentType="${CT}.sharedStrings+xml"/>`
      : '') +
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
    '</Types>';
  const rootRels =
    `${XML_HEAD}<Relationships xmlns="${NS_PKG_REL}">` +
    `<Relationship Id="rId1" Type="${REL_OFFICE}" Target="xl/workbook.xml"/>` +
    `<Relationship Id="rId2" Type="${REL_CORE}" Target="docProps/core.xml"/>` +
    '</Relationships>';
  const author = creator ? escapeXml(creator) : '';
  const when = w3cdtf(created);
  const core =
    `${XML_HEAD}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"` +
    ' xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/"' +
    ' xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    (author
      ? `<dc:creator>${author}</dc:creator><cp:lastModifiedBy>${author}</cp:lastModifiedBy>`
      : '') +
    `<dcterms:created xsi:type="dcterms:W3CDTF">${when}</dcterms:created>` +
    `<dcterms:modified xsi:type="dcterms:W3CDTF">${when}</dcterms:modified>` +
    '</cp:coreProperties>';
  const workbookXml =
    `${XML_HEAD}<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_REL}">` +
    '<bookViews><workbookView/></bookViews><sheets>' +
    sheets
      .map(
        (sheet, i) =>
          `<sheet name="${escapeXml(sheet.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`,
      )
      .join('') +
    '</sheets></workbook>';
  const workbookRels =
    `${XML_HEAD}<Relationships xmlns="${NS_PKG_REL}">` +
    sheets
      .map(
        (_, i) =>
          `<Relationship Id="rId${i + 1}" Type="${REL_WORKSHEET}" Target="worksheets/sheet${i + 1}.xml"/>`,
      )
      .join('') +
    `<Relationship Id="rId${n + 1}" Type="${NS_REL}/styles" Target="styles.xml"/>` +
    (withStrings
      ? `<Relationship Id="rId${n + 2}" Type="${NS_REL}/sharedStrings" Target="sharedStrings.xml"/>`
      : '') +
    '</Relationships>';

  const part = (name: string, xml: string) => ({ name, data: Buffer.from(xml, 'utf8') });
  return zipArchive(
    [
      part('[Content_Types].xml', contentTypes),
      part('_rels/.rels', rootRels),
      part('docProps/core.xml', core),
      part('xl/workbook.xml', workbookXml),
      part('xl/_rels/workbook.xml.rels', workbookRels),
      part('xl/styles.xml', styles.xml()),
      ...(withStrings ? [part('xl/sharedStrings.xml', strings.xml())] : []),
      ...sheetParts.map((xml, i) => part(`xl/worksheets/sheet${i + 1}.xml`, xml)),
    ],
    created,
  );
}
