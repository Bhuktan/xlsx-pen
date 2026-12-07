import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import { MAX_CELL_TEXT, MAX_NUMBER, writeXlsx } from '../index.js';
import type { CellStyle, Row, Sheet, Workbook } from '../index.js';
import { unzip } from './unzip.js';

const created = new Date('2026-12-06T10:20:30.456Z');
const book = (
  rows: Row[],
  sheet: Partial<Sheet> = {},
  extra: Partial<Workbook> = {},
): Workbook => ({
  created,
  sheets: [{ name: 'Sheet1', rows, ...sheet }],
  ...extra,
});

/** Reads the file back with exceljs: a reader by a different author. */
async function read(buffer: Buffer) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer as unknown as ArrayBuffer);
  return workbook;
}
async function first(rows: Row[], sheet: Partial<Sheet> = {}) {
  return (await read(writeXlsx(book(rows, sheet)))).worksheets[0]!;
}
const xml = (buffer: Buffer, part: string) => unzip(buffer).get(part)!.toString('utf8');

describe('writeXlsx: values', () => {
  it('writes text, numbers and empty cells in their places', async () => {
    const sheet = await first([['text', 42, -7.5, 0, 0.125, null, undefined, '', 'last']]);
    const row = sheet.getRow(1);
    expect([1, 2, 3, 4, 5].map((c) => row.getCell(c).value)).toEqual(['text', 42, -7.5, 0, 0.125]);
    expect([6, 7, 8].map((c) => row.getCell(c).value)).toEqual([null, null, null]);
    expect(row.getCell(9).value).toBe('last');
  });

  it('keeps row positions when rows are empty, and writes nothing for them', async () => {
    const buffer = writeXlsx(book([['a'], [], [null, undefined], ['d']]));
    const sheet = (await read(buffer)).worksheets[0]!;
    expect(sheet.getRow(4).getCell(1).value).toBe('d');
    const data = xml(buffer, 'xl/worksheets/sheet1.xml');
    expect(data).not.toContain('<row r="2"');
    expect(data).not.toContain('<row r="3"');
    expect(data).toContain('<dimension ref="A1:A4"/>');
  });

  it('writes a sheet with no rows, and no shared strings part when there is no text', async () => {
    const buffer = writeXlsx(book([]));
    expect([...unzip(buffer).keys()]).not.toContain('xl/sharedStrings.xml');
    expect(xml(buffer, '[Content_Types].xml')).not.toContain('sharedStrings');
    const workbook = await read(buffer);
    expect(workbook.worksheets[0]!.rowCount).toBe(0);
  });

  it('accepts a cell object with a value and no style', async () => {
    const sheet = await first([[{ value: 'boxed' }, { value: 3 }, {}]]);
    expect(sheet.getRow(1).getCell(1).value).toBe('boxed');
    expect(sheet.getRow(1).getCell(2).value).toBe(3);
  });

  it('stores repeated text once', () => {
    const buffer = writeXlsx(
      book([
        ['same', 'same'],
        ['same', 'other'],
      ]),
    );
    const sst = xml(buffer, 'xl/sharedStrings.xml');
    expect(sst).toContain('count="4" uniqueCount="2"');
    expect(sst.match(/<si>/g)).toHaveLength(2);
  });

  it('round-trips text that matches a built-in JavaScript name', async () => {
    const names = ['constructor', 'toString', '__proto__', 'hasOwnProperty', 'valueOf'];
    const sheet = await first([names, names]);
    for (const r of [1, 2]) {
      expect(names.map((_, c) => sheet.getRow(r).getCell(c + 1).value)).toEqual(names);
    }
  });

  it('refuses NaN, Infinity and values that are not text or numbers', () => {
    expect(() => writeXlsx(book([[NaN]]))).toThrow(/A1 is NaN/);
    expect(() => writeXlsx(book([[1, -Infinity]]))).toThrow(/B1 is -Infinity/);
    expect(() => writeXlsx(book([[true as unknown as string]]))).toThrow(/boolean/);
    expect(() => writeXlsx(book([[{ value: new Date() as unknown as string }]]))).toThrow(/object/);
    expect(() => writeXlsx(book(['not a row' as unknown as Row]))).toThrow(/not a list/);
  });

  it('refuses an object that is not { value, style } as a cell, instead of an empty cell', () => {
    class Money {
      constructor(readonly paise: number) {}
    }
    for (const item of [new Date(), [1], new Money(100)]) {
      expect(() => writeXlsx(book([['ok', item as unknown as string]]))).toThrow(
        /B1 holds an object that is not/,
      );
    }
    const bare = Object.assign(Object.create(null) as object, { value: 'no prototype' });
    expect(() => writeXlsx(book([[bare as unknown as string]]))).not.toThrow();
  });

  it('refuses numbers larger than Excel can hold', () => {
    expect(() => writeXlsx(book([[1e308]]))).toThrow(/larger than Excel/);
    expect(() => writeXlsx(book([[-1e308]]))).toThrow(/larger than Excel/);
    expect(() => writeXlsx(book([[MAX_NUMBER, -MAX_NUMBER]]))).not.toThrow();
  });

  it('has no formula cells: text that looks like a formula stays text', async () => {
    const buffer = writeXlsx(book([['=1+1', '=HYPERLINK("http://x","y")']]));
    expect(xml(buffer, 'xl/worksheets/sheet1.xml')).not.toContain('<f>');
    const sheet = (await read(buffer)).worksheets[0]!;
    expect(sheet.getRow(1).getCell(1).value).toBe('=1+1');
  });
});

describe('writeXlsx: escaping', () => {
  it('round-trips markup characters, quotes and a CDATA end', async () => {
    const text = `a < b > c & "d" 'e' ]]> <x/> &amp;`;
    const sheet = await first([[text]]);
    expect(sheet.getRow(1).getCell(1).value).toBe(text);
  });

  it('removes control characters XML cannot hold, keeps tab, line feed and carriage return', async () => {
    const sheet = await first([
      ['a\u0000b\u0001c\u0007d\u000be\u000cf\u001fg\u{FFFE}h\u{FFFF}', 'tab\there\nline\r\nend'],
    ]);
    expect(sheet.getRow(1).getCell(1).value).toBe('abcdefgh');
    expect(sheet.getRow(1).getCell(2).value).toBe('tab\there\nline\r\nend');
  });

  it('removes a lone surrogate and keeps a real pair', async () => {
    const sheet = await first([['x\uD800y\uDC00z 😀']]);
    expect(sheet.getRow(1).getCell(1).value).toBe('xyz 😀');
  });

  it('keeps a literal _x000D_ as typed', async () => {
    const buffer = writeXlsx(book([['Literal _x000D_ and _x0041_ and _x12_']]));
    expect(xml(buffer, 'xl/sharedStrings.xml')).toContain('_x005F_x000D_');
    const sheet = (await read(buffer)).worksheets[0]!;
    expect(sheet.getRow(1).getCell(1).value).toBe('Literal _x000D_ and _x0041_ and _x12_');
  });

  it('protects escapes that share an underscore, and an already protected one', async () => {
    const texts = ['_x0041_x0042_', '_x005F_x0041_', 'a_x0041_x0042_x0043_b'];
    const buffer = writeXlsx(book([texts]));
    expect(xml(buffer, 'xl/sharedStrings.xml')).toContain('>_x005F_x0041_x005F_x0042_<');
    const sheet = (await read(buffer)).worksheets[0]!;
    expect(texts.map((_, c) => sheet.getRow(1).getCell(c + 1).value)).toEqual(texts);
  });

  it('cuts before protecting, so an escape at the end of long text stays whole', async () => {
    const text = `${'a'.repeat(32_760)}_x000D_`;
    const sheet = await first([[text]]);
    expect(sheet.getRow(1).getCell(1).value).toBe(text);
  });

  it('round-trips a carriage return with a line feed and a lone carriage return', async () => {
    const buffer = writeXlsx(book([['one\r\ntwo', 'three\rfour']]));
    expect(xml(buffer, 'xl/sharedStrings.xml')).toContain('one&#13;\ntwo');
    const sheet = (await read(buffer)).worksheets[0]!;
    expect(sheet.getRow(1).getCell(1).value).toBe('one\r\ntwo');
    expect(sheet.getRow(1).getCell(2).value).toBe('three\rfour');
  });

  it('round-trips rupee sign, Devanagari and emoji', async () => {
    const text = '₹1,18,000.00 हिंदी टिप्पणी 🙏😀👍';
    const sheet = await first([[text]]);
    expect(sheet.getRow(1).getCell(1).value).toBe(text);
  });

  it('cuts text above 32,767 characters and never splits an emoji', async () => {
    const sheet = await first([['a'.repeat(40_000), `${'b'.repeat(MAX_CELL_TEXT - 1)}😀`]]);
    expect((sheet.getRow(1).getCell(1).value as string).length).toBe(MAX_CELL_TEXT);
    expect(sheet.getRow(1).getCell(2).value).toBe('b'.repeat(MAX_CELL_TEXT - 1));
  });

  it('escapes the creator and a sheet name with &', async () => {
    const buffer = writeXlsx(book([['x']], { name: 'R&D <1>' }, { creator: 'Mehta & "Sons"' }));
    expect(xml(buffer, 'xl/workbook.xml')).toContain('name="R&amp;D &lt;1&gt;"');
    const workbook = await read(buffer);
    expect(workbook.worksheets[0]!.name).toBe('R&D <1>');
    expect(workbook.creator).toBe('Mehta & "Sons"');
  });
});

describe('writeXlsx: styles', () => {
  it('applies each style alone', async () => {
    const sheet = await first([
      [
        { value: 'bold', style: { bold: true } },
        { value: 'big', style: { fontSize: 14 } },
        { value: 'grey', style: { fill: 'e5e7eb' } },
        { value: 1234.5, style: { numberFormat: '#,##0.00' } },
        { value: 'thin', style: { borderTop: 'thin' } },
        { value: 'medium', style: { borderTop: 'medium' } },
        'plain',
      ],
    ]);
    const cell = (c: number) => sheet.getRow(1).getCell(c);
    expect(cell(1).font).toMatchObject({ bold: true, size: 11, name: 'Calibri' });
    expect(cell(2).font).toMatchObject({ size: 14, name: 'Calibri' });
    expect(cell(2).font.bold).toBeFalsy();
    expect(cell(3).fill).toMatchObject({
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFE5E7EB' },
    });
    expect(cell(4).numFmt).toBe('#,##0.00');
    expect(cell(5).border.top).toMatchObject({ style: 'thin' });
    expect(cell(6).border.top).toMatchObject({ style: 'medium' });
    // A plain cell has no style index, so it uses font 0: Calibri 11, not bold.
    expect(cell(7).font?.bold).toBeFalsy();
    expect(cell(7).border?.top).toBeUndefined();
  });

  it('makes the default font Calibri 11 with no theme references', () => {
    const styles = xml(writeXlsx(book([['x']])), 'xl/styles.xml');
    expect(styles).toContain(
      '<fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts>',
    );
    expect(styles).not.toContain('theme');
  });

  it('combines styles on one cell and on an empty cell', async () => {
    const style = {
      bold: true,
      fontSize: 12,
      fill: 'FFF000',
      numberFormat: '0.0%',
      borderTop: 'medium',
    } as const;
    const buffer = writeXlsx(book([[{ value: 0.25, style }, { value: '', style }, { style }]]));
    expect(xml(buffer, 'xl/worksheets/sheet1.xml')).toMatch(
      /<c r="B1" s="\d+"\/><c r="C1" s="\d+"\/>/,
    );
    const sheet = (await read(buffer)).worksheets[0]!;
    for (const c of [1, 2, 3]) {
      const cell = sheet.getRow(1).getCell(c);
      expect(cell.font).toMatchObject({ bold: true, size: 12 });
      expect(cell.fill).toMatchObject({ fgColor: { argb: 'FFFFF000' } });
      expect(cell.border.top).toMatchObject({ style: 'medium' });
      expect(cell.numFmt).toBe('0.0%');
    }
    expect(sheet.getRow(1).getCell(1).value).toBe(0.25);
  });

  it('writes one format per distinct style, shared by equal style objects', () => {
    const buffer = writeXlsx(
      book([
        [
          { value: 1, style: { bold: true } },
          { value: 2, style: { bold: true } },
        ],
        [
          { value: 3, style: { numberFormat: '0.00' } },
          { value: 4, style: { numberFormat: '0.00' } },
        ],
      ]),
    );
    const styles = xml(buffer, 'xl/styles.xml');
    expect(styles).toContain('<cellXfs count="3">');
    expect(styles).toContain(
      '<numFmts count="1"><numFmt numFmtId="164" formatCode="0.00"/></numFmts>',
    );
    expect(styles).toContain(
      '<fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>',
    );
    // The order Excel requires.
    const order = [
      '<numFmts',
      '<fonts',
      '<fills',
      '<borders',
      '<cellStyleXfs',
      '<cellXfs',
      '<cellStyles',
    ];
    const at = order.map((tag) => styles.indexOf(tag));
    expect(at.every((n, i) => n >= 0 && (i === 0 || n > at[i - 1]!))).toBe(true);
  });

  it('refuses a bad style', () => {
    const bad = (style: object) => () => writeXlsx(book([[{ value: 1, style }]]));
    expect(bad({ fontSize: 0 })).toThrow(/font size/);
    expect(bad({ fontSize: NaN })).toThrow(/font size/);
    expect(bad({ fill: 'red' })).toThrow(/six hex/);
    expect(bad({ fill: '"/><x' })).toThrow(/six hex/);
    expect(bad({ numberFormat: '' })).toThrow(/number format/);
    expect(bad({ numberFormat: '0'.repeat(256) })).toThrow(/number format/);
    expect(bad({ borderTop: 'thick' })).toThrow(/border/);
    expect(bad({ numberFormat: '0.00\t' })).toThrow(/control characters/);
    expect(bad({ numberFormat: '0\n0' })).toThrow(/control characters/);
    expect(bad({ numberFormat: '0\u0001' })).toThrow(/control characters/);
    for (const style of ['bold', [1], new Date()]) {
      expect(() => writeXlsx(book([[{ value: 1, style: style as unknown as CellStyle }]]))).toThrow(
        /a style must be an object/,
      );
    }
  });

  it('refuses more distinct styles than Excel allows', () => {
    const fonts: Row = Array.from({ length: 1_025 }, (_, i) => ({
      value: 1,
      style: { fontSize: 1 + i * 0.25 },
    }));
    expect(() => writeXlsx(book([fonts]))).toThrow(/more than 1024 fonts/);
    const formats: Row[] = Array.from({ length: 64_000 }, (_, i) => [
      { value: 1, style: { numberFormat: `0.00"${i}"` } },
    ]);
    expect(() => writeXlsx(book(formats))).toThrow(/more than 64000 distinct cell styles/);
  }, 30_000);

  it('escapes a number format with quotes and markup', async () => {
    const format = '"Rs "#,##0.00;[Red]-"Rs "#,##0.00';
    const sheet = await first([[{ value: 5, style: { numberFormat: format } }]]);
    expect(sheet.getRow(1).getCell(1).numFmt).toBe(format);
  });
});

describe('writeXlsx: sheets and layout', () => {
  it('freezes rows and sets column widths', async () => {
    const buffer = writeXlsx(
      book([['a'], ['b'], ['c']], { frozenRows: 2, columnWidths: [14, undefined, 56.5] }),
    );
    expect(xml(buffer, 'xl/worksheets/sheet1.xml')).toContain(
      '<sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft"/></sheetView></sheetViews>',
    );
    const sheet = (await read(buffer)).worksheets[0]!;
    expect(sheet.views[0]).toMatchObject({ state: 'frozen', ySplit: 2, topLeftCell: 'A3' });
    expect(sheet.getColumn(1).width).toBe(14);
    expect(sheet.getColumn(3).width).toBe(56.5);
  });

  it('writes no pane without frozen rows, and refuses bad frozen rows and widths', () => {
    expect(xml(writeXlsx(book([['a']])), 'xl/worksheets/sheet1.xml')).not.toContain('<pane');
    expect(() => writeXlsx(book([['a']], { frozenRows: 1.5 }))).toThrow(/frozen rows/);
    expect(() => writeXlsx(book([['a']], { frozenRows: -1 }))).toThrow(/frozen rows/);
    expect(() => writeXlsx(book([['a']], { columnWidths: [300] }))).toThrow(/width/);
    expect(() => writeXlsx(book([['a']], { columnWidths: [NaN] }))).toThrow(/width/);
    expect(() => writeXlsx(book([['a']], { columnWidths: 'wide' as unknown as number[] }))).toThrow(
      /column widths must be a list/,
    );
  });

  it('treats null column widths like no widths', () => {
    const buffer = writeXlsx(book([['a']], { columnWidths: null as unknown as number[] }));
    expect(xml(buffer, 'xl/worksheets/sheet1.xml')).not.toContain('<cols>');
  });

  it('writes two sheets in order, only the first selected', async () => {
    const buffer = writeXlsx({
      created,
      sheets: [
        { name: 'First', rows: [['one']] },
        { name: 'Second', rows: [['two', 2]] },
      ],
    });
    const workbook = await read(buffer);
    expect(workbook.worksheets.map((s) => s.name)).toEqual(['First', 'Second']);
    expect(workbook.worksheets[1]!.getRow(1).getCell(2).value).toBe(2);
    expect(xml(buffer, 'xl/worksheets/sheet2.xml')).not.toContain('tabSelected');
  });

  it('refuses every bad sheet name', () => {
    const named =
      (...names: string[]) =>
      () =>
        writeXlsx({ sheets: names.map((name) => ({ name, rows: [] })) });
    expect(named('')).toThrow(/empty/);
    expect(named('x'.repeat(32))).toThrow(/31/);
    for (const ch of ['[', ']', ':', '*', '?', '/', '\\', '\u0001'])
      expect(named(`a${ch}b`)).toThrow(/contains/);
    expect(named("'quoted")).toThrow(/apostrophe/);
    expect(named("quoted'")).toThrow(/apostrophe/);
    expect(named('Data', 'data')).toThrow(/twice/);
    // Characters XML cannot hold would leave the name empty or equal to another one.
    expect(named('\u{FFFF}')).toThrow(/XML cannot hold/);
    expect(named('A', 'A\u{FFFE}')).toThrow(/XML cannot hold/);
    expect(named('x\uD800')).toThrow(/XML cannot hold/);
    expect(named('History')).toThrow(/reserved/);
    expect(named('HISTORY')).toThrow(/reserved/);
    expect(named('History 2026')).not.toThrow();
    expect(named('x'.repeat(31))).not.toThrow();
    expect(() => writeXlsx({ sheets: [] })).toThrow(/at least one sheet/);
  });

  it('refuses too many rows or columns', () => {
    const rows: Row[] = [];
    rows.length = 1_048_577;
    expect(() => writeXlsx(book(rows))).toThrow(/rows/);
    const wide: Row = [];
    wide.length = 16_385;
    expect(() => writeXlsx(book([wide]))).toThrow(/cells/);
  });

  it('writes the last column name right (XFD)', () => {
    const wide: Row = [];
    wide[16_383] = 'end';
    expect(xml(writeXlsx(book([wide])), 'xl/worksheets/sheet1.xml')).toContain(
      '<c r="XFD1" t="s">',
    );
  });
});

describe('writeXlsx: the file', () => {
  it('starts with PK, has the parts in order and the author and dates in the properties', async () => {
    const buffer = writeXlsx(book([['x']], {}, { creator: 'Bhuktan' }));
    expect(buffer.subarray(0, 2).toString()).toBe('PK');
    expect([...unzip(buffer).keys()]).toEqual([
      '[Content_Types].xml',
      '_rels/.rels',
      'docProps/core.xml',
      'xl/workbook.xml',
      'xl/_rels/workbook.xml.rels',
      'xl/styles.xml',
      'xl/sharedStrings.xml',
      'xl/worksheets/sheet1.xml',
    ]);
    expect(xml(buffer, 'docProps/core.xml')).toContain('>2026-12-06T10:20:30Z</dcterms:created>');
    const workbook = await read(buffer);
    expect(workbook.creator).toBe('Bhuktan');
    expect(workbook.lastModifiedBy).toBe('Bhuktan');
    expect(workbook.created.toISOString()).toBe('2026-12-06T10:20:30.000Z');
  });

  it('gives equal bytes for two runs with the same date', () => {
    const input = book(
      [['a', 1, { value: 'b', style: { bold: true } }]],
      { frozenRows: 1 },
      { creator: 'x' },
    );
    expect(writeXlsx(input).equals(writeXlsx(input))).toBe(true);
  });

  it('refuses an invalid created date or creator', () => {
    expect(() => writeXlsx(book([], {}, { created: new Date('nope') }))).toThrow(/valid date/);
    expect(() => writeXlsx(book([], {}, { creator: 5 as unknown as string }))).toThrow(/creator/);
  });

  it('builds and loads 20,000 rows by 8 columns', async () => {
    const money = { numberFormat: '#,##0.00' };
    const rows: Row[] = Array.from({ length: 20_000 }, (_, r) => [
      `2026-04-${String((r % 28) + 1).padStart(2, '0')}`,
      'credit sale',
      `INV-${r}`,
      r % 3 ? '' : 'remark',
      { value: r * 1.5, style: money },
      { value: 0, style: money },
      { value: r, style: money },
      r,
    ]);
    const buffer = writeXlsx(book(rows));
    const sheet = (await read(buffer)).worksheets[0]!;
    expect(sheet.rowCount).toBe(20_000);
    expect(sheet.getRow(20_000).getCell(3).value).toBe('INV-19999');
    expect(sheet.getRow(20_000).getCell(5).value).toBe(19_999 * 1.5);
  }, 30_000); // about 1.5 s alone; the pre-PR check may run it beside other suites
});
