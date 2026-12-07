# xlsx-pen

A small xlsx (Excel) writer for Node. No dependencies: it builds the OOXML parts as text and zips
them with `node:zlib`. It writes exactly what simple business exports need and refuses anything that
would give a broken file.

- Zero runtime dependencies, ESM, TypeScript types included.
- Styled cells: bold, font size, fill, number format, top border. Column widths, frozen rows, several sheets.
- Safe by construction: text is always text (no formulas), invalid XML characters are removed.
- Deterministic: the same input and `created` date give the same bytes on the same Node version.
- Needs Node 22.2 or newer (`zlib.crc32`).
- TypeScript users need `@types/node` (the result is a `Buffer`).

## Install

```sh
npm install xlsx-pen
```

## Use

```ts
import { writeXlsx } from 'xlsx-pen';
import { writeFileSync } from 'node:fs';

const money = { numberFormat: '#,##0.00' };
const buffer: Buffer = writeXlsx({
  creator: 'Acme Ltd',
  sheets: [
    {
      name: 'Statement',
      columnWidths: [14, 24, 14],
      frozenRows: 1,
      rows: [
        [
          { value: 'Date', style: { bold: true, fill: 'E5E7EB' } },
          { value: 'Reference', style: { bold: true, fill: 'E5E7EB' } },
          { value: 'Amount', style: { bold: true, fill: 'E5E7EB' } },
        ],
        ['05 Apr 2026', 'INV-1', { value: 1180, style: money }],
        [
          { value: 'TOTAL', style: { bold: true, borderTop: 'medium' } },
          { style: { borderTop: 'medium' } }, // an empty cell that still shows the border
          { value: 1180, style: { ...money, bold: true, borderTop: 'medium' } },
        ],
      ],
    },
  ],
});

writeFileSync('statement.xlsx', buffer);
```

## API

`writeXlsx(workbook: Workbook): Buffer`

| Type        | Fields                                                                                                                                             |
| ----------- | -------------------------------------------------------------------------------------------------------------------------------------------------- |
| `Workbook`  | `sheets: Sheet[]` (at least one), `creator?: string` (author and "last modified by"), `created?: Date` (default now; also the zip time)            |
| `Sheet`     | `name: string`, `rows: Row[]`, `columnWidths?: (number \| null \| undefined)[]` (characters, 0 to 255, from column A), `frozenRows?: number`       |
| `Row`       | `Array<CellValue \| Cell>`; an empty row writes nothing but keeps its row number                                                                   |
| `CellValue` | `string \| number \| null \| undefined`; `''`, `null` and `undefined` are empty                                                                    |
| `Cell`      | `{ value?: CellValue; style?: CellStyle }`                                                                                                         |
| `CellStyle` | `bold?`, `fontSize?` (1 to 409, default 11), `fill?` (six hex digits RGB), `numberFormat?` (1 to 255 characters), `borderTop?: 'thin' \| 'medium'` |

Also exported: `MAX_ROWS` (1,048,576), `MAX_COLUMNS` (16,384), `MAX_CELL_TEXT` (32,767),
`MAX_NUMBER` (9.99999999999999e307, Excel's largest number).

## Behaviour you can rely on

- **No formulas.** There is no formula cell type; text that starts with `=` is stored as text. If the
  file is later saved as CSV by a user, guard formula-like text yourself (for example a leading `'`).
- **Text is escaped in one place:** characters XML 1.0 cannot hold are removed (control characters
  except tab, line feed and carriage return; lone surrogates; U+FFFE, U+FFFF), text is cut to 32,767
  characters without leaving half a character (a surrogate pair), a literal `_xHHHH_` (also two joined, `_x0041_x0042_`) is
  kept as typed, and a carriage return survives the XML reader.
- **Shared strings in a `Map`:** text such as `constructor` or `__proto__` is stored like any other.
- **Throws** (`RangeError` or `TypeError`) on: no sheets; a sheet name that is empty, longer than
  31 characters, contains `[ ] : * ? / \`, a control character or a character XML cannot hold,
  starts or ends with `'`, is `History` (reserved by Excel), or is used twice (any case); more than
  1,048,576 rows or 16,384 cells in a row; a number that is not finite or is above `MAX_NUMBER`; a
  value that is not text or a number, including an object that is not a plain `{ value, style }`
  (a `Date`, an array, a class instance); a style that is not a plain object or has a bad value
  (a number format with control characters); more than 1,024 fonts or 64,000 distinct cell styles;
  a bad width, frozen row count or date.
- **Deterministic on the same Node version:** the same input and `created` date give the same
  bytes. A newer zlib may compress differently.
- **Synchronous:** it is fast; run very large exports in a worker
  thread so they do not block a server.
- Every cell uses Calibri; no theme part is written.

## Limits

- The whole file is built in memory: fine to about 100,000 rows. A row-streaming variant on
  `zlib.createDeflateRaw` can be added when an export goes beyond that.
- No zip64: a file of 4 GiB or more, or 65,535 or more parts, throws.
- Only the styles above: no italic, colours of text, other borders, merged cells, dates as date
  cells, images or formulas.

## Security notes

- No runtime dependencies and no install scripts, so installing adds no other code to your project.
- Cell text, sheet names and the creator are escaped or validated before they reach the file, and
  there is no way to write a formula. Spreadsheet programs can still treat text beginning with `=`,
  `+`, `-` or `@` as a formula when a user re-saves the file as CSV; guard that where you export CSV.
- From version 0.1.1, releases are published from GitHub Actions with npm provenance.
- To report a vulnerability, see [SECURITY.md](SECURITY.md).

## Development

```sh
npm ci
npm test
```

`npm test` type-checks the tests and runs them with Vitest. Every file is read back with `exceljs`
(a reader by a different author, a dev dependency only). A test helper also reads the zip itself:
signatures, CRC, sizes and offsets, and each local header's name, flags, method and sizes against
its central record, and the two entry counts of the end record.

## Licence

[MIT](LICENSE)
