# Changelog

All notable changes to this project are recorded here. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/) and the project follows
[Semantic Versioning](https://semver.org/). Before 1.0.0 the call shape may still change in a minor version.

## [0.1.1] - 2026-12-07

No code change. First release published from GitHub Actions with npm provenance.

## [0.1.0] - 2026-12-07

First public release.

### Added

- `writeXlsx(workbook)`: builds an .xlsx file as a `Buffer`, with no runtime dependencies (OOXML text parts zipped with `node:zlib`).
- Cell values: text, numbers and empty cells. Styles: bold, font size, solid fill, number format, top border.
- Column widths, frozen header rows, several sheets, author and created time.
- Exports `MAX_ROWS`, `MAX_COLUMNS`, `MAX_CELL_TEXT`, `MAX_NUMBER` and the types `Workbook`, `Sheet`, `Row`, `Cell`, `CellValue`, `CellStyle`.
- Safe text: characters XML cannot hold are removed, long text is cut at Excel's limit, no formulas are ever written.
- Strict input checks that throw `RangeError` or `TypeError` instead of writing a file Excel would repair or refuse.
- Same input and `created` date give the same bytes on the same Node version.

[0.1.1]: https://github.com/Bhuktan/xlsx-pen/releases/tag/v0.1.1
[0.1.0]: https://github.com/Bhuktan/xlsx-pen/releases/tag/v0.1.0
