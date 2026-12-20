# Changelog

All notable changes to this project are documented here. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/) and the project uses
[Semantic Versioning](https://semver.org/).

## [Unreleased]

First public development version; nothing is tagged yet.

### Added

- Streaming `.xlsx` writer (`Xlsx\Writer`) for files, streams and PHP output,
  with a zip writer that never seeks (data descriptors, optional zip64) and
  byte-identical output when you fix the timestamp.
- Styles (font, colour, fill, borders, alignment, rotation, number formats),
  merged cells, column widths, freeze panes, outline levels, auto filters,
  hyperlinks, defined names, document properties, sheet view options.
- Data validation (lists, numbers, dates, text length, custom formulas) and
  conditional formatting (cell rules, formulas, duplicates, top and bottom,
  above average, colour scales, data bars, icon sets).
- Print setup: orientation, paper size, fit to pages, margins, headers and
  footers, print area, repeated rows and columns, centring.
- Streaming reader (`Xlsx\Reader`): sheets, rows, shared and inline strings,
  rich text, dates, errors, formulas with cached values.
- Template filling (`Xlsx\Template`): `{{placeholders}}`, cell values, appended
  rows that keep a model row's style; the rest of the package is copied
  through.
- PDF printing (`Pdf\Printer`, through the optional `dskripchenko/php-pdf`): one
  section per visible sheet with paper, orientation, margins, scale, repeated
  title rows, header and footer, Excel number formats, fonts, fills, borders,
  merged cells and conditional formats (cell rules, top and bottom, average,
  duplicates, text, blanks, errors, colour scales).
- Pictures (PNG, JPEG, GIF) and charts (column, bar, line, area, pie, doughnut,
  scatter) placed on a sheet with `addImage` and `addChart`.
- `Template::repeat` turns a model row into a row for each item and moves the
  rows below, keeping formulas, merges, conditional formats, validation, links,
  filters, defined names, chart ranges and picture anchors true.
- Sheet protection (`Xlsx\SheetProtection`) with a salted SHA-512 password
  hash and a list of allowed actions.
- The writer accepts `Value\CellError` and writes error cells.
- CSV reader and writer with delimiter detection, BOM, legacy encodings and a
  formula-injection guard.
- ECMA-376 schema validation and a LibreOffice and openpyxl smoke test in CI.
