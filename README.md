# dskripchenko/php-excel

> 🌐 **English** · [Deutsch](docs/de/README.md) · [Русский](docs/ru/README.md) · [中文](docs/zh/README.md)

[![Tests](https://img.shields.io/github/actions/workflow/status/dskripchenko/php-excel/tests.yml?branch=main&label=tests&logo=github)](https://github.com/dskripchenko/php-excel/actions/workflows/tests.yml)
[![Conformance](https://img.shields.io/github/actions/workflow/status/dskripchenko/php-excel/conformance.yml?branch=main&label=ECMA-376%20%C2%B7%20LibreOffice&logo=github)](https://github.com/dskripchenko/php-excel/actions/workflows/conformance.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
[![PHP](https://img.shields.io/badge/PHP-8.2%2B-purple.svg)](https://www.php.net)

**Excel in PHP without the memory bill.** Write `.xlsx` files of any size as a stream, read them back row by row, fill templates, and keep styles, formulas, filters, validation, conditional formatting and print setup. Pure PHP, MIT, no dependencies beyond standard extensions.

## Features

- **Streaming writer.** Rows go straight into the zip; memory does not grow with the row count. The zip writer never seeks, so output can go to a file, a stream or the HTTP response, with optional zip64.
- **Rich formatting.** Fonts, colours, fills, borders, alignment, rotation, number formats, merged cells, column widths, freeze panes, outline levels, hyperlinks, defined names.
- **Rules.** Data validation (lists, numbers, dates, text length, formulas) and conditional formatting (cell rules, duplicates, top and bottom, colour scales, data bars, icon sets).
- **Print setup.** Orientation, paper size, fit to pages, margins, headers and footers, print area, repeated rows and columns.
- **PDF.** Print a workbook through php-pdf: paper, orientation, scale, title rows, headers and footers, number formats, conditional formats.
- **Pictures, charts, protection.** PNG, JPEG and GIF pictures; column, bar, line, area, pie, doughnut and scatter charts; sheet protection with a salted password hash.
- **Streaming reader.** Sheets, rows, shared and inline strings, rich text, dates, errors, formulas with cached values; limits against zip bombs and XML entities.
- **Templates.** Fill `{{placeholders}}`, set cells, append or repeat rows in the style of a model row in an existing workbook; the rest of the package is copied through.
- **CSV.** Streaming reader and writer, delimiter detection, BOM, legacy encodings, formula-injection guard.
- **Checked against the standard.** Output is validated against the ECMA-376 schema and opened by LibreOffice and openpyxl in CI.

## Requirements

PHP 8.2 or newer with `dom`, `libxml`, `mbstring`, `xmlreader`, `zip` and `zlib`. No Composer dependencies.

## Installation

```bash
composer require dskripchenko/php-excel
```

## Quick start

### Write a file

```php
use Dskripchenko\PhpExcel\Style\{NumberFormat, Style};
use Dskripchenko\PhpExcel\Value\Formula;
use Dskripchenko\PhpExcel\Xlsx\{SheetOptions, Writer};

$book = Writer::toFile('report.xlsx');

$sheet = $book->addSheet('Sales', SheetOptions::new()
    ->freeze(1)
    ->column('A', 24)
    ->column('B', 14, Style::new()->format(NumberFormat::THOUSANDS_DECIMAL)));

$sheet->addRow(['Region', 'Total'], Style::new()->bold()->background('DDEBF7'));
foreach ($rows as $row) {
    $sheet->addRow($row);          // written to the file at once, not kept
}
$sheet->addRow(['Sum', new Formula('SUM(B2:B3)')]);
$sheet->autoFilter('A1:B3');

$book->close();                    // the file appears here, atomically
```

Every `addRow` call writes to the file at once. Styles are shared and stored once; a style set on the row, the column or the cell applies in that order of priority.

### Stream a download

```php
foreach (Writer::downloadHeaders('report.xlsx') as $name => $value) {
    header("{$name}: {$value}");
}

$book = Writer::toOutput();        // Writer::toStream($resource) works too
$sheet = $book->addSheet('Export');
foreach ($query->cursor() as $record) {
    $sheet->addRow([$record->id, $record->name, $record->created_at]);
}
$book->close();
```

Nothing is buffered, so a million rows cost the same memory as ten.

### Validation, conditional formats, links, merges

```php
use Dskripchenko\PhpExcel\Rule\{Conditional, Operator, Validation};
use Dskripchenko\PhpExcel\Value\Hyperlink;

$sheet->validate('B2:B100', Validation::list(['new', 'paid', 'shipped'])
    ->error('Status', 'Pick a status from the list.'));

$sheet->conditionalFormat('C2:C100', Conditional::colorScale('F8696B', 'FFEB84', '63BE7B'));
$sheet->conditionalFormat('C2:C100', Conditional::cell(
    Operator::LessThan, 10, null,
    Style::new()->color('9C0006')->background('FFC7CE'),
));

$sheet->addRow([1, 'new', 42, new Hyperlink('https://example.com/orders/1', 'open')]);
$sheet->mergeCells('A5:D5');
```

### Print setup

```php
use Dskripchenko\PhpExcel\Page\{PageSetup, PaperSize};

$book->addSheet('Report', SheetOptions::new()->page(
    PageSetup::new()
        ->landscape()
        ->paper(PaperSize::A4)
        ->fitTo(1, 0)              // one page wide, as many tall as needed
        ->repeat('1:1')            // header row on every page
        ->footer('&P / &N')
        ->printArea('A1:F200'),
));
```

The settings are saved in the file; Excel and LibreOffice use them when printing.

### Pictures and charts

```php
use Dskripchenko\PhpExcel\Drawing\{Chart, Image};

$sheet = $book->addSheet('Sales');
$sheet->addRow(['Region', 'Q1', 'Q2']);
$sheet->addRow(['North', 10, 14]);
$sheet->addRow(['South', 20, 18]);

$sheet->addImage(Image::fromFile('logo.png'), 'F1', width: 120);   // the height keeps the proportions
$sheet->addChart(
    Chart::column()
        ->title('By region')
        ->axisTitles('Region', 'Units')
        ->series('B2:B3', 'Q1', categories: 'A2:A3')
        ->series('C2:C3', 'Q2', categories: 'A2:A3'),
    'F8',
    width: 480,
    height: 288,
);
```

Pictures are PNG, JPEG or GIF; one picture used twice is stored once. Charts are column, bar, line, area, pie, doughnut and scatter, with a title, axis titles, a legend, stacked and smoothed variants, and a colour for each series. A chart reads its numbers from cell ranges, which may name another sheet (`'Other'!B2:B9`). Pass `cache:` and `categoryCache:` to a series if the file will be shown by a viewer that does not recalculate. Both go to the sheet that is being written, so call them before the next `addSheet`.

### Protect a sheet

```php
use Dskripchenko\PhpExcel\Xlsx\SheetProtection;

$book->addSheet('Form', SheetOptions::new()->protect(
    SheetProtection::new()
        ->password('secret')
        ->allow('sort', 'autoFilter', 'formatColumns'),
));
$sheet->addRow(['Locked', new Cell('Editable', Style::new()->locked(false))]);
```

The password is stored as a salted SHA-512 hash, as Excel does; without `password()` the sheet is locked and anyone can unprotect it. Protection stops accidental edits, it is not encryption: the data stays readable in the file.
### Print to PDF

`Pdf\Printer` prints a workbook with [php-pdf](https://github.com/dskripchenko/php-pdf). Every visible sheet becomes a section with its own paper, orientation, margins, scale, repeated title rows, header and footer. Cells show their values the way Excel formats them (number formats with sections, conditions, colours, dates, fractions, scientific and elapsed time), with fonts, fills, borders, alignment, merged cells and print gridlines.

```php
use Dskripchenko\PhpExcel\Pdf\Printer;

Printer::open('report.xlsx')->toFile('report.pdf');

Printer::open('report.xlsx')
    ->sheets('Sales', 2)              // by name or position; hidden sheets only when named
    ->defaultPaper('Letter')          // for sheets that do not set a paper size
    ->title('Sales report')
    ->toStream($response);
```

Install `dskripchenko/php-pdf`, and `dskripchenko/php-pdf-fonts-liberation` for Cyrillic, Greek and extended Latin text; without it the PDF engine needs fonts you register yourself (`->engine($engine)`).

Limits: the workbook is loaded into memory (up to 5 million cells), so printing is not streaming. Columns never split across pages; a sheet wider than the page is scaled down. Conditional formats are drawn for cell rules, top and bottom, average, duplicates, text, blanks, errors and colour scales; expression rules, data bars and icon sets are not. Images, charts, rotated text, manual page breaks, clickable links and repeated title columns are not drawn yet. Month and day names are English, and dates use the 1900 system unless the file says 1904.

### Read a file

```php
use Dskripchenko\PhpExcel\Xlsx\{ReadOptions, Reader};

$reader = Reader::open('report.xlsx', new ReadOptions(formulas: true));

foreach ($reader->sheets() as $info) {
    echo $info->index, ' ', $info->name, "\n";
}

foreach ($reader->rows('Sales') as $number => $cells) {
    // $cells[0] is column A; a gap in the row is null
    // dates arrive as DateTimeImmutable, formulas as Formula with the cached value
}
```

The reader streams the sheet XML and never loads a whole sheet.

### Fill a template

```php
use Dskripchenko\PhpExcel\Xlsx\Template;

Template::open('invoice-template.xlsx')
    ->replace(['customer' => 'ACME', 'total' => 1234.5])   // {{customer}}, {{total}}
    ->set('Items', 'B2', 'Paid')                           // keeps the cell style
    ->appendRows('Items', $lines, styleFromRow: 5)         // copies the style of a model row
    ->save('invoice.xlsx');
```

`Template` edits one sheet at a time in memory (up to 64 MB of XML per sheet). `calcChain` is dropped and the workbook is set to recalculate on open.

#### Repeat a row

```php
Template::open('invoice-template.xlsx')
    ->repeat('Items', 5, $lines)    // row 5 is the model: {{name}}, {{qty}}, {{price}}, {{customer.city}}, {{_index}}
    ->save('invoice.xlsx');
```

Row 5 becomes one row for each item, and the rows below move down; with no items the model row is removed. Everything that points at the sheet follows: formulas in every sheet, merged cells, conditional formats, validation, links, filters, defined names, chart ranges and the position of pictures. A relative reference in the model row moves with each copy, as when the row is copied and pasted (`=B5*C5` becomes `=B6*C6`); in a total below, `SUM(D5:D5)` grows to cover all the copies. The repetition runs before `replace`, `set` and `appendRows`, so their cell references are to the finished layout. A sheet with a table or with comments cannot be repeated, and neither can a merged range that includes the model row and another row. Numbers cached inside a chart are refreshed when the file is opened.

### CSV

```php
use Dskripchenko\PhpExcel\Csv;

$csv = Csv\Writer::toFile('export.csv', new Csv\CsvOptions(delimiter: ';', bom: true));
$csv->addRow(['name', '=HYPERLINK("http://evil")'])->close();   // second cell is stored as text

foreach (Csv\Reader::rows('export.csv') as $row) {             // delimiter and encoding are guessed
    // ...
}
```

## php-excel and other libraries

php-excel is for the jobs where a file is produced or consumed by a server: exports, reports, imports, templates. If you need to load a whole workbook into an object model and edit it cell by cell, with images and charts, [PhpSpreadsheet](https://github.com/PHPOffice/PhpSpreadsheet) is built for that, at the price of memory. The two are not exclusive.

## Status and plans

The package is under development and not released yet. The Laravel adapter is a separate package, [`laravel-php-excel`](https://github.com/dskripchenko/laravel-php-excel). The [`sheet`](https://github.com/dskripchenko/sheet) widget edits the same workbooks in the browser.

## Development

```bash
composer install
composer test     # PHPUnit
composer stan     # PHPStan, level 8
bash scripts/fetch-ooxml-schemas.sh && php scripts/conformance/generate.php && bash scripts/conformance/xsd-check.sh
```

## License

[MIT](LICENSE)
