# dskripchenko/php-excel

> 🌐 [English](../../README.md) · **Deutsch** · [Русский](../ru/README.md) · [中文](../zh/README.md)

[![Tests](https://img.shields.io/github/actions/workflow/status/dskripchenko/php-excel/tests.yml?branch=main&label=tests&logo=github)](https://github.com/dskripchenko/php-excel/actions/workflows/tests.yml)
[![Conformance](https://img.shields.io/github/actions/workflow/status/dskripchenko/php-excel/conformance.yml?branch=main&label=ECMA-376%20%C2%B7%20LibreOffice&logo=github)](https://github.com/dskripchenko/php-excel/actions/workflows/conformance.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](../../LICENSE)
[![PHP](https://img.shields.io/badge/PHP-8.2%2B-purple.svg)](https://www.php.net)

**Excel in PHP ohne Speicherrechnung.** `.xlsx`-Dateien beliebiger Größe als Stream schreiben, zeilenweise lesen, Vorlagen füllen und dabei Formatierung, Formeln, Filter, Datenüberprüfung, bedingte Formatierung und Druckeinstellungen behalten. Reines PHP, MIT, keine Abhängigkeiten außer Standarderweiterungen.

## Funktionen

- **Streaming-Writer.** Zeilen gehen direkt ins Zip; der Speicherbedarf wächst nicht mit der Zeilenzahl. Der Zip-Writer springt nie zurück, die Ausgabe kann also in eine Datei, einen Stream oder die HTTP-Antwort gehen, bei Bedarf mit zip64.
- **Umfangreiche Formatierung.** Schriften, Farben, Füllungen, Rahmen, Ausrichtung, Drehung, Zahlenformate, verbundene Zellen, Spaltenbreiten, fixierte Bereiche, Gliederungsebenen, Hyperlinks, definierte Namen.
- **Regeln.** Datenüberprüfung (Listen, Zahlen, Datum, Textlänge, Formeln) und bedingte Formatierung (Zellregeln, Duplikate, Größte und Kleinste, Farbskalen, Datenbalken, Symbolsätze).
- **Drucken.** Ausrichtung, Papierformat, Anpassen auf Seiten, Ränder, Kopf- und Fußzeilen, Druckbereich, Wiederholungszeilen und -spalten.
- **PDF.** Eine Arbeitsmappe über php-pdf drucken: Papier, Ausrichtung, Skalierung, Titelzeilen, Kopf- und Fußzeilen, Zahlenformate, bedingte Formate.
- **Bilder, Diagramme, Schutz.** Bilder als PNG, JPEG und GIF; Säulen-, Balken-, Linien-, Flächen-, Kreis-, Ring- und Streudiagramme; Blattschutz mit gesalzenem Kennwort-Hash.
- **Streaming-Reader.** Blätter, Zeilen, gemeinsame und Inline-Strings, Rich Text, Datum, Fehler, Formeln mit zwischengespeicherten Werten; Schutz vor Zip-Bomben und XML-Entities.
- **Vorlagen.** `{{Platzhalter}}` ersetzen, Zellen setzen, Zeilen im Stil einer Musterzeile anhängen oder wiederholen; der Rest des Pakets wird unverändert übernommen.
- **CSV.** Streaming-Reader und -Writer, Trennzeichenerkennung, BOM, alte Kodierungen, Schutz vor Formel-Injection.
- **Gegen den Standard geprüft.** Die Ausgabe wird in der CI gegen das ECMA-376-Schema validiert und mit LibreOffice und openpyxl geöffnet.

## Voraussetzungen

PHP 8.2 oder neuer mit `dom`, `libxml`, `mbstring`, `xmlreader`, `zip` und `zlib`. Keine Composer-Abhängigkeiten.

## Installation

```bash
composer require dskripchenko/php-excel
```

## Schnellstart

### Datei schreiben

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

Jeder `addRow`-Aufruf schreibt sofort in die Datei. Formate werden geteilt und einmal gespeichert; Zeilen-, Spalten- und Zellformat gelten in dieser Rangfolge.

### Download streamen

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

Nichts wird gepuffert: eine Million Zeilen brauchen so viel Speicher wie zehn.

### Datenüberprüfung, bedingte Formate, Links, verbundene Zellen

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

### Druckeinstellungen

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

Die Einstellungen werden in der Datei gespeichert; Excel und LibreOffice verwenden sie beim Drucken.

### Bilder und Diagramme

```php
use Dskripchenko\PhpExcel\Drawing\{Chart, Image};

$sheet = $book->addSheet('Sales');
$sheet->addRow(['Region', 'Q1', 'Q2']);
$sheet->addRow(['North', 10, 14]);
$sheet->addRow(['South', 20, 18]);

$sheet->addImage(Image::fromFile('logo.png'), 'F1', width: 120);   // die Höhe behält das Seitenverhältnis
$sheet->addChart(
    Chart::column()
        ->title('Nach Region')
        ->axisTitles('Region', 'Stück')
        ->series('B2:B3', 'Q1', categories: 'A2:A3')
        ->series('C2:C3', 'Q2', categories: 'A2:A3'),
    'F8',
    width: 480,
    height: 288,
);
```

Bilder sind PNG, JPEG oder GIF; ein zweimal verwendetes Bild wird nur einmal gespeichert. Diagramme: Säulen, Balken, Linien, Flächen, Kreis, Ring und Streuung, mit Titel, Achsentiteln, Legende, gestapelten und geglätteten Varianten und einer Farbe je Reihe. Ein Diagramm liest seine Zahlen aus Zellbereichen, auch von einem anderen Blatt (`'Other'!B2:B9`). Wird die Datei in einem Viewer ohne Neuberechnung gezeigt, geben Sie der Reihe `cache:` und `categoryCache:` mit. Beide Methoden wirken auf das Blatt, das gerade geschrieben wird; rufen Sie sie vor dem nächsten `addSheet` auf.

### Blattschutz

```php
use Dskripchenko\PhpExcel\Xlsx\SheetProtection;

$book->addSheet('Form', SheetOptions::new()->protect(
    SheetProtection::new()
        ->password('secret')
        ->allow('sort', 'autoFilter', 'formatColumns'),
));
$sheet->addRow(['Locked', new Cell('Editable', Style::new()->locked(false))]);
```

Das Kennwort wird wie in Excel als gesalzener SHA-512-Hash gespeichert; ohne `password()` ist das Blatt gesperrt, aber jeder kann den Schutz aufheben. Der Schutz verhindert versehentliche Änderungen und ist keine Verschlüsselung: Die Daten bleiben in der Datei lesbar.
### Als PDF drucken

`Pdf\Printer` druckt eine Arbeitsmappe mit [php-pdf](https://github.com/dskripchenko/php-pdf). Jedes sichtbare Blatt wird zu einem Abschnitt mit eigenem Papier, eigener Ausrichtung, eigenen Rändern, Skalierung, wiederholten Titelzeilen sowie Kopf- und Fußzeile. Zellen zeigen ihre Werte so, wie Excel sie formatiert (Zahlenformate mit Abschnitten, Bedingungen, Farben, Datum, Brüche, wissenschaftliche Schreibweise und verstrichene Zeit), mit Schriften, Füllungen, Rahmen, Ausrichtung, verbundenen Zellen und Gitternetzlinien.

```php
use Dskripchenko\PhpExcel\Pdf\Printer;

Printer::open('report.xlsx')->toFile('report.pdf');

Printer::open('report.xlsx')
    ->sheets('Sales', 2)              // by name or position; hidden sheets only when named
    ->defaultPaper('Letter')          // for sheets that do not set a paper size
    ->title('Sales report')
    ->toStream($response);
```

Installieren Sie `dskripchenko/php-pdf` und für kyrillischen, griechischen und erweiterten lateinischen Text `dskripchenko/php-pdf-fonts-liberation`; ohne dieses Paket braucht die PDF-Engine Schriften, die Sie selbst registrieren (`->engine($engine)`).

Grenzen: Die Mappe wird komplett in den Speicher geladen (bis zu 5 Millionen Zellen), das Drucken ist also kein Streaming. Spalten werden nie über Seiten geteilt; ein Blatt, das breiter als die Seite ist, wird verkleinert. Bedingte Formate werden für Zellregeln, Höchst- und Tiefstwerte, Durchschnitt, Duplikate, Text, leere Zellen, Fehler und Farbskalen gezeichnet; Ausdrucksregeln, Datenbalken und Symbolsätze nicht. Bilder, Diagramme, gedrehter Text, manuelle Seitenumbrüche, klickbare Links und wiederholte Titelspalten werden noch nicht gezeichnet. Monats- und Tagesnamen sind englisch; es gilt das Datumssystem 1900, sofern die Datei nicht 1904 vorgibt.

### Datei lesen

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

Der Reader streamt das Blatt-XML und lädt nie ein ganzes Blatt.

### Vorlage füllen

```php
use Dskripchenko\PhpExcel\Xlsx\Template;

Template::open('invoice-template.xlsx')
    ->replace(['customer' => 'ACME', 'total' => 1234.5])   // {{customer}}, {{total}}
    ->set('Items', 'B2', 'Paid')                           // keeps the cell style
    ->appendRows('Items', $lines, styleFromRow: 5)         // copies the style of a model row
    ->save('invoice.xlsx');
```

`Template` bearbeitet jeweils ein Blatt im Speicher (bis 64 MB XML pro Blatt). `calcChain` entfällt, die Arbeitsmappe wird beim Öffnen neu berechnet.

#### Zeile wiederholen

```php
Template::open('invoice-template.xlsx')
    ->repeat('Items', 5, $lines)    // Zeile 5 ist die Vorlage: {{name}}, {{qty}}, {{price}}, {{customer.city}}, {{_index}}
    ->save('invoice.xlsx');
```

Zeile 5 wird zu einer Zeile je Element, die Zeilen darunter rutschen nach unten; ohne Elemente entfällt die Mustermarke. Alles, was auf das Blatt verweist, zieht mit: Formeln in allen Blättern, verbundene Zellen, bedingte Formate, Datenüberprüfung, Links, Filter, definierte Namen, Diagrammbereiche und die Position von Bildern. Ein relativer Bezug in der Mustermarke wandert mit jeder Kopie, wie beim Kopieren und Einfügen der Zeile (`=B5*C5` wird zu `=B6*C6`); in einer Summe darunter wächst `SUM(D5:D5)` und umfasst alle Kopien. Die Wiederholung läuft vor `replace`, `set` und `appendRows`, deren Zelladressen sich daher auf das fertige Layout beziehen. Ein Blatt mit Tabelle oder Kommentaren lässt sich nicht wiederholen, ebenso wenig ein verbundener Bereich, der die Musterzeile und eine weitere Zeile umfasst. In einem Diagramm zwischengespeicherte Zahlen werden beim Öffnen der Datei aktualisiert.

### CSV

```php
use Dskripchenko\PhpExcel\Csv;

$csv = Csv\Writer::toFile('export.csv', new Csv\CsvOptions(delimiter: ';', bom: true));
$csv->addRow(['name', '=HYPERLINK("http://evil")'])->close();   // second cell is stored as text

foreach (Csv\Reader::rows('export.csv') as $row) {             // delimiter and encoding are guessed
    // ...
}
```

## php-excel und andere Bibliotheken

php-excel ist für Aufgaben gedacht, bei denen ein Server die Datei erzeugt oder liest: Exporte, Berichte, Importe, Vorlagen. Wer eine ganze Arbeitsmappe in ein Objektmodell laden und zellenweise bearbeiten will, mit Bildern und Diagrammen, ist mit [PhpSpreadsheet](https://github.com/PHPOffice/PhpSpreadsheet) besser bedient, auf Kosten des Speichers. Beides schließt sich nicht aus.

## Stand und Pläne

Das Paket ist in Entwicklung und noch nicht veröffentlicht. Der Laravel-Adapter ist ein eigenes Paket, [`laravel-php-excel`](https://github.com/dskripchenko/laravel-php-excel). Das Widget [`sheet`](https://github.com/dskripchenko/sheet) bearbeitet dieselben Arbeitsmappen im Browser.

## Entwicklung

```bash
composer install
composer test     # PHPUnit
composer stan     # PHPStan, level 8
bash scripts/fetch-ooxml-schemas.sh && php scripts/conformance/generate.php && bash scripts/conformance/xsd-check.sh
```

## Lizenz

[MIT](../../LICENSE)
