<?php

declare(strict_types=1);

// Writes build/conformance/reference.xlsx, a workbook that uses every feature
// the writer has, for the schema and consumer checks in this directory.

require __DIR__ . '/../../vendor/autoload.php';

use Dskripchenko\PhpExcel\Drawing\Chart;
use Dskripchenko\PhpExcel\Drawing\Image;
use Dskripchenko\PhpExcel\Page\PageSetup;
use Dskripchenko\PhpExcel\Rule\Conditional;
use Dskripchenko\PhpExcel\Rule\IconSet;
use Dskripchenko\PhpExcel\Rule\Operator;
use Dskripchenko\PhpExcel\Rule\Validation;
use Dskripchenko\PhpExcel\Style\HAlign;
use Dskripchenko\PhpExcel\Style\NumberFormat;
use Dskripchenko\PhpExcel\Style\Style;
use Dskripchenko\PhpExcel\Style\VAlign;
use Dskripchenko\PhpExcel\Value\Cell;
use Dskripchenko\PhpExcel\Value\Formula;
use Dskripchenko\PhpExcel\Value\Hyperlink;
use Dskripchenko\PhpExcel\Xlsx\DocumentProperties;
use Dskripchenko\PhpExcel\Xlsx\SheetOptions;
use Dskripchenko\PhpExcel\Xlsx\SheetProtection;
use Dskripchenko\PhpExcel\Xlsx\Writer;
use Dskripchenko\PhpExcel\Xlsx\WriterOptions;

$dir = __DIR__ . '/../../build/conformance';
if (!is_dir($dir) && !mkdir($dir, 0777, true) && !is_dir($dir)) {
    fwrite(STDERR, "Cannot create {$dir}\n");
    exit(1);
}
$path = $dir . '/reference.xlsx';

$book = Writer::toFile($path, new WriterOptions(timestamp: 1_700_000_000))
    ->properties(new DocumentProperties(title: 'Reference', creator: 'php-excel', created: new DateTimeImmutable('2026-01-01 00:00:00 UTC')));
$book->defineName('Rate', "'Sales & Co'!\$B\$2");

$head = Style::new()->bold()->color('FFFFFF')->background('1F4E78')->align(HAlign::Center, VAlign::Center)->border()->wrap();
$money = Style::new()->format(NumberFormat::THOUSANDS_DECIMAL);
$sales = $book->addSheet('Sales & Co', SheetOptions::new()
    ->freeze(1, 1)
    ->tabColor('1F4E78')
    ->column('A', 22)
    ->column('B', 14, $money)
    ->column('C', 12, null, false, 'D')
    ->zoom(110)
    ->page(PageSetup::new()->landscape()->fitTo(1, 0)->printArea('A1:F40')->repeat('1:1', 'A:A')
        ->header('&L&F&CSales&R&D')->footer('&P / &N')->center()->margins(0.5, 0.5, 0.75, 0.75)));
$sales->addRow(['Region', 'Total', 'Date', 'Status', 'Link', 'Formula'], $head, 28);
$regions = ['North', 'South', 'East', 'West', 'Центр', '東'];
foreach ($regions as $i => $region) {
    $sales->addRow([
        $region . ($i === 1 ? ' & <b>' : ''),
        1000.5 * ($i + 1),
        new DateTimeImmutable('2026-03-01 +' . $i . ' days'),
        $i % 2 === 0 ? 'Open' : 'Closed',
        new Hyperlink('https://example.com/r/' . $i . '?a=1&b=2', 'details', 'Open details'),
        new Formula('B' . ($i + 2) . '*Rate', 1000.5 * ($i + 1) * 1000.5),
    ]);
}
$sales->addRow(['Total', new Formula('SUM(B2:B7)', 21010.5), null, null, Hyperlink::internal("'Second'!A1", 'go'), new Cell('=not a formula', Style::new()->italic()->indent(1))], Style::new()->bold());
$sales->mergeCells('A9:C9')->autoFilter('A1:F8');
$sales->conditionalFormat('B2:B7', Conditional::cell(Operator::GreaterThan, 3000, null, Style::new()->color('9C0006')->background('FFC7CE')->bold()));
$sales->conditionalFormat('B2:B7', Conditional::dataBar());
$sales->conditionalFormat('F2:F7', Conditional::colorScale('F8696B', 'FFEB84', '63BE7B'));
$sales->conditionalFormat('D2:D7', Conditional::containsText('Open', Style::new()->background('C6EFCE')));
$sales->conditionalFormat('A2:A7', Conditional::duplicates(Style::new()->italic()));
$sales->conditionalFormat('B2:B7', Conditional::iconSet(IconSet::Arrows3));
$sales->validate('D2:D7', Validation::list(['Open', 'Closed'])->error('Status', 'Pick from the list.')->prompt('Status', 'Open or Closed'));
$sales->validate('B2:B7', Validation::decimal(Operator::GreaterThanOrEqual, 0));

$other = $book->addSheet('Second', SheetOptions::new()->hidden()->rightToLeft()->gridlines(false));
for ($i = 1; $i <= 50; $i++) {
    $other->addRow([$i, $i * $i, new Formula("A{$i}+B{$i}", $i + $i * $i), "row {$i}"]);
}
$locked = $book->addSheet('Protected', SheetOptions::new()
    ->protect(SheetProtection::new()->password('secret', str_repeat("\x07", 16))->allow('sort', 'autoFilter', 'formatColumns')));
$locked->addRow(['Locked', new Cell('Editable', Style::new()->locked(false))]);

$art = $book->addSheet('Drawings');
$art->addRow(['Region', 'Q1', 'Q2']);
$art->addRow(['North', 10, 14]);
$art->addRow(['South', 20, 18]);
$art->addRow(['East', 15, 21]);
$art->addImage(Image::fromBytes((string) base64_decode('iVBORw0KGgoAAAANSUhEUgAAAAIAAAADCAYAAAC56t6BAAAAEUlEQVR4nGP4z8Dwn4GBgQEAEBQCAH+fBBAAAAAASUVORK5CYII=')), 'A6', 64, null, 3, 3, 'Sample');
foreach ([
    ['D1', Chart::column()->title('Columns')->axisTitles('Region', 'Units')],
    ['D17', Chart::bar()->stacked()],
    ['L1', Chart::line()->smooth()->legend('bottom')],
    ['L17', Chart::area()],
    ['T1', Chart::pie()->title('Pie')],
    ['T17', Chart::doughnut()],
    ['AB1', Chart::scatter()],
] as [$cell, $chart]) {
    $art->addChart(
        $chart->series('B2:B4', 'Q1', 'A2:A4', '1F4E78', 'B1', [10, 20, 15], ['North', 'South', 'East'])->series('C2:C4', 'Q2', 'A2:A4', null, 'C1'),
        $cell,
    );
}
$book->addSheet('Empty');
$book->close();

echo $path, "\n";
