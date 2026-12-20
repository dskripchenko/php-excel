<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Tests\Pdf;

use Dskripchenko\PhpExcel\Exception\InvalidFileException;
use Dskripchenko\PhpExcel\Page\Orientation;
use Dskripchenko\PhpExcel\Page\PageSetup;
use Dskripchenko\PhpExcel\Pdf\Book;
use Dskripchenko\PhpExcel\Value\CellError;
use Dskripchenko\PhpExcel\Xlsx\SheetOptions;
use PHPUnit\Framework\TestCase;

final class BookTest extends TestCase
{
    use MakesWorkbooks;

    public function testReadsSheetsCellsAndStyles(): void
    {
        $book = Book::open($this->sales());
        [$sales, $notes, $quiet] = $book->sheets();

        self::assertSame(['Sales', 'Notes', 'Quiet'], [$sales->name, $notes->name, $quiet->name]);
        self::assertTrue($quiet->hidden);
        self::assertFalse($sales->hidden);

        self::assertSame('Region', $sales->cells[1][1]->value);
        self::assertSame(1234.5, $sales->cells[2][2]->value);
        self::assertSame('Центр', $sales->cells[3][1]->value);

        $head = $book->styles()->get($sales->cells[1][1]->style);
        self::assertTrue($head->bold);
        self::assertSame('1F4E78', $head->fill);
        self::assertSame('FFFFFF', $head->color);
        self::assertSame('#,##0.00', $book->styles()->get($sales->cells[2][2]->style)->format);
    }

    public function testReadsSizesMergesAndHiddenColumns(): void
    {
        $sales = Book::open($this->sales())->sheets()[0];

        self::assertEqualsWithDelta(20.0, $sales->columnWidths[1], 0.01);
        self::assertArrayHasKey(3, $sales->hiddenColumns);
        self::assertSame([[4, 1, 4, 2]], $sales->merges);
        self::assertSame([4, 3], [$sales->usedRange()[2] ?? null, $sales->usedRange()[3] ?? null]);
    }

    public function testReadsPageSetup(): void
    {
        $page = Book::open($this->sales())->sheets()[0]->page;

        self::assertSame(Orientation::Landscape, $page->orientation);
        self::assertSame('1:1', $page->titleRows);
        self::assertSame('&L&F&R&A', $page->header);
        self::assertSame('&P of &N', $page->footer);
    }

    public function testReadsPrintAreaAndTitlesFromDefinedNames(): void
    {
        $path = $this->workbook(function ($book): void {
            $sheet = $book->addSheet('Report Q1', SheetOptions::new()->page(PageSetup::new()->printArea('B2:D9')->repeat('1:2', 'A:A')));
            $sheet->addRow(['x']);
        });
        $page = Book::open($path)->sheets()[0]->page;

        self::assertSame('B2:D9', $page->printArea);
        self::assertSame('1:2', $page->titleRows);
        self::assertSame('A:A', $page->titleColumns);
    }

    public function testErrorsAndBooleans(): void
    {
        $path = $this->workbook(function ($book): void {
            $book->addSheet('S')->addRow([true, new CellError('#N/A'), 'text']);
        });
        $cells = Book::open($path)->sheets()[0]->cells[1];

        self::assertTrue($cells[1]->value);
        self::assertEquals(new CellError('#N/A'), $cells[2]->value);
    }

    public function testRefusesAFileThatIsNotAWorkbook(): void
    {
        $path = tempnam(sys_get_temp_dir(), 'pxp') ?: '';
        file_put_contents($path, 'not a zip');
        try {
            $this->expectException(InvalidFileException::class);
            Book::open($path);
        } finally {
            @unlink($path);
        }
    }

    public function testRefusesASheetOverTheCellLimit(): void
    {
        $this->expectException(InvalidFileException::class);
        Book::open($this->sales(), 3);
    }
}
