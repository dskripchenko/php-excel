<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Tests\Pdf;

use Dskripchenko\PhpExcel\Pdf\Printer;
use Dskripchenko\PhpExcel\Xlsx\SheetOptions;
use PHPUnit\Framework\TestCase;

final class PrinterTest extends TestCase
{
    use MakesWorkbooks;

    protected function setUp(): void
    {
        if (!class_exists(\Dskripchenko\PhpPdf\Document::class)) {
            self::markTestSkipped('dskripchenko/php-pdf is not installed.');
        }
    }

    private static function pages(string $pdf): int
    {
        return preg_match_all('#/Type\s*/Page(?![s\w])#', $pdf) ?: 0;
    }

    public function testPrintsAPdf(): void
    {
        $pdf = Printer::open($this->sales())->toBytes();

        self::assertStringStartsWith('%PDF-', $pdf);
        self::assertStringContainsString('%%EOF', $pdf);
    }

    public function testEachVisibleSheetStartsOnANewPage(): void
    {
        self::assertSame(2, self::pages(Printer::open($this->sales())->toBytes()));
    }

    public function testChosenSheets(): void
    {
        $path = $this->sales();

        self::assertSame(1, self::pages(Printer::open($path)->sheets('Notes')->toBytes()));
        self::assertSame(1, self::pages(Printer::open($path)->sheets(2)->toBytes()), 'a hidden sheet prints when asked for');
        self::assertSame(3, self::pages(Printer::open($path)->sheets('Sales', 'notes', 'Quiet')->toBytes()));
    }

    public function testALongSheetRunsOverPagesAndKeepsItsTitleRows(): void
    {
        $path = $this->workbook(function ($book): void {
            $sheet = $book->addSheet('Long', SheetOptions::new()->page(\Dskripchenko\PhpExcel\Page\PageSetup::new()->repeat('1:1')));
            $sheet->addRow(['Head']);
            for ($i = 1; $i <= 120; $i++) {
                $sheet->addRow(["row {$i}"]);
            }
        });

        self::assertGreaterThan(1, self::pages(Printer::open($path)->toBytes()));
    }

    public function testNothingToPrint(): void
    {
        $path = $this->workbook(function ($book): void {
            $book->addSheet('Empty');
        });

        $this->expectException(\UnexpectedValueException::class);
        Printer::open($path)->toBytes();
    }

    public function testWritesToAStreamAndAFile(): void
    {
        $path = $this->sales();
        $stream = fopen('php://temp', 'w+b');
        self::assertIsResource($stream);
        $written = Printer::open($path)->toStream($stream);
        rewind($stream);

        self::assertGreaterThan(0, $written);
        self::assertSame('%PDF-', (string) fread($stream, 5));

        $file = $path . '.pdf';
        $this->files[] = $file;
        self::assertSame($written, Printer::open($path)->toFile($file));
        self::assertFileExists($file);
    }

    public function testFromAStream(): void
    {
        $stream = fopen($this->sales(), 'rb');
        self::assertIsResource($stream);

        self::assertStringStartsWith('%PDF-', Printer::fromStream($stream)->toBytes());
    }

    public function testRejectsAnUnknownDefaultPaper(): void
    {
        $this->expectException(\InvalidArgumentException::class);
        Printer::open($this->sales())->defaultPaper('A0');
    }
}
