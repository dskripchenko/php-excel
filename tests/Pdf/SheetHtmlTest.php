<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Tests\Pdf;

use Dskripchenko\PhpExcel\Page\PageSetup;
use Dskripchenko\PhpExcel\Pdf\Book;
use Dskripchenko\PhpExcel\Pdf\SheetHtml;
use Dskripchenko\PhpExcel\Style\NumberFormat;
use Dskripchenko\PhpExcel\Style\Style;
use Dskripchenko\PhpExcel\Value\CellError;
use Dskripchenko\PhpExcel\Xlsx\SheetOptions;
use PHPUnit\Framework\TestCase;

final class SheetHtmlTest extends TestCase
{
    use MakesWorkbooks;

    private function html(string $path, int $sheet = 0): SheetHtml
    {
        $book = Book::open($path);

        return new SheetHtml($book->sheets()[$sheet], $book->styles());
    }

    public function testTitleRowsGoToTheTableHead(): void
    {
        $html = $this->html($this->sales());

        self::assertStringContainsString('<thead><tr', $html->html);
        self::assertSame(1, substr_count($html->html, 'Region'));
        self::assertLessThan(strpos($html->html, 'North'), strpos($html->html, 'Region'));
    }

    public function testHiddenColumnsAreLeftOut(): void
    {
        $html = $this->html($this->sales());

        self::assertSame(2, substr_count($html->html, '<col '));
        self::assertStringNotContainsString('Hidden', $html->html);
    }

    public function testMergedCellsSpan(): void
    {
        self::assertStringContainsString('colspan="2"', $this->html($this->sales())->html);
    }

    public function testCellsShowTheirNumberFormats(): void
    {
        $html = $this->html($this->sales())->html;

        self::assertStringContainsString('1,234.50', $html);
        self::assertStringContainsString('100.00', $html);
        self::assertStringContainsString('Центр', $html);
        self::assertStringContainsString('text-align:right', $html);
    }

    public function testTextIsEscaped(): void
    {
        $path = $this->workbook(function ($book): void {
            $book->addSheet('S', SheetOptions::new()->column('A', 40))->addRow(['<b>x</b> & "q"']);
        });

        $html = $this->html($path)->html;
        self::assertStringNotContainsString('<b>', $html);
        self::assertStringContainsString('&lt;b&gt;x&lt;/b&gt; &amp;', $html);
    }

    public function testStylesBecomeCss(): void
    {
        $path = $this->workbook(function ($book): void {
            $book->addSheet('S')->addRow(['x'], Style::new()->bold()->italic()->underline()->color('FF0000')->background('00FF00')->border());
        });

        $html = $this->html($path)->html;
        self::assertStringContainsString('font-weight:bold', $html);
        self::assertStringContainsString('font-style:italic', $html);
        self::assertStringContainsString('color:#FF0000', $html);
        self::assertStringContainsString('background-color:#00FF00', $html);
        self::assertStringContainsString('border-top:', $html);
    }

    public function testAWideSheetIsShrunkToThePage(): void
    {
        $path = $this->workbook(function ($book): void {
            $sheet = $book->addSheet('Wide', SheetOptions::new()->column('A', 200)->page(PageSetup::new()->portrait()));
            $sheet->addRow(['a', 'b']);
        });

        $html = $this->html($path);
        self::assertLessThan(1.0, $html->scale);
        self::assertEqualsWithDelta($html->paper[0] - $html->marginLeft - $html->marginRight, $html->tableWidth, 1.0);
    }

    public function testExplicitScaleIsKept(): void
    {
        $path = $this->workbook(function ($book): void {
            $book->addSheet('S', SheetOptions::new()->page(PageSetup::new()->scale(50)))->addRow(['a']);
        });

        self::assertEqualsWithDelta(0.5, $this->html($path)->scale, 0.001);
    }

    public function testLongTextRunsOverEmptyNeighbours(): void
    {
        $path = $this->workbook(function ($book): void {
            $book->addSheet('S', SheetOptions::new()->column('A', 8))->addRow(['A text that is much longer than its cell and has room to run on', null, null, null, 'end']);
        });

        self::assertMatchesRegularExpression('/colspan="[2-9]"/', $this->html($path)->html);
    }

    public function testTextThatCannotRunOverIsClipped(): void
    {
        $path = $this->workbook(function ($book): void {
            $book->addSheet('S', SheetOptions::new()->column('A', 8))->addRow(['A text that is much longer than its cell', 'next']);
        });

        $html = $this->html($path)->html;
        self::assertStringNotContainsString('much longer than its cell', $html);
        self::assertStringContainsString('>A text', $html);
    }

    public function testANumberThatDoesNotFitShowsHashes(): void
    {
        $path = $this->workbook(function ($book): void {
            $book->addSheet('S', SheetOptions::new()->column('A', 4, Style::new()->format(NumberFormat::THOUSANDS_DECIMAL)))->addRow([123456789.123]);
        });

        self::assertStringContainsString('##', $this->html($path)->html);
    }

    public function testGeneralNumbersGiveUpDecimalsToFit(): void
    {
        $path = $this->workbook(function ($book): void {
            $book->addSheet('S', SheetOptions::new()->column('A', 7))->addRow([1234.56789012]);
        });

        $html = $this->html($path)->html;
        self::assertStringNotContainsString('1234.56789012', $html);
        self::assertMatchesRegularExpression('/>123[45](\.\d+)?</', $html);
    }

    public function testErrorsAndBooleansAreCentred(): void
    {
        $path = $this->workbook(function ($book): void {
            $book->addSheet('S')->addRow([true, new CellError('#N/A')]);
        });

        $html = $this->html($path)->html;
        self::assertStringContainsString('TRUE', $html);
        self::assertStringContainsString('#N/A', $html);
        self::assertSame(2, substr_count($html, 'text-align:center'));
    }

    public function testConditionalFormatsReachTheHtml(): void
    {
        $path = $this->workbook(function ($book): void {
            $sheet = $book->addSheet('S');
            $sheet->addRow([1]);
            $sheet->addRow([9]);
            $sheet->conditionalFormat('A1:A2', \Dskripchenko\PhpExcel\Rule\Conditional::cell(\Dskripchenko\PhpExcel\Rule\Operator::GreaterThan, 5, null, Style::new()->background('FFC7CE')));
        });

        $html = $this->html($path)->html;
        self::assertSame(1, substr_count($html, 'background-color:#FFC7CE'));
    }

    public function testAnEmptySheetHasNothingToPrint(): void
    {
        $path = $this->workbook(function ($book): void {
            $book->addSheet('Empty');
        });

        self::assertTrue($this->html($path)->empty);
    }
}
