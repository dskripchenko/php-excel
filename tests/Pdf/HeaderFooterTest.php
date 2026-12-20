<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Tests\Pdf;

use DateTimeImmutable;
use Dskripchenko\PhpExcel\Pdf\HeaderFooter;
use PHPUnit\Framework\TestCase;

final class HeaderFooterTest extends TestCase
{
    private function html(string $code): string
    {
        return HeaderFooter::html($code, 'Sales', 'report', new DateTimeImmutable('2026-03-05 14:07:00'));
    }

    public function testSectionsAndCodes(): void
    {
        $html = $this->html('&L&F&C&A&R&D &T');

        self::assertMatchesRegularExpression('/text-align:left[^>]*>report</', $html);
        self::assertMatchesRegularExpression('/text-align:center[^>]*>Sales</', $html);
        self::assertMatchesRegularExpression('/text-align:right[^>]*>3\/5\/2026 2:07 PM</', $html);
    }

    public function testPageNumbers(): void
    {
        $html = $this->html('&CPage &P of &N');

        self::assertStringContainsString('Page <span class="pg-p"></span> of <span class="pg-n"></span>', $html);
        self::assertStringContainsString('counter(page)', $html);
    }

    public function testBoldItalicAndUnderline(): void
    {
        $html = $this->html('&C&BBold&B plain &IItalic&I &UUnder');

        self::assertStringContainsString('<span style="font-weight:bold;">Bold</span>', $html);
        self::assertStringContainsString('<span style="font-style:italic;">Italic</span>', $html);
        self::assertStringContainsString('<span style="text-decoration:underline;">Under</span>', $html);
    }

    public function testFontSizesAndColoursAreDropped(): void
    {
        self::assertStringContainsString('>Text<', $this->html('&C&"Arial,Bold"&14&KFF0000Text'));
    }

    public function testAmpersandAndEscaping(): void
    {
        $html = $this->html('&CR&&D <b>');

        self::assertStringContainsString('R&amp;D &lt;b&gt;', $html);
    }
}
