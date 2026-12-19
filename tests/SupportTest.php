<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Tests;

use DateTimeImmutable;
use Dskripchenko\PhpExcel\Support\ExcelDate;
use Dskripchenko\PhpExcel\Support\Ref;
use Dskripchenko\PhpExcel\Support\Xml;
use PHPUnit\Framework\Attributes\DataProvider;
use PHPUnit\Framework\TestCase;

final class SupportTest extends TestCase
{
    #[DataProvider('columns')]
    public function testColumnLetters(int $index, string $letters): void
    {
        $this->assertSame($letters, Ref::column($index));
        $this->assertSame($index, Ref::columnIndex($letters));
    }

    /** @return iterable<array{int, string}> */
    public static function columns(): iterable
    {
        yield [1, 'A'];
        yield [26, 'Z'];
        yield [27, 'AA'];
        yield [52, 'AZ'];
        yield [703, 'AAA'];
        yield [16384, 'XFD'];
    }

    public function testRangeParsing(): void
    {
        $this->assertSame([2, 1, 5, 3], Ref::parseRange('C5:A2'));
        $this->assertSame([1, 1, 1, 1], Ref::parseRange('$A$1'));
        $this->assertSame('A1:C3', Ref::range(1, 1, 3, 3));
    }

    public function testRejectsOutOfRange(): void
    {
        $this->expectException(\InvalidArgumentException::class);
        Ref::parseCell('XFE1');
    }

    #[DataProvider('dates')]
    public function testSerials(string $date, int|float $serial): void
    {
        $this->assertEqualsWithDelta($serial, ExcelDate::toSerial(new DateTimeImmutable($date)), 1e-9);
    }

    /** @return iterable<array{string, int|float}> */
    public static function dates(): iterable
    {
        yield ['1900-01-01', 1];
        yield ['1900-02-28', 59];
        yield ['1900-03-01', 61];
        yield ['1970-01-01', 25569];
        yield ['2026-03-01', 46082];
        yield ['2026-03-01 12:00:00', 46082.5];
    }

    public function testTimeZoneIsIgnored(): void
    {
        $a = new DateTimeImmutable('2026-03-01 10:00', new \DateTimeZone('Asia/Tokyo'));
        $b = new DateTimeImmutable('2026-03-01 10:00', new \DateTimeZone('America/New_York'));
        $this->assertSame(ExcelDate::toSerial($a), ExcelDate::toSerial($b));
    }

    public function testXmlTextEscaping(): void
    {
        $this->assertSame('a &amp; b &lt;c&gt;', Xml::text('a & b <c>'));
        $this->assertSame('ab', Xml::text("a\x00\x08b"));
        $this->assertSame('x_x000D_y', Xml::text("x\ry"));
        $this->assertSame('_x005F_x0041_', Xml::text('_x0041_'));
        $this->assertSame('_x', Xml::text('_x'));
        $this->assertSame('?', Xml::text(mb_scrub("\xff")));
    }
}
