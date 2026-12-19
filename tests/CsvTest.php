<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Tests;

use DateTimeImmutable;
use Dskripchenko\PhpExcel\Csv\CsvOptions;
use Dskripchenko\PhpExcel\Csv\Reader;
use Dskripchenko\PhpExcel\Csv\Writer;
use PHPUnit\Framework\TestCase;

final class CsvTest extends TestCase
{
    private string $path;

    protected function setUp(): void
    {
        $this->path = sys_get_temp_dir() . '/pe-csv-' . bin2hex(random_bytes(4)) . '.csv';
    }

    protected function tearDown(): void
    {
        @unlink($this->path);
    }

    public function testRoundTripWithQuotingAndTypes(): void
    {
        $w = Writer::toFile($this->path);
        $w->addRow(['a', 'b,c', 'say "hi"', "multi\nline", ' padded ', null, 1, 2.5, true, new DateTimeImmutable('2026-03-01'), 'юникод']);
        $w->close();

        $rows = iterator_to_array(Reader::rows($this->path));
        $this->assertSame(['a', 'b,c', 'say "hi"', "multi\nline", ' padded ', '', '1', '2.5', 'TRUE', '2026-03-01', 'юникод'], $rows[1]);
    }

    public function testFormulaInjectionIsNeutralisedForTextOnly(): void
    {
        $w = Writer::toFile($this->path);
        $w->addRow(['=cmd()', '+1', '-1', '@SUM(A1)', -5, 3.5, 'safe']);
        $w->close();

        $this->assertSame("'=cmd(),'+1,'-1,'@SUM(A1),-5,3.5,safe\r\n", (string) file_get_contents($this->path));
    }

    public function testInjectionGuardCanBeTurnedOff(): void
    {
        $w = Writer::toFile($this->path, new CsvOptions(escapeFormulas: false));
        $w->addRow(['=1+1']);
        $w->close();
        $this->assertSame("=1+1\r\n", (string) file_get_contents($this->path));
    }

    public function testBomAndSemicolon(): void
    {
        $w = Writer::toFile($this->path, new CsvOptions(delimiter: ';', bom: true));
        $w->addRow(['x', 'y;z']);
        $w->close();

        $raw = (string) file_get_contents($this->path);
        $this->assertStringStartsWith("\xEF\xBB\xBF", $raw);
        $rows = iterator_to_array(Reader::rows($this->path));
        $this->assertSame(['x', 'y;z'], $rows[1]);
    }

    public function testDelimiterIsGuessedAndEncodingConverted(): void
    {
        file_put_contents($this->path, mb_convert_encoding("имя;город\r\nИван;\"Санкт;Петербург\"\r\n", 'Windows-1251', 'UTF-8'));
        $rows = iterator_to_array(Reader::rows($this->path, encoding: 'Windows-1251'));
        $this->assertSame(['имя', 'город'], $rows[1]);
        $this->assertSame(['Иван', 'Санкт;Петербург'], $rows[2]);
    }

    public function testRejectsUnsupportedCells(): void
    {
        $w = Writer::toFile($this->path);
        $this->expectException(\InvalidArgumentException::class);
        $w->addRow([new \stdClass()]);
    }
}
