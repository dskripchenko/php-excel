<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Tests;

use DateTimeImmutable;
use Dskripchenko\PhpExcel\Style\Style;
use Dskripchenko\PhpExcel\Value\Formula;
use Dskripchenko\PhpExcel\Xlsx\Reader;
use Dskripchenko\PhpExcel\Xlsx\Template;
use Dskripchenko\PhpExcel\Xlsx\Writer;
use PHPUnit\Framework\TestCase;
use ZipArchive;

final class TemplateTest extends TestCase
{
    private string $src;
    private string $dst;

    protected function setUp(): void
    {
        $this->src = sys_get_temp_dir() . '/pe-t-' . bin2hex(random_bytes(4)) . '.xlsx';
        $this->dst = sys_get_temp_dir() . '/pe-t-' . bin2hex(random_bytes(4)) . '-out.xlsx';
    }

    protected function tearDown(): void
    {
        @unlink($this->src);
        @unlink($this->dst);
    }

    private function makeTemplate(): void
    {
        $book = Writer::toFile($this->src);
        $a = $book->addSheet('Invoice');
        $a->addRow(['Invoice for {{customer}}', null, '{{date}}']);
        $a->addRow(['Total', '{{total}}', new Formula('B2*2', 0)], Style::new()->bold());
        $a->addRow(['Item', 'Qty'], Style::new()->italic());
        $a->addRow(['seed', 1], Style::new()->format('0.000'));
        $book->addSheet('Other')->addRow(['{{customer}} again', 'untouched {{nope}}']);
        $book->close();
    }

    public function testReplacePlaceholders(): void
    {
        $this->makeTemplate();
        Template::open($this->src)
            ->replace(['customer' => 'Acme & Co', 'total' => 1250.5, '{{date}}' => new DateTimeImmutable('2026-03-01')])
            ->save($this->dst);

        $rows = iterator_to_array(Reader::open($this->dst)->rows('Invoice'));
        $this->assertSame('Invoice for Acme & Co', $rows[1][0]);
        $this->assertEquals(new DateTimeImmutable('2026-03-01 UTC'), $rows[1][2]);
        $this->assertSame(1250.5, $rows[2][1]);
        $other = iterator_to_array(Reader::open($this->dst)->rows('Other'));
        $this->assertSame(['Acme & Co again', 'untouched {{nope}}'], $other[1]);
    }

    public function testReplaceOnOneSheetOnly(): void
    {
        $this->makeTemplate();
        Template::open($this->src)->replace(['customer' => 'X'], 'Other')->save($this->dst);

        $rows = iterator_to_array(Reader::open($this->dst)->rows('Invoice'));
        $this->assertSame('Invoice for {{customer}}', $rows[1][0]);
    }

    public function testSetKeepsStyleAndAppendRowsCopyStyles(): void
    {
        $this->makeTemplate();
        Template::open($this->src)
            ->set('Invoice', 'B2', 99)
            ->set('Invoice', 'E7', 'far away')
            ->appendRows('Invoice', [['a', 2], ['b', 3.5, new DateTimeImmutable('2026-01-02')]], styleFromRow: 4)
            ->save($this->dst);

        $rows = iterator_to_array(Reader::open($this->dst)->rows('Invoice'));
        $this->assertSame(99, $rows[2][1]);
        $this->assertSame('far away', $rows[7][4]);
        $this->assertSame(['a', 2], $rows[8]);
        $this->assertSame('b', $rows[9][0]);
        $this->assertEquals(new DateTimeImmutable('2026-01-02 UTC'), $rows[9][2]);

        $zip = new ZipArchive();
        $zip->open($this->dst);
        $sheet = (string) $zip->getFromName('xl/worksheets/sheet1.xml');
        $this->assertMatchesRegularExpression('/<c r="B2" s="\d+">/', $sheet);
        $this->assertMatchesRegularExpression('/<c r="B8" s="(\d+)"/', $sheet);
        $this->assertStringContainsString('fullCalcOnLoad="1"', (string) $zip->getFromName('xl/workbook.xml'));
    }

    public function testOtherPartsAreCarriedOver(): void
    {
        $this->makeTemplate();
        Template::open($this->src)->set('Other', 'A5', 1)->save($this->dst);

        $a = new ZipArchive();
        $b = new ZipArchive();
        $a->open($this->src);
        $b->open($this->dst);
        $this->assertSame($a->getFromName('xl/worksheets/sheet1.xml'), $b->getFromName('xl/worksheets/sheet1.xml'));
        $this->assertSame($a->getFromName('docProps/core.xml'), $b->getFromName('docProps/core.xml'));
    }

    public function testFormulaCanReplaceWholeCell(): void
    {
        $this->makeTemplate();
        Template::open($this->src)->replace(['total' => new Formula('SUM(1,2)')])->save($this->dst);

        $rows = iterator_to_array(Reader::open($this->dst, new \Dskripchenko\PhpExcel\Xlsx\ReadOptions(formulas: true))->rows('Invoice'));
        $this->assertEquals(new Formula('SUM(1,2)'), $rows[2][1]);
    }

    public function testFormulaInsideTextIsRejected(): void
    {
        $this->makeTemplate();
        $this->expectException(\InvalidArgumentException::class);
        Template::open($this->src)->replace(['customer' => new Formula('1+1')])->save($this->dst);
    }

    public function testSharedStringTemplateFromAnotherProducer(): void
    {
        $soffice = trim((string) shell_exec('command -v soffice'));
        if ($soffice === '') {
            $this->markTestSkipped('LibreOffice is not installed.');
        }
        $this->makeTemplate();
        $dir = sys_get_temp_dir() . '/pe-lo-' . bin2hex(random_bytes(4));
        mkdir($dir);
        exec(escapeshellarg($soffice) . ' --headless --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir ' . escapeshellarg($dir) . ' ' . escapeshellarg($this->src) . ' 2>&1', $o, $code);
        $converted = $dir . '/' . basename($this->src);
        $this->assertSame(0, $code);
        $zip = new ZipArchive();
        $zip->open($converted);
        $this->assertNotFalse($zip->locateName('xl/sharedStrings.xml'), 'the converted file uses shared strings');
        $zip->close();

        Template::open($converted)->replace(['customer' => 'Zed', 'total' => 5])->save($this->dst);
        $rows = iterator_to_array(Reader::open($this->dst)->rows('Invoice'));
        $this->assertSame('Invoice for Zed', $rows[1][0]);
        $this->assertSame(5, $rows[2][1]);

        @unlink($converted);
        @rmdir($dir);
    }
}
