<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Tests;

use DateTimeImmutable;
use Dskripchenko\PhpExcel\Page\PageSetup;
use Dskripchenko\PhpExcel\Style\HAlign;
use Dskripchenko\PhpExcel\Style\NumberFormat;
use Dskripchenko\PhpExcel\Style\Style;
use Dskripchenko\PhpExcel\Value\Cell;
use Dskripchenko\PhpExcel\Value\Formula;
use Dskripchenko\PhpExcel\Value\Hyperlink;
use Dskripchenko\PhpExcel\Xlsx\DocumentProperties;
use Dskripchenko\PhpExcel\Xlsx\SheetOptions;
use Dskripchenko\PhpExcel\Xlsx\Writer;
use Dskripchenko\PhpExcel\Xlsx\WriterOptions;
use DOMDocument;
use PHPUnit\Framework\TestCase;
use ZipArchive;

final class WriterTest extends TestCase
{
    private string $path;

    protected function setUp(): void
    {
        $this->path = sys_get_temp_dir() . '/pe-' . bin2hex(random_bytes(4)) . '.xlsx';
    }

    protected function tearDown(): void
    {
        @unlink($this->path);
    }

    private function part(string $name): string
    {
        $zip = new ZipArchive();
        $this->assertTrue($zip->open($this->path, ZipArchive::CHECKCONS));
        $data = $zip->getFromName($name);
        $zip->close();
        $this->assertIsString($data, "missing part {$name}");

        return $data;
    }

    private function assertWellFormedPackage(): void
    {
        $zip = new ZipArchive();
        $this->assertTrue($zip->open($this->path, ZipArchive::CHECKCONS));
        for ($i = 0; $i < $zip->numFiles; $i++) {
            $name = (string) $zip->getNameIndex($i);
            $doc = new DOMDocument();
            $this->assertTrue($doc->loadXML((string) $zip->getFromIndex($i)), "{$name} is not well-formed XML");
        }
    }

    public function testMinimalWorkbook(): void
    {
        $book = Writer::toFile($this->path);
        $book->addSheet('Data')->addRow(['a', 1, 2.5, true]);
        $book->close();

        $this->assertWellFormedPackage();
        $sheet = $this->part('xl/worksheets/sheet1.xml');
        $this->assertStringContainsString('<c r="A1" t="inlineStr"><is><t>a</t></is></c>', $sheet);
        $this->assertStringContainsString('<c r="B1"><v>1</v></c>', $sheet);
        $this->assertStringContainsString('<c r="C1"><v>2.5</v></c>', $sheet);
        $this->assertStringContainsString('<c r="D1" t="b"><v>1</v></c>', $sheet);
        $this->assertStringContainsString('name="Data"', $this->part('xl/workbook.xml'));
    }

    public function testEmptyWorkbookStillHasASheet(): void
    {
        $book = Writer::toFile($this->path);
        $book->close();
        $this->assertWellFormedPackage();
        $this->assertStringContainsString('Sheet1', $this->part('xl/workbook.xml'));
    }

    public function testFileAppearsOnlyOnClose(): void
    {
        $book = Writer::toFile($this->path);
        $book->addSheet('A')->addRow([1]);
        $this->assertFileDoesNotExist($this->path);
        $book->close();
        $this->assertFileExists($this->path);
    }

    public function testAbandonedWorkbookLeavesNothingBehind(): void
    {
        $dir = sys_get_temp_dir() . '/pe-dir-' . bin2hex(random_bytes(4));
        mkdir($dir);
        $book = Writer::toFile($dir . '/x.xlsx');
        $book->addSheet('A')->addRow([1]);
        unset($book);
        $this->assertSame([], glob($dir . '/*') ?: []);
        rmdir($dir);
    }

    public function testStylesAreSharedAndDeduplicated(): void
    {
        $bold = Style::new()->bold();
        $book = Writer::toFile($this->path);
        $s = $book->addSheet('S');
        $s->addRow(['a', 'b'], $bold);
        $s->addRow(['c', new Cell('d', Style::new()->bold())]);
        $s->addRow([new Cell('e', $bold)]);
        $book->close();

        $styles = $this->part('xl/styles.xml');
        $this->assertSame(1, substr_count($styles, '<b/>'), 'the same style is stored once');
        $this->assertStringContainsString('<cellXfs count="2">', $styles);
    }

    public function testColumnStyleReachesCellsWithoutOwnStyle(): void
    {
        $book = Writer::toFile($this->path);
        $s = $book->addSheet('S', SheetOptions::new()->column('B', 10, Style::new()->format(NumberFormat::PERCENT)));
        $s->addRow([1, 0.5]);
        $book->close();

        $this->assertMatchesRegularExpression('/<c r="B1" s="1"><v>0\.5<\/v>/', $this->part('xl/worksheets/sheet1.xml'));
    }

    public function testDatesGetAFormat(): void
    {
        $book = Writer::toFile($this->path);
        $book->addSheet('S')->addRow([new DateTimeImmutable('2026-03-01'), new DateTimeImmutable('2026-03-01 13:30:00')]);
        $book->close();

        $sheet = $this->part('xl/worksheets/sheet1.xml');
        $this->assertStringContainsString('<v>46082</v>', $sheet);
        $this->assertStringContainsString('<v>46082.5625</v>', $sheet);
        $styles = $this->part('xl/styles.xml');
        $this->assertStringContainsString('formatCode="yyyy-mm-dd"', $styles);
        $this->assertStringContainsString('formatCode="yyyy-mm-dd hh:mm:ss"', $styles);
    }

    public function testFormulasAskExcelToRecalculate(): void
    {
        $book = Writer::toFile($this->path);
        $s = $book->addSheet('S');
        $s->addRow([1, 2, new Formula('=A1+B1', 3), new Formula('"x"&A1', 'x1')]);
        $book->close();

        $sheet = $this->part('xl/worksheets/sheet1.xml');
        $this->assertStringContainsString('<c r="C1"><f>A1+B1</f><v>3</v></c>', $sheet);
        $this->assertStringContainsString('<c r="D1" t="str"><f>"x"&amp;A1</f><v>x1</v></c>', $sheet);
        $this->assertStringContainsString('fullCalcOnLoad="1"', $this->part('xl/workbook.xml'));
    }

    public function testTextBeginningWithEqualsStaysText(): void
    {
        $book = Writer::toFile($this->path);
        $book->addSheet('S')->addRow(['=HYPERLINK("http://evil","x")']);
        $book->close();

        $sheet = $this->part('xl/worksheets/sheet1.xml');
        $this->assertStringNotContainsString('<f>', $sheet);
        $this->assertStringContainsString('t="inlineStr"', $sheet);
        $this->assertStringNotContainsString('fullCalcOnLoad', $this->part('xl/workbook.xml'));
    }

    public function testMergesFiltersFreezeAndLinks(): void
    {
        $book = Writer::toFile($this->path);
        $s = $book->addSheet('S', SheetOptions::new()->freeze(1, 1));
        $s->addRow(['h1', 'h2', 'h3']);
        $s->addRow(['a', new Hyperlink('https://example.com/?a=1&b=2', 'site'), Hyperlink::internal("'Other'!A1", 'go')]);
        $s->mergeCells('A3:B3')->autoFilter();
        $s->addRow(['m']);
        $book->addSheet('Other');
        $book->close();

        $this->assertWellFormedPackage();
        $sheet = $this->part('xl/worksheets/sheet1.xml');
        $this->assertStringContainsString('<pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/>', $sheet);
        $this->assertStringContainsString('<mergeCell ref="A3:B3"/>', $sheet);
        $this->assertStringContainsString('<autoFilter ref="A1:C3"/>', $sheet);
        $this->assertStringContainsString('<hyperlink ref="B2" r:id="rId1"/>', $sheet);
        $this->assertStringContainsString('<hyperlink ref="C2" location="\'Other\'!A1"/>', $sheet);
        $this->assertStringContainsString('Target="https://example.com/?a=1&amp;b=2" TargetMode="External"', $this->part('xl/worksheets/_rels/sheet1.xml.rels'));
        $this->assertStringContainsString('_xlnm._FilterDatabase', $this->part('xl/workbook.xml'));
    }

    public function testOverlappingMergesAreRejected(): void
    {
        $s = Writer::toFile($this->path)->addSheet('S');
        $s->mergeCells('A1:B2');
        $this->expectException(\InvalidArgumentException::class);
        $s->mergeCells('B2:C3');
    }

    public function testPrintSetupAndDefinedNames(): void
    {
        $book = Writer::toFile($this->path);
        $book->addSheet("Bob's", SheetOptions::new()->page(
            PageSetup::new()->landscape()->fitTo(1, 0)->printArea('A1:D20')->repeat('1:2', 'A:A')->header('&CTitle')->footer('&P of &N'),
        ))->addRow([1]);
        $book->defineName('Rate', "'Bob''s'!\$B\$2");
        $book->close();

        $this->assertWellFormedPackage();
        $wb = $this->part('xl/workbook.xml');
        $this->assertStringContainsString("<definedName name=\"_xlnm.Print_Area\" localSheetId=\"0\">'Bob''s'!\$A\$1:\$D\$20</definedName>", $wb);
        $this->assertStringContainsString("'Bob''s'!\$A:\$A,'Bob''s'!\$1:\$2", $wb);
        $this->assertStringContainsString('<definedName name="Rate">', $wb);
        $sheet = $this->part('xl/worksheets/sheet1.xml');
        $this->assertStringContainsString('<pageSetUpPr fitToPage="1"/>', $sheet);
        $this->assertStringContainsString('<pageSetup fitToWidth="1" fitToHeight="0" orientation="landscape"/>', $sheet);
        $this->assertStringContainsString('<oddFooter>&amp;P of &amp;N</oddFooter>', $sheet);
    }

    public function testSheetNameRules(): void
    {
        $book = Writer::toFile($this->path);
        $book->addSheet('One');
        foreach (['one', '', str_repeat('x', 32), 'a/b', "'x", 'a[1]'] as $bad) {
            try {
                $book->addSheet($bad);
                $this->fail("accepted \"{$bad}\"");
            } catch (\InvalidArgumentException) {
                $this->addToAssertionCount(1);
            }
        }
        $book->close();
    }

    public function testStreamsToAnyStreamWithoutSeeking(): void
    {
        $sock = fopen('php://temp', 'w+b');
        $book = Writer::toStream($sock, new WriterOptions(timestamp: 1_700_000_000));
        $book->addSheet('S')->addRow(['x']);
        $book->close();
        $this->assertTrue(is_resource($sock), 'a stream we do not own stays open');
        rewind($sock);
        file_put_contents($this->path, stream_get_contents($sock));
        $this->assertWellFormedPackage();
    }

    public function testManyRowsKeepMemoryFlat(): void
    {
        $book = Writer::toFile($this->path, new WriterOptions(compression: 1));
        $s = $book->addSheet('S');
        $row = ['text value', 12345, 3.14, 'more text', true];
        for ($i = 0; $i < 20000; $i++) {
            $s->addRow($row);
        }
        $before = memory_get_usage();
        for ($i = 0; $i < 200000; $i++) {
            $s->addRow($row);
        }
        $growth = memory_get_usage() - $before;
        $book->close();

        $this->assertLessThan(2_000_000, $growth, 'rows must not accumulate in memory');
        $this->assertSame(220000, $s->currentRow());
    }

    public function testRejectsUnsupportedValues(): void
    {
        $s = Writer::toFile($this->path)->addSheet('S');
        $this->expectException(\InvalidArgumentException::class);
        $s->addRow([new \stdClass()]);
    }

    public function testDocumentProperties(): void
    {
        $book = Writer::toFile($this->path)->properties(new DocumentProperties(title: 'T & T', creator: 'Me', created: new DateTimeImmutable('2026-01-02 03:04:05 UTC')));
        $book->addSheet('S');
        $book->close();
        $core = $this->part('docProps/core.xml');
        $this->assertStringContainsString('<dc:title>T &amp; T</dc:title>', $core);
        $this->assertStringContainsString('2026-01-02T03:04:05Z', $core);
    }

    public function testStyleDetails(): void
    {
        $book = Writer::toFile($this->path);
        $book->addSheet('S')->addRow(['x'], Style::new()->font('Arial', 9)->italic()->align(HAlign::Right)->wrap()->indent(2)->locked(false));
        $book->close();
        $styles = $this->part('xl/styles.xml');
        $this->assertStringContainsString('<name val="Arial"/>', $styles);
        $this->assertStringContainsString('<alignment horizontal="right" wrapText="1" indent="2"/>', $styles);
        $this->assertStringContainsString('<protection locked="0" hidden="0"/>', $styles);
    }
}
