<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Tests;

use DateTimeImmutable;
use Dskripchenko\PhpExcel\Exception\InvalidFileException;
use Dskripchenko\PhpExcel\Style\Style;
use Dskripchenko\PhpExcel\Value\Cell;
use Dskripchenko\PhpExcel\Value\CellError;
use Dskripchenko\PhpExcel\Value\Formula;
use Dskripchenko\PhpExcel\Xlsx\ReadOptions;
use Dskripchenko\PhpExcel\Xlsx\Reader;
use Dskripchenko\PhpExcel\Xlsx\SheetOptions;
use Dskripchenko\PhpExcel\Xlsx\Writer;
use PHPUnit\Framework\TestCase;
use ZipArchive;

final class ReaderTest extends TestCase
{
    private string $path;

    protected function setUp(): void
    {
        $this->path = sys_get_temp_dir() . '/pe-r-' . bin2hex(random_bytes(4)) . '.xlsx';
    }

    protected function tearDown(): void
    {
        @unlink($this->path);
    }

    public function testWrittenValuesComeBack(): void
    {
        $book = Writer::toFile($this->path);
        $s = $book->addSheet('Data');
        $s->addRow(['text', 42, 2.5, true, new DateTimeImmutable('2026-03-01'), new DateTimeImmutable('2026-03-01 13:30:15'), null, 'after gap']);
        $s->addRow([' padded ', "line\nbreak", "cr\rhere", '_x0041_', 'a & <b>', 'юникод 😀']);
        $s->skipRows(2);
        $s->addRow([new Cell('styled', Style::new()->bold()), 0.1 + 0.2, -7, 1.0E+25]);
        $book->addSheet('Second')->addRow([1]);
        $book->close();

        $r = Reader::open($this->path);
        $this->assertSame(['Data', 'Second'], array_map(static fn ($i) => $i->name, $r->sheets()));
        $rows = iterator_to_array($r->rows('Data'));
        $this->assertSame([1, 2, 5], array_keys($rows));
        $this->assertSame('text', $rows[1][0]);
        $this->assertSame(42, $rows[1][1]);
        $this->assertSame(2.5, $rows[1][2]);
        $this->assertTrue($rows[1][3]);
        $this->assertEquals(new DateTimeImmutable('2026-03-01 00:00:00 UTC'), $rows[1][4]);
        $this->assertEquals(new DateTimeImmutable('2026-03-01 13:30:15 UTC'), $rows[1][5]);
        $this->assertNull($rows[1][6]);
        $this->assertSame('after gap', $rows[1][7]);
        $this->assertSame([' padded ', "line\nbreak", "cr\rhere", '_x0041_', 'a & <b>', 'юникод 😀'], $rows[2]);
        $this->assertSame(['styled', 0.1 + 0.2, -7, 1.0E+25], $rows[5]);
        $this->assertSame([[1]], array_values(iterator_to_array($r->rows(1))));
    }

    public function testErrorValuesRoundTrip(): void
    {
        $book = Writer::toFile($this->path);
        $book->addSheet('E')->addRow([new CellError('#N/A'), new CellError('#DIV/0!')]);
        $book->close();

        $rows = iterator_to_array(Reader::open($this->path)->rows());
        $this->assertEquals([new CellError('#N/A'), new CellError('#DIV/0!')], $rows[1]);
    }

    public function testAnUnknownErrorValueIsRejected(): void
    {
        $book = Writer::toFile($this->path);
        $this->expectException(\InvalidArgumentException::class);
        $book->addSheet('E')->addRow([new CellError('#WRONG')]);
    }

    public function testFormulasAreReadWithTheirCachedValue(): void
    {
        $book = Writer::toFile($this->path);
        $book->addSheet('S')->addRow([1, 2, new Formula('A1+B1', 3)]);
        $book->close();

        $plain = iterator_to_array(Reader::open($this->path)->rows());
        $this->assertSame([1, 2, 3], $plain[1]);

        $withFormulas = iterator_to_array(Reader::open($this->path, new ReadOptions(formulas: true))->rows());
        $this->assertEquals(new Formula('A1+B1', 3), $withFormulas[1][2]);
    }

    public function testDatesCanBeLeftAsNumbers(): void
    {
        $book = Writer::toFile($this->path);
        $book->addSheet('S')->addRow([new DateTimeImmutable('2026-03-01')]);
        $book->close();

        $rows = iterator_to_array(Reader::open($this->path, new ReadOptions(dates: false))->rows());
        $this->assertSame(46082, $rows[1][0]);
    }

    public function testHandBuiltFileWithSharedStringsAndOddities(): void
    {
        $this->build([
            'sheet' => '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="D1" t="e"><v>#DIV/0!</v></c></row>'
                . '<row r="3"><c r="A3" s="1"><v>1</v></c><c r="B3" s="2"><v>0.5</v></c><c r="C3" t="inlineStr"><is><r><t>ri</t></r><r><t>ch</t></r></is></c></row>'
                . '<row r="4"><c><v>7</v></c><c><v>8</v></c></row><row r="5"/>',
            'shared' => '<si><t>plain</t></si><si><r><t>rich </t></r><r><rPr><b/></rPr><t>text</t></r><rPh><t>PHON</t></rPh></si>',
            'numFmts' => '<numFmt numFmtId="170" formatCode="[Red]0.00&quot;d&quot;"/><numFmt numFmtId="171" formatCode="[h]:mm"/>',
            'xfs' => '<xf numFmtId="0"/><xf numFmtId="14"/><xf numFmtId="171"/><xf numFmtId="170"/>',
        ]);
        $rows = iterator_to_array(Reader::open($this->path)->rows());

        $this->assertSame('plain', $rows[1][0]);
        $this->assertSame('rich text', $rows[1][1]);
        $this->assertNull($rows[1][2]);
        $this->assertEquals(new CellError('#DIV/0!'), $rows[1][3]);
        $this->assertSame(['ri' . 'ch'], [$rows[3][2]]);
        $this->assertEquals(new DateTimeImmutable('1900-01-01 00:00:00 UTC'), $rows[3][0]);
        $this->assertEquals(new DateTimeImmutable('1899-12-30 12:00:00 UTC'), $rows[3][1]);
        $this->assertSame([7, 8], $rows[4]);
        $this->assertArrayNotHasKey(5, $rows);
    }

    public function testDate1904System(): void
    {
        $this->build(['sheet' => '<row r="1"><c r="A1" s="1"><v>1</v></c></row>', 'xfs' => '<xf numFmtId="0"/><xf numFmtId="14"/>', 'date1904' => true]);
        $rows = iterator_to_array(Reader::open($this->path)->rows());
        $this->assertEquals(new DateTimeImmutable('1904-01-02 00:00:00 UTC'), $rows[1][0]);
    }

    public function testRejectsNonWorkbooks(): void
    {
        file_put_contents($this->path, 'not a zip');
        $this->expectException(InvalidFileException::class);
        Reader::open($this->path);
    }

    public function testRejectsDoctype(): void
    {
        $this->build(['sheet' => '<row r="1"><c r="A1"><v>1</v></c></row>', 'doctype' => true]);
        $this->expectException(InvalidFileException::class);
        iterator_to_array(Reader::open($this->path)->rows());
    }

    public function testUnknownSheet(): void
    {
        $book = Writer::toFile($this->path);
        $book->addSheet('A');
        $book->close();
        $this->expectException(\InvalidArgumentException::class);
        iterator_to_array(Reader::open($this->path)->rows('nope'));
    }

    public function testReadsFromAStream(): void
    {
        $book = Writer::toFile($this->path);
        $book->addSheet('A')->addRow(['x']);
        $book->close();
        $h = fopen($this->path, 'rb');
        $rows = iterator_to_array(Reader::fromStream($h)->rows());
        $this->assertSame([[ 'x' ]], array_values($rows));
    }

    public function testLargeFileReadsWithFlatMemory(): void
    {
        $book = Writer::toFile($this->path);
        $s = $book->addSheet('S', SheetOptions::new());
        for ($i = 1; $i <= 100000; $i++) {
            $s->addRow(["row {$i}", $i, $i / 7]);
        }
        $book->close();

        $r = Reader::open($this->path);
        $count = 0;
        $peak0 = memory_get_usage();
        $peak = 0;
        foreach ($r->rows() as $n => $cells) {
            $count++;
            $peak = max($peak, memory_get_usage() - $peak0);
            if ($n === 100000) {
                $this->assertSame('row 100000', $cells[0]);
            }
        }
        $this->assertSame(100000, $count);
        $this->assertLessThan(2_000_000, $peak);
    }

    /**
     * @param array{sheet: string, shared?: string, numFmts?: string, xfs?: string, date1904?: bool, doctype?: bool} $p
     */
    private function build(array $p): void
    {
        $z = new ZipArchive();
        $z->open($this->path, ZipArchive::CREATE | ZipArchive::OVERWRITE);
        $ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
        $z->addFromString('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
        $z->addFromString('xl/workbook.xml', "<workbook {$ns} xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
            . (($p['date1904'] ?? false) ? '<workbookPr date1904="1"/>' : '') . '<sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>');
        $z->addFromString('xl/_rels/workbook.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            . '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
            . '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="/xl/styles.xml"/>'
            . '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>');
        $z->addFromString('xl/styles.xml', "<styleSheet {$ns}>" . (isset($p['numFmts']) ? '<numFmts>' . $p['numFmts'] . '</numFmts>' : '')
            . '<cellXfs>' . ($p['xfs'] ?? '<xf numFmtId="0"/>') . '</cellXfs></styleSheet>');
        $z->addFromString('xl/sharedStrings.xml', "<sst {$ns}>" . ($p['shared'] ?? '') . '</sst>');
        $doctype = ($p['doctype'] ?? false) ? '<!DOCTYPE worksheet [<!ENTITY x "y">]>' : '';
        $z->addFromString('xl/worksheets/sheet1.xml', $doctype . "<worksheet {$ns}><sheetData>" . $p['sheet'] . '</sheetData></worksheet>');
        $z->close();
    }
}
