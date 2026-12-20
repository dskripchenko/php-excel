<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Tests;

use Dskripchenko\PhpExcel\Drawing\Chart;
use Dskripchenko\PhpExcel\Rule\Conditional;
use Dskripchenko\PhpExcel\Rule\Operator;
use Dskripchenko\PhpExcel\Rule\Validation;
use Dskripchenko\PhpExcel\Support\FormulaRefs;
use Dskripchenko\PhpExcel\Value\Formula;
use Dskripchenko\PhpExcel\Value\Hyperlink;
use Dskripchenko\PhpExcel\Xlsx\Reader;
use Dskripchenko\PhpExcel\Xlsx\Template;
use Dskripchenko\PhpExcel\Xlsx\Writer;
use PHPUnit\Framework\TestCase;
use ZipArchive;

final class RepeatTest extends TestCase
{
    private string $src;
    private string $dst;

    protected function setUp(): void
    {
        $this->src = sys_get_temp_dir() . '/pe-r-' . bin2hex(random_bytes(4)) . '.xlsx';
        $this->dst = sys_get_temp_dir() . '/pe-r-' . bin2hex(random_bytes(4)) . '-out.xlsx';
    }

    protected function tearDown(): void
    {
        @unlink($this->src);
        @unlink($this->dst);
    }

    private function makeTemplate(): void
    {
        $book = Writer::toFile($this->src);
        $book->defineName('Lines', 'Items!$A$2:$D$3');
        $items = $book->addSheet('Items');
        $items->addRow(['Item', 'Qty', 'Price', 'Sum']);
        $items->addRow(['{{name}} ({{_index}})', '{{qty}}', '{{price}}', new Formula('B2*C2*$F$1', 0)]);
        $items->addRow(['Total', null, null, new Formula('SUM(D2:D2)', 0)]);
        $items->addRow(['Check', new Formula('D3+D1', 0), new Formula('Items!D3', 0)]);
        $items->mergeCells('A3:C3');
        $items->conditionalFormat('B2:B2', Conditional::cell(Operator::GreaterThan, 5, null, \Dskripchenko\PhpExcel\Style\Style::new()->bold()));
        $items->validate('B2:B2', Validation::whole(Operator::GreaterThanOrEqual, 0));
        $items->addChart(Chart::column()->series('B2:B2', 'Qty', 'A2:A2'), 'F6');
        $items->autoFilter('A1:D2');
        $book->addSheet('Summary')->addRow([new Formula('Items!D3 + SUM(Items!B2:B2)', 0), new Formula("'Items'!\$D\$3", 0)]);
        $book->close();
    }

    /** @return array<string, string> */
    private function parts(): array
    {
        $zip = new ZipArchive();
        $zip->open($this->dst);
        $out = [];
        for ($i = 0; $i < $zip->numFiles; $i++) {
            $out[(string) $zip->getNameIndex($i)] = (string) $zip->getFromIndex($i);
        }
        $zip->close();

        return $out;
    }

    /** @return list<array<string, mixed>> */
    private function threeItems(): array
    {
        return [
            ['name' => 'Bolt', 'qty' => 10, 'price' => 1.5],
            ['name' => 'Nut', 'qty' => 20, 'price' => 0.5],
            ['name' => 'Washer', 'qty' => 30, 'price' => 0.25],
        ];
    }

    public function testRepeatsTheRowAndMovesWhatIsBelow(): void
    {
        $this->makeTemplate();
        Template::open($this->src)->repeat('Items', 2, $this->threeItems())->save($this->dst);

        $rows = [];
        foreach (Reader::open($this->dst)->rows('Items') as $n => $row) {
            $rows[$n] = $row;
        }
        self::assertSame('Bolt (1)', $rows[2][0]);
        self::assertSame('Nut (2)', $rows[3][0]);
        self::assertSame('Washer (3)', $rows[4][0]);
        self::assertSame(30, $rows[4][1]);
        self::assertSame('Total', $rows[5][0]);
        self::assertSame('Check', $rows[6][0]);
    }

    public function testFormulasFollow(): void
    {
        $this->makeTemplate();
        Template::open($this->src)->repeat('Items', 2, $this->threeItems())->save($this->dst);
        $p = $this->parts();
        $sheet = $p['xl/worksheets/sheet1.xml'];

        self::assertStringContainsString('<f>B2*C2*$F$1</f>', $sheet);
        self::assertStringContainsString('<f>B3*C3*$F$1</f>', $sheet);
        self::assertStringContainsString('<f>B4*C4*$F$1</f>', $sheet);
        self::assertStringContainsString('<f>SUM(D2:D4)</f>', $sheet);
        self::assertStringContainsString('<f>D5+D1</f>', $sheet);
        self::assertStringContainsString('<f>Items!D5</f>', $sheet);
        self::assertStringContainsString('<f>Items!D5 + SUM(Items!B2:B4)</f>', $p['xl/worksheets/sheet2.xml']);
        self::assertStringContainsString("<f>'Items'!\$D\$5</f>", $p['xl/worksheets/sheet2.xml']);
        self::assertStringContainsString('Items!$A$2:$D$5', $p['xl/workbook.xml']);
    }

    public function testStructuresFollow(): void
    {
        $this->makeTemplate();
        Template::open($this->src)->repeat('Items', 2, $this->threeItems())->save($this->dst);
        $p = $this->parts();
        $sheet = $p['xl/worksheets/sheet1.xml'];

        self::assertStringContainsString('sqref="B2:B4"', $sheet);
        self::assertStringContainsString('<autoFilter ref="A1:D4"', $sheet);
        self::assertStringContainsString('<mergeCell ref="A5:C5"/>', $sheet);
        self::assertStringContainsString('<mergeCells count="1">', $sheet);
        self::assertStringContainsString('<xdr:row>7</xdr:row>', $p['xl/drawings/drawing1.xml']);
        self::assertStringContainsString("'Items'!\$B\$2:\$B\$4", $p['xl/charts/chart1.xml']);
        self::assertStringContainsString("'Items'!\$A\$2:\$A\$4", $p['xl/charts/chart1.xml']);
    }

    public function testMergesInsideTheTemplateRowAreRepeated(): void
    {
        $book = Writer::toFile($this->src);
        $sheet = $book->addSheet('S');
        $sheet->addRow(['head']);
        $sheet->addRow(['{{a}}', null, '{{b}}', new Hyperlink('https://example.com', 'x')]);
        $sheet->mergeCells('A2:B2');
        $sheet->addRow(['foot']);
        $book->close();

        Template::open($this->src)->repeat('S', 2, [['a' => 1, 'b' => 2], ['a' => 3, 'b' => 4]])->save($this->dst);
        $xml = $this->parts()['xl/worksheets/sheet1.xml'];

        self::assertStringContainsString('<mergeCell ref="A2:B2"/>', $xml);
        self::assertStringContainsString('<mergeCell ref="A3:B3"/>', $xml);
        self::assertStringContainsString('<mergeCells count="2">', $xml);
        self::assertStringContainsString('<hyperlink ref="D2"', $xml);
        self::assertStringContainsString('<hyperlink ref="D3"', $xml);
        self::assertSame(2, substr_count($xml, '<hyperlink '));
    }

    public function testNoItemsRemoveTheRow(): void
    {
        $this->makeTemplate();
        Template::open($this->src)->repeat('Items', 2, [])->save($this->dst);
        $p = $this->parts();
        $sheet = $p['xl/worksheets/sheet1.xml'];

        $rows = [];
        foreach (Reader::open($this->dst)->rows('Items') as $n => $row) {
            $rows[$n] = $row[0];
        }
        self::assertSame([1 => 'Item', 2 => 'Total', 3 => 'Check'], $rows);
        self::assertStringContainsString('<f>SUM(#REF!)</f>', $sheet);
        self::assertStringContainsString('<f>D2+D1</f>', $sheet);
        self::assertStringNotContainsString('conditionalFormatting', $sheet);
    }

    public function testNestedValuesAndOtherOperationsSeeTheNewLayout(): void
    {
        $this->makeTemplate();
        Template::open($this->src)
            ->repeat('Items', 2, [['name' => 'A', 'qty' => 1, 'price' => 2], ['name' => 'B', 'qty' => 2, 'price' => 3]])
            ->set('Items', 'A4', 'Grand total')
            ->save($this->dst);

        $rows = [];
        foreach (Reader::open($this->dst)->rows('Items') as $n => $row) {
            $rows[$n] = $row[0];
        }
        self::assertSame('Grand total', $rows[4]);
        self::assertSame('Check', $rows[5]);
    }

    public function testNestedArraysUseDottedNames(): void
    {
        $book = Writer::toFile($this->src);
        $book->addSheet('S')->addRow(['{{user.name}}', '{{user.tags.0}}']);
        $book->close();

        Template::open($this->src)->repeat('S', 1, [['user' => ['name' => 'Ann', 'tags' => ['x']]]])->save($this->dst);

        foreach (Reader::open($this->dst)->rows('S') as $row) {
            self::assertSame(['Ann', 'x'], $row);
        }
    }

    public function testSharedFormulasAreUnsharedBeforeTheyMove(): void
    {
        $book = Writer::toFile($this->src);
        $sheet = $book->addSheet('S');
        $sheet->addRow(['{{v}}', new Formula('A1*2', 0)]);
        $sheet->addRow([5, new Formula('A2*2', 0)]);
        $sheet->addRow([6, new Formula('A3*2', 0)]);
        $book->close();
        $this->patchSheet(static fn (string $xml): string => (string) preg_replace(
            ['~<f>A2\*2</f>~', '~<f>A3\*2</f>~', '~<f>A1\*2</f>~'],
            ['<f t="shared" si="0"/>', '<f t="shared" si="0"/>', '<f t="shared" ref="B1:B3" si="0">A1*2</f>'],
            $xml,
        ));

        Template::open($this->src)->repeat('S', 1, [['v' => 1], ['v' => 2]])->save($this->dst);
        $xml = $this->parts()['xl/worksheets/sheet1.xml'];

        self::assertStringNotContainsString('shared', $xml);
        foreach (['A1*2', 'A2*2', 'A3*2', 'A4*2'] as $f) {
            self::assertStringContainsString('<f>' . $f . '</f>', $xml);
        }
    }

    public function testASheetWithATableIsRefused(): void
    {
        $book = Writer::toFile($this->src);
        $book->addSheet('S')->addRow(['{{v}}']);
        $book->close();
        $this->patchSheet(static fn (string $xml): string => str_replace('</worksheet>', '<tableParts count="1"><tablePart r:id="rId9"/></tableParts></worksheet>', $xml));

        $this->expectException(\InvalidArgumentException::class);
        Template::open($this->src)->repeat('S', 1, [['v' => 1]])->save($this->dst);
    }

    public function testAMergeThroughTheTemplateRowIsRefused(): void
    {
        $book = Writer::toFile($this->src);
        $sheet = $book->addSheet('S');
        $sheet->addRow(['a', 'b']);
        $sheet->addRow(['{{v}}']);
        $sheet->mergeCells('A1:A2');
        $book->close();

        $this->expectException(\InvalidArgumentException::class);
        Template::open($this->src)->repeat('S', 2, [['v' => 1]])->save($this->dst);
    }

    public function testRejectsAMissingRowAndBadItems(): void
    {
        $this->makeTemplate();
        try {
            Template::open($this->src)->repeat('Items', 40, [['a' => 1]])->save($this->dst);
            self::fail('A missing row should be refused.');
        } catch (\InvalidArgumentException) {
        }
        $this->expectException(\InvalidArgumentException::class);
        Template::open($this->src)->repeat('Items', 2, ['not an array']);
    }

    public function testReferencesAreRewrittenByPosition(): void
    {
        $shift = static fn (string $f): string => FormulaRefs::map($f, static function (?string $q, array $eps): array {
            foreach ($eps as $k => $e) {
                if ($e['r'] !== null) {
                    $eps[$k]['r'] = $e['r'] + 10;
                }
            }

            return $eps;
        });

        self::assertSame('A11+$B$12+SUM(C11:D13)', $shift('A1+$B$2+SUM(C1:D3)'));
        self::assertSame('"A1 text"&A11', $shift('"A1 text"&A1'));
        self::assertSame('LOG10(A11)+Sheet2!B12+\'My Sheet\'!C13', $shift('LOG10(A1)+Sheet2!B2+\'My Sheet\'!C3'));
        self::assertSame('SUM(11:12)+SUM(A:A)', $shift('SUM(1:2)+SUM(A:A)'));
        self::assertSame('Table1[Q1]+Rate+Tax_2024', $shift('Table1[Q1]+Rate+Tax_2024'));
        self::assertSame("[1]Sheet1!A1+'[book.xlsx]S'!A1", $shift("[1]Sheet1!A1+'[book.xlsx]S'!A1"));
    }

    /** @param \Closure(string): string $change */
    private function patchSheet(\Closure $change): void
    {
        $zip = new ZipArchive();
        $zip->open($this->src);
        $zip->addFromString('xl/worksheets/sheet1.xml', $change((string) $zip->getFromName('xl/worksheets/sheet1.xml')));
        $zip->close();
    }
}
