<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Tests;

use Dskripchenko\PhpExcel\Rule\Conditional;
use Dskripchenko\PhpExcel\Rule\IconSet;
use Dskripchenko\PhpExcel\Rule\Operator;
use Dskripchenko\PhpExcel\Rule\Validation;
use Dskripchenko\PhpExcel\Style\Style;
use Dskripchenko\PhpExcel\Xlsx\Writer;
use PHPUnit\Framework\TestCase;
use ZipArchive;

final class RulesTest extends TestCase
{
    private string $path;

    protected function setUp(): void
    {
        $this->path = sys_get_temp_dir() . '/pe-rules-' . bin2hex(random_bytes(4)) . '.xlsx';
    }

    protected function tearDown(): void
    {
        @unlink($this->path);
    }

    private function sheetXml(callable $fill): string
    {
        $book = Writer::toFile($this->path);
        $s = $book->addSheet('S');
        $s->addRow(['a', 'b', 'c']);
        $fill($s);
        $book->close();
        $zip = new ZipArchive();
        $zip->open($this->path);
        $xml = (string) $zip->getFromName('xl/worksheets/sheet1.xml');
        $this->styles = (string) $zip->getFromName('xl/styles.xml');

        return $xml;
    }

    private string $styles = '';

    public function testValidations(): void
    {
        $xml = $this->sheetXml(function ($s): void {
            $s->validate('A2:A9', Validation::list(['Open', 'Closed'])->error('Status', 'Pick one.')->prompt('Hint', 'Choose'));
            $s->validate('B2:B9 D2:D9', Validation::whole(Operator::Between, 1, 100));
            $s->validate('C2', Validation::date(Operator::GreaterThan, new \DateTimeImmutable('2026-01-01')));
            $s->validate('C3', Validation::custom('=COUNTIF($A:$A,A3)=1'));
            $s->validate('C4', Validation::listFromRange("Lists!\$A\$1:\$A\$5"));
        });

        $this->assertStringContainsString('<dataValidations count="5">', $xml);
        $this->assertStringContainsString('type="list"', $xml);
        $this->assertStringContainsString('<formula1>"Open,Closed"</formula1>', $xml);
        $this->assertStringContainsString('errorTitle="Status" error="Pick one."', $xml);
        $this->assertStringContainsString('sqref="B2:B9 D2:D9"><formula1>1</formula1><formula2>100</formula2>', $xml);
        $this->assertStringContainsString('operator="greaterThan"', $xml);
        $this->assertStringContainsString('<formula1>46023</formula1>', $xml);
        $this->assertStringContainsString('<formula1>COUNTIF($A:$A,A3)=1</formula1>', $xml);
        $this->assertStringContainsString('<formula1>Lists!$A$1:$A$5</formula1>', $xml);
    }

    public function testValidationInputIsChecked(): void
    {
        $this->expectException(\InvalidArgumentException::class);
        Validation::list(['a,b']);
    }

    public function testBetweenNeedsTwoValues(): void
    {
        $this->expectException(\InvalidArgumentException::class);
        Validation::whole(Operator::Between, 1);
    }

    public function testConditionalFormats(): void
    {
        $red = Style::new()->color('9C0006')->background('FFC7CE');
        $xml = $this->sheetXml(function ($s) use ($red): void {
            $s->conditionalFormat('A2:A9', Conditional::cell(Operator::GreaterThan, 1000, null, $red));
            $s->conditionalFormat('B2:B9', Conditional::colorScale('F8696B', 'FFEB84', '63BE7B'));
            $s->conditionalFormat('C2:C9', Conditional::dataBar());
            $s->conditionalFormat('A2:A9', Conditional::iconSet(IconSet::TrafficLights3));
            $s->conditionalFormat('B2:C9', Conditional::formula('=$B2>$C2', $red));
            $s->conditionalFormat('C2:C9', Conditional::containsText('say "x"', $red)->stopIfTrue());
            $s->conditionalFormat('A2:A9', Conditional::top(3, $red));
            $s->conditionalFormat('A2:A9', Conditional::duplicates($red));
        });

        $this->assertStringContainsString('<cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>1000</formula></cfRule>', $xml);
        $this->assertStringContainsString('<colorScale><cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/><color rgb="FFF8696B"/>', $xml);
        $this->assertStringContainsString('<dataBar>', $xml);
        $this->assertStringContainsString('<iconSet iconSet="3TrafficLights1"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="66"/>', $xml);
        $this->assertStringContainsString('<formula>$B2&gt;$C2</formula>', $xml);
        $this->assertStringContainsString('stopIfTrue="1"', $xml);
        $this->assertStringContainsString('SEARCH("say ""x""",C2)', $xml);
        $this->assertStringContainsString('type="top10"', $xml);
        $this->assertStringContainsString('<dxfs count="1"><dxf><font><color rgb="FF9C0006"/></font><fill>', $this->styles);
    }
}
