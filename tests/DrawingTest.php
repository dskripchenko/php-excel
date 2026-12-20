<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Tests;

use Dskripchenko\PhpExcel\Drawing\Chart;
use Dskripchenko\PhpExcel\Drawing\Image;
use Dskripchenko\PhpExcel\Xlsx\Reader;
use Dskripchenko\PhpExcel\Xlsx\Writer;
use PHPUnit\Framework\TestCase;

final class DrawingTest extends TestCase
{
    private const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAIAAAADCAYAAAC56t6BAAAAEUlEQVR4nGP4z8Dwn4GBgQEAEBQCAH+fBBAAAAAASUVORK5CYII=';

    private function png(): Image
    {
        return Image::fromBytes((string) base64_decode(self::PNG));
    }

    /** @return array<string, string> */
    private function build(callable $fill): array
    {
        $path = tempnam(sys_get_temp_dir(), 'pxd') ?: '';
        $book = Writer::toFile($path);
        $fill($book);
        $book->close();
        $zip = new \ZipArchive();
        $zip->open($path);
        $parts = [];
        for ($i = 0; $i < $zip->numFiles; $i++) {
            $name = (string) $zip->getNameIndex($i);
            $parts[$name] = (string) $zip->getFromIndex($i);
        }
        $zip->close();
        unlink($path);

        return $parts;
    }

    public function testImageSizeComesFromTheFile(): void
    {
        $image = $this->png();

        self::assertSame(2, $image->width);
        self::assertSame(3, $image->height);
        self::assertSame('png', $image->extension);
    }

    public function testRejectsAnythingButPngJpegAndGif(): void
    {
        $this->expectException(\InvalidArgumentException::class);
        Image::fromBytes('<svg xmlns="http://www.w3.org/2000/svg"/>');
    }

    public function testPlacesAPictureWithItsRelationshipsAndContentType(): void
    {
        $parts = $this->build(function (Writer $book): void {
            $sheet = $book->addSheet('S');
            $sheet->addRow(['a']);
            $sheet->addImage($this->png(), 'C2', 40, null, 5, 6, 'logo');
        });

        self::assertStringContainsString('<drawing r:id="rId1"/>', $parts['xl/worksheets/sheet1.xml']);
        self::assertStringContainsString('Target="../drawings/drawing1.xml"', $parts['xl/worksheets/_rels/sheet1.xml.rels']);
        self::assertStringContainsString('<xdr:col>2</xdr:col><xdr:colOff>' . 5 * 9525, $parts['xl/drawings/drawing1.xml']);
        self::assertStringContainsString('<xdr:row>1</xdr:row>', $parts['xl/drawings/drawing1.xml']);
        self::assertStringContainsString('<xdr:ext cx="' . 40 * 9525 . '" cy="' . 60 * 9525 . '"/>', $parts['xl/drawings/drawing1.xml']);
        self::assertStringContainsString('descr="logo"', $parts['xl/drawings/drawing1.xml']);
        self::assertStringContainsString('Target="../media/image1.png"', $parts['xl/drawings/_rels/drawing1.xml.rels']);
        self::assertSame((string) base64_decode(self::PNG), $parts['xl/media/image1.png']);
        self::assertStringContainsString('<Default Extension="png" ContentType="image/png"/>', $parts['[Content_Types].xml']);
        self::assertStringContainsString('/xl/drawings/drawing1.xml', $parts['[Content_Types].xml']);
    }

    public function testStoresTheSamePictureOnce(): void
    {
        $parts = $this->build(function (Writer $book): void {
            $image = $this->png();
            $book->addSheet('A')->addRow(['x'])->addImage($image, 'A1')->addImage($image, 'D1');
            $book->addSheet('B')->addRow(['y'])->addImage($image, 'A1');
        });

        self::assertArrayHasKey('xl/media/image1.png', $parts);
        self::assertArrayNotHasKey('xl/media/image2.png', $parts);
        self::assertArrayHasKey('xl/drawings/drawing2.xml', $parts);
    }

    public function testChartPartPointsAtTheSheetRange(): void
    {
        $parts = $this->build(function (Writer $book): void {
            $sheet = $book->addSheet('Sales 2024');
            $sheet->addRow(['Region', 'Total']);
            $sheet->addRow(['North', 10]);
            $sheet->addRow(['South', 20]);
            $sheet->addChart(
                Chart::column()->title('Totals')->series('B2:B3', 'Total', 'A2:A3'),
                'D2',
            );
        });

        $chart = $parts['xl/charts/chart1.xml'];
        self::assertStringContainsString("'Sales 2024'!\$B\$2:\$B\$3", $chart);
        self::assertStringContainsString("'Sales 2024'!\$A\$2:\$A\$3", $chart);
        self::assertStringContainsString('<c:barChart>', $chart);
        self::assertStringContainsString('Totals', $chart);
        self::assertStringContainsString('Target="../charts/chart1.xml"', $parts['xl/drawings/_rels/drawing1.xml.rels']);
        self::assertStringContainsString('/xl/charts/chart1.xml', $parts['[Content_Types].xml']);
        self::assertStringContainsString('<c:chart ', $parts['xl/drawings/drawing1.xml']);
        self::assertNotFalse(simplexml_load_string($chart));
        self::assertNotFalse(simplexml_load_string($parts['xl/drawings/drawing1.xml']));
    }

    public function testEveryChartTypeIsWellFormed(): void
    {
        foreach ([Chart::column(), Chart::bar(), Chart::line()->smooth(), Chart::area()->stacked(), Chart::pie(), Chart::doughnut(), Chart::scatter()] as $chart) {
            $xml = $chart->series('B2:B4', 'S', 'A2:A4', 'ff0000', null, [1, 2, null], ['a', 'b', 'c'])->axisTitles('X', 'Y')->legend('bottom')->toXml('S');
            self::assertNotFalse(simplexml_load_string($xml), $chart->type->name);
        }
    }

    public function testRejectsBadInput(): void
    {
        $this->expectException(\InvalidArgumentException::class);
        Chart::column()->series('not a range');
    }

    public function testChartWithoutSeriesCannotBeWritten(): void
    {
        $this->expectException(\LogicException::class);
        $this->build(function (Writer $book): void {
            $book->addSheet('S')->addChart(Chart::pie(), 'A1');
        });
    }

    public function testReaderStillOpensAFileWithDrawings(): void
    {
        $path = tempnam(sys_get_temp_dir(), 'pxd') ?: '';
        $book = Writer::toFile($path);
        $sheet = $book->addSheet('S');
        $sheet->addRow(['a', 1])->addRow(['b', 2]);
        $sheet->addImage($this->png(), 'D1');
        $sheet->addChart(Chart::pie()->series('B1:B2', null, 'A1:A2'), 'D5');
        $book->close();

        $rows = [];
        foreach (Reader::open($path)->rows() as $row) {
            $rows[] = $row;
        }
        unlink($path);

        self::assertSame([['a', 1], ['b', 2]], $rows);
    }
}
