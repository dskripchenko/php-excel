<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Tests\Pdf;

use Dskripchenko\PhpExcel\Page\PageSetup;
use Dskripchenko\PhpExcel\Style\NumberFormat;
use Dskripchenko\PhpExcel\Style\Style;
use Dskripchenko\PhpExcel\Xlsx\SheetOptions;
use Dskripchenko\PhpExcel\Xlsx\Writer;
use Dskripchenko\PhpExcel\Xlsx\WriterOptions;

/** Builds the workbooks the print tests read. */
trait MakesWorkbooks
{
    /** @var list<string> */
    private array $files = [];

    protected function tearDown(): void
    {
        foreach ($this->files as $file) {
            @unlink($file);
        }
        parent::tearDown();
    }

    /** @param callable(Writer): void $build */
    private function workbook(callable $build): string
    {
        $path = tempnam(sys_get_temp_dir(), 'pxp') ?: throw new \RuntimeException('No temp file.');
        $this->files[] = $path;
        $book = Writer::toFile($path, new WriterOptions(timestamp: 1_700_000_000));
        $build($book);
        $book->close();

        return $path;
    }

    private function sales(): string
    {
        return $this->workbook(function (Writer $book): void {
            $head = Style::new()->bold()->color('FFFFFF')->background('1F4E78');
            $sheet = $book->addSheet('Sales', SheetOptions::new()
                ->column('A', 20)
                ->column('B', 14, Style::new()->format(NumberFormat::THOUSANDS_DECIMAL))
                ->column('C', 12, null, true)
                ->page(PageSetup::new()->landscape()->repeat('1:1')->header('&L&F&R&A')->footer('&P of &N')));
            $sheet->addRow(['Region', 'Total', 'Hidden'], $head);
            $sheet->addRow(['North', 1234.5, 'x']);
            $sheet->addRow(['Центр', 99.999, 'y']);
            $sheet->addRow(['Merged title', null, null]);
            $sheet->mergeCells('A4:B4');
            $book->addSheet('Notes')->addRow(['A note']);
            $book->addSheet('Quiet', SheetOptions::new()->hidden())->addRow(['hidden sheet']);
        });
    }
}
