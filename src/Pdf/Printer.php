<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Pdf;

use DateTimeImmutable;
use InvalidArgumentException;
use RuntimeException;

/**
 * Prints a workbook to PDF with dskripchenko/php-pdf: each visible sheet is a
 * section with its own paper, orientation, margins, scale, repeated title
 * rows, header and footer, and cells show their values as their number formats
 * say.
 *
 *     Printer::open('report.xlsx')->toFile('report.pdf');
 *
 * Columns never split across pages: a sheet wider than the page is shrunk to
 * fit it. Conditional formats, images, charts and rotated text are not drawn.
 * Without an engine the printer uses the Liberation fonts when
 * dskripchenko/php-pdf-fonts-liberation is installed, which cover Latin,
 * Cyrillic and Greek.
 */
final class Printer
{
    /** @var list<string|int>|null */
    private ?array $only = null;
    private ?object $engine = null;
    private string $title = '';
    private ?DateTimeImmutable $now = null;
    private string $paper = 'A4';

    private function __construct(private readonly Book $book)
    {
        if (!class_exists(\Dskripchenko\PhpPdf\Document::class)) {
            throw new RuntimeException('Printing to PDF needs dskripchenko/php-pdf: composer require dskripchenko/php-pdf');
        }
    }

    public static function open(string $path): self
    {
        $printer = new self(Book::open($path));
        $printer->title = pathinfo($path, PATHINFO_FILENAME);

        return $printer;
    }

    /** @param resource $stream */
    public static function fromStream($stream): self
    {
        return new self(Book::fromStream($stream));
    }

    public static function fromBook(Book $book): self
    {
        return new self($book);
    }

    /** Prints only these sheets, by name or by 0-based position; hidden sheets are skipped unless named here. */
    public function sheets(string|int ...$which): static
    {
        $this->only = array_values($which);

        return $this;
    }

    /** The php-pdf Layout\Engine to lay the pages out with, to choose fonts or compression. */
    public function engine(object $engine): static
    {
        if (!$engine instanceof \Dskripchenko\PhpPdf\Layout\Engine) {
            throw new InvalidArgumentException('The engine must be a Dskripchenko\PhpPdf\Layout\Engine.');
        }
        $this->engine = $engine;

        return $this;
    }

    /** The file name that the &F code of a header or footer prints. */
    public function title(string $title): static
    {
        $this->title = $title;

        return $this;
    }

    /** The moment that the &D and &T codes print; the current time by default. */
    public function at(DateTimeImmutable $now): static
    {
        $this->now = $now;

        return $this;
    }

    /** The paper for sheets that do not name one: "A4" (the default) or "Letter". */
    public function defaultPaper(string $paper): static
    {
        if (!in_array($paper, ['A4', 'Letter'], true)) {
            throw new InvalidArgumentException('The default paper is "A4" or "Letter".');
        }
        $this->paper = $paper;

        return $this;
    }

    public function document(): \Dskripchenko\PhpPdf\Document
    {
        $sections = [];
        foreach ($this->book->sheets() as $position => $sheet) {
            if (!$this->wanted($sheet, $position)) {
                continue;
            }
            $html = new SheetHtml($sheet, $this->book->styles(), $this->paper, $this->measurer());
            if ($html->empty) {
                continue;
            }
            $sections[] = $this->section($sheet, $html);
        }
        if ($sections === []) {
            throw new \UnexpectedValueException('There is nothing to print: the chosen sheets are empty or hidden.');
        }
        $first = array_shift($sections);

        return new \Dskripchenko\PhpPdf\Document($first, ['Title' => $this->title], $sections);
    }

    public function toBytes(): string
    {
        return $this->document()->toBytes($this->engineOrDefault());
    }

    public function toFile(string $path): int
    {
        return $this->document()->toFile($path, $this->engineOrDefault());
    }

    /**
     * @param resource $stream
     * @return int The bytes written.
     */
    public function toStream($stream): int
    {
        return $this->document()->toStream($stream, $this->engineOrDefault());
    }

    private function wanted(Sheet $sheet, int $position): bool
    {
        if ($this->only === null) {
            return !$sheet->hidden;
        }
        foreach ($this->only as $which) {
            if (is_int($which) ? $which === $position : strcasecmp($which, $sheet->name) === 0) {
                return true;
            }
        }

        return false;
    }

    private function section(Sheet $sheet, SheetHtml $html): \Dskripchenko\PhpPdf\Section
    {
        $page = $sheet->page;
        $custom = $html->customPaper();
        $paper = match ($html->paperName) {
            'Letter' => \Dskripchenko\PhpPdf\Style\PaperSize::Letter,
            'Legal' => \Dskripchenko\PhpPdf\Style\PaperSize::Legal,
            'A3' => \Dskripchenko\PhpPdf\Style\PaperSize::A3,
            'A5' => \Dskripchenko\PhpPdf\Style\PaperSize::A5,
            'Executive' => \Dskripchenko\PhpPdf\Style\PaperSize::Executive,
            'Tabloid' => \Dskripchenko\PhpPdf\Style\PaperSize::Tabloid,
            default => \Dskripchenko\PhpPdf\Style\PaperSize::A4,
        };
        $setup = new \Dskripchenko\PhpPdf\Style\PageSetup(
            paperSize: $paper,
            orientation: $html->landscape ? \Dskripchenko\PhpPdf\Style\Orientation::Landscape : \Dskripchenko\PhpPdf\Style\Orientation::Portrait,
            margins: new \Dskripchenko\PhpPdf\Style\PageMargins(
                topPt: $html->marginTop,
                rightPt: $html->marginRight,
                bottomPt: $html->marginBottom,
                leftPt: $html->marginLeft,
            ),
            customDimensionsPt: $custom,
            firstPageNumber: $page->firstPageNumber ?? 1,
            headerDistancePt: $page->marginHeader * 72,
            footerDistancePt: $page->marginFooter * 72,
        );

        $parser = new \Dskripchenko\PhpPdf\Html\HtmlParser(11.0);
        $body = $parser->parse($html->html);
        $header = $page->header !== null ? $parser->parse(HeaderFooter::html($page->header, $sheet->name, $this->title, $this->now ?? new DateTimeImmutable())) : [];
        $footer = $page->footer !== null ? $parser->parse(HeaderFooter::html($page->footer, $sheet->name, $this->title, $this->now ?? new DateTimeImmutable())) : [];

        return new \Dskripchenko\PhpPdf\Section($body, $setup, $header, $footer);
    }

    /** @return (\Closure(string, float, bool): float)|null */
    private function measurer(): ?\Closure
    {
        $engine = $this->engineOrDefault();
        $regular = $engine?->defaultFont;
        if ($regular === null) {
            return null;
        }
        $bold = $engine->boldFont ?? $regular;

        return static fn (string $text, float $size, bool $isBold): float => (new \Dskripchenko\PhpPdf\Layout\TextMeasurer($isBold ? $bold : $regular, $size, false))->widthPt($text);
    }

    private function engineOrDefault(): ?\Dskripchenko\PhpPdf\Layout\Engine
    {
        if ($this->engine instanceof \Dskripchenko\PhpPdf\Layout\Engine) {
            return $this->engine;
        }
        $provider = \Dskripchenko\PhpPdfFontsLiberation\LiberationFontProvider::class;
        if (!class_exists($provider)) {
            return null;
        }
        $fonts = new $provider();
        $regular = $fonts->resolve('LiberationSans-Regular');
        $bold = $fonts->resolve('LiberationSans-Bold');
        $italic = $fonts->resolve('LiberationSans-Italic');
        $boldItalic = $fonts->resolve('LiberationSans-BoldItalic');
        if ($regular === null) {
            return null;
        }

        return new \Dskripchenko\PhpPdf\Layout\Engine(
            defaultFont: new \Dskripchenko\PhpPdf\Pdf\PdfFont($regular),
            defaultFontSizePt: 11.0,
            boldFont: $bold === null ? null : new \Dskripchenko\PhpPdf\Pdf\PdfFont($bold),
            italicFont: $italic === null ? null : new \Dskripchenko\PhpPdf\Pdf\PdfFont($italic),
            boldItalicFont: $boldItalic === null ? null : new \Dskripchenko\PhpPdf\Pdf\PdfFont($boldItalic),
            fontProvider: $fonts,
        );
    }

}
