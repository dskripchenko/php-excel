<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Page;

use Dskripchenko\PhpExcel\Support\Ref;
use InvalidArgumentException;

/**
 * How a sheet prints. Margins are in inches. Header and footer text takes
 * Excel's codes: &L &C &R pick the section, &P the page, &N the page count,
 * &D the date, &F the file name, &A the sheet name.
 */
final readonly class PageSetup
{
    public function __construct(
        public ?Orientation $orientation = null,
        public ?PaperSize $paper = null,
        public ?int $fitToWidth = null,
        public ?int $fitToHeight = null,
        public ?int $scale = null,
        public float $marginLeft = 0.7,
        public float $marginRight = 0.7,
        public float $marginTop = 0.75,
        public float $marginBottom = 0.75,
        public float $marginHeader = 0.3,
        public float $marginFooter = 0.3,
        public bool $centerHorizontally = false,
        public bool $centerVertically = false,
        public bool $gridlines = false,
        public bool $headings = false,
        public ?string $header = null,
        public ?string $footer = null,
        public ?string $printArea = null,
        public ?string $titleRows = null,
        public ?string $titleColumns = null,
        public ?int $firstPageNumber = null,
    ) {
        if ($scale !== null && ($scale < 10 || $scale > 400)) {
            throw new InvalidArgumentException('Scale must be between 10 and 400.');
        }
        if ($scale !== null && ($fitToWidth !== null || $fitToHeight !== null)) {
            throw new InvalidArgumentException('Use either a scale or fit-to pages, not both.');
        }
        foreach ([$fitToWidth, $fitToHeight] as $pages) {
            if ($pages !== null && ($pages < 0 || $pages > 32767)) {
                throw new InvalidArgumentException('Fit-to pages must be between 0 and 32767.');
            }
        }
        if ($printArea !== null) {
            Ref::parseRange($printArea);
        }
        if ($titleRows !== null && preg_match('/^[1-9][0-9]*(:[1-9][0-9]*)?$/', $titleRows) !== 1) {
            throw new InvalidArgumentException('Title rows look like "1" or "1:2".');
        }
        if ($titleColumns !== null && preg_match('/^[A-Za-z]{1,3}(:[A-Za-z]{1,3})?$/', $titleColumns) !== 1) {
            throw new InvalidArgumentException('Title columns look like "A" or "A:B".');
        }
    }

    public static function new(): self
    {
        return new self();
    }

    public function landscape(): self
    {
        return $this->with(orientation: Orientation::Landscape);
    }

    public function portrait(): self
    {
        return $this->with(orientation: Orientation::Portrait);
    }

    public function paper(PaperSize $paper): self
    {
        return $this->with(paper: $paper);
    }

    /** Shrinks the print to the given pages across and down; 0 leaves that direction free. */
    public function fitTo(int $width = 1, int $height = 0): self
    {
        return $this->with(fitToWidth: $width, fitToHeight: $height, scale: null);
    }

    public function scale(int $percent): self
    {
        return $this->with(scale: $percent, fitToWidth: null, fitToHeight: null);
    }

    public function margins(float $left, float $right, float $top, float $bottom, ?float $header = null, ?float $footer = null): self
    {
        return $this->with(
            marginLeft: $left,
            marginRight: $right,
            marginTop: $top,
            marginBottom: $bottom,
            marginHeader: $header ?? $this->marginHeader,
            marginFooter: $footer ?? $this->marginFooter,
        );
    }

    public function center(bool $horizontally = true, bool $vertically = false): self
    {
        return $this->with(centerHorizontally: $horizontally, centerVertically: $vertically);
    }

    public function printGridlines(bool $on = true): self
    {
        return $this->with(gridlines: $on);
    }

    public function printHeadings(bool $on = true): self
    {
        return $this->with(headings: $on);
    }

    public function header(?string $text): self
    {
        return $this->with(header: $text);
    }

    public function footer(?string $text): self
    {
        return $this->with(footer: $text);
    }

    public function printArea(?string $range): self
    {
        return $this->with(printArea: $range);
    }

    /** Rows ("1:1") and columns ("A:A") repeated on every page. */
    public function repeat(?string $rows = null, ?string $columns = null): self
    {
        return $this->with(titleRows: $rows, titleColumns: $columns);
    }

    public function firstPageNumber(?int $number): self
    {
        return $this->with(firstPageNumber: $number);
    }

    public function fitsPages(): bool
    {
        return $this->fitToWidth !== null || $this->fitToHeight !== null;
    }

    private function with(mixed ...$changes): self
    {
        return new self(...[...get_object_vars($this), ...$changes]);
    }
}
