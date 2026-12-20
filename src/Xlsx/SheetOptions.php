<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Xlsx;

use Dskripchenko\PhpExcel\Page\PageSetup;
use Dskripchenko\PhpExcel\Style\Color;
use Dskripchenko\PhpExcel\Style\Style;
use Dskripchenko\PhpExcel\Support\Ref;
use InvalidArgumentException;

/**
 * What a sheet needs before its first row: the part of the file that precedes
 * the data. Everything that can follow the rows (merged cells, filters,
 * validation) is set on the {@see SheetWriter} instead.
 */
final class SheetOptions
{
    public const STATE_VISIBLE = 'visible';
    public const STATE_HIDDEN = 'hidden';

    /** @var array<int, array{max: int, width: ?float, style: ?Style, hidden: bool}> keyed by first column */
    private array $columns = [];
    private int $freezeRows = 0;
    private int $freezeColumns = 0;
    private bool $gridlines = true;
    private bool $headings = true;
    private int $zoom = 100;
    private ?string $tabColor = null;
    private bool $rightToLeft = false;
    private string $state = self::STATE_VISIBLE;
    private ?float $defaultRowHeight = null;
    private ?float $defaultColumnWidth = null;
    private PageSetup $page;
    private ?SheetProtection $protection = null;

    public function __construct()
    {
        $this->page = new PageSetup();
    }

    public static function new(): self
    {
        return new self();
    }

    /**
     * Width in characters of the default font, a style for the empty cells of
     * the column, or both. $toColumn makes it a range of columns.
     */
    public function column(int|string $column, ?float $width = null, ?Style $style = null, bool $hidden = false, int|string|null $toColumn = null): self
    {
        $from = Ref::toColumnIndex($column);
        $to = $toColumn === null ? $from : Ref::toColumnIndex($toColumn);
        if ($to < $from) {
            throw new InvalidArgumentException('The last column of a range cannot precede the first.');
        }
        if ($width !== null && ($width < 0 || $width > 255)) {
            throw new InvalidArgumentException('Column width must be between 0 and 255 characters.');
        }
        $c = clone $this;
        $c->columns[$from] = ['max' => $to, 'width' => $width, 'style' => $style, 'hidden' => $hidden];
        ksort($c->columns);

        return $c;
    }

    /** Keeps the first $rows rows and $columns columns in view while the rest scrolls. */
    public function freeze(int $rows = 0, int $columns = 0): self
    {
        if ($rows < 0 || $columns < 0 || $rows >= Ref::MAX_ROWS || $columns >= Ref::MAX_COLUMNS) {
            throw new InvalidArgumentException('Invalid freeze position.');
        }
        $c = clone $this;
        $c->freezeRows = $rows;
        $c->freezeColumns = $columns;

        return $c;
    }

    public function gridlines(bool $show): self
    {
        $c = clone $this;
        $c->gridlines = $show;

        return $c;
    }

    public function headings(bool $show): self
    {
        $c = clone $this;
        $c->headings = $show;

        return $c;
    }

    public function zoom(int $percent): self
    {
        if ($percent < 10 || $percent > 400) {
            throw new InvalidArgumentException('Zoom must be between 10 and 400.');
        }
        $c = clone $this;
        $c->zoom = $percent;

        return $c;
    }

    public function tabColor(?string $color): self
    {
        $c = clone $this;
        $c->tabColor = $color === null ? null : Color::normalize($color);

        return $c;
    }

    public function rightToLeft(bool $on = true): self
    {
        $c = clone $this;
        $c->rightToLeft = $on;

        return $c;
    }

    public function hidden(bool $on = true): self
    {
        $c = clone $this;
        $c->state = $on ? self::STATE_HIDDEN : self::STATE_VISIBLE;

        return $c;
    }

    public function defaultRowHeight(?float $points): self
    {
        if ($points !== null && ($points <= 0 || $points > 409)) {
            throw new InvalidArgumentException('Row height must be between 0 and 409 points.');
        }
        $c = clone $this;
        $c->defaultRowHeight = $points;

        return $c;
    }

    public function defaultColumnWidth(?float $characters): self
    {
        $c = clone $this;
        $c->defaultColumnWidth = $characters;

        return $c;
    }

    public function page(PageSetup $page): self
    {
        $c = clone $this;
        $c->page = $page;

        return $c;
    }

    /** Locks the sheet; cells styled with locked(false) stay editable. */
    public function protect(?SheetProtection $protection): self
    {
        $c = clone $this;
        $c->protection = $protection;

        return $c;
    }

    public function protection(): ?SheetProtection
    {
        return $this->protection;
    }

    /** @return array<int, array{max: int, width: ?float, style: ?Style, hidden: bool}> */
    public function columns(): array
    {
        return $this->columns;
    }

    public function freezeRows(): int
    {
        return $this->freezeRows;
    }

    public function freezeColumns(): int
    {
        return $this->freezeColumns;
    }

    public function showGridlines(): bool
    {
        return $this->gridlines;
    }

    public function showHeadings(): bool
    {
        return $this->headings;
    }

    public function zoomPercent(): int
    {
        return $this->zoom;
    }

    public function tabColorValue(): ?string
    {
        return $this->tabColor;
    }

    public function isRightToLeft(): bool
    {
        return $this->rightToLeft;
    }

    public function state(): string
    {
        return $this->state;
    }

    public function rowHeight(): ?float
    {
        return $this->defaultRowHeight;
    }

    public function columnWidth(): ?float
    {
        return $this->defaultColumnWidth;
    }

    public function pageSetup(): PageSetup
    {
        return $this->page;
    }
}
