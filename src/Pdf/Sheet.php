<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Pdf;

use Dskripchenko\PhpExcel\Page\PageSetup;

/**
 * A worksheet held in memory with everything printing needs. Rows and columns
 * are 1-based.
 */
final class Sheet
{
    /**
     * @param array<int, array<int, Cell>> $cells Row, then column.
     * @param array<int, float> $columnWidths Column to width in characters.
     * @param array<int, float> $rowHeights Row to height in points, for rows with their own height.
     * @param array<int, true> $hiddenColumns
     * @param array<int, true> $hiddenRows
     * @param list<array{0: int, 1: int, 2: int, 3: int}> $merges [firstRow, firstColumn, lastRow, lastColumn]
     * @param list<Rule> $rules Conditional formatting rules.
     */
    public function __construct(
        public readonly string $name,
        public readonly bool $hidden,
        public readonly array $cells,
        public readonly array $columnWidths,
        public readonly float $defaultColumnWidth,
        public readonly array $rowHeights,
        public readonly float $defaultRowHeight,
        public readonly array $hiddenColumns,
        public readonly array $hiddenRows,
        public readonly array $merges,
        public readonly PageSetup $page,
        public readonly bool $fitToPage,
        public readonly bool $date1904,
        public readonly array $rules = [],
    ) {
    }

    /**
     * The rows and columns that hold something: [firstRow, firstColumn, lastRow, lastColumn], or null for an empty sheet.
     *
     * @return array{0: int, 1: int, 2: int, 3: int}|null
     */
    public function usedRange(): ?array
    {
        $r1 = $c1 = PHP_INT_MAX;
        $r2 = $c2 = 0;
        foreach ($this->cells as $row => $cols) {
            foreach ($cols as $col => $_) {
                $r1 = min($r1, $row);
                $r2 = max($r2, $row);
                $c1 = min($c1, $col);
                $c2 = max($c2, $col);
            }
        }
        foreach ($this->merges as [$a, $b, $c, $d]) {
            $r1 = min($r1, $a);
            $c1 = min($c1, $b);
            $r2 = max($r2, $c);
            $c2 = max($c2, $d);
        }

        return $r2 === 0 ? null : [$r1, $c1, $r2, $c2];
    }
}
