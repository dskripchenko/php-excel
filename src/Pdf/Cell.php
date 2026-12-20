<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Pdf;

use Dskripchenko\PhpExcel\Value\CellError;

/** A cell of a loaded sheet: what it holds and the index of its format. */
final readonly class Cell
{
    public function __construct(
        public int|float|string|bool|CellError|null $value,
        public int $style = 0,
    ) {
    }
}
