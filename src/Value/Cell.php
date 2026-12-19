<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Value;

use Dskripchenko\PhpExcel\Style\Style;

/** A value with its own style, for a cell that differs from the row's. */
final readonly class Cell
{
    public function __construct(public mixed $value, public ?Style $style = null)
    {
    }
}
