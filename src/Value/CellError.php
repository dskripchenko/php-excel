<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Value;

/** A cell that holds an error, such as #DIV/0! or #N/A. */
final readonly class CellError implements \Stringable
{
    public function __construct(public string $code)
    {
    }

    public function __toString(): string
    {
        return $this->code;
    }
}
