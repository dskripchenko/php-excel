<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Xlsx;

final readonly class SheetInfo
{
    public function __construct(
        public int $index,
        public string $name,
        public bool $hidden,
        public string $part,
    ) {
    }
}
