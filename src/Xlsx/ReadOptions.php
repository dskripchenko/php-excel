<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Xlsx;

use DateTimeZone;

final readonly class ReadOptions
{
    /**
     * @param bool $dates Turn numbers in date formats into DateTimeImmutable.
     * @param bool $formulas Give a Formula (with its cached value) where a cell holds one, instead of the value alone.
     * @param DateTimeZone|null $timezone Zone to attach to dates; a sheet stores wall-clock time, so UTC is the default.
     * @param int $maxPartBytes Refuse a part that unpacks larger than this (a guard against zip bombs).
     */
    public function __construct(
        public bool $dates = true,
        public bool $formulas = false,
        public ?DateTimeZone $timezone = null,
        public int $maxPartBytes = 2_147_483_648,
    ) {
    }
}
