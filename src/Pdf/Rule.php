<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Pdf;

/** A conditional formatting rule as the file holds it. */
final readonly class Rule
{
    /**
     * @param list<array{0: int, 1: int, 2: int, 3: int}> $ranges
     * @param list<string> $formulas
     * @param list<array{0: string, 1: ?string}> $stops Colour scale stops: [cfvo type, value].
     * @param list<string> $colors Colour scale colours, RRGGBB.
     */
    public function __construct(
        public string $type,
        public array $ranges,
        public int $priority,
        public bool $stop,
        public ?int $dxf,
        public ?string $operator,
        public array $formulas,
        public ?string $text,
        public int $rank,
        public bool $percent,
        public bool $bottom,
        public bool $above,
        public bool $equalAverage,
        public array $stops,
        public array $colors,
    ) {
    }
}
