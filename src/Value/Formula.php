<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Value;

use InvalidArgumentException;

/**
 * A formula. $cached is the value Excel shows before it recalculates; viewers
 * that do not calculate (previews, parsers) show only that.
 */
final readonly class Formula
{
    public string $expression;

    public function __construct(string $expression, public int|float|string|bool|null $cached = null)
    {
        $expression = ltrim($expression);
        if (str_starts_with($expression, '=')) {
            $expression = substr($expression, 1);
        }
        if ($expression === '') {
            throw new InvalidArgumentException('A formula cannot be empty.');
        }
        $this->expression = $expression;
    }
}
