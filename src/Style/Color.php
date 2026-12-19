<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Style;

use InvalidArgumentException;

final class Color
{
    /** Turns "RRGGBB", "#RRGGBB", "RGB" or "AARRGGBB" into the ARGB form the file stores. */
    public static function normalize(string $color): string
    {
        $c = strtoupper(ltrim($color, '#'));
        if (preg_match('/^[0-9A-F]{3}$/', $c) === 1) {
            $c = $c[0] . $c[0] . $c[1] . $c[1] . $c[2] . $c[2];
        }
        if (preg_match('/^[0-9A-F]{6}$/', $c) === 1) {
            return 'FF' . $c;
        }
        if (preg_match('/^[0-9A-F]{8}$/', $c) === 1) {
            return $c;
        }

        throw new InvalidArgumentException("Invalid colour \"{$color}\".");
    }
}
