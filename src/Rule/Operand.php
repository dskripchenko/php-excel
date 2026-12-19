<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Rule;

use DateTimeInterface;
use Dskripchenko\PhpExcel\Support\ExcelDate;
use Dskripchenko\PhpExcel\Support\Xml;
use InvalidArgumentException;

/**
 * The value side of a rule: a number, a date, text, or a formula when the
 * string starts with "=". Text is quoted; a formula is passed as written.
 */
final class Operand
{
    public static function toFormula(mixed $value): string
    {
        return match (true) {
            is_int($value) => (string) $value,
            is_float($value) => is_finite($value) ? rtrim(rtrim(sprintf('%.15F', $value), '0'), '.') : throw new InvalidArgumentException('A rule value must be finite.'),
            is_bool($value) => $value ? 'TRUE' : 'FALSE',
            $value instanceof DateTimeInterface => (string) ExcelDate::toSerial($value),
            is_string($value) && str_starts_with($value, '=') => substr($value, 1),
            is_string($value) => '"' . str_replace('"', '""', $value) . '"',
            default => throw new InvalidArgumentException('Unsupported rule value of type ' . get_debug_type($value) . '.'),
        };
    }

    public static function xml(mixed $value): string
    {
        return Xml::text(self::toFormula($value));
    }
}
