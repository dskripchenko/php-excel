<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Xlsx;

use Dskripchenko\PhpExcel\Support\ExcelDate;
use Dskripchenko\PhpExcel\Support\Xml;
use Dskripchenko\PhpExcel\Value\CellError;
use Dskripchenko\PhpExcel\Value\Formula;

/** The XML of a single cell, shared by the streaming writer and the template editor. */
final class CellXml
{
    public const MAX_STRING = 32767;

    /**
     * A cell for any plain value. $s is the style attribute (' s="3"' or ''); $dateStyle
     * gives the style index a date needs, given whether it carries a time.
     *
     * @param \Closure(bool): int $dateStyle
     */
    public static function encode(string $ref, mixed $value, string $s, \Closure $dateStyle): string
    {
        if ($value === null || $value === '') {
            return $s === '' ? '' : '<c r="' . $ref . '"' . $s . '/>';
        }

        return match (true) {
            is_string($value) => self::string($ref, $s, $value),
            is_int($value) => '<c r="' . $ref . '"' . $s . '><v>' . $value . '</v></c>',
            is_float($value) => is_nan($value) || is_infinite($value)
                ? '<c r="' . $ref . '"' . $s . ' t="e"><v>#NUM!</v></c>'
                : '<c r="' . $ref . '"' . $s . '><v>' . self::number($value) . '</v></c>',
            is_bool($value) => '<c r="' . $ref . '"' . $s . ' t="b"><v>' . ($value ? 1 : 0) . '</v></c>',
            $value instanceof \DateTimeInterface => '<c r="' . $ref . '" s="' . $dateStyle(ExcelDate::hasTime($value)) . '"><v>'
                . self::number(ExcelDate::toSerial($value)) . '</v></c>',
            $value instanceof Formula => self::formula($ref, $s, $value),
            $value instanceof CellError => self::error($ref, $s, $value),
            $value instanceof \Stringable => self::string($ref, $s, (string) $value),
            default => throw new \InvalidArgumentException('A cell cannot hold a value of type ' . get_debug_type($value) . '.'),
        };
    }

    private const ERRORS = ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#GETTING_DATA'];

    private static function error(string $ref, string $s, CellError $error): string
    {
        if (!in_array($error->code, self::ERRORS, true)) {
            throw new \InvalidArgumentException('"' . $error->code . '" is not an Excel error value.');
        }

        return '<c r="' . $ref . '"' . $s . ' t="e"><v>' . $error->code . '</v></c>';
    }

    /** @param string $s an attribute string such as ' s="3"', or '' */
    public static function string(string $ref, string $s, string $value): string
    {
        if (strlen($value) > self::MAX_STRING) {
            $value = mb_substr($value, 0, self::MAX_STRING);
        }
        $preserve = preg_match('/^\s|\s$/', $value) === 1 ? ' xml:space="preserve"' : '';

        return '<c r="' . $ref . '"' . $s . ' t="inlineStr"><is><t' . $preserve . '>' . Xml::text($value) . '</t></is></c>';
    }

    public static function formula(string $ref, string $s, Formula $f): string
    {
        $cached = $f->cached;
        $t = match (true) {
            is_string($cached) => ' t="str"',
            is_bool($cached) => ' t="b"',
            default => '',
        };
        $v = match (true) {
            $cached === null => '',
            is_bool($cached) => '<v>' . ($cached ? 1 : 0) . '</v>',
            is_float($cached) => '<v>' . self::number($cached) . '</v>',
            default => '<v>' . Xml::text((string) $cached) . '</v>',
        };

        return '<c r="' . $ref . '"' . $s . $t . '><f>' . Xml::text($f->expression) . '</f>' . $v . '</c>';
    }

    public static function number(int|float $v): string
    {
        if (is_int($v)) {
            return (string) $v;
        }
        if (abs($v) < 1e15 && $v == floor($v)) {
            return (string) (int) $v;
        }

        return var_export($v, true);
    }
}
