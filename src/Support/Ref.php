<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Support;

use InvalidArgumentException;

/** A1-style references. Columns and rows are 1-based. */
final class Ref
{
    public const MAX_COLUMNS = 16384;
    public const MAX_ROWS = 1048576;

    /** @var array<int, string> */
    private static array $letters = [];

    public static function column(int $index): string
    {
        if ($index < 1 || $index > self::MAX_COLUMNS) {
            throw new InvalidArgumentException("Column {$index} is outside A..XFD.");
        }
        if (isset(self::$letters[$index])) {
            return self::$letters[$index];
        }
        $n = $index;
        $s = '';
        while ($n > 0) {
            $n--;
            $s = chr(65 + $n % 26) . $s;
            $n = intdiv($n, 26);
        }

        return self::$letters[$index] = $s;
    }

    public static function columnIndex(string $letters): int
    {
        $letters = strtoupper($letters);
        if (preg_match('/^[A-Z]{1,3}$/', $letters) !== 1) {
            throw new InvalidArgumentException("Invalid column \"{$letters}\".");
        }
        $n = 0;
        for ($i = 0, $l = strlen($letters); $i < $l; $i++) {
            $n = $n * 26 + ord($letters[$i]) - 64;
        }
        if ($n > self::MAX_COLUMNS) {
            throw new InvalidArgumentException("Column \"{$letters}\" is outside A..XFD.");
        }

        return $n;
    }

    /** Column as a 1-based index or letters. */
    public static function toColumnIndex(int|string $column): int
    {
        return is_int($column) ? self::checkColumn($column) : self::columnIndex($column);
    }

    public static function cell(int $row, int $column): string
    {
        return self::column($column) . $row;
    }

    /** @return array{0: int, 1: int} [row, column] */
    public static function parseCell(string $ref): array
    {
        if (preg_match('/^\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)$/', $ref, $m) !== 1) {
            throw new InvalidArgumentException("Invalid cell reference \"{$ref}\".");
        }
        $row = (int) $m[2];
        if ($row > self::MAX_ROWS) {
            throw new InvalidArgumentException("Row {$row} is beyond " . self::MAX_ROWS . '.');
        }

        return [$row, self::columnIndex($m[1])];
    }

    /**
     * @return array{0: int, 1: int, 2: int, 3: int} [firstRow, firstColumn, lastRow, lastColumn]
     */
    public static function parseRange(string $range): array
    {
        $parts = explode(':', $range);
        if (count($parts) > 2) {
            throw new InvalidArgumentException("Invalid range \"{$range}\".");
        }
        [$r1, $c1] = self::parseCell($parts[0]);
        [$r2, $c2] = self::parseCell($parts[1] ?? $parts[0]);

        return [min($r1, $r2), min($c1, $c2), max($r1, $r2), max($c1, $c2)];
    }

    public static function range(int $row1, int $col1, int $row2, int $col2): string
    {
        return $row1 === $row2 && $col1 === $col2
            ? self::cell($row1, $col1)
            : self::cell($row1, $col1) . ':' . self::cell($row2, $col2);
    }

    private static function checkColumn(int $column): int
    {
        if ($column < 1 || $column > self::MAX_COLUMNS) {
            throw new InvalidArgumentException("Column {$column} is outside A..XFD.");
        }

        return $column;
    }
}
