<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Support;

/**
 * Finds the cell references in a formula and lets a callback rewrite them.
 * Text in quotes, structured references and references into other workbooks
 * are left alone.
 *
 * An endpoint is ['ca' => absolute column, 'c' => column or null, 'ra' => absolute row, 'r' => row or null];
 * a whole column has no row and a whole row has no column.
 *
 * @internal
 *
 * @phpstan-type Endpoint array{ca: bool, c: ?int, ra: bool, r: ?int}
 */
final class FormulaRefs
{
    private const PATTERN = '/"(?:[^"]|"")*"|(?<![\p{L}\p{N}_.])(?:(\'(?:[^\']|\'\')+\'|(?:\[[^\]]+\])?[\p{L}_\\\\][\p{L}\p{N}_.]*)!)?(\$?[A-Za-z]{1,3}\$?[0-9]+(?::\$?[A-Za-z]{1,3}\$?[0-9]+)?|\$?[0-9]+:\$?[0-9]+|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3})(?![\p{L}\p{N}_.(\[!])|\[[^\]]*\]/u';

    /**
     * Rewrites every reference. The callback gets the sheet the reference
     * names (null when it names none) and its endpoints, and returns the new
     * endpoints, or null when the reference no longer exists.
     *
     * @param \Closure(?string, list<Endpoint>): (list<Endpoint>|null) $fn
     */
    public static function map(string $formula, \Closure $fn): string
    {
        return preg_replace_callback(self::PATTERN, static function (array $m) use ($fn): string {
            if (!isset($m[2])) {
                return $m[0];
            }
            $quoted = $m[1];
            $sheet = $quoted === '' ? null : self::unquote($quoted);
            if ($sheet !== null && str_contains($sheet, '[')) {
                return $m[0];
            }
            $eps = self::parse($m[2]);
            if ($eps === null) {
                return $m[0];
            }
            $out = $fn($sheet, $eps);

            return $out === null ? '#REF!' : ($quoted === '' ? '' : $quoted . '!') . self::build($out);
        }, $formula) ?? $formula;
    }

    /**
     * Rewrites a list of ranges such as "A1:B2 D5"; a range the callback
     * drops disappears from the list.
     *
     * @param \Closure(list<Endpoint>): (list<Endpoint>|null) $fn
     */
    public static function mapRanges(string $sqref, \Closure $fn): string
    {
        $out = [];
        foreach (preg_split('/\s+/', trim($sqref), -1, PREG_SPLIT_NO_EMPTY) ?: [] as $token) {
            $eps = self::parse($token);
            $new = $eps === null ? null : $fn($eps);
            if ($new !== null) {
                $out[] = self::build($new);
            }
        }

        return implode(' ', $out);
    }

    /** @return list<Endpoint>|null */
    public static function parse(string $body): ?array
    {
        $parts = explode(':', $body);
        if (count($parts) > 2) {
            return null;
        }
        $out = [];
        foreach ($parts as $part) {
            if (preg_match('/^(\$?)([A-Za-z]*)(\$?)([0-9]*)$/', $part, $m) !== 1 || ($m[2] === '' && $m[4] === '')) {
                return null;
            }
            $row = $m[4] === '' ? null : (int) $m[4];
            if ($row !== null && ($row < 1 || $row > Ref::MAX_ROWS)) {
                return null;
            }
            try {
                $col = $m[2] === '' ? null : Ref::columnIndex($m[2]);
            } catch (\InvalidArgumentException) {
                return null;
            }
            $out[] = $col === null
                ? ['ca' => false, 'c' => null, 'ra' => $m[1] === '$', 'r' => $row]
                : ['ca' => $m[1] === '$', 'c' => $col, 'ra' => $row !== null && $m[3] === '$', 'r' => $row];
        }

        return $out;
    }

    /** @param list<Endpoint> $eps */
    public static function build(array $eps): string
    {
        $parts = [];
        foreach ($eps as $e) {
            $parts[] = ($e['c'] === null ? '' : ($e['ca'] ? '$' : '') . Ref::column($e['c'])) . ($e['r'] === null ? '' : ($e['ra'] ? '$' : '') . $e['r']);
        }

        return implode(':', $parts);
    }

    private static function unquote(string $name): string
    {
        return $name[0] === "'" ? str_replace("''", "'", substr($name, 1, -1)) : $name;
    }
}
