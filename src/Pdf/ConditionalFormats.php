<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Pdf;

use Dskripchenko\PhpExcel\Support\Ref;
use Dskripchenko\PhpExcel\Value\CellError;

/**
 * Works out which cells a sheet's conditional formats change. Cell rules,
 * top and bottom, above and below average, duplicates and uniques, text rules,
 * blanks, errors and colour scales are applied. Rules that need a formula
 * evaluated (expressions), data bars and icon sets are not drawn.
 *
 * @internal
 */
final class ConditionalFormats
{
    /** Largest area a blanks rule scans cell by cell. */
    private const SCAN_LIMIT = 200_000;

    /**
     * @return array<int, array<int, array{fill?: string, color?: string, bold?: bool, italic?: bool, underline?: bool, strike?: bool}>> Row, then column.
     */
    public static function overrides(Sheet $sheet, Styles $styles): array
    {
        $rules = $sheet->rules;
        usort($rules, static fn (Rule $a, Rule $b): int => $a->priority <=> $b->priority);

        /** @var array<int, array<int, array<string, mixed>>> $out */
        $out = [];
        /** @var array<int, array<int, true>> $stopped */
        $stopped = [];
        foreach ($rules as $rule) {
            $hits = self::evaluate($sheet, $rule);
            foreach ($hits as $row => $cols) {
                foreach ($cols as $col => $style) {
                    if (isset($stopped[$row][$col])) {
                        continue;
                    }
                    if ($style === true) {
                        $style = $rule->dxf !== null ? $styles->dxf($rule->dxf) : [];
                    }
                    foreach ($style as $key => $value) {
                        $out[$row][$col][$key] ??= $value;
                    }
                    if ($rule->stop) {
                        $stopped[$row][$col] = true;
                    }
                }
            }
        }

        return $out;
    }

    /**
     * The cells a rule matches: true where the rule's own format applies, or a style where the rule computes one.
     *
     * @return array<int, array<int, true|array<string, mixed>>>
     */
    private static function evaluate(Sheet $sheet, Rule $rule): array
    {
        /** @var array<int, array<int, Cell|null>> $cells */
        $cells = [];
        $scan = in_array($rule->type, ['containsBlanks', 'notContainsBlanks'], true);
        $budget = self::SCAN_LIMIT;
        foreach ($rule->ranges as [$r1, $c1, $r2, $c2]) {
            if ($scan) {
                if (($r2 - $r1 + 1) * ($c2 - $c1 + 1) > $budget) {
                    continue;
                }
                $budget -= ($r2 - $r1 + 1) * ($c2 - $c1 + 1);
                for ($r = $r1; $r <= $r2; $r++) {
                    for ($c = $c1; $c <= $c2; $c++) {
                        $cells[$r][$c] = $sheet->cells[$r][$c] ?? null;
                    }
                }
                continue;
            }
            foreach ($sheet->cells as $r => $row) {
                if ($r < $r1 || $r > $r2) {
                    continue;
                }
                foreach ($row as $c => $cell) {
                    if ($c >= $c1 && $c <= $c2) {
                        $cells[$r][$c] = $cell;
                    }
                }
            }
        }

        $numbers = [];
        foreach ($cells as $r => $row) {
            foreach ($row as $c => $cell) {
                $v = $cell->value ?? null;
                if (is_int($v) || is_float($v)) {
                    $numbers[$r][$c] = (float) $v;
                }
            }
        }

        $hit = [];
        $mark = static function (int $r, int $c) use (&$hit): void {
            $hit[$r][$c] = true;
        };

        switch ($rule->type) {
            case 'cellIs':
                $operands = array_map(static fn (string $f): int|float|string|bool|null => self::operand($sheet, $f), $rule->formulas);
                if ($operands === [] || in_array(null, $operands, true)) {
                    return [];
                }
                foreach ($cells as $r => $row) {
                    foreach ($row as $c => $cell) {
                        $v = $cell?->value;
                        if ($v !== null && !$v instanceof CellError && self::compare($v, (string) $rule->operator, $operands)) {
                            $mark($r, $c);
                        }
                    }
                }
                break;

            case 'top10':
                $sorted = [];
                foreach ($numbers as $row) {
                    foreach ($row as $n) {
                        $sorted[] = $n;
                    }
                }
                if ($sorted === []) {
                    return [];
                }
                $rule->bottom ? sort($sorted) : rsort($sorted);
                $count = $rule->percent ? max(1, (int) floor(count($sorted) * $rule->rank / 100)) : $rule->rank;
                $edge = $sorted[min(count($sorted), max(1, $count)) - 1];
                foreach ($numbers as $r => $row) {
                    foreach ($row as $c => $n) {
                        if ($rule->bottom ? $n <= $edge : $n >= $edge) {
                            $mark($r, $c);
                        }
                    }
                }
                break;

            case 'aboveAverage':
                $all = [];
                foreach ($numbers as $row) {
                    array_push($all, ...array_values($row));
                }
                if ($all === []) {
                    return [];
                }
                $avg = array_sum($all) / count($all);
                foreach ($numbers as $r => $row) {
                    foreach ($row as $c => $n) {
                        $above = $n > $avg || ($rule->equalAverage && $n == $avg);
                        $below = $n < $avg || ($rule->equalAverage && $n == $avg);
                        if ($rule->above ? $above : $below) {
                            $mark($r, $c);
                        }
                    }
                }
                break;

            case 'duplicateValues':
            case 'uniqueValues':
                $seen = [];
                foreach ($cells as $row) {
                    foreach ($row as $cell) {
                        $key = self::key($cell?->value);
                        if ($key !== null) {
                            $seen[$key] = ($seen[$key] ?? 0) + 1;
                        }
                    }
                }
                foreach ($cells as $r => $row) {
                    foreach ($row as $c => $cell) {
                        $key = self::key($cell?->value);
                        if ($key !== null && (($seen[$key] > 1) === ($rule->type === 'duplicateValues'))) {
                            $mark($r, $c);
                        }
                    }
                }
                break;

            case 'containsText':
            case 'notContainsText':
            case 'beginsWith':
            case 'endsWith':
                $needle = mb_strtolower((string) $rule->text);
                if ($needle === '') {
                    return [];
                }
                foreach ($cells as $r => $row) {
                    foreach ($row as $c => $cell) {
                        $v = $cell?->value;
                        if ($v === null || $v instanceof CellError || is_bool($v)) {
                            $text = $v instanceof CellError ? (string) $v : '';
                        } else {
                            $text = mb_strtolower(is_string($v) ? $v : Format::general($v));
                        }
                        $found = match ($rule->type) {
                            'beginsWith' => str_starts_with($text, $needle),
                            'endsWith' => str_ends_with($text, $needle),
                            default => str_contains($text, $needle),
                        };
                        if ($found === ($rule->type !== 'notContainsText')) {
                            $mark($r, $c);
                        }
                    }
                }
                break;

            case 'containsBlanks':
            case 'notContainsBlanks':
                foreach ($cells as $r => $row) {
                    foreach ($row as $c => $cell) {
                        $v = $cell?->value;
                        $blank = $v === null || (is_string($v) && trim($v) === '');
                        if ($blank === ($rule->type === 'containsBlanks')) {
                            $mark($r, $c);
                        }
                    }
                }
                break;

            case 'containsErrors':
            case 'notContainsErrors':
                foreach ($cells as $r => $row) {
                    foreach ($row as $c => $cell) {
                        if (($cell?->value instanceof CellError) === ($rule->type === 'containsErrors')) {
                            $mark($r, $c);
                        }
                    }
                }
                break;

            case 'colorScale':
                return self::scale($rule, $numbers);

            default:
                return [];
        }

        return $hit;
    }

    /**
     * @param array<int, array<int, float>> $numbers
     * @return array<int, array<int, array<string, mixed>>>
     */
    private static function scale(Rule $rule, array $numbers): array
    {
        $all = [];
        foreach ($numbers as $row) {
            array_push($all, ...array_values($row));
        }
        $n = count($rule->colors);
        if ($all === [] || $n < 2 || count($rule->stops) !== $n) {
            return [];
        }
        sort($all);
        $min = $all[0];
        $max = $all[count($all) - 1];

        $points = [];
        foreach ($rule->stops as $i => [$type, $val]) {
            $number = $val !== null && is_numeric($val) ? (float) $val : null;
            $at = match ($type) {
                'min' => $min,
                'max' => $max,
                'num' => $number,
                'percent' => $number === null ? null : $min + ($max - $min) * $number / 100,
                'percentile' => $number === null ? null : self::percentile($all, $number / 100),
                default => $number,
            };
            if ($at === null) {
                return [];
            }
            $points[$i] = $at;
        }

        $out = [];
        foreach ($numbers as $r => $row) {
            foreach ($row as $c => $v) {
                $out[$r][$c] = ['fill' => self::blend($points, $rule->colors, $v)];
            }
        }

        return $out;
    }

    /** @param list<float> $sorted */
    private static function percentile(array $sorted, float $p): float
    {
        $pos = max(0.0, min(1.0, $p)) * (count($sorted) - 1);
        $lo = (int) floor($pos);
        $hi = (int) ceil($pos);

        return $sorted[$lo] + ($sorted[$hi] - $sorted[$lo]) * ($pos - $lo);
    }

    /**
     * @param array<int, float> $points
     * @param list<string> $colors
     */
    private static function blend(array $points, array $colors, float $v): string
    {
        $last = count($colors) - 1;
        if ($v <= $points[0]) {
            return $colors[0];
        }
        if ($v >= $points[$last]) {
            return $colors[$last];
        }
        for ($i = 1; $i <= $last; $i++) {
            if ($v <= $points[$i]) {
                $span = $points[$i] - $points[$i - 1];
                $t = $span > 0 ? ($v - $points[$i - 1]) / $span : 1.0;
                $out = '';
                foreach ([0, 2, 4] as $o) {
                    $a = hexdec(substr($colors[$i - 1], $o, 2));
                    $b = hexdec(substr($colors[$i], $o, 2));
                    $out .= sprintf('%02X', (int) round($a + ($b - $a) * $t));
                }

                return $out;
            }
        }

        return $colors[$last];
    }

    private static function key(int|float|string|bool|CellError|null $v): ?string
    {
        return match (true) {
            $v === null || (is_string($v) && $v === '') => null,
            is_string($v) => 's' . mb_strtolower($v),
            is_bool($v) => 'b' . (int) $v,
            $v instanceof CellError => 'e' . $v->code,
            default => 'n' . (float) $v,
        };
    }

    /** A rule operand that is a number, a quoted text, TRUE or FALSE, or a reference to a plain cell. */
    private static function operand(Sheet $sheet, string $formula): int|float|string|bool|null
    {
        $f = trim($formula);
        if ($f === '') {
            return null;
        }
        if (is_numeric($f)) {
            return (float) $f;
        }
        if (preg_match('/^"((?:[^"]|"")*)"$/s', $f, $m) === 1) {
            return str_replace('""', '"', $m[1]);
        }
        if (strcasecmp($f, 'TRUE') === 0 || strcasecmp($f, 'FALSE') === 0) {
            return strcasecmp($f, 'TRUE') === 0;
        }
        if (preg_match('/^\$?[A-Za-z]{1,3}\$?[1-9][0-9]*$/', $f) === 1) {
            [$r, $c] = Ref::parseCell($f);
            $v = $sheet->cells[$r][$c]->value ?? null;

            return $v instanceof CellError ? null : ($v ?? 0.0);
        }

        return null;
    }

    /**
     * @param array<int, int|float|string|bool|null> $operands
     */
    private static function compare(int|float|string|bool $v, string $operator, array $operands): bool
    {
        $cmp = static function (int|float|string|bool $a, int|float|string|bool $b): int {
            $rank = static fn (int|float|string|bool $x): int => is_bool($x) ? 2 : (is_string($x) ? 1 : 0);
            if ($rank($a) !== $rank($b)) {
                return $rank($a) <=> $rank($b);
            }

            return is_string($a) && is_string($b) ? strcasecmp($a, $b) <=> 0 : $a <=> $b;
        };
        $a = $operands[0];
        $b = $operands[1] ?? null;
        if ($a === null) {
            return false;
        }

        return match ($operator) {
            'equal' => $cmp($v, $a) === 0,
            'notEqual' => $cmp($v, $a) !== 0,
            'greaterThan' => $cmp($v, $a) > 0,
            'greaterThanOrEqual' => $cmp($v, $a) >= 0,
            'lessThan' => $cmp($v, $a) < 0,
            'lessThanOrEqual' => $cmp($v, $a) <= 0,
            'between' => $b !== null && $cmp($v, $a) >= 0 && $cmp($v, $b) <= 0,
            'notBetween' => $b !== null && ($cmp($v, $a) < 0 || $cmp($v, $b) > 0),
            default => false,
        };
    }
}
