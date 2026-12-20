<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Pdf;

/**
 * Shows a number, a date or a text the way an Excel number format code says:
 * sections and conditions, digit placeholders, thousands and scaling commas,
 * percent, scientific and fraction formats, dates and times, text sections,
 * colours and literals. Month and day names are English.
 */
final class Format
{
    private const COLORS = [
        'black' => '000000', 'blue' => '0000FF', 'cyan' => '00FFFF', 'green' => '00FF00',
        'magenta' => 'FF00FF', 'red' => 'FF0000', 'white' => 'FFFFFF', 'yellow' => 'FFFF00',
    ];

    private const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
    private const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

    /** @var array<string, list<array{cond: ?array{string, float}, color: ?string, body: string}>> */
    private static array $cache = [];

    /**
     * @param int|float|string $value A number (a date is its serial number) or a text.
     * @return array{0: string, 1: ?string} The text, and the colour the format asks for as RRGGBB.
     */
    public static function render(int|float|string $value, string $code, bool $date1904 = false): array
    {
        $sections = self::sections($code);
        if (is_string($value)) {
            return self::renderText($value, $sections);
        }
        $n = (float) $value;
        if (is_nan($n) || is_infinite($n)) {
            return ['#NUM!', null];
        }

        [$index, $absolute] = self::choose($sections, $n);
        $section = $sections[$index];
        $body = $section['body'];
        $out = match (true) {
            strcasecmp(trim($body), 'General') === 0 => (($n < 0 && !$absolute ? '-' : '') . self::general(abs($n))),
            self::isDate($body) => self::date($body, $n, $date1904),
            default => self::number($body, $absolute ? abs($n) : $n),
        };

        return [$out, $section['color']];
    }

    public static function general(int|float $n): string
    {
        $n = (float) $n;
        if ($n == floor($n) && abs($n) < 1e11) {
            return (string) (int) $n;
        }
        $abs = abs($n);
        if ($abs >= 1e11 || $abs < 1e-9) {
            $s = sprintf('%.5E', $n);
            [$m, $e] = explode('E', $s);
            $m = str_contains($m, '.') ? rtrim(rtrim($m, '0'), '.') : $m;
            $sign = $e[0] === '-' ? '-' : '+';

            return $m . 'E' . $sign . str_pad(ltrim(substr($e, 1), '0'), 2, '0', STR_PAD_LEFT);
        }
        $digits = max(0, 10 - ((int) floor(log10($abs)) + 1));
        $s = sprintf('%.' . $digits . 'F', $n);

        return str_contains($s, '.') ? rtrim(rtrim($s, '0'), '.') : $s;
    }

    /**
     * @param list<array{cond: ?array{string, float}, color: ?string, body: string}> $sections
     * @return array{0: string, 1: ?string}
     */
    private static function renderText(string $text, array $sections): array
    {
        $section = count($sections) >= 4 ? $sections[3] : null;
        if ($section === null && count($sections) === 1 && str_contains($sections[0]['body'], '@')) {
            $section = $sections[0];
        }
        if ($section === null) {
            return [$text, null];
        }
        $out = '';
        foreach (self::tokens($section['body']) as [$kind, $s]) {
            $out .= match ($kind) {
                'at' => $text,
                'lit' => $s,
                default => '',
            };
        }

        return [$out, $section['color']];
    }

    /**
     * @param list<array{cond: ?array{string, float}, color: ?string, body: string}> $sections
     * @return array{0: int, 1: bool} The section and whether the sign is left to it.
     */
    private static function choose(array $sections, float $n): array
    {
        $count = count($sections);
        $conditional = false;
        foreach ($sections as $s) {
            $conditional = $conditional || $s['cond'] !== null;
        }
        if (!$conditional) {
            return match (true) {
                $count === 1 => [0, false],
                $count === 2 => $n < 0 ? [1, true] : [0, false],
                default => $n > 0 ? [0, false] : ($n < 0 ? [1, true] : [2, false]),
            };
        }
        for ($i = 0; $i < min($count, 2); $i++) {
            $cond = $sections[$i]['cond'];
            if ($cond !== null && self::test($cond, $n)) {
                return [$i, $i === 1 && in_array($cond[0], ['<', '<='], true)];
            }
        }
        $else = min($count, 3) - 1;

        return [max($else, 0), false];
    }

    /** @param array{string, float} $cond */
    private static function test(array $cond, float $n): bool
    {
        return match ($cond[0]) {
            '>' => $n > $cond[1],
            '>=' => $n >= $cond[1],
            '<' => $n < $cond[1],
            '<=' => $n <= $cond[1],
            '<>' => $n != $cond[1],
            default => $n == $cond[1],
        };
    }

    /** @return list<array{cond: ?array{string, float}, color: ?string, body: string}> */
    private static function sections(string $code): array
    {
        if (isset(self::$cache[$code])) {
            return self::$cache[$code];
        }
        if (count(self::$cache) > 500) {
            self::$cache = [];
        }
        $raw = [];
        $cur = '';
        $quote = false;
        $bracket = false;
        for ($i = 0, $l = strlen($code); $i < $l; $i++) {
            $c = $code[$i];
            if ($c === '\\' && !$quote && $i + 1 < $l) {
                $cur .= $c . $code[++$i];
                continue;
            }
            if ($c === '"') {
                $quote = !$quote;
            } elseif (!$quote && $c === '[') {
                $bracket = true;
            } elseif (!$quote && $c === ']') {
                $bracket = false;
            } elseif ($c === ';' && !$quote && !$bracket) {
                $raw[] = $cur;
                $cur = '';
                continue;
            }
            $cur .= $c;
        }
        $raw[] = $cur;

        $sections = [];
        foreach (array_slice($raw, 0, 4) as $text) {
            $cond = null;
            $color = null;
            $body = preg_replace_callback('/"[^"]*"|\[([^\]]*)\]/', static function (array $m) use (&$cond, &$color): string {
                if (!isset($m[1])) {
                    return $m[0];
                }
                $t = $m[1];
                if (preg_match('/^(>=|<=|<>|>|<|=)\s*(-?[0-9.]+(?:E[+-]?[0-9]+)?)$/i', $t, $c) === 1) {
                    $cond = [$c[1], (float) $c[2]];

                    return '';
                }
                if (isset(self::COLORS[strtolower($t)])) {
                    $color = self::COLORS[strtolower($t)];

                    return '';
                }
                if (preg_match('/^\$([^-\]]*)(?:-.*)?$/', $t, $c) === 1) {
                    return $c[1] === '' ? '' : '"' . str_replace('"', '', $c[1]) . '"';
                }
                if (preg_match('/^(h+|m+|s+)$/i', $t) === 1) {
                    return $m[0];
                }

                return '';
            }, $text) ?? $text;
            $sections[] = ['cond' => $cond, 'color' => $color, 'body' => $body];
        }

        return self::$cache[$code] = $sections;
    }

    private static function isDate(string $body): bool
    {
        $s = preg_replace('/"[^"]*"|\\\\.|_.|\*./', '', $body) ?? $body;
        $s = preg_replace('/\[(?![hms]+\])[^\]]*\]/i', '', $s) ?? $s;

        return preg_match('/[dmyhs]|AM\/PM|A\/P/i', $s) === 1;
    }

    /**
     * Splits a number or date format into tokens: lit (text), at (@), digit (0 # ?),
     * dot, comma, pct, exp (E+ / E-), slash, and for dates the letters runs.
     *
     * @return list<array{0: string, 1: string}>
     */
    private static function tokens(string $body): array
    {
        $out = [];
        for ($i = 0, $l = strlen($body); $i < $l; $i++) {
            $c = $body[$i];
            if ($c === '"') {
                $end = strpos($body, '"', $i + 1);
                $end = $end === false ? $l : $end;
                $out[] = ['lit', substr($body, $i + 1, $end - $i - 1)];
                $i = $end;
            } elseif ($c === '\\' && $i + 1 < $l) {
                $out[] = ['lit', $body[++$i]];
            } elseif ($c === '_' && $i + 1 < $l) {
                $i++;
                $out[] = ['lit', ' '];
            } elseif ($c === '*' && $i + 1 < $l) {
                $i++;
            } elseif ($c === '0' || $c === '#' || $c === '?') {
                $out[] = ['digit', $c];
            } elseif ($c === '.') {
                $out[] = ['dot', '.'];
            } elseif ($c === ',') {
                $out[] = ['comma', ','];
            } elseif ($c === '%') {
                $out[] = ['pct', '%'];
            } elseif ($c === '/') {
                $out[] = ['slash', '/'];
            } elseif ($c === '@') {
                $out[] = ['at', '@'];
            } elseif (($c === 'E' || $c === 'e') && $i + 1 < $l && ($body[$i + 1] === '+' || $body[$i + 1] === '-')) {
                $out[] = ['exp', $body[$i + 1]];
                $i++;
            } else {
                $out[] = ['lit', $c];
            }
        }

        return $out;
    }

    private static function number(string $body, float $n): string
    {
        $tokens = self::tokens($body);
        $negative = $n < 0;
        $abs = abs($n);

        $hasSlash = false;
        $hasExp = false;
        $firstDigit = null;
        $lastDigit = null;
        $dotAt = null;
        foreach ($tokens as $i => [$kind]) {
            if ($kind === 'pct') {
                $abs *= 100;
            } elseif ($kind === 'slash') {
                $hasSlash = $hasSlash || ($firstDigit !== null);
            } elseif ($kind === 'exp') {
                $hasExp = true;
            } elseif ($kind === 'digit') {
                $firstDigit ??= $i;
                $lastDigit = $i;
            } elseif ($kind === 'dot' && $dotAt === null && $firstDigit !== null && !$hasExp) {
                $dotAt = $i;
            }
        }
        if ($firstDigit === null) {
            return ($negative ? '-' : '') . implode('', array_map(static fn (array $t): string => $t[0] === 'lit' ? $t[1] : ($t[0] === 'pct' ? '%' : ''), $tokens));
        }
        if ($hasSlash) {
            return self::fraction($tokens, $abs, $negative);
        }

        // Trailing commas right after the last integer placeholder scale by a thousand each.
        $intEnd = $dotAt ?? $lastDigit;
        for ($k = $lastDigit + 1; isset($tokens[$k]) && $tokens[$k][0] === 'comma'; $k++) {
            $abs /= 1000;
            $tokens[$k] = ['skip', ''];
        }
        if ($dotAt !== null) {
            for ($k = $dotAt - 1; $k > $firstDigit && $tokens[$k][0] === 'comma'; $k--) {
                $abs /= 1000;
                $tokens[$k] = ['skip', ''];
            }
        }

        $grouping = false;
        $intSlots = [];
        $decSlots = [];
        $expDigits = 0;
        $expSign = '+';
        $seenDot = false;
        $seenExp = false;
        foreach ($tokens as $i => [$kind, $s]) {
            if ($kind === 'exp') {
                $seenExp = true;
                $expSign = $s;
            } elseif ($kind === 'digit') {
                if ($seenExp) {
                    $expDigits++;
                } elseif ($seenDot) {
                    $decSlots[] = $s;
                } else {
                    $intSlots[] = $i;
                }
            } elseif ($kind === 'dot' && $i === $dotAt) {
                $seenDot = true;
            } elseif ($kind === 'comma' && !$seenDot && !$seenExp && $i > $firstDigit && $i < $intEnd) {
                $grouping = true;
            }
        }
        $decimals = count($decSlots);

        $exponent = null;
        if ($hasExp) {
            $exponent = $abs == 0.0 ? 0 : (int) floor(log10($abs));
            $abs = $abs / (10 ** $exponent);
            if (round($abs, $decimals) >= 10) {
                $abs /= 10;
                $exponent++;
            }
        }

        $text = sprintf('%.' . $decimals . 'F', round($abs, $decimals));
        [$intDigits, $fracDigits] = array_pad(explode('.', $text), 2, '');
        $isZero = trim($text, '0.') === '';
        if ($isZero) {
            $negative = false;
        }
        for ($j = $decimals - 1; $j >= 0 && $decSlots[$j] !== '0' && ($fracDigits[$j] ?? '') === '0'; $j--) {
            $fracDigits[$j] = $decSlots[$j] === '?' ? ' ' : "\0";
        }
        $fracDigits = str_replace("\0", '', $fracDigits);

        $digits = $intDigits === '0' ? '' : $intDigits;
        $slotCount = count($intSlots);

        $out = '';
        $assign = [];
        if ($grouping) {
            $padded = $digits;
            $zeros = 0;
            foreach ($intSlots as $idx) {
                $zeros += $tokens[$idx][1] === '0' ? 1 : 0;
            }
            $padded = str_pad($padded, $zeros, '0', STR_PAD_LEFT);
            $withCommas = strrev(implode(',', str_split(strrev($padded), 3)));
            $placed = false;
        } else {
            $placed = true;
            $withCommas = '';
            // Digits fill the placeholders from the right; extra digits stay on the leftmost.
            $d = strlen($digits);
            for ($s = $slotCount - 1; $s >= 0; $s--) {
                $kindChar = $tokens[$intSlots[$s]][1];
                if ($d > 0) {
                    $assign[$s] = $digits[--$d];
                } else {
                    $assign[$s] = $kindChar === '0' ? '0' : ($kindChar === '?' ? ' ' : '');
                }
            }
            if ($d > 0 && $slotCount > 0) {
                $assign[0] = substr($digits, 0, $d) . $assign[0];
            }
        }

        $slot = 0;
        $fi = 0;
        $afterDot = false;
        $afterExp = false;
        foreach ($tokens as $i => [$kind, $s]) {
            switch ($kind) {
                case 'lit':
                    $out .= $s;
                    break;
                case 'pct':
                    $out .= '%';
                    break;
                case 'at':
                    break;
                case 'digit':
                    if ($afterExp) {
                        break;
                    }
                    if ($afterDot) {
                        $out .= $fracDigits[$fi] ?? '';
                        $fi++;
                    } elseif ($grouping) {
                        if (!$placed) {
                            $out .= $withCommas;
                            $placed = true;
                        }
                    } else {
                        $out .= $assign[$slot] ?? '';
                        $slot++;
                    }
                    break;
                case 'dot':
                    $afterDot = $afterDot || $i === $dotAt;
                    $out .= '.';
                    break;
                case 'exp':
                    $afterExp = true;
                    $e = (int) $exponent;
                    $out .= 'E' . ($e < 0 ? '-' : ($expSign === '+' ? '+' : '')) . str_pad((string) abs($e), $expDigits, '0', STR_PAD_LEFT);
                    break;
                default:
                    break;
            }
        }

        return ($negative ? '-' : '') . $out;
    }

    /** @param list<array{0: string, 1: string}> $tokens */
    private static function fraction(array $tokens, float $abs, bool $negative): string
    {
        $parts = ['whole' => 0, 'num' => 0, 'den' => 0, 'fixed' => null];
        $prefix = '';
        $between = '';
        $suffix = '';
        $stage = 'pre';
        foreach ($tokens as [$kind, $s]) {
            if ($kind === 'digit') {
                if ($stage === 'pre') {
                    $stage = 'whole';
                    $parts['whole']++;
                } elseif ($stage === 'whole') {
                    $parts['whole']++;
                } elseif ($stage === 'gap') {
                    $stage = 'num';
                    $parts['num']++;
                } elseif ($stage === 'num') {
                    $parts['num']++;
                } elseif ($stage === 'slash') {
                    $stage = 'den';
                    $parts['den']++;
                } elseif ($stage === 'den') {
                    $parts['den']++;
                }
            } elseif ($kind === 'slash') {
                if ($stage === 'whole') {
                    // No whole part: what was counted is the numerator.
                    $parts['num'] = $parts['whole'];
                    $parts['whole'] = 0;
                }
                $stage = 'slash';
            } elseif ($kind === 'lit' || $kind === 'pct') {
                $text = $kind === 'pct' ? '%' : $s;
                if ($stage === 'pre') {
                    $prefix .= $text;
                } elseif ($stage === 'whole') {
                    $stage = 'gap';
                    $between .= $text;
                } elseif ($stage === 'slash' && ctype_digit($text)) {
                    $parts['fixed'] = (int) $text;
                    $stage = 'den';
                } elseif ($stage === 'den' && $parts['fixed'] !== null && ctype_digit($text)) {
                    $parts['fixed'] = (int) ($parts['fixed'] . $text);
                } else {
                    $suffix .= $text;
                }
            }
        }
        $hasWhole = $parts['whole'] > 0;
        $maxDen = $parts['fixed'] ?? (int) (10 ** max(1, $parts['den']) - 1);
        $whole = (int) floor($abs);
        $frac = $abs - $whole;
        if (!$hasWhole) {
            $frac = $abs;
            $whole = 0;
        }
        if ($parts['fixed'] !== null) {
            $den = $parts['fixed'];
            $num = (int) round($frac * $den);
        } else {
            $best = [0, 1];
            $err = INF;
            for ($d = 1; $d <= $maxDen; $d++) {
                $nn = (int) round($frac * $d);
                $e = abs($frac - $nn / $d);
                if ($e < $err - 1e-12) {
                    $err = $e;
                    $best = [$nn, $d];
                    if ($e < 1e-9) {
                        break;
                    }
                }
            }
            [$num, $den] = $best;
        }
        if ($hasWhole && $num >= $den && $den > 0) {
            $whole += intdiv($num, $den);
            $num %= $den;
        }
        $g = $parts['fixed'] === null ? self::gcd($num, $den) : 1;
        if ($g > 1) {
            $num = intdiv($num, $g);
            $den = intdiv($den, $g);
        }
        $shown = $num === 0 ? '' : $num . '/' . $den;
        $core = match (true) {
            !$hasWhole => $num === 0 ? '0' : $shown,
            $num === 0 => (string) $whole,
            $whole === 0 => $shown,
            default => $whole . $between . $shown,
        };

        return ($negative && ($whole > 0 || $num > 0) ? '-' : '') . $prefix . $core . $suffix;
    }

    private static function gcd(int $a, int $b): int
    {
        while ($b !== 0) {
            [$a, $b] = [$b, $a % $b];
        }

        return $a;
    }

    private static function date(string $body, float $serial, bool $date1904): string
    {
        $tokens = self::dateTokens($body);
        $subSeconds = 0;
        $twelve = false;
        $maxElapsed = false;
        foreach ($tokens as [$kind, $s]) {
            $subSeconds = max($subSeconds, $kind === 'frac' ? strlen($s) : 0);
            $twelve = $twelve || $kind === 'ampm';
            $maxElapsed = $maxElapsed || $kind === 'elapsed';
        }

        $days = (int) floor($serial);
        $total = round(($serial - $days) * 86400, $subSeconds);
        if ($total >= 86400.0) {
            $days++;
            $total -= 86400.0;
        }
        $seconds = (int) floor($total);
        $fraction = $total - $seconds;
        $hour = intdiv($seconds, 3600);
        $minute = intdiv($seconds % 3600, 60);
        $second = $seconds % 60;

        $negative = $serial < 0;
        if ($negative) {
            return '########';
        }
        [$y, $mo, $d] = self::civil($days, $date1904);
        $dow = $date1904 ? ($days + 4) % 7 : (($days - 1) % 7 + 7) % 7;

        $out = '';
        $count = count($tokens);
        foreach ($tokens as $i => [$kind, $s]) {
            switch ($kind) {
                case 'lit':
                    $out .= $s;
                    break;
                case 'y':
                    $out .= strlen($s) <= 2 ? str_pad((string) ($y % 100), 2, '0', STR_PAD_LEFT) : str_pad((string) $y, 4, '0', STR_PAD_LEFT);
                    break;
                case 'month':
                    $minute_ = false;
                    for ($j = $i - 1; $j >= 0; $j--) {
                        if ($tokens[$j][0] === 'lit') {
                            continue;
                        }
                        $minute_ = in_array($tokens[$j][0], ['h', 'elapsed'], true) && ($tokens[$j][0] === 'h' || str_starts_with($tokens[$j][1], 'h'));
                        break;
                    }
                    if (!$minute_) {
                        for ($j = $i + 1; $j < $count; $j++) {
                            if ($tokens[$j][0] === 'lit') {
                                continue;
                            }
                            $minute_ = $tokens[$j][0] === 's' || ($tokens[$j][0] === 'elapsed' && str_starts_with($tokens[$j][1], 's'));
                            break;
                        }
                    }
                    $len = strlen($s);
                    if ($minute_) {
                        $out .= $len === 1 ? (string) $minute : str_pad((string) $minute, 2, '0', STR_PAD_LEFT);
                    } elseif ($len === 1) {
                        $out .= (string) $mo;
                    } elseif ($len === 2) {
                        $out .= str_pad((string) $mo, 2, '0', STR_PAD_LEFT);
                    } elseif ($len === 3) {
                        $out .= substr(self::MONTHS[$mo - 1], 0, 3);
                    } elseif ($len === 4) {
                        $out .= self::MONTHS[$mo - 1];
                    } else {
                        $out .= self::MONTHS[$mo - 1][0];
                    }
                    break;
                case 'd':
                    $len = strlen($s);
                    $out .= $len === 1 ? (string) $d : ($len === 2 ? str_pad((string) $d, 2, '0', STR_PAD_LEFT) : ($len === 3 ? substr(self::DAYS[$dow], 0, 3) : self::DAYS[$dow]));
                    break;
                case 'h':
                    $h = $twelve ? ($hour % 12 === 0 ? 12 : $hour % 12) : $hour;
                    $out .= strlen($s) === 1 ? (string) $h : str_pad((string) $h, 2, '0', STR_PAD_LEFT);
                    break;
                case 's':
                    $out .= strlen($s) === 1 ? (string) $second : str_pad((string) $second, 2, '0', STR_PAD_LEFT);
                    break;
                case 'frac':
                    $out .= '.' . str_pad(substr((string) (int) round($fraction * 10 ** strlen($s)), 0, strlen($s)), strlen($s), '0', STR_PAD_LEFT);
                    break;
                case 'elapsed':
                    $unit = strtolower($s[0]);
                    $width = strlen($s);
                    $whole = $days * 86400 + $seconds;
                    $value = match ($unit) {
                        'h' => intdiv($whole, 3600),
                        'm' => intdiv($whole, 60),
                        default => $whole,
                    };
                    $out .= str_pad((string) $value, $width, '0', STR_PAD_LEFT);
                    break;
                case 'ampm':
                    $am = $hour < 12;
                    $out .= match (true) {
                        strcasecmp($s, 'A/P') === 0 => ctype_lower($s[0]) ? ($am ? 'a' : 'p') : ($am ? 'A' : 'P'),
                        ctype_lower($s[0]) => $am ? 'am' : 'pm',
                        default => $am ? 'AM' : 'PM',
                    };
                    break;
            }
        }

        return $out;
    }

    /** @return list<array{0: string, 1: string}> */
    private static function dateTokens(string $body): array
    {
        $out = [];
        for ($i = 0, $l = strlen($body); $i < $l; $i++) {
            $c = $body[$i];
            $lc = strtolower($c);
            if ($c === '"') {
                $end = strpos($body, '"', $i + 1);
                $end = $end === false ? $l : $end;
                $out[] = ['lit', substr($body, $i + 1, $end - $i - 1)];
                $i = $end;
            } elseif ($c === '\\' && $i + 1 < $l) {
                $out[] = ['lit', $body[++$i]];
            } elseif (($c === '_' || $c === '*') && $i + 1 < $l) {
                $i++;
                if ($c === '_') {
                    $out[] = ['lit', ' '];
                }
            } elseif ($c === '[' && ($end = strpos($body, ']', $i)) !== false) {
                $out[] = ['elapsed', substr($body, $i + 1, $end - $i - 1)];
                $i = $end;
            } elseif (strncasecmp(substr($body, $i, 5), 'AM/PM', 5) === 0) {
                $out[] = ['ampm', substr($body, $i, 5)];
                $i += 4;
            } elseif (strncasecmp(substr($body, $i, 3), 'A/P', 3) === 0) {
                $out[] = ['ampm', substr($body, $i, 3)];
                $i += 2;
            } elseif (in_array($lc, ['y', 'm', 'd', 'h', 's'], true)) {
                $j = $i;
                while ($j + 1 < $l && strtolower($body[$j + 1]) === $lc) {
                    $j++;
                }
                $run = substr($body, $i, $j - $i + 1);
                $out[] = [$lc === 'm' ? 'month' : $lc, $run];
                $i = $j;
                if ($lc === 's' && $j + 1 < $l && $body[$j + 1] === '.' && $j + 2 < $l && $body[$j + 2] === '0') {
                    $k = $j + 1;
                    while ($k + 1 < $l && $body[$k + 1] === '0') {
                        $k++;
                    }
                    $out[] = ['frac', substr($body, $j + 2, $k - $j)];
                    $i = $k;
                }
            } else {
                $out[] = ['lit', $c];
            }
        }

        return $out;
    }

    /** @return array{0: int, 1: int, 2: int} year, month, day */
    private static function civil(int $serial, bool $date1904): array
    {
        if (!$date1904 && $serial === 60) {
            return [1900, 2, 29];
        }
        $days = $date1904 ? $serial + 1462 : ($serial < 60 ? $serial + 1 : $serial);
        // Days since 1899-12-30 as a proleptic Gregorian date.
        $z = $days + 719468 - 25569;
        $era = intdiv($z >= 0 ? $z : $z - 146096, 146097);
        $doe = $z - $era * 146097;
        $yoe = intdiv($doe - intdiv($doe, 1460) + intdiv($doe, 36524) - intdiv($doe, 146096), 365);
        $y = $yoe + $era * 400;
        $doy = $doe - (365 * $yoe + intdiv($yoe, 4) - intdiv($yoe, 100));
        $mp = intdiv(5 * $doy + 2, 153);
        $d = $doy - intdiv(153 * $mp + 2, 5) + 1;
        $m = $mp < 10 ? $mp + 3 : $mp - 9;

        return [$m <= 2 ? $y + 1 : $y, $m, $d];
    }
}
