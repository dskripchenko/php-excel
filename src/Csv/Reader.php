<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Csv;

use InvalidArgumentException;
use RuntimeException;

/**
 * Reads CSV row by row. The delimiter is guessed from the first line unless
 * given, and an encoding such as Windows-1251 is converted to UTF-8.
 */
final class Reader
{
    /**
     * @return \Generator<int, list<?string>> rows keyed by their number, from 1; an empty field is an empty string and an empty line a row with one null
     */
    public static function rows(string $path, ?string $delimiter = null, string $enclosure = '"', ?string $encoding = null): \Generator
    {
        if (!is_file($path) || !is_readable($path)) {
            throw new InvalidArgumentException("\"{$path}\" is not a readable file.");
        }
        $h = fopen($path, 'rb');
        if ($h === false) {
            throw new RuntimeException("Cannot open \"{$path}\".");
        }

        try {
            yield from self::read($h, $delimiter, $enclosure, $encoding);
        } finally {
            fclose($h);
        }
    }

    /**
     * @param resource $stream
     * @return \Generator<int, list<?string>>
     */
    public static function fromStream($stream, ?string $delimiter = null, string $enclosure = '"', ?string $encoding = null): \Generator
    {
        return self::read($stream, $delimiter, $enclosure, $encoding);
    }

    /**
     * @param resource $h
     * @return \Generator<int, list<?string>>
     */
    private static function read($h, ?string $delimiter, string $enclosure, ?string $encoding): \Generator
    {
        $head = (string) fread($h, 3);
        if ($head !== "\xEF\xBB\xBF") {
            rewind($h);
        }
        if ($delimiter === null) {
            $pos = ftell($h);
            $first = (string) fgets($h);
            if ($pos !== false) {
                fseek($h, $pos);
            }
            $delimiter = self::guess($first, $enclosure);
        }
        if (strlen($delimiter) !== 1) {
            throw new InvalidArgumentException('The delimiter is a single character.');
        }
        $encoded = $encoding !== null && strcasecmp($encoding, 'UTF-8') !== 0;

        $n = 0;
        while (($row = fgetcsv($h, null, $delimiter, $enclosure, '')) !== false) {
            $n++;
            if ($encoded) {
                $row = array_map(static fn (?string $c): ?string => $c === null ? null : (string) mb_convert_encoding($c, 'UTF-8', (string) $encoding), $row);
            }

            yield $n => $row;
        }
    }

    private static function guess(string $line, string $enclosure): string
    {
        $best = ',';
        $bestCount = 0;
        foreach ([',', ';', "\t", '|'] as $d) {
            $count = 0;
            $quoted = false;
            for ($i = 0, $l = strlen($line); $i < $l; $i++) {
                if ($line[$i] === $enclosure) {
                    $quoted = !$quoted;
                } elseif (!$quoted && $line[$i] === $d) {
                    $count++;
                }
            }
            if ($count > $bestCount) {
                $best = $d;
                $bestCount = $count;
            }
        }

        return $best;
    }
}
