<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Pdf;

use DateTimeImmutable;

/**
 * Excel's header and footer codes (&L &C &R &P &N &D &T &F &A &B &I &U) as HTML.
 *
 * @internal
 */
final class HeaderFooter
{
    /**
     * The text as a three-part bar: left, centre and right. The page number and
     * the page count are spans that php-pdf fills in with its page counters.
     */
    public static function html(string $code, string $sheetName, string $fileName, DateTimeImmutable $now): string
    {
        $st = ['parts' => ['L' => '', 'C' => '', 'R' => ''], 'section' => 'C', 'flags' => ['B' => false, 'I' => false, 'U' => false], 'text' => ''];

        for ($i = 0, $l = strlen($code); $i < $l; $i++) {
            $c = $code[$i];
            if ($c !== '&' || $i + 1 >= $l) {
                $st['text'] .= $c;
                continue;
            }
            $n = $code[++$i];
            if ($n === '&') {
                $st['text'] .= '&';
            } elseif ($n === 'L' || $n === 'C' || $n === 'R') {
                self::flush($st);
                $st['section'] = $n;
            } elseif ($n === 'P' || $n === 'N') {
                self::flush($st);
                $st['parts'][$st['section']] .= self::styled('<span class="' . ($n === 'P' ? 'pg-p' : 'pg-n') . '"></span>', $st['flags']);
            } elseif ($n === 'D') {
                $st['text'] .= $now->format('n/j/Y');
            } elseif ($n === 'T') {
                $st['text'] .= $now->format('g:i A');
            } elseif ($n === 'F') {
                $st['text'] .= $fileName;
            } elseif ($n === 'A') {
                $st['text'] .= $sheetName;
            } elseif ($n === 'B' || $n === 'I' || $n === 'U') {
                self::flush($st);
                $st['flags'][$n] = !$st['flags'][$n];
            } elseif ($n === '"') {
                $end = strpos($code, '"', $i + 1);
                $i = $end === false ? $l : $end;
            } elseif ($n === 'K') {
                $i += 6;
            } elseif (ctype_digit($n)) {
                while ($i + 1 < $l && ctype_digit($code[$i + 1])) {
                    $i++;
                }
            }
        }
        self::flush($st);

        $cell = static fn (string $align, string $html): string => '<td style="width:33%;text-align:' . $align . ';white-space:nowrap">' . $html . '</td>';

        return '<style>.pg-p::after{content:counter(page)}.pg-n::after{content:counter(pages)}</style>'
            . '<table style="width:100%;border-collapse:collapse;font-size:9pt;font-family:Arial,sans-serif"><tr>'
            . $cell('left', $st['parts']['L']) . $cell('center', $st['parts']['C']) . $cell('right', $st['parts']['R'])
            . '</tr></table>';
    }

    /** @param array{parts: array{L: string, C: string, R: string}, section: 'L'|'C'|'R', flags: array{B: bool, I: bool, U: bool}, text: string} $st */
    private static function flush(array &$st): void
    {
        if ($st['text'] === '') {
            return;
        }
        $st['parts'][$st['section']] .= self::styled(htmlspecialchars($st['text'], ENT_QUOTES | ENT_SUBSTITUTE, 'UTF-8'), $st['flags']);
        $st['text'] = '';
    }

    /** @param array{B: bool, I: bool, U: bool} $flags */
    private static function styled(string $html, array $flags): string
    {
        $style = ($flags['B'] ? 'font-weight:bold;' : '') . ($flags['I'] ? 'font-style:italic;' : '') . ($flags['U'] ? 'text-decoration:underline;' : '');

        return $style === '' ? $html : '<span style="' . $style . '">' . $html . '</span>';
    }
}
