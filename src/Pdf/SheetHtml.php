<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Pdf;

use Dskripchenko\PhpExcel\Page\Orientation;
use Dskripchenko\PhpExcel\Page\PaperSize;
use Dskripchenko\PhpExcel\Support\Ref;
use Dskripchenko\PhpExcel\Value\CellError;

/**
 * Turns a sheet into the HTML table that php-pdf prints, and works out the
 * page: paper, orientation, margins and the scale that fits the columns on
 * the page. Cell text is formatted with the cell's number format.
 *
 * @internal
 */
final class SheetHtml
{
    /** The 1.0 of Excel's default font: a digit is 7 pixels wide, a pixel 0.75 point. */
    private const DIGIT_PX = 7;

    /** @var array{0: float, 1: float} */
    public array $paper = [595.28, 841.89];
    public float $scale = 1.0;
    public float $marginTop = 54.0;
    public float $marginRight = 50.4;
    public float $marginBottom = 54.0;
    public float $marginLeft = 50.4;
    public float $tableWidth = 0.0;
    public bool $landscape = false;
    public string $html = '';
    public bool $empty = true;

    /** @var array<int, array<int, array{fill?: string, color?: string, bold?: bool, italic?: bool, underline?: bool, strike?: bool}>> What conditional formats change, by row and column. */
    private array $changes;

    /** @var array{0: float, 1: float}|null */
    private ?array $customPaper = null;
    public ?string $paperName = null;

    /** @param \Closure(string, float, bool): float|null $measure The width in points of a text at a font size, bold or not; a rough estimate without it. */
    public function __construct(
        private readonly Sheet $sheet,
        private readonly Styles $styles,
        string $defaultPaper = 'A4',
        private readonly ?\Closure $measure = null,
    ) {
        $this->changes = $sheet->rules === [] ? [] : ConditionalFormats::overrides($sheet, $styles);
        $this->build($defaultPaper);
    }

    /** @return array{0: float, 1: float}|null */
    public function customPaper(): ?array
    {
        return $this->customPaper;
    }

    public static function columnPoints(float $width): float
    {
        $px = (int) floor(((256 * $width + (int) floor(128 / self::DIGIT_PX)) / 256) * self::DIGIT_PX);

        return $px * 0.75;
    }

    private function build(string $defaultPaper): void
    {
        $sheet = $this->sheet;
        $page = $sheet->page;

        $area = $page->printArea !== null ? Ref::parseRange($page->printArea) : $sheet->usedRange();
        if ($area === null) {
            return;
        }
        [$r1, $c1, $r2, $c2] = $area;
        if ($r2 - $r1 > 20000 || $c2 - $c1 > 700) {
            throw new \LengthException('The print range is too large to render as a table.');
        }

        $columns = [];
        for ($c = $c1; $c <= $c2; $c++) {
            if (!isset($sheet->hiddenColumns[$c])) {
                $columns[] = $c;
            }
        }
        $rows = [];
        for ($r = $r1; $r <= $r2; $r++) {
            if (!isset($sheet->hiddenRows[$r])) {
                $rows[] = $r;
            }
        }
        if ($columns === [] || $rows === []) {
            return;
        }
        $this->empty = false;

        $this->pageGeometry($defaultPaper);
        $printW = $this->paper[0] - $this->marginLeft - $this->marginRight;
        $printH = $this->paper[1] - $this->marginTop - $this->marginBottom;

        $widths = [];
        $totalW = 0.0;
        foreach ($columns as $c) {
            $widths[$c] = self::columnPoints($sheet->columnWidths[$c] ?? $sheet->defaultColumnWidth);
            $totalW += $widths[$c];
        }

        $heights = [];
        $totalH = 0.0;
        foreach ($rows as $r) {
            $heights[$r] = $this->rowHeight($r, $c1, $c2);
            $totalH += $heights[$r];
        }

        $scale = $page->scale !== null ? $page->scale / 100 : 1.0;
        if ($page->scale === null && $sheet->fitToPage) {
            $fitH = $page->fitToHeight ?? 1;
            if ($fitH > 0 && $totalH > 0) {
                $scale = min($scale, $printH * $fitH / $totalH);
            }
        }
        // Columns never split across pages, so a table wider than the page is always shrunk to it.
        if ($totalW * $scale > $printW) {
            $scale = $printW / $totalW;
        }
        $this->scale = max(0.1, min(4.0, $scale));
        $s = $this->scale;
        $this->tableWidth = $totalW * $s;

        $spans = [];
        $covered = [];
        foreach ($sheet->merges as [$mr1, $mc1, $mr2, $mc2]) {
            if (!in_array($mr1, $rows, true) || !in_array($mc1, $columns, true)) {
                continue;
            }
            $cs = count(array_filter($columns, static fn (int $c): bool => $c >= $mc1 && $c <= $mc2));
            $rs = count(array_filter($rows, static fn (int $r): bool => $r >= $mr1 && $r <= $mr2));
            $spans[$mr1][$mc1] = [$rs, $cs, $mr2, $mc2];
            for ($r = $mr1; $r <= min($mr2, $r2); $r++) {
                for ($c = $mc1; $c <= min($mc2, $c2); $c++) {
                    if ($r !== $mr1 || $c !== $mc1) {
                        $covered[$r][$c] = true;
                    }
                }
            }
        }

        $titleRows = [];
        if ($page->titleRows !== null) {
            $parts = array_map('intval', explode(':', $page->titleRows));
            for ($r = $parts[0]; $r <= ($parts[1] ?? $parts[0]); $r++) {
                if (!isset($sheet->hiddenRows[$r]) && $r <= 1048576) {
                    $titleRows[] = $r;
                }
            }
        }
        $head = $titleRows;
        $body = $rows;
        if ($head !== []) {
            $body = array_values(array_filter($rows, static fn (int $r): bool => !in_array($r, $head, true)));
            foreach ($head as $r) {
                $heights[$r] ??= $this->rowHeight($r, $c1, $c2);
            }
        }

        $out = '<table style="border-collapse:collapse;table-layout:fixed;width:' . self::pt($this->tableWidth) . ($page->centerHorizontally ? ';margin-left:auto;margin-right:auto' : '') . '">';
        $out .= '<colgroup>';
        foreach ($columns as $c) {
            $out .= '<col style="width:' . self::pt($widths[$c] * $s) . '">';
        }
        $out .= '</colgroup>';

        $renderRow = function (int $r) use ($columns, $widths, $heights, $s, $spans, $covered, $page): string {
            $tr = '<tr style="height:' . self::pt(($heights[$r] ?? 15.0) * $s) . '">';
            $skip = 0;
            foreach ($columns as $i => $c) {
                if ($skip > 0) {
                    $skip--;
                    continue;
                }
                if (isset($covered[$r][$c])) {
                    continue;
                }
                $span = $spans[$r][$c] ?? null;
                $free = [];
                if ($span === null) {
                    for ($j = $i + 1; isset($columns[$j]); $j++) {
                        $next = $columns[$j];
                        if (isset($covered[$r][$next]) || isset($spans[$r][$next]) || ($this->sheet->cells[$r][$next]->value ?? null) !== null) {
                            break;
                        }
                        $free[] = $widths[$next];
                    }
                }
                $own = $span === null ? $widths[$c] : array_sum(array_map(static fn (int $k): float => $widths[$k] ?? 0.0, array_filter($columns, static fn (int $k): bool => $k >= $c && $k <= $span[3])));
                [$html, $taken] = $this->cell($r, $c, $span, $s, $page->gridlines, $own, $free);
                $skip = $taken;
                $tr .= $html;
            }

            return $tr . '</tr>';
        };

        if ($head !== []) {
            $out .= '<thead>';
            foreach ($head as $r) {
                $out .= $renderRow($r);
            }
            $out .= '</thead>';
        }
        $out .= '<tbody>';
        foreach ($body as $r) {
            $out .= $renderRow($r);
        }
        $out .= '</tbody></table>';
        $this->html = $out;
    }

    private function pageGeometry(string $defaultPaper): void
    {
        $page = $this->sheet->page;
        $paper = $page->paper ?? ($defaultPaper === 'Letter' ? PaperSize::Letter : PaperSize::A4);
        $dims = match ($paper) {
            PaperSize::Letter => [612.0, 792.0],
            PaperSize::Legal => [612.0, 1008.0],
            PaperSize::A3 => [841.89, 1190.55],
            PaperSize::A4 => [595.28, 841.89],
            PaperSize::A5 => [419.53, 595.28],
            PaperSize::B4 => [708.66, 1000.63],
            PaperSize::B5 => [498.9, 708.66],
            PaperSize::Executive => [522.0, 756.0],
            PaperSize::Tabloid => [792.0, 1224.0],
        };
        $this->paperName = match ($paper) {
            PaperSize::B4, PaperSize::B5 => null,
            default => $paper->name,
        };
        if ($this->paperName === null) {
            $this->customPaper = $dims;
        }
        $this->landscape = $page->orientation === Orientation::Landscape;
        $this->paper = $this->landscape ? [$dims[1], $dims[0]] : $dims;
        $this->marginLeft = $page->marginLeft * 72;
        $this->marginRight = $page->marginRight * 72;
        $this->marginTop = $page->marginTop * 72;
        $this->marginBottom = $page->marginBottom * 72;
    }

    private function rowHeight(int $row, int $c1, int $c2): float
    {
        $sheet = $this->sheet;
        if (isset($sheet->rowHeights[$row])) {
            return $sheet->rowHeights[$row];
        }
        $size = 0.0;
        foreach ($sheet->cells[$row] ?? [] as $col => $cell) {
            if ($col >= $c1 && $col <= $c2 && $cell->value !== null) {
                $size = max($size, $this->styles->get($cell->style)->size);
            }
        }

        return max($sheet->defaultRowHeight, ceil($size * 1.36));
    }

    /**
     * @param array{0: int, 1: int, 2: int, 3: int}|null $span rows, columns, last row, last column of a merge anchored here
     * @param float $width The width in points the cell has, merged cells counted.
     * @param list<float> $free Widths of the empty cells to the right that text may run over.
     * @return array{0: string, 1: int} The cell and how many cells to its right it took over.
     */
    private function cell(int $r, int $c, ?array $span, float $s, bool $gridlines, float $width, array $free): array
    {
        $cell = $this->sheet->cells[$r][$c] ?? null;
        $xf = $this->styles->get($cell->style ?? 0);
        if (isset($this->changes[$r][$c])) {
            $xf = $xf->with($this->changes[$r][$c]);
        }
        $value = $cell->value ?? null;

        $css = [];
        $css[] = 'font-family:' . self::family($xf->font);
        $css[] = 'font-size:' . self::pt($xf->size * $s);
        if ($xf->bold) {
            $css[] = 'font-weight:bold';
        }
        if ($xf->italic) {
            $css[] = 'font-style:italic';
        }
        $decoration = trim(($xf->underline ? 'underline ' : '') . ($xf->strike ? 'line-through' : ''));
        if ($decoration !== '') {
            $css[] = 'text-decoration:' . $decoration;
        }

        [$plain, $formatColor] = $this->text($value, $xf);
        $color = $formatColor ?? $xf->color;
        if ($color !== null) {
            $css[] = 'color:#' . $color;
        }
        if ($xf->fill !== null) {
            $css[] = 'background-color:#' . $xf->fill;
        }

        $align = $xf->horizontal;
        if ($align === null || $align === 'general') {
            $align = match (true) {
                is_int($value) || is_float($value) => 'right',
                is_bool($value) || $value instanceof CellError => 'center',
                default => 'left',
            };
        }
        $align = match ($align) {
            'centerContinuous', 'distributed' => 'center',
            'fill' => 'left',
            default => $align,
        };
        $css[] = 'text-align:' . $align;
        $css[] = 'vertical-align:' . match ($xf->vertical) {
            'center' => 'middle',
            'top' => 'top',
            default => 'bottom',
        };
        $pad = 2.0;
        $leftPad = $pad + ($align === 'left' ? $xf->indent * 6.0 : 0.0);
        $rightPad = $pad + ($align === 'right' ? $xf->indent * 6.0 : 0.0);
        $css[] = 'padding:0 ' . self::pt($rightPad * $s) . ' 0 ' . self::pt($leftPad * $s);
        $css[] = $xf->wrap ? 'white-space:pre-wrap' : 'white-space:nowrap';

        $taken = 0;
        if (!$xf->wrap && $plain !== '') {
            $inner = fn (float $w): float => $w - $leftPad - $rightPad;
            $numeric = is_int($value) || is_float($value);
            if ($this->width($plain, $xf) > $inner($width)) {
                if ($numeric) {
                    $plain = $this->fitNumber($value, $plain, $inner($width), $xf);
                } else {
                    $extra = 0.0;
                    if ($align === 'left' && !str_contains($plain, "\n")) {
                        foreach ($free as $w) {
                            if ($this->width($plain, $xf) <= $inner($width + $extra)) {
                                break;
                            }
                            $extra += $w;
                            $taken++;
                        }
                    }
                    $plain = $this->clip($plain, $inner($width + $extra), $xf);
                    if ($taken > 0) {
                        $span ??= [1, 1 + $taken, $r, $c + $taken];
                        $span[1] = max($span[1], 1 + $taken);
                    }
                }
            }
        }
        $text = str_replace(["\r\n", "\r", "\n"], '<br>', htmlspecialchars($plain, ENT_QUOTES | ENT_SUBSTITUTE, 'UTF-8'));

        $borders = $xf->borders;
        if ($span !== null && $taken === 0) {
            $bottomLeft = $this->styles->get($this->sheet->cells[$span[2]][$c]->style ?? 0);
            $topRight = $this->styles->get($this->sheet->cells[$r][$span[3]]->style ?? 0);
            $borders['bottom'] = $bottomLeft->borders['bottom'] ?? $borders['bottom'];
            $borders['right'] = $topRight->borders['right'] ?? $borders['right'];
        }
        foreach (['top', 'right', 'bottom', 'left'] as $side) {
            $b = $borders[$side];
            if ($b !== null) {
                $css[] = 'border-' . $side . ':' . self::border($b[0], $b[1], $s);
            } elseif ($gridlines) {
                $css[] = 'border-' . $side . ':' . self::pt(0.25 * $s) . ' solid #A6A6A6';
            }
        }

        $attrs = '';
        if ($span !== null) {
            $attrs .= $span[0] > 1 ? ' rowspan="' . $span[0] . '"' : '';
            $attrs .= $span[1] > 1 ? ' colspan="' . $span[1] . '"' : '';
        }

        return ['<td' . $attrs . ' style="' . htmlspecialchars(implode(';', $css), ENT_QUOTES | ENT_SUBSTITUTE, 'UTF-8') . '">' . $text . '</td>', $taken];
    }

    private function width(string $text, Xf $xf): float
    {
        $longest = 0.0;
        foreach (explode("\n", $text) as $line) {
            $longest = max($longest, $this->measure !== null
                ? ($this->measure)($line, $xf->size, $xf->bold)
                : mb_strlen($line) * $xf->size * 0.52);
        }

        return $longest;
    }

    /** Cuts a text that does not fit its cell, as a cell clips what it cannot show. */
    private function clip(string $text, float $room, Xf $xf): string
    {
        if ($this->width($text, $xf) <= $room) {
            return $text;
        }
        $chars = mb_str_split($text);
        $lo = 0;
        $hi = count($chars);
        while ($lo < $hi) {
            $mid = intdiv($lo + $hi + 1, 2);
            if ($this->width(implode('', array_slice($chars, 0, $mid)), $xf) <= $room) {
                $lo = $mid;
            } else {
                $hi = $mid - 1;
            }
        }

        return implode('', array_slice($chars, 0, $lo));
    }

    /** A number that does not fit: General gives up decimals and then digits, any other format shows hashes, as Excel does. */
    private function fitNumber(int|float $value, string $text, float $room, Xf $xf): string
    {
        $n = (float) $value;
        if (strcasecmp($xf->format, 'General') === 0) {
            for ($d = 9; $d >= 0; $d--) {
                $t = sprintf('%.' . $d . 'F', $n);
                $t = str_contains($t, '.') ? rtrim(rtrim($t, '0'), '.') : $t;
                if (strlen($t) < strlen($text) && $this->width($t, $xf) <= $room) {
                    return $t;
                }
            }
            for ($k = 5; $k >= 0; $k--) {
                [$m, $e] = explode('E', sprintf('%.' . $k . 'E', $n));
                $t = $m . 'E' . $e[0] . str_pad(ltrim(substr($e, 1), '0'), 2, '0', STR_PAD_LEFT);
                if ($this->width($t, $xf) <= $room) {
                    return $t;
                }
            }
        }
        $one = max(0.1, $this->width('#', $xf));

        return str_repeat('#', max(1, (int) floor($room / $one)));
    }

    /** @return array{0: string, 1: ?string} The cell's text as shown, and the colour the number format asks for. */
    private function text(int|float|string|bool|CellError|null $value, Xf $xf): array
    {
        $color = null;
        if ($value === null) {
            return ['', null];
        }
        if ($value instanceof CellError) {
            $shown = $value->code;
        } elseif (is_bool($value)) {
            $shown = $value ? 'TRUE' : 'FALSE';
        } elseif (is_string($value)) {
            [$shown, $color] = $xf->format === 'General' || $xf->format === '@' ? [$value, null] : Format::render($value, $xf->format, $this->sheet->date1904);
        } else {
            [$shown, $color] = Format::render($value, $xf->format, $this->sheet->date1904);
        }
        return [str_replace("\r", '', $shown), $color];
    }

    private static function border(string $style, ?string $color, float $s): string
    {
        [$w, $kind] = match (true) {
            $style === 'hair' => [0.25, 'solid'],
            str_starts_with($style, 'medium') => [1.0, str_contains($style, 'ash') || str_contains($style, 'Dot') ? 'dashed' : 'solid'],
            $style === 'thick' => [1.75, 'solid'],
            $style === 'double' => [1.5, 'solid'],
            $style === 'dotted' => [0.5, 'dotted'],
            str_contains($style, 'ash') => [0.5, 'dashed'],
            str_contains($style, 'ot') => [0.5, 'dotted'],
            default => [0.5, 'solid'],
        };

        return self::pt(max(0.25, $w * $s)) . ' ' . $kind . ' #' . ($color ?? '000000');
    }

    private static function family(string $font): string
    {
        $name = str_replace(["'", '"', ';', '<', '>'], '', $font);

        return "'" . $name . "',Arial,sans-serif";
    }

    private static function pt(float $v): string
    {
        return rtrim(rtrim(sprintf('%.2F', $v), '0'), '.') . 'pt';
    }
}
