<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Pdf;

use DOMDocument;
use DOMElement;
use DOMXPath;

/** The cell formats of a workbook, resolved: fonts, fills, borders and number formats looked up, theme colours worked out. */
final class Styles
{
    private const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    private const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';

    private const BUILTIN = [
        0 => 'General', 1 => '0', 2 => '0.00', 3 => '#,##0', 4 => '#,##0.00', 9 => '0%', 10 => '0.00%',
        11 => '0.00E+00', 12 => '# ?/?', 13 => '# ??/??', 14 => 'm/d/yyyy', 15 => 'd-mmm-yy', 16 => 'd-mmm',
        17 => 'mmm-yy', 18 => 'h:mm AM/PM', 19 => 'h:mm:ss AM/PM', 20 => 'h:mm', 21 => 'h:mm:ss',
        22 => 'm/d/yyyy h:mm', 37 => '#,##0 ;(#,##0)', 38 => '#,##0 ;[Red](#,##0)', 39 => '#,##0.00;(#,##0.00)',
        40 => '#,##0.00;[Red](#,##0.00)', 45 => 'mm:ss', 46 => '[h]:mm:ss', 47 => 'mmss.0', 48 => '##0.0E+0', 49 => '@',
    ];

    private const INDEXED = [
        '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
        '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
        '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080',
        '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF',
        '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF',
        '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99',
        '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696',
        '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333',
    ];

    /** @var list<Xf> */
    private array $xfs = [];

    /** @var list<array{fill?: string, color?: string, bold?: bool, italic?: bool, underline?: bool, strike?: bool}> */
    private array $dxfs = [];
    private Xf $default;

    /** @var array<int, string> Theme colours in the order a file refers to them: light 1, dark 1, light 2, dark 2, accents 1-6, links. */
    private array $theme = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72'];

    public function __construct(?DOMDocument $styles, ?DOMDocument $theme)
    {
        $this->default = new Xf();
        if ($theme !== null) {
            $this->readTheme($theme);
        }
        if ($styles !== null) {
            $this->readStyles($styles);
        }
    }

    public function get(int $index): Xf
    {
        return $this->xfs[$index] ?? $this->xfs[0] ?? $this->default;
    }

    /**
     * The changes a differential format makes: fill, colour, bold, italic, underline, strike.
     *
     * @return array{fill?: string, color?: string, bold?: bool, italic?: bool, underline?: bool, strike?: bool}
     */
    public function dxf(int $index): array
    {
        return $this->dxfs[$index] ?? [];
    }

    private function readTheme(DOMDocument $doc): void
    {
        $x = new DOMXPath($doc);
        $x->registerNamespace('a', self::NS_A);
        $order = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
        foreach ($order as $i => $name) {
            $found = $x->query('//a:clrScheme/a:' . $name . '/*');
            $el = $found === false ? null : $found->item(0);
            if (!$el instanceof DOMElement) {
                continue;
            }
            $v = $el->localName === 'sysClr' ? $el->getAttribute('lastClr') : $el->getAttribute('val');
            if (preg_match('/^[0-9A-Fa-f]{6}$/', $v) === 1) {
                $this->theme[$i] = strtoupper($v);
            }
        }
    }

    private function readStyles(DOMDocument $doc): void
    {
        $x = new DOMXPath($doc);
        $x->registerNamespace('m', self::NS);

        $codes = [];
        foreach ($x->query('//m:numFmts/m:numFmt') ?: [] as $f) {
            if ($f instanceof DOMElement) {
                $codes[(int) $f->getAttribute('numFmtId')] = $f->getAttribute('formatCode');
            }
        }

        $fonts = [];
        foreach ($x->query('//m:fonts/m:font') ?: [] as $font) {
            if (!$font instanceof DOMElement) {
                continue;
            }
            $fonts[] = [
                'name' => $this->child($font, 'name')?->getAttribute('val') ?: 'Calibri',
                'size' => (float) ($this->child($font, 'sz')?->getAttribute('val') ?: 11),
                'bold' => $this->flag($font, 'b'),
                'italic' => $this->flag($font, 'i'),
                'underline' => $this->flag($font, 'u'),
                'strike' => $this->flag($font, 'strike'),
                'color' => $this->color($this->child($font, 'color')),
            ];
        }

        $fills = [];
        foreach ($x->query('//m:fills/m:fill') ?: [] as $fill) {
            $pattern = $fill instanceof DOMElement ? $this->child($fill, 'patternFill') : null;
            $fills[] = $pattern !== null && $pattern->getAttribute('patternType') === 'solid'
                ? $this->color($this->child($pattern, 'fgColor'))
                : null;
        }

        $borders = [];
        foreach ($x->query('//m:borders/m:border') ?: [] as $border) {
            $sides = ['top' => null, 'right' => null, 'bottom' => null, 'left' => null];
            if ($border instanceof DOMElement) {
                foreach (array_keys($sides) as $side) {
                    $el = $this->child($border, $side === 'left' ? 'left' : ($side === 'right' ? 'right' : $side));
                    $el ??= $this->child($border, $side === 'left' ? 'start' : ($side === 'right' ? 'end' : $side));
                    $style = $el?->getAttribute('style') ?? '';
                    if ($el !== null && $style !== '' && $style !== 'none') {
                        $sides[$side] = [$style, $this->color($this->child($el, 'color'))];
                    }
                }
            }
            $borders[] = $sides;
        }

        foreach ($x->query('//m:dxfs/m:dxf') ?: [] as $dxf) {
            $entry = [];
            if ($dxf instanceof DOMElement) {
                $font = $this->child($dxf, 'font');
                if ($font !== null) {
                    foreach (['b' => 'bold', 'i' => 'italic', 'u' => 'underline', 'strike' => 'strike'] as $tag => $key) {
                        if ($this->child($font, $tag) !== null) {
                            $entry[$key] = $this->flag($font, $tag);
                        }
                    }
                    $color = $this->color($this->child($font, 'color'));
                    if ($color !== null) {
                        $entry['color'] = $color;
                    }
                }
                $pattern = ($fill = $this->child($dxf, 'fill')) === null ? null : $this->child($fill, 'patternFill');
                if ($pattern !== null && $pattern->getAttribute('patternType') !== 'none') {
                    $color = $this->color($this->child($pattern, 'bgColor')) ?? $this->color($this->child($pattern, 'fgColor'));
                    if ($color !== null) {
                        $entry['fill'] = $color;
                    }
                }
            }
            $this->dxfs[] = $entry;
        }
        foreach ($x->query('//m:cellXfs/m:xf') ?: [] as $xf) {
            if (!$xf instanceof DOMElement) {
                continue;
            }
            $font = $fonts[(int) $xf->getAttribute('fontId')] ?? ['name' => 'Calibri', 'size' => 11.0, 'bold' => false, 'italic' => false, 'underline' => false, 'strike' => false, 'color' => null];
            $id = (int) $xf->getAttribute('numFmtId');
            $align = $this->child($xf, 'alignment');
            $horizontal = $align?->getAttribute('horizontal') ?: null;
            $vertical = $align?->getAttribute('vertical') ?: null;
            $this->xfs[] = new Xf(
                font: $font['name'],
                size: $font['size'],
                bold: $font['bold'],
                italic: $font['italic'],
                underline: $font['underline'],
                strike: $font['strike'],
                color: $font['color'],
                fill: $fills[(int) $xf->getAttribute('fillId')] ?? null,
                borders: $borders[(int) $xf->getAttribute('borderId')] ?? ['top' => null, 'right' => null, 'bottom' => null, 'left' => null],
                horizontal: $horizontal,
                vertical: $vertical,
                wrap: in_array($align?->getAttribute('wrapText'), ['1', 'true'], true),
                indent: (int) ($align?->getAttribute('indent') ?: 0),
                format: $codes[$id] ?? self::BUILTIN[$id] ?? 'General',
            );
        }
        if ($this->xfs === []) {
            $this->xfs[] = $this->default;
        }
    }

    private function child(DOMElement $parent, string $name): ?DOMElement
    {
        foreach ($parent->childNodes as $node) {
            if ($node instanceof DOMElement && $node->localName === $name) {
                return $node;
            }
        }

        return null;
    }

    private function flag(DOMElement $parent, string $name): bool
    {
        $el = $this->child($parent, $name);
        if ($el === null) {
            return false;
        }
        $val = $el->getAttribute('val');

        return $val === '' || !in_array($val, ['0', 'false', 'none'], true);
    }

    public function colorOf(DOMElement $el): ?string
    {
        return $this->color($el);
    }

    private function color(?DOMElement $el): ?string
    {
        if ($el === null) {
            return null;
        }
        $rgb = $el->getAttribute('rgb');
        if ($rgb !== '') {
            return preg_match('/^[0-9A-Fa-f]{6,8}$/', $rgb) === 1 ? strtoupper(substr($rgb, -6)) : null;
        }
        $theme = $el->getAttribute('theme');
        if ($theme !== '') {
            $base = $this->theme[(int) $theme] ?? null;

            return $base === null ? null : self::tint($base, (float) ($el->getAttribute('tint') ?: 0));
        }
        $indexed = $el->getAttribute('indexed');
        if ($indexed !== '') {
            $i = (int) $indexed;

            return $i === 64 ? null : (self::INDEXED[$i] ?? null);
        }

        return null;
    }

    private static function tint(string $hex, float $tint): string
    {
        if ($tint == 0.0) {
            return $hex;
        }
        [$r, $g, $b] = [hexdec(substr($hex, 0, 2)) / 255, hexdec(substr($hex, 2, 2)) / 255, hexdec(substr($hex, 4, 2)) / 255];
        $max = max($r, $g, $b);
        $min = min($r, $g, $b);
        $l = ($max + $min) / 2;
        $d = $max - $min;
        $h = 0.0;
        $s = 0.0;
        if ($d > 0) {
            $s = $l > 0.5 ? $d / (2 - $max - $min) : $d / ($max + $min);
            $h = match ($max) {
                $r => fmod(($g - $b) / $d + 6, 6),
                $g => ($b - $r) / $d + 2,
                default => ($r - $g) / $d + 4,
            } / 6;
        }
        $l = $tint < 0 ? $l * (1 + $tint) : $l * (1 - $tint) + $tint;
        $channel = static function (float $p, float $q, float $t): float {
            $t = fmod($t + 1, 1);
            if ($t < 1 / 6) {
                return $p + ($q - $p) * 6 * $t;
            }
            if ($t < 1 / 2) {
                return $q;
            }
            if ($t < 2 / 3) {
                return $p + ($q - $p) * (2 / 3 - $t) * 6;
            }

            return $p;
        };
        if ($s == 0.0) {
            $r = $g = $b = $l;
        } else {
            $q = $l < 0.5 ? $l * (1 + $s) : $l + $s - $l * $s;
            $p = 2 * $l - $q;
            $r = $channel($p, $q, $h + 1 / 3);
            $g = $channel($p, $q, $h);
            $b = $channel($p, $q, $h - 1 / 3);
        }

        return sprintf('%02X%02X%02X', (int) round($r * 255), (int) round($g * 255), (int) round($b * 255));
    }
}
