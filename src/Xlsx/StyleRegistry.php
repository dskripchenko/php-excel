<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Xlsx;

use Dskripchenko\PhpExcel\Style\Border;
use Dskripchenko\PhpExcel\Style\NumberFormat;
use Dskripchenko\PhpExcel\Style\Style;
use Dskripchenko\PhpExcel\Support\Xml;
use WeakMap;

/**
 * Collects the distinct styles of a workbook and writes styles.xml. Cells refer
 * to a style by index, so the registry is filled while the sheets stream out
 * and written last.
 */
final class StyleRegistry
{
    private const BUILTIN_FORMATS = [
        'General' => 0,
        '0' => 1,
        '0.00' => 2,
        '#,##0' => 3,
        '#,##0.00' => 4,
        '0%' => 9,
        '0.00%' => 10,
        '0.00E+00' => 11,
        '@' => 49,
    ];

    /** @var array<string, int> */
    private array $fonts = [];
    /** @var array<string, int> */
    private array $fills = [];
    /** @var array<string, int> */
    private array $borders = [];
    /** @var array<string, int> format code => id */
    private array $customFormats = [];
    /** @var array<string, int> */
    private array $xfs = [];
    /** @var list<string> */
    private array $dxfs = [];
    /** @var array<string, int> */
    private array $dxfIndex = [];
    /** @var WeakMap<Style, int> */
    private WeakMap $cache;

    public function __construct(private readonly string $defaultFont = 'Calibri', private readonly float $defaultSize = 11.0)
    {
        $this->cache = new WeakMap();
        $this->fonts[$this->fontXml(new Style(), false)] = 0;
        $this->fills['<fill><patternFill patternType="none"/></fill>'] = 0;
        $this->fills['<fill><patternFill patternType="gray125"/></fill>'] = 1;
        $this->borders['<border><left/><right/><top/><bottom/><diagonal/></border>'] = 0;
        $this->xfs[$this->xfXml(0, 0, 0, 0, new Style())] = 0;
    }

    /** The index of the cell format for a style; 0 for none. */
    public function index(?Style $style): int
    {
        if ($style === null) {
            return 0;
        }
        if (isset($this->cache[$style])) {
            return $this->cache[$style];
        }
        $xf = $this->xfXml(
            $this->formatId($style->numberFormat),
            $this->intern($this->fonts, $this->fontXml($style, false)),
            $this->intern($this->fills, $this->fillXml($style->fill)),
            $this->intern($this->borders, $this->borderXml($style)),
            $style,
        );

        return $this->cache[$style] = $this->intern($this->xfs, $xf);
    }

    /** The index of a differential format, the look conditional formatting applies on top of a cell's own. */
    public function dxf(Style $style): int
    {
        $xml = '<dxf>' . $this->fontXml($style, true);
        if ($style->numberFormat !== null && $style->numberFormat !== NumberFormat::GENERAL) {
            $xml .= '<numFmt numFmtId="' . $this->formatId($style->numberFormat) . '" formatCode="'
                . Xml::attr($style->numberFormat) . '"/>';
        }
        if ($style->fill !== null) {
            $xml .= '<fill><patternFill patternType="solid"><fgColor rgb="' . $style->fill . '"/><bgColor rgb="'
                . $style->fill . '"/></patternFill></fill>';
        }
        $border = $this->borderXml($style);
        if ($border !== '<border><left/><right/><top/><bottom/><diagonal/></border>') {
            $xml .= $border;
        }
        $xml .= '</dxf>';

        return $this->dxfIndex[$xml] ??= array_push($this->dxfs, $xml) - 1;
    }

    public function toXml(): string
    {
        $xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' . "\n"
            . '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">';
        if ($this->customFormats !== []) {
            $xml .= '<numFmts count="' . count($this->customFormats) . '">';
            foreach ($this->customFormats as $code => $id) {
                $xml .= '<numFmt numFmtId="' . $id . '" formatCode="' . Xml::attr($code) . '"/>';
            }
            $xml .= '</numFmts>';
        }
        $xml .= '<fonts count="' . count($this->fonts) . '">' . implode('', array_keys($this->fonts)) . '</fonts>'
            . '<fills count="' . count($this->fills) . '">' . implode('', array_keys($this->fills)) . '</fills>'
            . '<borders count="' . count($this->borders) . '">' . implode('', array_keys($this->borders)) . '</borders>'
            . '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            . '<cellXfs count="' . count($this->xfs) . '">' . implode('', array_keys($this->xfs)) . '</cellXfs>'
            . '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
            . '<dxfs count="' . count($this->dxfs) . '">' . implode('', $this->dxfs) . '</dxfs>'
            . '<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>'
            . '</styleSheet>';

        return $xml;
    }

    /**
     * @param array<string, int> $pool
     */
    private function intern(array &$pool, string $xml): int
    {
        return $pool[$xml] ??= count($pool);
    }

    private function formatId(?string $code): int
    {
        if ($code === null) {
            return 0;
        }
        if (isset(self::BUILTIN_FORMATS[$code])) {
            return self::BUILTIN_FORMATS[$code];
        }

        return $this->customFormats[$code] ??= 164 + count($this->customFormats);
    }

    private function fontXml(Style $s, bool $differential): string
    {
        $x = '<font>';
        if ($s->bold) {
            $x .= '<b/>';
        }
        if ($s->italic) {
            $x .= '<i/>';
        }
        if ($s->strike) {
            $x .= '<strike/>';
        }
        if ($s->underline !== null) {
            $x .= '<u' . ($s->underline->value === 'single' ? '' : ' val="' . $s->underline->value . '"') . '/>';
        }
        if (!$differential) {
            $x .= '<sz val="' . ($s->fontSize ?? $this->defaultSize) . '"/>';
        }
        if ($s->color !== null) {
            $x .= '<color rgb="' . $s->color . '"/>';
        }
        if (!$differential) {
            $x .= '<name val="' . Xml::attr($s->fontName ?? $this->defaultFont) . '"/><family val="2"/>';
        }

        return $x . '</font>';
    }

    private function fillXml(?string $color): string
    {
        if ($color === null) {
            return '<fill><patternFill patternType="none"/></fill>';
        }

        return '<fill><patternFill patternType="solid"><fgColor rgb="' . $color . '"/><bgColor indexed="64"/></patternFill></fill>';
    }

    private function borderXml(Style $s): string
    {
        $side = static fn (string $tag, ?Border $b): string => $b === null
            ? "<{$tag}/>"
            : "<{$tag} style=\"{$b->style->value}\"><color rgb=\"{$b->color}\"/></{$tag}>";

        return '<border>' . $side('left', $s->borderLeft) . $side('right', $s->borderRight)
            . $side('top', $s->borderTop) . $side('bottom', $s->borderBottom) . '<diagonal/></border>';
    }

    private function xfXml(int $numFmtId, int $fontId, int $fillId, int $borderId, Style $s): string
    {
        $x = '<xf numFmtId="' . $numFmtId . '" fontId="' . $fontId . '" fillId="' . $fillId . '" borderId="' . $borderId . '" xfId="0"';
        if ($numFmtId !== 0) {
            $x .= ' applyNumberFormat="1"';
        }
        if ($fontId !== 0) {
            $x .= ' applyFont="1"';
        }
        if ($fillId !== 0) {
            $x .= ' applyFill="1"';
        }
        if ($borderId !== 0) {
            $x .= ' applyBorder="1"';
        }

        $align = '';
        if ($s->horizontal !== null) {
            $align .= ' horizontal="' . $s->horizontal->value . '"';
        }
        if ($s->vertical !== null) {
            $align .= ' vertical="' . $s->vertical->value . '"';
        }
        if ($s->rotation !== null) {
            $align .= ' textRotation="' . ($s->rotation < 0 ? 90 - $s->rotation : $s->rotation) . '"';
        }
        if ($s->wrap) {
            $align .= ' wrapText="1"';
        }
        if ($s->indent > 0) {
            $align .= ' indent="' . $s->indent . '"';
        }
        if ($s->shrink) {
            $align .= ' shrinkToFit="1"';
        }
        $protect = !$s->locked || $s->hiddenFormula;

        if ($align === '' && !$protect) {
            return $x . '/>';
        }
        $x .= ($align !== '' ? ' applyAlignment="1"' : '') . ($protect ? ' applyProtection="1"' : '') . '>';
        if ($align !== '') {
            $x .= '<alignment' . $align . '/>';
        }
        if ($protect) {
            $x .= '<protection locked="' . ($s->locked ? '1' : '0') . '" hidden="' . ($s->hiddenFormula ? '1' : '0') . '"/>';
        }

        return $x . '</xf>';
    }
}
