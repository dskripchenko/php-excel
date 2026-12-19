<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Rule;

use Dskripchenko\PhpExcel\Style\Color;
use Dskripchenko\PhpExcel\Style\Style;
use Dskripchenko\PhpExcel\Support\Xml;
use Dskripchenko\PhpExcel\Xlsx\StyleRegistry;
use InvalidArgumentException;

/**
 * A look Excel applies by itself, from the cell's value: a colour for values
 * over a limit, a scale from red to green, bars, icons. The look is a
 * {@see Style} whose font, fill, border and number format are laid over the
 * cell's own.
 *
 *     $sheet->conditionalFormat('B2:B100', Conditional::cell(Operator::GreaterThan, 1000, Style::new()->background('C6EFCE')));
 *     $sheet->conditionalFormat('C2:C100', Conditional::colorScale('F8696B', 'FFEB84', '63BE7B'));
 */
final readonly class Conditional
{
    /**
     * @param array<string, string> $attributes
     * @param list<string> $formulas
     */
    private function __construct(
        private string $type,
        private ?Style $style,
        private array $attributes = [],
        private array $formulas = [],
        private string $inner = '',
        private bool $stop = false,
    ) {
    }

    public static function cell(Operator $operator, mixed $a, mixed $b, Style $style): self
    {
        if ($operator->needsTwo() !== ($b !== null)) {
            throw new InvalidArgumentException($operator->needsTwo() ? 'between and notBetween need two values.' : 'This operator takes one value.');
        }
        $formulas = [Operand::xml($a)];
        if ($b !== null) {
            $formulas[] = Operand::xml($b);
        }

        return new self('cellIs', $style, ['operator' => $operator->value], $formulas);
    }

    /** Applies when the formula is true; refer to the first cell of the range, as in "=$A2>$B2". */
    public static function formula(string $formula, Style $style): self
    {
        return new self('expression', $style, [], [Xml::text(ltrim($formula, '='))]);
    }

    public static function duplicates(Style $style): self
    {
        return new self('duplicateValues', $style);
    }

    public static function unique(Style $style): self
    {
        return new self('uniqueValues', $style);
    }

    public static function top(int $count, Style $style, bool $percent = false): self
    {
        return self::ranked($count, $style, $percent, false);
    }

    public static function bottom(int $count, Style $style, bool $percent = false): self
    {
        return self::ranked($count, $style, $percent, true);
    }

    public static function aboveAverage(Style $style, bool $below = false): self
    {
        return new self('aboveAverage', $style, $below ? ['aboveAverage' => '0'] : []);
    }

    public static function containsText(string $text, Style $style): self
    {
        return new self('containsText', $style, ['operator' => 'containsText', 'text' => $text], ['@NOT(ISERROR(SEARCH("' . str_replace('"', '""', $text) . '",{cell})))']);
    }

    public static function blanks(Style $style): self
    {
        return new self('containsBlanks', $style, [], ['@LEN(TRIM({cell}))=0']);
    }

    public static function errors(Style $style): self
    {
        return new self('containsErrors', $style, [], ['@ISERROR({cell})']);
    }

    /** Two colours, or three with a midpoint at the 50th percentile. */
    public static function colorScale(string $low, string $middleOrHigh, ?string $high = null): self
    {
        $three = $high !== null;
        $cfvo = '<cfvo type="min"/>' . ($three ? '<cfvo type="percentile" val="50"/>' : '') . '<cfvo type="max"/>';
        $colors = '<color rgb="' . Color::normalize($low) . '"/>'
            . '<color rgb="' . Color::normalize($middleOrHigh) . '"/>'
            . ($three ? '<color rgb="' . Color::normalize((string) $high) . '"/>' : '');

        return new self('colorScale', null, [], [], '<colorScale>' . $cfvo . $colors . '</colorScale>');
    }

    public static function dataBar(string $color = '638EC6'): self
    {
        return new self('dataBar', null, [], [], '<dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="' . Color::normalize($color) . '"/></dataBar>');
    }

    public static function iconSet(IconSet $set, bool $reverse = false): self
    {
        $n = $set->count();
        $cfvo = '';
        for ($i = 0; $i < $n; $i++) {
            $cfvo .= '<cfvo type="percent" val="' . (int) floor(100 * $i / $n) . '"/>';
        }

        return new self('iconSet', null, [], [], '<iconSet iconSet="' . $set->value . '"' . ($reverse ? ' reverse="1"' : '') . '>' . $cfvo . '</iconSet>');
    }

    /** Later rules for the same cell are skipped once this one applies. */
    public function stopIfTrue(): self
    {
        return new self($this->type, $this->style, $this->attributes, $this->formulas, $this->inner, true);
    }

    /** @internal */
    public function toXml(string $topLeft, int $priority, StyleRegistry $styles): string
    {
        $x = '<cfRule type="' . $this->type . '"';
        if ($this->style !== null) {
            $x .= ' dxfId="' . $styles->dxf($this->style) . '"';
        }
        $x .= ' priority="' . $priority . '"';
        if ($this->stop) {
            $x .= ' stopIfTrue="1"';
        }
        foreach ($this->attributes as $k => $v) {
            $x .= ' ' . $k . '="' . Xml::attr($v) . '"';
        }
        $x .= '>';
        foreach ($this->formulas as $f) {
            $x .= '<formula>' . (str_starts_with($f, '@') ? Xml::text(str_replace('{cell}', $topLeft, substr($f, 1))) : $f) . '</formula>';
        }

        return $x . $this->inner . '</cfRule>';
    }

    private static function ranked(int $count, Style $style, bool $percent, bool $bottom): self
    {
        if ($count < 1 || $count > ($percent ? 100 : 1000)) {
            throw new InvalidArgumentException('The rank is 1 to 1000, or 1 to 100 percent.');
        }
        $a = ['rank' => (string) $count];
        if ($percent) {
            $a['percent'] = '1';
        }
        if ($bottom) {
            $a['bottom'] = '1';
        }

        return new self('top10', $style, $a);
    }
}
