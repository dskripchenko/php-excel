<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Drawing;

use InvalidArgumentException;

/**
 * A chart over cells of the workbook. It does not hold the data: a series
 * names the cells, and Excel draws from them. Give a series its values as a
 * cache and viewers that do not recalculate show the chart too.
 *
 *     $sheet->addChart(
 *         Chart::column()->title('Sales')->series(values: 'B2:B5', categories: 'A2:A5', nameRef: 'B1'),
 *         'D2',
 *     );
 *
 * A range without a sheet name is on the sheet the chart is added to.
 */
final class Chart
{
    public const MAX_SERIES = 255;
    public const LEGENDS = ['right', 'bottom', 'top', 'none'];

    private ?string $title = null;
    private bool $stacked = false;
    private bool $smooth = false;
    private string $legend = 'right';
    private ?string $xTitle = null;
    private ?string $yTitle = null;
    /** @var list<array{values: string, name: ?string, nameRef: ?string, categories: ?string, color: ?string, cache: ?list<float|int|null>, categoryCache: ?list<string>}> */
    private array $series = [];

    private function __construct(public readonly ChartType $type)
    {
    }

    public static function column(): self
    {
        return new self(ChartType::Column);
    }

    public static function bar(): self
    {
        return new self(ChartType::Bar);
    }

    public static function line(): self
    {
        return new self(ChartType::Line);
    }

    public static function area(): self
    {
        return new self(ChartType::Area);
    }

    public static function pie(): self
    {
        return new self(ChartType::Pie);
    }

    public static function doughnut(): self
    {
        return new self(ChartType::Doughnut);
    }

    public static function scatter(): self
    {
        return new self(ChartType::Scatter);
    }

    public function title(?string $title): self
    {
        $c = clone $this;
        $c->title = $title;

        return $c;
    }

    /** Stacks the series of a column, bar, line or area chart. */
    public function stacked(bool $on = true): self
    {
        $c = clone $this;
        $c->stacked = $on;

        return $c;
    }

    /** Smooths the lines of a line or scatter chart. */
    public function smooth(bool $on = true): self
    {
        $c = clone $this;
        $c->smooth = $on;

        return $c;
    }

    /** Where the legend goes: right, bottom, top, or none. */
    public function legend(string $position): self
    {
        if (!in_array($position, self::LEGENDS, true)) {
            throw new InvalidArgumentException('The legend goes ' . implode(', ', self::LEGENDS) . '.');
        }
        $c = clone $this;
        $c->legend = $position;

        return $c;
    }

    public function axisTitles(?string $x, ?string $y): self
    {
        $c = clone $this;
        $c->xTitle = $x;
        $c->yTitle = $y;

        return $c;
    }

    /**
     * Adds a series. $values and $categories are ranges such as "B2:B10" or "'Other sheet'!B2:B10"; a scatter chart
     * takes its x values from $categories. The name is a text or a cell ($nameRef).
     *
     * @param list<float|int|null>|null $cache The values, for viewers that do not recalculate.
     * @param list<string>|null $categoryCache The category labels, likewise.
     */
    public function series(
        string $values,
        ?string $name = null,
        ?string $categories = null,
        ?string $color = null,
        ?string $nameRef = null,
        ?array $cache = null,
        ?array $categoryCache = null,
    ): self {
        if (count($this->series) >= self::MAX_SERIES) {
            throw new InvalidArgumentException('A chart holds at most ' . self::MAX_SERIES . ' series.');
        }
        self::checkRange($values);
        foreach ([$categories, $nameRef] as $ref) {
            if ($ref !== null) {
                self::checkRange($ref);
            }
        }
        if ($color !== null && preg_match('/^[0-9A-Fa-f]{6}$/', $color) !== 1) {
            throw new InvalidArgumentException('A series colour is six hex digits such as "4E79A7".');
        }
        $c = clone $this;
        $c->series[] = [
            'values' => $values,
            'name' => $name,
            'nameRef' => $nameRef,
            'categories' => $categories,
            'color' => $color === null ? null : strtoupper($color),
            'cache' => $cache,
            'categoryCache' => $categoryCache,
        ];

        return $c;
    }

    /** @internal */
    public function toXml(string $sheetName): string
    {
        if ($this->series === []) {
            throw new \LogicException('A chart needs at least one series.');
        }

        return ChartXml::render($this->type, $this->title, $this->stacked, $this->smooth, $this->legend, $this->xTitle, $this->yTitle, $this->series, $sheetName);
    }

    private static function checkRange(string $ref): void
    {
        if (preg_match('/^(?:(?:\'(?:[^\']|\'\')+\'|[^\s!\'\[\]:*?\/\\\\]+)!)?\$?[A-Za-z]{1,3}\$?[1-9][0-9]*(?::\$?[A-Za-z]{1,3}\$?[1-9][0-9]*)?$/', $ref) !== 1) {
            throw new InvalidArgumentException("\"{$ref}\" is not a cell range such as \"B2:B10\" or \"'Sheet 2'!B2:B10\".");
        }
    }
}
