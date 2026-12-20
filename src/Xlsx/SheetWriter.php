<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Xlsx;

use DateTimeInterface;
use Dskripchenko\PhpExcel\Drawing\Chart;
use Dskripchenko\PhpExcel\Drawing\Image;
use Dskripchenko\PhpExcel\Page\PageSetup;
use Dskripchenko\PhpExcel\Rule\Conditional;
use Dskripchenko\PhpExcel\Rule\Validation;
use Dskripchenko\PhpExcel\Style\NumberFormat;
use Dskripchenko\PhpExcel\Style\Style;
use Dskripchenko\PhpExcel\Support\Ref;
use Dskripchenko\PhpExcel\Support\Xml;
use Dskripchenko\PhpExcel\Value\Cell;
use Dskripchenko\PhpExcel\Value\Formula;
use Dskripchenko\PhpExcel\Value\Hyperlink;
use Dskripchenko\PhpExcel\Zip\ZipStream;
use InvalidArgumentException;
use LogicException;

/**
 * One sheet of a workbook being written. Rows go to the archive as they are
 * added and are not kept; what is kept is small: merged ranges, links, and the
 * other things the format places after the rows.
 */
final class SheetWriter
{
    private const FLUSH_AT = 65536;
        private const MAX_LINKS = 65530;
    private const MAX_DRAWINGS = 1000;
    private const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    private const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

    private string $buf = '';
    private int $row = 0;
    private int $maxColumn = 0;
    private bool $closed = false;
    private bool $formulas = false;

    /** @var list<array{0: int, 1: int, 2: int, 3: int}> */
    private array $merges = [];
    /** @var list<array{ref: string, target: string, tooltip: ?string, internal: bool}> */
    private array $links = [];
    /** @var list<array{0: string, 1: string, 2: Conditional}> */
    private array $conditionals = [];
    /** @var list<array{0: string, 1: Validation}> */
    private array $validations = [];
    /** @var list<array{kind: string, object: Image|Chart, row: int, col: int, dx: int, dy: int, w: int, h: int, descr: ?string}> */
    private array $drawings = [];
    private bool $filter = false;
    private ?string $filterRange = null;
    private int $filterHeaderRow = 1;
    private ?string $filterResolved = null;

    /** @var array<int, Style> column index => style of its empty cells */
    private array $columnStyles = [];
    /** @var array<int, array{0: Style, 1: int}> */
    private array $dateStyles = [];
    private ?int $linkStyle = null;

    public function __construct(
        private readonly ZipStream $zip,
        private readonly StyleRegistry $styles,
        private readonly int $index,
        private readonly string $name,
        private readonly SheetOptions $options,
        bool $selected,
        bool $zip64,
    ) {
        foreach ($options->columns() as $from => $c) {
            if ($c['style'] !== null) {
                for ($i = $from; $i <= $c['max']; $i++) {
                    $this->columnStyles[$i] = $c['style'];
                }
            }
        }
        $this->zip->beginEntry($this->partName(), $zip64);
        $this->buf = $this->head($selected);
    }

    public function name(): string
    {
        return $this->name;
    }

    public function index(): int
    {
        return $this->index;
    }

    public function partName(): string
    {
        return 'xl/worksheets/sheet' . $this->index . '.xml';
    }

    /** The number of the last row written. */
    public function currentRow(): int
    {
        return $this->row;
    }

    public function hasFormulas(): bool
    {
        return $this->formulas;
    }

    /**
     * Appends a row. A cell is a string, number, bool, DateTimeInterface,
     * CellError, Formula, Hyperlink, null (an empty cell), or a Cell carrying its own
     * style. A cell without a style takes the row's, or else its column's.
     *
     * @param array<array-key, mixed> $cells
     */
    public function addRow(array $cells, ?Style $style = null, ?float $height = null, bool $hidden = false, int $outlineLevel = 0): static
    {
        $this->assertOpen();
        if ($this->row + 1 > Ref::MAX_ROWS) {
            throw new LogicException('A sheet holds at most ' . Ref::MAX_ROWS . ' rows.');
        }
        if ($height !== null && ($height < 0 || $height > 409)) {
            throw new InvalidArgumentException('Row height must be between 0 and 409 points.');
        }
        if ($outlineLevel < 0 || $outlineLevel > 7) {
            throw new InvalidArgumentException('Outline level must be between 0 and 7.');
        }
        $this->row++;

        $x = '<row r="' . $this->row . '"';
        if ($height !== null) {
            $x .= ' ht="' . $height . '" customHeight="1"';
        }
        if ($hidden) {
            $x .= ' hidden="1"';
        }
        if ($outlineLevel > 0) {
            $x .= ' outlineLevel="' . $outlineLevel . '"';
        }
        $x .= '>';

        $col = 0;
        foreach ($cells as $value) {
            if (++$col > Ref::MAX_COLUMNS) {
                throw new LogicException('A sheet holds at most ' . Ref::MAX_COLUMNS . ' columns.');
            }
            $x .= $this->cell($col, $value, $style);
        }
        if ($col > $this->maxColumn) {
            $this->maxColumn = $col;
        }
        $this->buf .= $x . '</row>';
        if (strlen($this->buf) >= self::FLUSH_AT) {
            $this->flush();
        }

        return $this;
    }

    /**
     * @param iterable<array<array-key, mixed>> $rows
     */
    public function addRows(iterable $rows, ?Style $style = null): static
    {
        foreach ($rows as $cells) {
            $this->addRow($cells, $style);
        }

        return $this;
    }

    /** Leaves $count rows empty. */
    public function skipRows(int $count = 1): static
    {
        $this->assertOpen();
        if ($count < 0 || $this->row + $count > Ref::MAX_ROWS) {
            throw new InvalidArgumentException('Cannot skip that many rows.');
        }
        $this->row += $count;

        return $this;
    }

    /** Merges a range such as "A1:C1". Ranges must not overlap. */
    public function mergeCells(string $range): static
    {
        $this->assertOpen();
        $r = Ref::parseRange($range);
        if ($r[0] === $r[2] && $r[1] === $r[3]) {
            throw new InvalidArgumentException('A merged range needs at least two cells.');
        }
        foreach ($this->merges as $m) {
            if ($r[0] <= $m[2] && $r[2] >= $m[0] && $r[1] <= $m[3] && $r[3] >= $m[1]) {
                throw new InvalidArgumentException("Range {$range} overlaps an already merged range.");
            }
        }
        $this->merges[] = $r;

        return $this;
    }

    /**
     * Applies a rule to a range, or to several separated by spaces ("A2:A9 C2:C9").
     * Rules are checked in the order they were added.
     */
    public function conditionalFormat(string $range, Conditional $rule): static
    {
        $this->assertOpen();
        [$sqref, $first] = self::sqref($range);
        $this->conditionals[] = [$sqref, Ref::cell($first[0], $first[1]), $rule];

        return $this;
    }

    /** Limits what the cells of a range may hold. Several ranges are separated by spaces. */
    public function validate(string $range, Validation $rule): static
    {
        $this->assertOpen();
        $this->validations[] = [self::sqref($range)[0], $rule];

        return $this;
    }

    /**
     * @return array{0: string, 1: array{0: int, 1: int}} the normalised reference list and the row and column of its first cell
     */
    private static function sqref(string $range): array
    {
        $parts = preg_split('/\s+/', trim($range)) ?: [];
        if ($parts === [] || $parts[0] === '') {
            throw new InvalidArgumentException('A range is needed.');
        }
        $head = Ref::parseRange($parts[0]);
        foreach ($parts as $p) {
            Ref::parseRange($p);
        }

        return [implode(' ', array_map(static fn (string $p): string => str_replace('$', '', $p), $parts)), [$head[0], $head[1]]];
    }

    /**
     * Adds filter buttons to a header row. With no range, the filter covers
     * the columns and rows written by the time the sheet is closed.
     */
    public function autoFilter(?string $range = null, int $headerRow = 1): static
    {
        $this->assertOpen();
        if ($range !== null) {
            Ref::parseRange($range);
        }
        if ($headerRow < 1) {
            throw new InvalidArgumentException('The header row starts at 1.');
        }
        $this->filter = true;
        $this->filterRange = $range;
        $this->filterHeaderRow = $headerRow;

        return $this;
    }

    /** The filter's range once the sheet is closed, such as "A1:D100". */
    public function autoFilterRange(): ?string
    {
        return $this->filterResolved;
    }

    /**
     * @return list<array{ref: string, target: string, tooltip: ?string, internal: bool}>
     */
    public function links(): array
    {
        return $this->links;
    }

    /**
     * Places a picture with its top left corner in a cell, at its own size unless a width or a height in pixels is
     * given; with one of them the other keeps the proportions.
     */
    public function addImage(Image $image, string $cell, ?int $width = null, ?int $height = null, int $offsetX = 0, int $offsetY = 0, ?string $description = null): static
    {
        $this->assertOpen();
        if ($width === null && $height === null) {
            [$width, $height] = [$image->width, $image->height];
        } elseif ($width === null) {
            $width = max(1, (int) round($image->width * $height / $image->height));
        } elseif ($height === null) {
            $height = max(1, (int) round($image->height * $width / $image->width));
        }

        return $this->place('image', $image, $cell, $width, (int) $height, $offsetX, $offsetY, $description);
    }

    /** Places a chart with its top left corner in a cell; the size is in pixels. */
    public function addChart(Chart $chart, string $cell, int $width = 480, int $height = 288, int $offsetX = 0, int $offsetY = 0): static
    {
        $this->assertOpen();

        return $this->place('chart', $chart, $cell, $width, $height, $offsetX, $offsetY, null);
    }

    private function place(string $kind, Image|Chart $object, string $cell, int $w, int $h, int $dx, int $dy, ?string $descr): static
    {
        if ($w < 1 || $h < 1 || $w > 4000 || $h > 4000) {
            throw new InvalidArgumentException('A picture or chart is 1 to 4000 pixels wide and tall.');
        }
        if ($dx < 0 || $dy < 0 || $dx > 4000 || $dy > 4000) {
            throw new InvalidArgumentException('The offset in a cell is 0 to 4000 pixels.');
        }
        if (count($this->drawings) >= self::MAX_DRAWINGS) {
            throw new LogicException('A sheet holds at most ' . self::MAX_DRAWINGS . ' pictures and charts.');
        }
        [$row, $col] = Ref::parseCell($cell);
        $this->drawings[] = ['kind' => $kind, 'object' => $object, 'row' => $row - 1, 'col' => $col - 1, 'dx' => $dx, 'dy' => $dy, 'w' => $w, 'h' => $h, 'descr' => $descr];

        return $this;
    }

    /**
     * @internal Read by the workbook writer.
     *
     * @return list<array{kind: string, object: Image|Chart, row: int, col: int, dx: int, dy: int, w: int, h: int, descr: ?string}>
     */
    public function drawings(): array
    {
        return $this->drawings;
    }

    public function pageSetup(): PageSetup
    {
        return $this->options->pageSetup();
    }

    public function options(): SheetOptions
    {
        return $this->options;
    }

    /** @internal Called by the workbook writer. */
    public function finish(): void
    {
        if ($this->closed) {
            return;
        }
        $this->buf .= '</sheetData>';
        if ($this->options->protection() !== null) {
            $this->buf .= $this->options->protection()->toXml();
        }

        if ($this->filter) {
            $this->filterResolved = $this->filterRange
                ?? ($this->maxColumn > 0 && $this->row >= $this->filterHeaderRow
                    ? Ref::range($this->filterHeaderRow, 1, $this->row, $this->maxColumn)
                    : null);
            if ($this->filterResolved !== null) {
                $this->buf .= '<autoFilter ref="' . $this->filterResolved . '"/>';
            }
        }
        if ($this->merges !== []) {
            $this->buf .= '<mergeCells count="' . count($this->merges) . '">';
            foreach ($this->merges as $m) {
                $this->buf .= '<mergeCell ref="' . Ref::range(...$m) . '"/>';
            }
            $this->buf .= '</mergeCells>';
        }
        $priority = 0;
        foreach ($this->conditionals as [$sqref, $topLeft, $rule]) {
            $this->buf .= '<conditionalFormatting sqref="' . $sqref . '">' . $rule->toXml($topLeft, ++$priority, $this->styles) . '</conditionalFormatting>';
        }
        if ($this->validations !== []) {
            $this->buf .= '<dataValidations count="' . count($this->validations) . '">';
            foreach ($this->validations as [$sqref, $rule]) {
                $this->buf .= $rule->toXml($sqref);
            }
            $this->buf .= '</dataValidations>';
        }
        if ($this->links !== []) {
            $this->buf .= '<hyperlinks>';
            $rid = 0;
            foreach ($this->links as $l) {
                $this->buf .= '<hyperlink ref="' . $l['ref'] . '"';
                if ($l['internal']) {
                    $this->buf .= ' location="' . Xml::attr($l['target']) . '"';
                } else {
                    $this->buf .= ' r:id="rId' . ++$rid . '"';
                }
                if ($l['tooltip'] !== null) {
                    $this->buf .= ' tooltip="' . Xml::attr($l['tooltip']) . '"';
                }
                $this->buf .= '/>';
            }
            $this->buf .= '</hyperlinks>';
        }
        $this->buf .= $this->printXml($this->options->pageSetup());
        if ($this->drawings !== []) {
            $this->buf .= '<drawing r:id="rId' . (count(array_filter($this->links, static fn (array $l): bool => !$l['internal'])) + 1) . '"/>';
        }
        $this->buf .= '</worksheet>';
        $this->flush();
        $this->zip->endEntry();
        $this->closed = true;
    }

    /** Relationship part for the external links and the drawing, or null when there are none. */
    public function relationshipsXml(?int $drawingNumber = null): ?string
    {
        $x = '';
        $rid = 0;
        foreach ($this->links as $l) {
            if (!$l['internal']) {
                $x .= '<Relationship Id="rId' . ++$rid . '" Type="' . self::NS_R . '/hyperlink" Target="'
                    . Xml::attr($l['target']) . '" TargetMode="External"/>';
            }
        }

        if ($drawingNumber !== null) {
            $x .= '<Relationship Id="rId' . (++$rid) . '" Type="' . self::NS_R . '/drawing" Target="../drawings/drawing' . $drawingNumber . '.xml"/>';
        }

        return $x === '' ? null : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' . "\n"
            . '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' . $x . '</Relationships>';
    }

    private function head(bool $selected): string
    {
        $o = $this->options;
        $page = $o->pageSetup();
        $x = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' . "\n"
            . '<worksheet xmlns="' . self::NS . '" xmlns:r="' . self::NS_R . '">';

        if ($o->tabColorValue() !== null || $page->fitsPages()) {
            $x .= '<sheetPr>';
            if ($o->tabColorValue() !== null) {
                $x .= '<tabColor rgb="' . $o->tabColorValue() . '"/>';
            }
            if ($page->fitsPages()) {
                $x .= '<pageSetUpPr fitToPage="1"/>';
            }
            $x .= '</sheetPr>';
        }

        $x .= '<sheetViews><sheetView';
        if (!$o->showGridlines()) {
            $x .= ' showGridLines="0"';
        }
        if (!$o->showHeadings()) {
            $x .= ' showRowColHeaders="0"';
        }
        if ($o->isRightToLeft()) {
            $x .= ' rightToLeft="1"';
        }
        if ($selected) {
            $x .= ' tabSelected="1"';
        }
        if ($o->zoomPercent() !== 100) {
            $x .= ' zoomScale="' . $o->zoomPercent() . '" zoomScaleNormal="' . $o->zoomPercent() . '"';
        }
        $x .= ' workbookViewId="0">' . $this->paneXml($o->freezeRows(), $o->freezeColumns()) . '</sheetView></sheetViews>';

        $x .= '<sheetFormatPr defaultRowHeight="' . ($o->rowHeight() ?? 15) . '"'
            . ($o->rowHeight() !== null ? ' customHeight="1"' : '')
            . ($o->columnWidth() !== null ? ' defaultColWidth="' . $o->columnWidth() . '"' : '') . '/>';

        if ($o->columns() !== []) {
            $x .= '<cols>';
            foreach ($o->columns() as $from => $c) {
                $width = $c['width'] ?? $o->columnWidth() ?? 9.140625;
                $x .= '<col min="' . $from . '" max="' . $c['max'] . '" width="' . $width . '"'
                    . ($c['width'] !== null ? ' customWidth="1"' : '')
                    . ($c['style'] !== null ? ' style="' . $this->styles->index($c['style']) . '"' : '')
                    . ($c['hidden'] ? ' hidden="1"' : '') . '/>';
            }
            $x .= '</cols>';
        }

        return $x . '<sheetData>';
    }

    private function paneXml(int $rows, int $columns): string
    {
        if ($rows === 0 && $columns === 0) {
            return '';
        }
        $top = Ref::cell($rows + 1, $columns + 1);
        if ($rows > 0 && $columns > 0) {
            return '<pane xSplit="' . $columns . '" ySplit="' . $rows . '" topLeftCell="' . $top . '" activePane="bottomRight" state="frozen"/>'
                . '<selection pane="topRight"/><selection pane="bottomLeft"/>'
                . '<selection pane="bottomRight" activeCell="' . $top . '" sqref="' . $top . '"/>';
        }
        if ($rows > 0) {
            return '<pane ySplit="' . $rows . '" topLeftCell="' . $top . '" activePane="bottomLeft" state="frozen"/>'
                . '<selection pane="bottomLeft" activeCell="' . $top . '" sqref="' . $top . '"/>';
        }

        return '<pane xSplit="' . $columns . '" topLeftCell="' . $top . '" activePane="topRight" state="frozen"/>'
            . '<selection pane="topRight" activeCell="' . $top . '" sqref="' . $top . '"/>';
    }

    private function printXml(PageSetup $p): string
    {
        $x = '';
        if ($p->centerHorizontally || $p->centerVertically || $p->gridlines || $p->headings) {
            $x .= '<printOptions'
                . ($p->centerHorizontally ? ' horizontalCentered="1"' : '')
                . ($p->centerVertically ? ' verticalCentered="1"' : '')
                . ($p->headings ? ' headings="1"' : '')
                . ($p->gridlines ? ' gridLines="1"' : '') . '/>';
        }
        $x .= '<pageMargins left="' . $p->marginLeft . '" right="' . $p->marginRight . '" top="' . $p->marginTop
            . '" bottom="' . $p->marginBottom . '" header="' . $p->marginHeader . '" footer="' . $p->marginFooter . '"/>';

        $attrs = '';
        if ($p->paper !== null) {
            $attrs .= ' paperSize="' . $p->paper->value . '"';
        }
        if ($p->scale !== null) {
            $attrs .= ' scale="' . $p->scale . '"';
        }
        if ($p->fitToWidth !== null) {
            $attrs .= ' fitToWidth="' . $p->fitToWidth . '"';
        }
        if ($p->fitToHeight !== null) {
            $attrs .= ' fitToHeight="' . $p->fitToHeight . '"';
        }
        if ($p->firstPageNumber !== null) {
            $attrs .= ' firstPageNumber="' . $p->firstPageNumber . '" useFirstPageNumber="1"';
        }
        if ($p->orientation !== null) {
            $attrs .= ' orientation="' . $p->orientation->value . '"';
        }
        if ($attrs !== '') {
            $x .= '<pageSetup' . $attrs . '/>';
        }
        if ($p->header !== null || $p->footer !== null) {
            $x .= '<headerFooter>'
                . ($p->header !== null ? '<oddHeader>' . Xml::text($p->header) . '</oddHeader>' : '')
                . ($p->footer !== null ? '<oddFooter>' . Xml::text($p->footer) . '</oddFooter>' : '')
                . '</headerFooter>';
        }

        return $x;
    }

    private function cell(int $col, mixed $value, ?Style $rowStyle): string
    {
        $style = $rowStyle;
        if ($value instanceof Cell) {
            $style = $value->style ?? $rowStyle;
            $value = $value->value;
        }
        $style ??= $this->columnStyles[$col] ?? null;
        $ref = Ref::column($col) . $this->row;

        if ($value instanceof Hyperlink) {
            if (count($this->links) >= self::MAX_LINKS) {
                throw new LogicException('A sheet holds at most ' . self::MAX_LINKS . ' links.');
            }
            $this->links[] = ['ref' => $ref, 'target' => $value->target, 'tooltip' => $value->tooltip, 'internal' => $value->internal];
            $s = $style === null ? ' s="' . $this->linkStyle() . '"' : $this->s($style);

            return CellXml::string($ref, $s, $value->text ?? $value->target);
        }
        if ($value === null || $value === '') {
            return $style === null ? '' : '<c r="' . $ref . '" s="' . $this->styles->index($style) . '"/>';
        }
        if ($value instanceof Formula) {
            $this->formulas = true;
        }

        return CellXml::encode($ref, $value, $this->s($style), fn (bool $time): int => $this->dateStyle($style, $time));
    }

    private function s(?Style $style): string
    {
        if ($style === null) {
            return '';
        }
        $i = $this->styles->index($style);

        return $i === 0 ? '' : ' s="' . $i . '"';
    }

    /** A date shows as a date even in a style that names no format. */
    private function dateStyle(?Style $style, bool $time): int
    {
        if ($style !== null && $style->numberFormat !== null) {
            return $this->styles->index($style);
        }
        $key = ($style === null ? 0 : spl_object_id($style)) * 2 + ($time ? 1 : 0);
        if (!isset($this->dateStyles[$key])) {
            $base = $style ?? new Style();
            $this->dateStyles[$key] = [$base, $this->styles->index($base->format($time ? NumberFormat::DATE_TIME : NumberFormat::DATE))];
        }

        return $this->dateStyles[$key][1];
    }

    private function linkStyle(): int
    {
        return $this->linkStyle ??= $this->styles->index(Style::new()->color('0563C1')->underline());
    }

    private function flush(): void
    {
        if ($this->buf !== '') {
            $this->zip->write($this->buf);
            $this->buf = '';
        }
    }

    private function assertOpen(): void
    {
        if ($this->closed) {
            throw new LogicException('The sheet is closed: a new sheet closes the previous one.');
        }
    }
}
