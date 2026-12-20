<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Pdf;

use DOMDocument;
use DOMElement;
use DOMXPath;
use Dskripchenko\PhpExcel\Exception\InvalidFileException;
use Dskripchenko\PhpExcel\Page\Orientation;
use Dskripchenko\PhpExcel\Page\PageSetup;
use Dskripchenko\PhpExcel\Page\PaperSize;
use Dskripchenko\PhpExcel\Support\Ref;
use Dskripchenko\PhpExcel\Value\CellError;
use InvalidArgumentException;
use ZipArchive;

/**
 * A whole workbook read into memory, for printing: sheets with their cells,
 * formats, sizes, merged cells and page setup. Unlike the row reader it holds
 * every cell, so it suits documents you print, not millions of rows.
 */
final class Book
{
    private const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    private const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    private const NS_PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
    private const MAX_PART = 512 * 1024 * 1024;

    private ZipArchive $zip;
    private ?string $tempFile = null;
    private bool $date1904 = false;
    private Styles $styles;
    /** @var list<string> */
    private array $shared = [];
    /** @var list<Sheet> */
    private array $sheets = [];
    /** @var array<int, array{area: ?string, rows: ?string, columns: ?string}> Print names by sheet position. */
    private array $names = [];

    private function __construct(string $path, private readonly int $maxCells)
    {
        $this->zip = new ZipArchive();
        $code = $this->zip->open($path, ZipArchive::RDONLY);
        if ($code !== true) {
            throw new InvalidFileException("Cannot open \"{$path}\" as a zip archive (code {$code}).");
        }
        $this->load();
    }

    public function __destruct()
    {
        $this->zip->close();
        if ($this->tempFile !== null) {
            @unlink($this->tempFile);
        }
    }

    public static function open(string $path, int $maxCells = 5_000_000): self
    {
        if (!is_file($path) || !is_readable($path)) {
            throw new InvalidArgumentException("\"{$path}\" is not a readable file.");
        }

        return new self($path, $maxCells);
    }

    /** @param resource $stream */
    public static function fromStream($stream, int $maxCells = 5_000_000): self
    {
        if (!is_resource($stream)) {
            throw new InvalidArgumentException('fromStream needs a stream resource.');
        }
        $temp = tempnam(sys_get_temp_dir(), 'pexl');
        if ($temp === false) {
            throw new \RuntimeException('Cannot create a temporary file.');
        }
        $out = fopen($temp, 'wb');
        if ($out === false || stream_copy_to_stream($stream, $out) === false) {
            @unlink($temp);
            throw new \RuntimeException('Cannot copy the stream.');
        }
        fclose($out);
        try {
            $book = new self($temp, $maxCells);
        } catch (\Throwable $e) {
            @unlink($temp);
            throw $e;
        }
        $book->tempFile = $temp;

        return $book;
    }

    /** @return list<Sheet> */
    public function sheets(): array
    {
        return $this->sheets;
    }

    public function styles(): Styles
    {
        return $this->styles;
    }

    public function date1904(): bool
    {
        return $this->date1904;
    }

    private function load(): void
    {
        $rels = $this->dom('_rels/.rels');
        $workbookPart = null;
        foreach ($this->xpath($rels)->query('//p:Relationship') ?: [] as $rel) {
            if ($rel instanceof DOMElement && str_ends_with($rel->getAttribute('Type'), '/officeDocument')) {
                $workbookPart = self::resolve('', $rel->getAttribute('Target'));
            }
        }
        if ($workbookPart === null) {
            throw new InvalidFileException('The archive has no workbook part; it is not an .xlsx file.');
        }
        $dir = dirname($workbookPart) === '.' ? '' : dirname($workbookPart);
        $relsPart = ($dir === '' ? '' : $dir . '/') . '_rels/' . basename($workbookPart) . '.rels';
        $targets = [];
        foreach ($this->xpath($this->dom($relsPart))->query('//p:Relationship') ?: [] as $rel) {
            if ($rel instanceof DOMElement) {
                $targets[$rel->getAttribute('Id')] = [$rel->getAttribute('Type'), self::resolve($dir, $rel->getAttribute('Target'))];
            }
        }

        $wb = $this->dom($workbookPart);
        $x = $this->xpath($wb);
        $pr = $this->one($x, '//m:workbookPr');
        $this->date1904 = $pr !== null && in_array($pr->getAttribute('date1904'), ['1', 'true'], true);

        $stylesPart = $themePart = $sharedPart = null;
        foreach ($targets as [$type, $target]) {
            if (str_ends_with($type, '/styles')) {
                $stylesPart = $target;
            } elseif (str_ends_with($type, '/theme')) {
                $themePart = $target;
            } elseif (str_ends_with($type, '/sharedStrings')) {
                $sharedPart = $target;
            }
        }
        $this->styles = new Styles(
            $stylesPart !== null && $this->zip->locateName($stylesPart) !== false ? $this->dom($stylesPart) : null,
            $themePart !== null && $this->zip->locateName($themePart) !== false ? $this->dom($themePart) : null,
        );
        if ($sharedPart !== null && $this->zip->locateName($sharedPart) !== false) {
            $this->readShared($this->dom($sharedPart));
        }

        $this->readNames($x);

        $position = 0;
        foreach ($x->query('//m:sheets/m:sheet') ?: [] as $sheet) {
            if (!$sheet instanceof DOMElement) {
                continue;
            }
            $rid = $sheet->getAttributeNS(self::NS_R, 'id');
            if (isset($targets[$rid]) && $this->zip->locateName($targets[$rid][1]) !== false) {
                $state = $sheet->getAttribute('state');
                $this->sheets[] = $this->readSheet($sheet->getAttribute('name'), $state !== '' && $state !== 'visible', $targets[$rid][1], $position);
            }
            $position++;
        }
    }

    private function readNames(DOMXPath $x): void
    {
        foreach ($x->query('//m:definedNames/m:definedName') ?: [] as $name) {
            if (!$name instanceof DOMElement || $name->getAttribute('localSheetId') === '') {
                continue;
            }
            $id = (int) $name->getAttribute('localSheetId');
            $this->names[$id] ??= ['area' => null, 'rows' => null, 'columns' => null];
            $value = $name->textContent;
            if ($name->getAttribute('name') === '_xlnm.Print_Area') {
                if (preg_match('/^(?:\'[^\']*(?:\'\'[^\']*)*\'|[^!,]+)!\$?([A-Z]{1,3})\$?([0-9]+)(?::\$?([A-Z]{1,3})\$?([0-9]+))?/', $value, $m) === 1) {
                    $this->names[$id]['area'] = $m[1] . $m[2] . ':' . ($m[3] ?? $m[1]) . ($m[4] ?? $m[2]);
                }
            } elseif ($name->getAttribute('name') === '_xlnm.Print_Titles') {
                foreach (explode(',', $value) as $part) {
                    $part = (string) preg_replace('/^(?:\'[^\']*(?:\'\'[^\']*)*\'|[^!]+)!/', '', $part);
                    $part = str_replace('$', '', $part);
                    if (preg_match('/^[0-9]+(:[0-9]+)?$/', $part) === 1) {
                        $this->names[$id]['rows'] = $part;
                    } elseif (preg_match('/^[A-Za-z]{1,3}(:[A-Za-z]{1,3})?$/', $part) === 1) {
                        $this->names[$id]['columns'] = strtoupper($part);
                    }
                }
            }
        }
    }

    private function readShared(DOMDocument $doc): void
    {
        $x = $this->xpath($doc);
        foreach ($x->query('//m:sst/m:si') ?: [] as $si) {
            $this->shared[] = $si instanceof DOMElement ? $this->text($si) : '';
        }
    }

    /** The text of a string item: its runs, without phonetic hints. */
    private function text(DOMElement $el): string
    {
        $out = '';
        foreach ($el->childNodes as $child) {
            if (!$child instanceof DOMElement) {
                continue;
            }
            if ($child->localName === 't') {
                $out .= $child->textContent;
            } elseif ($child->localName === 'r') {
                foreach ($child->childNodes as $t) {
                    if ($t instanceof DOMElement && $t->localName === 't') {
                        $out .= $t->textContent;
                    }
                }
            }
        }

        return self::unescape($out);
    }

    private static function unescape(string $s): string
    {
        if (!str_contains($s, '_x')) {
            return $s;
        }

        return preg_replace_callback(
            '/_x([0-9A-Fa-f]{4})_/',
            static fn (array $m): string => strtoupper($m[1]) === '005F' ? '_' : (string) mb_chr((int) hexdec($m[1]), 'UTF-8'),
            $s,
        ) ?? $s;
    }

    private function readSheet(string $name, bool $hidden, string $part, int $position): Sheet
    {
        $doc = $this->dom($part);
        $x = $this->xpath($doc);

        $fit = $this->one($x, '//m:sheetPr/m:pageSetUpPr');
        $fitToPage = $fit !== null && in_array($fit->getAttribute('fitToPage'), ['1', 'true'], true);

        $format = $this->one($x, '//m:sheetFormatPr');
        $defaultWidth = 9.140625;
        $defaultHeight = 15.0;
        if ($format !== null) {
            $defaultWidth = (float) ($format->getAttribute('defaultColWidth') ?: ($format->getAttribute('baseColWidth') !== '' ? (float) $format->getAttribute('baseColWidth') + 0.7109375 : 9.140625));
            $defaultHeight = (float) ($format->getAttribute('defaultRowHeight') ?: 15);
        }

        $widths = [];
        $hiddenCols = [];
        foreach ($x->query('//m:cols/m:col') ?: [] as $col) {
            if (!$col instanceof DOMElement) {
                continue;
            }
            $min = max(1, (int) $col->getAttribute('min'));
            $max = min(Ref::MAX_COLUMNS, (int) $col->getAttribute('max'));
            $width = $col->getAttribute('width');
            $isHidden = in_array($col->getAttribute('hidden'), ['1', 'true'], true);
            for ($c = $min; $c <= $max && $c - $min < 2000; $c++) {
                if ($width !== '') {
                    $widths[$c] = (float) $width;
                }
                if ($isHidden) {
                    $hiddenCols[$c] = true;
                }
            }
        }

        $cells = [];
        $heights = [];
        $hiddenRows = [];
        $count = 0;
        $nextRow = 0;
        foreach ($x->query('//m:sheetData/m:row') ?: [] as $row) {
            if (!$row instanceof DOMElement) {
                continue;
            }
            $r = $row->getAttribute('r') !== '' ? (int) $row->getAttribute('r') : $nextRow + 1;
            $nextRow = $r;
            if (in_array($row->getAttribute('hidden'), ['1', 'true'], true)) {
                $hiddenRows[$r] = true;
            }
            if ($row->getAttribute('ht') !== '' && in_array($row->getAttribute('customHeight'), ['1', 'true'], true)) {
                $heights[$r] = (float) $row->getAttribute('ht');
            }
            $nextCol = 0;
            foreach ($row->childNodes as $c) {
                if (!$c instanceof DOMElement || $c->localName !== 'c') {
                    continue;
                }
                $col = $nextCol + 1;
                if (preg_match('/^([A-Za-z]{1,3})/', $c->getAttribute('r'), $m) === 1) {
                    $col = Ref::columnIndex($m[1]);
                }
                $nextCol = $col;
                $style = (int) $c->getAttribute('s');
                $value = $this->value($c);
                if ($value === null && $style === 0) {
                    continue;
                }
                if (++$count > $this->maxCells) {
                    throw new InvalidFileException("The sheet \"{$name}\" has more than {$this->maxCells} cells; it is too large to print.");
                }
                $cells[$r][$col] = new Cell($value, $style);
            }
        }

        $merges = [];
        foreach ($x->query('//m:mergeCells/m:mergeCell') ?: [] as $merge) {
            if ($merge instanceof DOMElement) {
                try {
                    $range = Ref::parseRange($merge->getAttribute('ref'));
                } catch (InvalidArgumentException) {
                    continue;
                }
                if ($range[0] !== $range[2] || $range[1] !== $range[3]) {
                    $merges[] = $range;
                }
            }
        }

        $rules = [];
        foreach ($x->query('//m:conditionalFormatting') ?: [] as $block) {
            if (!$block instanceof DOMElement) {
                continue;
            }
            $ranges = [];
            foreach (preg_split('/\s+/', trim($block->getAttribute('sqref'))) ?: [] as $ref) {
                try {
                    $ranges[] = Ref::parseRange($ref);
                } catch (InvalidArgumentException) {
                }
            }
            if ($ranges === []) {
                continue;
            }
            foreach ($block->childNodes as $rule) {
                if ($rule instanceof DOMElement && $rule->localName === 'cfRule') {
                    $rules[] = $this->rule($rule, $ranges);
                }
            }
        }
        return new Sheet(
            name: $name,
            hidden: $hidden,
            cells: $cells,
            columnWidths: $widths,
            defaultColumnWidth: $defaultWidth,
            rowHeights: $heights,
            defaultRowHeight: $defaultHeight,
            hiddenColumns: $hiddenCols,
            hiddenRows: $hiddenRows,
            merges: $merges,
            page: $this->pageSetup($x, $position),
            fitToPage: $fitToPage,
            date1904: $this->date1904,
            rules: $rules,
        );
    }

    /** @param list<array{0: int, 1: int, 2: int, 3: int}> $ranges */
    private function rule(DOMElement $el, array $ranges): Rule
    {
        $flag = static fn (string $name, bool $default): bool => $el->hasAttribute($name) ? in_array($el->getAttribute($name), ['1', 'true'], true) : $default;
        $formulas = [];
        $stops = [];
        $colors = [];
        foreach ($el->childNodes as $child) {
            if (!$child instanceof DOMElement) {
                continue;
            }
            if ($child->localName === 'formula') {
                $formulas[] = $child->textContent;
            } elseif ($child->localName === 'colorScale') {
                foreach ($child->childNodes as $part) {
                    if (!$part instanceof DOMElement) {
                        continue;
                    }
                    if ($part->localName === 'cfvo') {
                        $stops[] = [$part->getAttribute('type'), $part->hasAttribute('val') ? $part->getAttribute('val') : null];
                    } elseif ($part->localName === 'color') {
                        $colors[] = $this->styles->colorOf($part) ?? 'FFFFFF';
                    }
                }
            }
        }

        return new Rule(
            type: $el->getAttribute('type'),
            ranges: $ranges,
            priority: (int) ($el->getAttribute('priority') ?: 1_000_000),
            stop: $flag('stopIfTrue', false),
            dxf: $el->hasAttribute('dxfId') ? (int) $el->getAttribute('dxfId') : null,
            operator: $el->getAttribute('operator') ?: null,
            formulas: $formulas,
            text: $el->hasAttribute('text') ? $el->getAttribute('text') : null,
            rank: (int) ($el->getAttribute('rank') ?: 10),
            percent: $flag('percent', false),
            bottom: $flag('bottom', false),
            above: $flag('aboveAverage', true),
            equalAverage: $flag('equalAverage', false),
            stops: $stops,
            colors: $colors,
        );
    }

    private function value(DOMElement $c): int|float|string|bool|CellError|null
    {
        $type = $c->getAttribute('t') ?: 'n';
        $v = null;
        $inline = null;
        foreach ($c->childNodes as $child) {
            if (!$child instanceof DOMElement) {
                continue;
            }
            if ($child->localName === 'v') {
                $v = $child->textContent;
            } elseif ($child->localName === 'is') {
                $inline = $this->text($child);
            }
        }

        return match ($type) {
            's' => $v === null ? null : ($this->shared[(int) $v] ?? null),
            'inlineStr' => $inline,
            'str' => $v,
            'b' => $v === null ? null : $v === '1',
            'e' => $v === null ? null : new CellError($v),
            'd' => $v,
            default => $v === null || $v === '' || !is_numeric($v) ? null : (preg_match('/^-?[0-9]{1,15}$/', $v) === 1 ? (int) $v : (float) $v),
        };
    }

    private function pageSetup(DOMXPath $x, int $position): PageSetup
    {
        $m = $this->one($x, '//m:pageMargins');
        $p = $this->one($x, '//m:pageSetup');
        $o = $this->one($x, '//m:printOptions');
        $hf = $this->one($x, '//m:headerFooter');

        $margin = static fn (?DOMElement $el, string $attr, float $default): float => $el !== null && $el->getAttribute($attr) !== '' ? (float) $el->getAttribute($attr) : $default;
        $flag = static fn (?DOMElement $el, string $attr): bool => $el !== null && in_array($el->getAttribute($attr), ['1', 'true'], true);

        $text = static function (?DOMElement $el, string $tag): ?string {
            if ($el === null) {
                return null;
            }
            foreach ($el->childNodes as $child) {
                if ($child instanceof DOMElement && $child->localName === $tag && $child->textContent !== '') {
                    return $child->textContent;
                }
            }

            return null;
        };

        $fitWidth = $p !== null && $p->getAttribute('fitToWidth') !== '' ? (int) $p->getAttribute('fitToWidth') : null;
        $fitHeight = $p !== null && $p->getAttribute('fitToHeight') !== '' ? (int) $p->getAttribute('fitToHeight') : null;
        $scale = $p !== null && $p->getAttribute('scale') !== '' ? (int) $p->getAttribute('scale') : null;
        $scale = $scale !== null && $scale >= 10 && $scale <= 400 ? $scale : null;
        $names = $this->names[$position] ?? ['area' => null, 'rows' => null, 'columns' => null];

        try {
            return new PageSetup(
                orientation: $p !== null ? Orientation::tryFrom($p->getAttribute('orientation')) : null,
                paper: $p !== null && $p->getAttribute('paperSize') !== '' ? PaperSize::tryFrom((int) $p->getAttribute('paperSize')) : null,
                fitToWidth: $scale === null ? $fitWidth : null,
                fitToHeight: $scale === null ? $fitHeight : null,
                scale: $scale,
                marginLeft: $margin($m, 'left', 0.7),
                marginRight: $margin($m, 'right', 0.7),
                marginTop: $margin($m, 'top', 0.75),
                marginBottom: $margin($m, 'bottom', 0.75),
                marginHeader: $margin($m, 'header', 0.3),
                marginFooter: $margin($m, 'footer', 0.3),
                centerHorizontally: $flag($o, 'horizontalCentered'),
                centerVertically: $flag($o, 'verticalCentered'),
                gridlines: $flag($o, 'gridLines'),
                headings: $flag($o, 'headings'),
                header: $text($hf, 'oddHeader'),
                footer: $text($hf, 'oddFooter'),
                printArea: $names['area'],
                titleRows: $names['rows'],
                titleColumns: $names['columns'],
                firstPageNumber: $p !== null && $p->getAttribute('firstPageNumber') !== '' && $p->getAttribute('useFirstPageNumber') === '1' ? (int) $p->getAttribute('firstPageNumber') : null,
            );
        } catch (InvalidArgumentException) {
            return new PageSetup();
        }
    }

    private function one(DOMXPath $x, string $query): ?DOMElement
    {
        $found = $x->query($query);
        $el = $found === false ? null : $found->item(0);

        return $el instanceof DOMElement ? $el : null;
    }

    private function dom(string $part): DOMDocument
    {
        $stat = $this->zip->statName($part);
        if ($stat === false) {
            throw new InvalidFileException("The archive has no part \"{$part}\".");
        }
        if ($stat['size'] > self::MAX_PART) {
            throw new InvalidFileException("Part \"{$part}\" is too large to load.");
        }
        $xml = $this->zip->getFromName($part);
        $doc = new DOMDocument();
        if ($xml === false || !$doc->loadXML($xml, LIBXML_NONET | LIBXML_COMPACT | LIBXML_PARSEHUGE)) {
            throw new InvalidFileException("Part \"{$part}\" is not valid XML.");
        }
        if ($doc->doctype !== null) {
            throw new InvalidFileException("Part \"{$part}\" has a DOCTYPE, which is not allowed.");
        }

        return $doc;
    }

    private function xpath(DOMDocument $doc): DOMXPath
    {
        $x = new DOMXPath($doc);
        $x->registerNamespace('m', self::NS);
        $x->registerNamespace('r', self::NS_R);
        $x->registerNamespace('p', self::NS_PKG);

        return $x;
    }

    private static function resolve(string $baseDir, string $target): string
    {
        $path = str_starts_with($target, '/') ? ltrim($target, '/') : ($baseDir === '' ? '' : $baseDir . '/') . $target;
        $out = [];
        foreach (explode('/', $path) as $seg) {
            if ($seg === '..') {
                array_pop($out);
            } elseif ($seg !== '' && $seg !== '.') {
                $out[] = $seg;
            }
        }

        return implode('/', $out);
    }
}
