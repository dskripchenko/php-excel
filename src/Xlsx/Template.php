<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Xlsx;

use DateTimeInterface;
use Dskripchenko\PhpExcel\Exception\InvalidFileException;
use Dskripchenko\PhpExcel\Support\Dom;
use Dskripchenko\PhpExcel\Support\Ref;
use Dskripchenko\PhpExcel\Value\Formula;
use Dskripchenko\PhpExcel\Zip\ZipStream;
use DOMDocument;
use DOMElement;
use DOMNode;
use DOMXPath;
use InvalidArgumentException;
use RuntimeException;
use ZipArchive;

/**
 * Fills an existing workbook: replaces {{placeholders}}, sets cells, appends
 * rows. Everything else in the file (styles, formulas, charts, images, macros'
 * absence, other sheets) is carried over as it was.
 *
 *     Template::open('invoice.xlsx')
 *         ->replace(['customer' => 'Acme', 'total' => 1250.5, 'date' => new DateTimeImmutable()])
 *         ->appendRows('Items', $rows, styleFromRow: 2)
 *         ->save('invoice-42.xlsx');
 *
 * Sheets are edited as a whole in memory, so this is for templates and
 * reports of ordinary size; to produce a large file, use {@see Writer}.
 */
final class Template
{
    private const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    private const PLACEHOLDER = '/\{\{\s*([\w.\-]+)\s*\}\}/u';
    private const MAX_SHEET_BYTES = 64 * 1024 * 1024;

    private Reader $reader;
    /** @var list<array{0: array<string, mixed>, 1: string|int|null}> */
    private array $replacements = [];
    /** @var list<array{0: string|int, 1: string, 2: mixed}> */
    private array $sets = [];
    /** @var list<array{0: string|int, 1: list<array<array-key, mixed>>, 2: ?int}> */
    private array $appends = [];
    /** @var list<array{0: string|int, 1: int, 2: list<array<string, mixed>>}> */
    private array $repeats = [];
    private ?string $tempFile = null;

    private function __construct(private readonly string $path)
    {
        $this->reader = Reader::open($path);
    }

    public function __destruct()
    {
        if ($this->tempFile !== null) {
            @unlink($this->tempFile);
        }
    }

    public static function open(string $path): self
    {
        return new self($path);
    }

    /**
     * @param resource $stream
     */
    public static function fromStream($stream): self
    {
        $temp = tempnam(sys_get_temp_dir(), 'pexl');
        if ($temp === false || ($out = fopen($temp, 'wb')) === false || stream_copy_to_stream($stream, $out) === false) {
            throw new RuntimeException('Cannot copy the stream.');
        }
        fclose($out);
        try {
            $t = new self($temp);
        } catch (\Throwable $e) {
            @unlink($temp);
            throw $e;
        }
        $t->tempFile = $temp;

        return $t;
    }

    /** @return list<SheetInfo> */
    public function sheets(): array
    {
        return $this->reader->sheets();
    }

    /**
     * Replaces {{key}} in text cells. A cell that holds only the placeholder
     * takes the value's own type (a number, a date, a formula); a placeholder
     * inside longer text is replaced by the value as text. A placeholder with
     * no value in the map is left as it is. Rich-text formatting inside a
     * cell that is replaced is dropped.
     *
     * @param array<string, mixed> $values keys without braces
     * @param string|int|null $sheet a sheet name or position; every sheet when null
     */
    public function replace(array $values, string|int|null $sheet = null): static
    {
        $clean = [];
        foreach ($values as $k => $v) {
            $clean[trim((string) $k, "{} \t")] = $v;
        }
        $this->replacements[] = [$clean, $sheet];

        return $this;
    }

    /** Puts a value into a cell, keeping the cell's style. */
    public function set(string|int $sheet, string $cell, mixed $value): static
    {
        Ref::parseCell($cell);
        $this->sets[] = [$sheet, strtoupper(str_replace('$', '', $cell)), $value];

        return $this;
    }

    /**
     * Adds rows after the last one. With $styleFromRow, each cell takes the
     * style of the cell in the same column of that existing row.
     *
     * @param iterable<array<array-key, mixed>> $rows
     */
    public function appendRows(string|int $sheet, iterable $rows, ?int $styleFromRow = null): static
    {
        $this->appends[] = [$sheet, is_array($rows) ? array_values($rows) : iterator_to_array($rows, false), $styleFromRow];

        return $this;
    }

    /**
     * Turns the model row into one row for each item: {{placeholders}} in the
     * copy take the item's values, and the rows below move down. The model row
     * is removed when there are no items. Formulas, merged cells, conditional
     * formats, validation, links, filters, defined names and charts in the
     * whole workbook follow the move; a relative reference in the model row
     * moves with each copy, as when the row is copied and pasted. In a footer,
     * a range that ends at the model row grows to cover all the copies.
     *
     * Nested arrays are reachable as {{customer.name}}; {{_index}} is the
     * number of the item, from 1. The repetition happens before replace, set
     * and appendRows, so their references are to the finished layout. When a
     * sheet is repeated more than once, each row number is a row of the sheet
     * as the earlier repetitions left it.
     *
     * A sheet with a table or with comments cannot be repeated. A conditional
     * format or validation that the sheet keeps in an extension is moved, but
     * the numbers cached inside a chart are not recalculated until the file
     * is opened.
     *
     * @param iterable<mixed> $items
     */
    public function repeat(string|int $sheet, int $templateRow, iterable $items): static
    {
        if ($templateRow < 1 || $templateRow > Ref::MAX_ROWS) {
            throw new InvalidArgumentException('The template row is a row number from 1.');
        }
        $list = [];
        foreach ($items as $item) {
            if (!is_array($item)) {
                throw new InvalidArgumentException('An item is an array of values keyed by placeholder name.');
            }
            $list[] = self::flatten($item) + ['_index' => count($list) + 1];
        }
        $this->repeats[] = [$sheet, $templateRow, $list];

        return $this;
    }

    /**
     * @param array<array-key, mixed> $values
     * @return array<string, mixed>
     */
    private static function flatten(array $values, string $prefix = ''): array
    {
        $out = [];
        foreach ($values as $k => $v) {
            if (is_array($v)) {
                $out += self::flatten($v, $prefix . $k . '.');
            } else {
                $out[$prefix . $k] = $v;
            }
        }

        return $out;
    }

    public function save(string $path): void
    {
        $temp = $path . '.' . bin2hex(random_bytes(4)) . '.part';
        $out = fopen($temp, 'wb');
        if ($out === false) {
            throw new RuntimeException("Cannot write \"{$temp}\".");
        }
        try {
            $this->write($out);
        } catch (\Throwable $e) {
            fclose($out);
            @unlink($temp);
            throw $e;
        }
        if (!fclose($out) || !rename($temp, $path)) {
            @unlink($temp);
            throw new RuntimeException("Cannot save \"{$path}\".");
        }
    }

    /**
     * @param resource $stream
     */
    public function saveToStream($stream): void
    {
        $this->write($stream);
    }

    /**
     * @param resource $out
     */
    private function write($out): void
    {
        $zip = new ZipArchive();
        if ($zip->open($this->path, ZipArchive::RDONLY) !== true) {
            throw new InvalidFileException('Cannot reopen the template.');
        }

        try {
            $sst = $this->reader->sharedStrings();
            $stylesPart = $this->reader->stylesPart();
            $stylesXml = $stylesPart === null ? false : $zip->getFromName($stylesPart);
            $styles = $stylesXml === false ? null : new StylesPatch($stylesXml);

            /** @var array<string, string> $replaced part name => new content */
            $replaced = $this->applyRepeats($zip, $sst, $styles);
            foreach ($this->reader->sheets() as $info) {
                $ops = $this->opsFor($info);
                if ($ops === null) {
                    continue;
                }
                $xml = $replaced[$info->part] ?? $zip->getFromName($info->part);
                if ($xml === false) {
                    throw new InvalidFileException("The archive has no part \"{$info->part}\".");
                }
                if (strlen($xml) > self::MAX_SHEET_BYTES) {
                    throw new InvalidFileException("Sheet \"{$info->name}\" is too large to edit as a template; write it with Writer instead.");
                }
                $replaced[$info->part] = $this->edit($xml, $ops, $sst, $styles);
            }
            if ($styles !== null && $styles->changed()) {
                $replaced[(string) $stylesPart] = $styles->toXml();
            }

            $this->copy($zip, $out, $replaced, $this->reader->workbookPart());
        } finally {
            $zip->close();
        }
    }

    /**
     * @param resource $out
     * @param array<string, string> $replaced
     */
    private function copy(ZipArchive $zip, $out, array $replaced, string $workbookPart): void
    {
        $dst = new ZipStream($out);
        $relsPart = dirname($workbookPart) . '/_rels/' . basename($workbookPart) . '.rels';
        for ($i = 0; $i < $zip->numFiles; $i++) {
            $name = (string) $zip->getNameIndex($i);
            if (str_ends_with($name, '/') || $name === 'xl/calcChain.xml') {
                continue;
            }
            if ($name === $workbookPart) {
                $dst->addString($name, $this->recalculateOnLoad($replaced[$name] ?? (string) $zip->getFromIndex($i)));
            } elseif (isset($replaced[$name])) {
                $dst->addString($name, $replaced[$name]);
            } elseif ($name === '[Content_Types].xml') {
                $dst->addString($name, preg_replace('~<Override\b[^>]*calcChain[^>]*/>~', '', (string) $zip->getFromIndex($i)) ?? '');
            } elseif ($name === $relsPart) {
                $dst->addString($name, preg_replace('~<Relationship\b[^>]*calcChain[^>]*/>~', '', (string) $zip->getFromIndex($i)) ?? '');
            } else {
                $dst->beginEntry($name);
                $stream = $zip->getStream($name);
                if ($stream === false) {
                    throw new InvalidFileException("Cannot read \"{$name}\".");
                }
                while (!feof($stream)) {
                    $chunk = fread($stream, 65536);
                    if ($chunk === false) {
                        throw new InvalidFileException("Cannot read \"{$name}\".");
                    }
                    $dst->write($chunk);
                }
                fclose($stream);
                $dst->endEntry();
            }
        }
        $dst->finish();
    }

    /**
     * @param list<string> $sst
     * @return array<string, string> part name => new content
     */
    private function applyRepeats(ZipArchive $zip, array $sst, ?StylesPatch $styles): array
    {
        /** @var array<string, string> $parts */
        $parts = [];
        if ($this->repeats === []) {
            return $parts;
        }
        $read = static function (string $name) use ($zip, &$parts): string {
            $xml = $parts[$name] ?? $zip->getFromName($name);
            if ($xml === false) {
                throw new InvalidFileException("The archive has no part \"{$name}\".");
            }
            if (strlen($xml) > self::MAX_SHEET_BYTES) {
                throw new InvalidFileException("\"{$name}\" is too large to edit as a template; write it with Writer instead.");
            }

            return $xml;
        };
        $dateStyle = static fn (int $base, bool $time): int => $styles?->dateFormat($base, $time) ?? $base;
        $workbook = $this->reader->workbookPart();

        foreach ($this->repeats as [$ref, $row, $items]) {
            $info = $this->find($ref);
            $repeat = new RowRepeat($info->name, $row, count($items));
            $parts[$info->part] = $repeat->sheet(
                $read($info->part),
                $items,
                fn (DOMDocument $doc, DOMElement $cell, array $item) => $this->replaceInCell($doc, $cell, $item, $sst, $dateStyle),
            );
            foreach ($this->reader->sheets() as $other) {
                if ($other->part !== $info->part && ($new = $repeat->otherSheet($read($other->part))) !== null) {
                    $parts[$other->part] = $new;
                }
            }
            if (($new = $repeat->workbook($read($workbook))) !== null) {
                $parts[$workbook] = $new;
            }
            for ($i = 0; $i < $zip->numFiles; $i++) {
                $name = (string) $zip->getNameIndex($i);
                if (preg_match('~^xl/charts/chart[^/]*\.xml$~', $name) === 1 && ($new = $repeat->chart($read($name))) !== null) {
                    $parts[$name] = $new;
                }
            }
            $drawing = $this->drawingOf($zip, $info->part);
            if ($drawing !== null && ($new = $repeat->drawing($read($drawing))) !== null) {
                $parts[$drawing] = $new;
            }
        }

        return $parts;
    }

    private function find(string|int $sheet): SheetInfo
    {
        foreach ($this->reader->sheets() as $info) {
            if (is_int($sheet) ? $sheet === $info->index : strcasecmp($sheet, $info->name) === 0) {
                return $info;
            }
        }

        throw new InvalidArgumentException('There is no sheet "' . $sheet . '".');
    }

    private function drawingOf(ZipArchive $zip, string $sheetPart): ?string
    {
        $rels = $zip->getFromName(dirname($sheetPart) . '/_rels/' . basename($sheetPart) . '.rels');
        if ($rels === false || preg_match('~<Relationship\b[^>]*\bType="[^"]*/drawing"[^>]*>~', $rels, $tag) !== 1
            || preg_match('~\bTarget="([^"]+)"~', $tag[0], $target) !== 1) {
            return null;
        }
        $path = str_starts_with($target[1], '/') ? ltrim($target[1], '/') : dirname($sheetPart) . '/' . $target[1];
        $out = [];
        foreach (explode('/', $path) as $seg) {
            if ($seg === '..') {
                array_pop($out);
            } elseif ($seg !== '.' && $seg !== '') {
                $out[] = $seg;
            }
        }

        return implode('/', $out);
    }

    private function recalculateOnLoad(string $xml): string
    {
        $doc = new DOMDocument();
        if (!$doc->loadXML($xml, LIBXML_NONET) || $doc->doctype !== null || $doc->documentElement === null) {
            throw new InvalidFileException('workbook.xml is not valid.');
        }
        $root = $doc->documentElement;
        $calc = $doc->getElementsByTagNameNS(self::NS, 'calcPr')->item(0);
        if (!$calc instanceof DOMElement) {
            $calc = $doc->createElementNS(self::NS, 'calcPr');
            $after = ['oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst'];
            $before = null;
            foreach ($root->childNodes as $child) {
                if ($child instanceof DOMElement && in_array($child->localName, $after, true)) {
                    $before = $child;
                    break;
                }
            }
            $root->insertBefore($calc, $before);
        }
        $calc->setAttribute('fullCalcOnLoad', '1');

        return (string) $doc->saveXML();
    }

    /**
     * @return array{replace: list<array<string, mixed>>, set: list<array{0: string, 1: mixed}>, append: list<array{0: list<array<array-key, mixed>>, 1: ?int}>}|null
     */
    private function opsFor(SheetInfo $info): ?array
    {
        $match = fn (string|int|null $s): bool => $s === null || (is_int($s) ? $s === $info->index : strcasecmp($s, $info->name) === 0);
        $ops = ['replace' => [], 'set' => [], 'append' => []];
        foreach ($this->replacements as [$map, $sheet]) {
            if ($match($sheet)) {
                $ops['replace'][] = $map;
            }
        }
        foreach ($this->sets as [$sheet, $cell, $value]) {
            if ($match($sheet)) {
                $ops['set'][] = [$cell, $value];
            }
        }
        foreach ($this->appends as [$sheet, $rows, $from]) {
            if ($match($sheet)) {
                $ops['append'][] = [$rows, $from];
            }
        }

        return $ops['replace'] === [] && $ops['set'] === [] && $ops['append'] === [] ? null : $ops;
    }

    /**
     * @param array{replace: list<array<string, mixed>>, set: list<array{0: string, 1: mixed}>, append: list<array{0: list<array<array-key, mixed>>, 1: ?int}>} $ops
     * @param list<string> $sst
     */
    private function edit(string $xml, array $ops, array $sst, ?StylesPatch $styles): string
    {
        $doc = new DOMDocument();
        if (!$doc->loadXML($xml, LIBXML_NONET) || $doc->doctype !== null) {
            throw new InvalidFileException('A worksheet is not valid XML.');
        }
        $x = new DOMXPath($doc);
        $x->registerNamespace('m', self::NS);
        $data = Dom::first($x, '//m:sheetData');
        if (!$data instanceof DOMElement) {
            throw new InvalidFileException('A worksheet has no sheetData.');
        }

        /** @var array<int, DOMElement> $rows */
        $rows = [];
        foreach ($data->childNodes as $row) {
            if ($row instanceof DOMElement && $row->localName === 'row') {
                $rows[(int) $row->getAttribute('r')] = $row;
            }
        }

        $dateStyle = static fn (int $base, bool $time): int => $styles?->dateFormat($base, $time) ?? $base;

        foreach ($ops['replace'] as $map) {
            foreach ($rows as $row) {
                foreach (iterator_to_array($row->childNodes) as $cell) {
                    if ($cell instanceof DOMElement && $cell->localName === 'c') {
                        $this->replaceInCell($doc, $cell, $map, $sst, $dateStyle);
                    }
                }
            }
        }
        foreach ($ops['set'] as [$ref, $value]) {
            [$r, $c] = Ref::parseCell($ref);
            $row = $this->row($doc, $data, $rows, $r);
            $existing = $this->cellAt($row, $c);
            $base = $existing === null ? 0 : (int) $existing->getAttribute('s');
            $this->putCell($doc, $row, $c, $value, $base, $dateStyle);
        }
        foreach ($ops['append'] as [$list, $from]) {
            $styleOf = $from === null || !isset($rows[$from]) ? [] : $this->columnStyles($rows[$from]);
            foreach ($list as $values) {
                $r = ($rows === [] ? 0 : max(array_keys($rows))) + 1;
                if ($r > Ref::MAX_ROWS) {
                    throw new RuntimeException('The sheet is full.');
                }
                $row = $this->row($doc, $data, $rows, $r);
                $col = 0;
                foreach ($values as $value) {
                    $col++;
                    $this->putCell($doc, $row, $col, $value, $styleOf[$col] ?? 0, $dateStyle);
                }
            }
        }

        foreach ($rows as $row) {
            $row->removeAttribute('spans');
        }
        $dimension = Dom::first($x, '//m:dimension');
        if ($dimension !== null) {
            $dimension->parentNode?->removeChild($dimension);
        }

        return (string) $doc->saveXML();
    }

    /**
     * @param array<string, mixed> $map
     * @param list<string> $sst
     * @param \Closure(int, bool): int $dateStyle
     */
    private function replaceInCell(DOMDocument $doc, DOMElement $cell, array $map, array $sst, \Closure $dateStyle): void
    {
        $type = $cell->getAttribute('t');
        if ($type === 's') {
            $text = $sst[(int) $this->childText($cell, 'v')] ?? '';
        } elseif ($type === 'inlineStr') {
            $text = $this->inlineText($cell);
        } else {
            return;
        }
        if (!str_contains($text, '{{')) {
            return;
        }

        $value = null;
        $whole = preg_match('/^\s*\{\{\s*([\w.\-]+)\s*\}\}\s*$/u', $text, $m) === 1 && array_key_exists($m[1], $map);
        if ($whole) {
            $value = $map[$m[1]];
        } else {
            $replaced = preg_replace_callback(
                self::PLACEHOLDER,
                static fn (array $p): string => array_key_exists($p[1], $map) ? self::stringify($map[$p[1]]) : $p[0],
                $text,
            ) ?? $text;
            if ($replaced === $text) {
                return;
            }
            $value = $replaced;
        }

        $ref = $cell->getAttribute('r');
        $base = (int) $cell->getAttribute('s');
        $new = $this->build($doc, $ref, $value, $base, $dateStyle);
        if ($new === null) {
            $new = $doc->createElementNS(self::NS, 'c');
            $new->setAttribute('r', $ref);
            if ($base !== 0) {
                $new->setAttribute('s', (string) $base);
            }
        }
        $cell->parentNode?->replaceChild($new, $cell);
    }

    private static function stringify(mixed $v): string
    {
        return match (true) {
            $v === null => '',
            is_bool($v) => $v ? 'TRUE' : 'FALSE',
            $v instanceof DateTimeInterface => $v->format(\Dskripchenko\PhpExcel\Support\ExcelDate::hasTime($v) ? 'Y-m-d H:i:s' : 'Y-m-d'),
            $v instanceof Formula => throw new InvalidArgumentException('A formula can replace a whole cell only, not part of a text.'),
            is_scalar($v) || $v instanceof \Stringable => (string) $v,
            default => throw new InvalidArgumentException('Cannot put a ' . get_debug_type($v) . ' into a text.'),
        };
    }

    /**
     * @param \Closure(int, bool): int $dateStyle
     */
    private function build(DOMDocument $doc, string $ref, mixed $value, int $base, \Closure $dateStyle): ?DOMElement
    {
        $s = $base === 0 ? '' : ' s="' . $base . '"';
        $xml = CellXml::encode($ref, $value, $s, static fn (bool $time): int => $dateStyle($base, $time));
        if ($xml === '') {
            return null;
        }
        $tmp = new DOMDocument();
        $tmp->loadXML('<x xmlns="' . self::NS . '">' . $xml . '</x>');
        $node = $tmp->documentElement?->firstChild;
        if (!$node instanceof DOMElement) {
            return null;
        }
        $imported = $doc->importNode($node, true);

        return $imported instanceof DOMElement ? $imported : null;
    }

    /**
     * @param \Closure(int, bool): int $dateStyle
     */
    private function putCell(DOMDocument $doc, DOMElement $row, int $col, mixed $value, int $base, \Closure $dateStyle): void
    {
        $ref = Ref::cell((int) $row->getAttribute('r'), $col);
        $new = $this->build($doc, $ref, $value, $base, $dateStyle);
        $existing = $this->cellAt($row, $col);
        if ($new === null) {
            $new = $doc->createElementNS(self::NS, 'c');
            $new->setAttribute('r', $ref);
            if ($base !== 0) {
                $new->setAttribute('s', (string) $base);
            }
        }
        if ($existing !== null) {
            $row->replaceChild($new, $existing);

            return;
        }
        foreach ($row->childNodes as $c) {
            if ($c instanceof DOMElement && $this->columnOf($c) > $col) {
                $row->insertBefore($new, $c);

                return;
            }
        }
        $row->appendChild($new);
    }

    private function cellAt(DOMElement $row, int $col): ?DOMElement
    {
        foreach ($row->childNodes as $c) {
            if ($c instanceof DOMElement && $c->localName === 'c' && $this->columnOf($c) === $col) {
                return $c;
            }
        }

        return null;
    }

    private function columnOf(DOMElement $cell): int
    {
        return preg_match('/^([A-Za-z]+)/', $cell->getAttribute('r'), $m) === 1 ? Ref::columnIndex($m[1]) : 0;
    }

    /** @return array<int, int> column => style index */
    private function columnStyles(DOMElement $row): array
    {
        $out = [];
        foreach ($row->childNodes as $c) {
            if ($c instanceof DOMElement && $c->localName === 'c') {
                $out[$this->columnOf($c)] = (int) $c->getAttribute('s');
            }
        }

        return $out;
    }

    /**
     * @param array<int, DOMElement> $rows
     */
    private function row(DOMDocument $doc, DOMElement $data, array &$rows, int $number): DOMElement
    {
        if (isset($rows[$number])) {
            return $rows[$number];
        }
        $row = $doc->createElementNS(self::NS, 'row');
        if ($row === false) {
            throw new RuntimeException('Cannot create a row.');
        }
        $row->setAttribute('r', (string) $number);
        $before = null;
        foreach ($rows as $n => $r) {
            if ($n > $number && ($before === null || $n < (int) $before->getAttribute('r'))) {
                $before = $r;
            }
        }
        $data->insertBefore($row, $before);

        return $rows[$number] = $row;
    }

    private function childText(DOMElement $cell, string $name): string
    {
        foreach ($cell->childNodes as $c) {
            if ($c instanceof DOMElement && $c->localName === $name) {
                return $c->textContent;
            }
        }

        return '';
    }

    private function inlineText(DOMElement $cell): string
    {
        $out = '';
        foreach ($cell->getElementsByTagNameNS(self::NS, 't') as $t) {
            $inPhonetic = false;
            for ($p = $t->parentNode; $p instanceof DOMNode && $p !== $cell; $p = $p->parentNode) {
                if ($p->localName === 'rPh') {
                    $inPhonetic = true;
                }
            }
            if (!$inPhonetic) {
                $out .= $t->textContent;
            }
        }

        return $out;
    }
}
