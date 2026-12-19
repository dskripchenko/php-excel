<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Xlsx;

use DateTimeImmutable;
use DateTimeZone;
use Dskripchenko\PhpExcel\Exception\InvalidFileException;
use Dskripchenko\PhpExcel\Support\Ref;
use Dskripchenko\PhpExcel\Value\CellError;
use Dskripchenko\PhpExcel\Value\Formula;
use DOMDocument;
use DOMElement;
use DOMXPath;
use InvalidArgumentException;
use XMLReader;
use ZipArchive;

/**
 * Reads an .xlsx file row by row. Rows are read from the sheet's XML as they
 * are asked for, so a file with millions of rows needs memory for its shared
 * strings and styles only.
 *
 *     $book = Reader::open('in.xlsx');
 *     foreach ($book->rows('Sales') as $number => $cells) {
 *         // $cells[0] is column A; a missing cell is null
 *     }
 */
final class Reader
{
    private const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    private const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    private const NS_PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';

    private const BUILTIN_DATE_IDS = [14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 45, 46, 47, 50, 51, 52, 53, 54, 55, 56, 57, 58];

    private ZipArchive $zip;
    private ?string $tempFile = null;
    /** @var list<SheetInfo> */
    private array $sheets = [];
    private bool $date1904 = false;
    /** @var list<string>|null */
    private ?array $sharedStrings = null;
    private ?string $sharedStringsPart = null;
    private string $workbookPart = '';
    private ?string $stylesPart = null;
    /** @var array<int, bool> cell format index => shows a date */
    private array $dateFormats = [];

    private function __construct(private readonly string $path, private readonly ReadOptions $options)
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

    public static function open(string $path, ?ReadOptions $options = null): self
    {
        if (!is_file($path) || !is_readable($path)) {
            throw new InvalidArgumentException("\"{$path}\" is not a readable file.");
        }

        return new self($path, $options ?? new ReadOptions());
    }

    /**
     * Reads from a stream, such as an upload. The stream is copied to a
     * temporary file first, because a zip archive is read by seeking.
     *
     * @param resource $stream
     */
    public static function fromStream($stream, ?ReadOptions $options = null): self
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
            $reader = new self($temp, $options ?? new ReadOptions());
        } catch (\Throwable $e) {
            @unlink($temp);
            throw $e;
        }
        $reader->tempFile = $temp;

        return $reader;
    }

    /** @internal */
    public function workbookPart(): string
    {
        return $this->workbookPart;
    }

    /** @internal */
    public function stylesPart(): ?string
    {
        return $this->stylesPart;
    }

    /** @return list<SheetInfo> */
    public function sheets(): array
    {
        return $this->sheets;
    }

    /**
     * Rows of a sheet, keyed by row number. Each row is a list in which index 0
     * is column A and a cell that is absent is null. Rows without cells are
     * skipped.
     *
     * @param string|int|null $sheet A name, a 0-based position, or null for the first sheet.
     * @return \Generator<int, list<mixed>>
     */
    public function rows(string|int|null $sheet = null): \Generator
    {
        $info = $this->sheet($sheet);
        $styles = $this->dateFormats;
        $shared = $this->sharedStrings();
        $reader = $this->openXml($info->part);

        try {
            while ($reader->read()) {
                if ($reader->nodeType === XMLReader::DOC_TYPE) {
                    throw new InvalidFileException('A DOCTYPE is not allowed in a worksheet.');
                }
                if ($reader->nodeType !== XMLReader::ELEMENT || $reader->localName !== 'row') {
                    continue;
                }
                $number = (int) ($reader->getAttribute('r') ?? 0);
                $cells = $reader->isEmptyElement ? [] : $this->readRow($reader, $shared, $styles);
                if ($cells === []) {
                    continue;
                }
                yield $number > 0 ? $number : count($cells) => $cells;
            }
        } finally {
            $reader->close();
        }
    }

    private function sheet(string|int|null $sheet): SheetInfo
    {
        if ($this->sheets === []) {
            throw new InvalidFileException('The workbook has no sheets.');
        }
        if ($sheet === null) {
            return $this->sheets[0];
        }
        foreach ($this->sheets as $s) {
            if (is_int($sheet) ? $s->index === $sheet : strcasecmp($s->name, $sheet) === 0) {
                return $s;
            }
        }

        throw new InvalidArgumentException('There is no sheet ' . (is_int($sheet) ? "#{$sheet}" : "\"{$sheet}\"") . '.');
    }

    /**
     * @param list<string> $shared
     * @param array<int, bool> $dateFormats
     * @return list<mixed>
     */
    private function readRow(XMLReader $r, array $shared, array $dateFormats): array
    {
        $cells = [];
        $next = 0;
        $depth = $r->depth;
        while ($r->read()) {
            if ($r->nodeType === XMLReader::END_ELEMENT && $r->depth === $depth) {
                break;
            }
            if ($r->nodeType !== XMLReader::ELEMENT || $r->localName !== 'c') {
                continue;
            }
            $ref = $r->getAttribute('r');
            if ($ref !== null && preg_match('/^([A-Za-z]{1,3})/', $ref, $m) === 1) {
                $col = Ref::columnIndex($m[1]) - 1;
            } else {
                $col = $next;
            }
            $next = $col + 1;
            $type = $r->getAttribute('t') ?? 'n';
            $style = (int) ($r->getAttribute('s') ?? 0);
            $value = $r->isEmptyElement ? null : $this->readCell($r, $type, $style, $shared, $dateFormats);
            if ($value === null) {
                continue;
            }
            while (count($cells) < $col) {
                $cells[] = null;
            }
            $cells[$col] = $value;
        }

        return array_values($cells);
    }

    /**
     * @param list<string> $shared
     * @param array<int, bool> $dateFormats
     */
    private function readCell(XMLReader $r, string $type, int $style, array $shared, array $dateFormats): mixed
    {
        $depth = $r->depth;
        $v = null;
        $text = null;
        $formula = null;
        while ($r->read()) {
            if ($r->nodeType === XMLReader::END_ELEMENT && $r->depth === $depth) {
                break;
            }
            if ($r->nodeType !== XMLReader::ELEMENT) {
                continue;
            }
            if ($r->localName === 'v') {
                $v = $r->readString();
            } elseif ($r->localName === 'is') {
                $text = $this->readRichText($r);
            } elseif ($r->localName === 'f') {
                $formula = $r->readString();
            }
        }

        $value = match ($type) {
            's' => $v === null ? null : ($shared[(int) $v] ?? null),
            'inlineStr' => $text,
            'str' => $v,
            'b' => $v === null ? null : $v === '1',
            'e' => $v === null ? null : new CellError($v),
            'd' => $v === null ? null : $this->isoDate($v),
            default => $v === null || $v === '' ? null : $this->number($v, $this->options->dates && ($dateFormats[$style] ?? false)),
        };

        if ($this->options->formulas && $formula !== null && $formula !== '') {
            return new Formula($formula, $value instanceof DateTimeImmutable || $value instanceof CellError ? null : $value);
        }

        return $value;
    }

    private function readRichText(XMLReader $r): string
    {
        if ($r->isEmptyElement) {
            return '';
        }
        $depth = $r->depth;
        $out = '';
        $inPhonetic = 0;
        while ($r->read()) {
            if ($r->nodeType === XMLReader::END_ELEMENT) {
                if ($r->localName === 'rPh') {
                    $inPhonetic--;
                }
                if ($r->depth === $depth) {
                    break;
                }
                continue;
            }
            if ($r->nodeType !== XMLReader::ELEMENT) {
                continue;
            }
            if ($r->localName === 'rPh' && !$r->isEmptyElement) {
                $inPhonetic++;
            } elseif ($r->localName === 't' && $inPhonetic === 0 && !$r->isEmptyElement) {
                $out .= $r->readString();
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

    private function number(string $v, bool $asDate): int|float|DateTimeImmutable|null
    {
        if (preg_match('/^-?[0-9]{1,15}$/', $v) === 1) {
            $n = (int) $v;
        } elseif (is_numeric($v)) {
            $n = (float) $v;
        } else {
            return null;
        }

        return $asDate ? $this->serialToDate($n) : $n;
    }

    private function serialToDate(int|float $serial): DateTimeImmutable
    {
        $zone = $this->options->timezone ?? new DateTimeZone('UTC');
        $days = (int) floor($serial);
        $millis = (int) round(($serial - $days) * 86_400_000);
        if ($millis >= 86_400_000) {
            $days++;
            $millis -= 86_400_000;
        }

        if ($this->date1904) {
            $base = new DateTimeImmutable('1904-01-01 00:00:00', $zone);
        } elseif ($days >= 61 || $days < 1) {
            $base = new DateTimeImmutable('1899-12-30 00:00:00', $zone);
        } else {
            // Excel's phantom 1900-02-29 shifts the serials before March.
            $base = new DateTimeImmutable('1899-12-31 00:00:00', $zone);
        }
        $date = $base->modify(($days >= 0 ? '+' : '') . $days . ' days');
        if ($date === false) {
            throw new InvalidFileException("Serial date {$serial} is out of range.");
        }

        return $millis === 0 ? $date : ($date->modify('+' . $millis . ' msec') ?: $date);
    }

    private function isoDate(string $v): ?DateTimeImmutable
    {
        try {
            return new DateTimeImmutable($v, $this->options->timezone ?? new DateTimeZone('UTC'));
        } catch (\Exception) {
            return null;
        }
    }

    private function load(): void
    {
        $rels = $this->dom('_rels/.rels');
        $workbookPart = null;
        foreach ($this->xpath($rels, ['p' => self::NS_PKG])->query('//p:Relationship') ?: [] as $rel) {
            if ($rel instanceof DOMElement && str_ends_with($rel->getAttribute('Type'), '/officeDocument')) {
                $workbookPart = self::resolve('', $rel->getAttribute('Target'));
            }
        }
        if ($workbookPart === null) {
            throw new InvalidFileException('The archive has no workbook part; it is not an .xlsx file.');
        }

        $this->workbookPart = $workbookPart;
        $wbRels = [];
        $dir = dirname($workbookPart);
        $relsPart = ($dir === '.' ? '' : $dir . '/') . '_rels/' . basename($workbookPart) . '.rels';
        $relDoc = $this->dom($relsPart);
        $x = $this->xpath($relDoc, ['p' => self::NS_PKG]);
        foreach ($x->query('//p:Relationship') ?: [] as $rel) {
            if ($rel instanceof DOMElement) {
                $wbRels[$rel->getAttribute('Id')] = [$rel->getAttribute('Type'), self::resolve($dir === '.' ? '' : $dir, $rel->getAttribute('Target'))];
            }
        }

        $wb = $this->dom($workbookPart);
        $x = $this->xpath($wb, ['m' => self::NS_MAIN, 'r' => self::NS_R]);
        $found = $x->query('//m:workbookPr');
        $pr = $found === false ? null : $found->item(0);
        $this->date1904 = $pr instanceof DOMElement && in_array($pr->getAttribute('date1904'), ['1', 'true'], true);

        $i = 0;
        foreach ($x->query('//m:sheets/m:sheet') ?: [] as $sheet) {
            if (!$sheet instanceof DOMElement) {
                continue;
            }
            $rid = $sheet->getAttributeNS(self::NS_R, 'id');
            if (!isset($wbRels[$rid])) {
                continue;
            }
            $this->sheets[] = new SheetInfo($i++, $sheet->getAttribute('name'), $sheet->getAttribute('state') !== '' && $sheet->getAttribute('state') !== 'visible', $wbRels[$rid][1]);
        }

        $stylesPart = null;
        foreach ($wbRels as [$type, $target]) {
            if (str_ends_with($type, '/sharedStrings')) {
                $this->sharedStringsPart = $target;
            } elseif (str_ends_with($type, '/styles')) {
                $stylesPart = $target;
            }
        }
        if ($stylesPart !== null && $this->zip->locateName($stylesPart) !== false) {
            $this->stylesPart = $stylesPart;
            $this->loadStyles($stylesPart);
        }
    }

    private function loadStyles(string $part): void
    {
        $doc = $this->dom($part);
        $x = $this->xpath($doc, ['m' => self::NS_MAIN]);
        $codes = [];
        foreach ($x->query('//m:numFmts/m:numFmt') ?: [] as $f) {
            if ($f instanceof DOMElement) {
                $codes[(int) $f->getAttribute('numFmtId')] = $f->getAttribute('formatCode');
            }
        }
        $i = 0;
        foreach ($x->query('//m:cellXfs/m:xf') ?: [] as $xf) {
            if ($xf instanceof DOMElement) {
                $id = (int) $xf->getAttribute('numFmtId');
                $this->dateFormats[$i] = self::isDateFormat($id, $codes[$id] ?? null);
            }
            $i++;
        }
    }

    /** @internal Whether a number format, by id and code, shows a date or time. */
    public static function isDateFormat(int $id, ?string $code): bool
    {
        if (in_array($id, self::BUILTIN_DATE_IDS, true)) {
            return true;
        }
        if ($code === null) {
            return false;
        }
        $first = explode(';', $code)[0];
        // Quoted text, escaped characters and bracketed colour or locale codes carry no date meaning;
        // [h], [mm] and [ss] (elapsed time) do.
        $first = preg_replace('/"[^"]*"|\\\\.|_.|\*.|\[(?![hms]+\])[^\]]*\]/i', '', $first) ?? $first;

        return preg_match('/[dmyhs]/i', $first) === 1;
    }

    /**
     * @internal
     * @return list<string>
     */
    public function sharedStrings(): array
    {
        if ($this->sharedStrings !== null) {
            return $this->sharedStrings;
        }
        $this->sharedStrings = [];
        if ($this->sharedStringsPart === null || $this->zip->locateName($this->sharedStringsPart) === false) {
            return $this->sharedStrings;
        }
        $r = $this->openXml($this->sharedStringsPart);
        try {
            while ($r->read()) {
                if ($r->nodeType === XMLReader::DOC_TYPE) {
                    throw new InvalidFileException('A DOCTYPE is not allowed in the shared strings.');
                }
                if ($r->nodeType === XMLReader::ELEMENT && $r->localName === 'si') {
                    $this->sharedStrings[] = $this->readRichText($r);
                }
            }
        } finally {
            $r->close();
        }

        return $this->sharedStrings;
    }

    private function openXml(string $part): XMLReader
    {
        $stat = $this->zip->statName($part);
        if ($stat === false) {
            throw new InvalidFileException("The archive has no part \"{$part}\".");
        }
        if ($stat['size'] > $this->options->maxPartBytes) {
            throw new InvalidFileException("Part \"{$part}\" unpacks to {$stat['size']} bytes, over the limit.");
        }
        $r = new XMLReader();
        if (!$r->open('zip://' . $this->path . '#' . $part, null, LIBXML_NONET | LIBXML_COMPACT)) {
            throw new InvalidFileException("Cannot read part \"{$part}\".");
        }

        return $r;
    }

    private function dom(string $part): DOMDocument
    {
        $stat = $this->zip->statName($part);
        if ($stat === false) {
            throw new InvalidFileException("The archive has no part \"{$part}\".");
        }
        if ($stat['size'] > 64 * 1024 * 1024) {
            throw new InvalidFileException("Part \"{$part}\" is too large to load.");
        }
        $xml = $this->zip->getFromName($part);
        $doc = new DOMDocument();
        if ($xml === false || !$doc->loadXML($xml, LIBXML_NONET | LIBXML_COMPACT)) {
            throw new InvalidFileException("Part \"{$part}\" is not valid XML.");
        }
        if ($doc->doctype !== null) {
            throw new InvalidFileException("Part \"{$part}\" has a DOCTYPE, which is not allowed.");
        }

        return $doc;
    }

    /**
     * @param array<string, string> $namespaces
     */
    private function xpath(DOMDocument $doc, array $namespaces): DOMXPath
    {
        $x = new DOMXPath($doc);
        foreach ($namespaces as $prefix => $uri) {
            $x->registerNamespace($prefix, $uri);
        }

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
