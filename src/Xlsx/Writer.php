<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Xlsx;

use DateTimeImmutable;
use DateTimeZone;
use Dskripchenko\PhpExcel\Drawing\Chart;
use Dskripchenko\PhpExcel\Drawing\DrawingXml;
use Dskripchenko\PhpExcel\Drawing\Image;
use Dskripchenko\PhpExcel\Support\Ref;
use Dskripchenko\PhpExcel\Support\Xml;
use Dskripchenko\PhpExcel\Zip\ZipStream;
use InvalidArgumentException;
use LogicException;
use RuntimeException;

/**
 * Writes an .xlsx file as a stream. A sheet's rows go to the file as they are
 * added, so a million rows cost the memory of one; the price is the order of
 * work: a sheet is written start to end, and a new sheet closes the previous.
 *
 *     $book = Writer::toFile('report.xlsx');
 *     $sheet = $book->addSheet('Sales', SheetOptions::new()->freeze(rows: 1));
 *     $sheet->addRow(['Region', 'Total'], Style::new()->bold());
 *     $sheet->addRow(['North', 1250.5]);
 *     $book->close();
 */
final class Writer
{
    private const CT_MAIN = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
    private const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

    private ZipStream $zip;
    private StyleRegistry $styles;
    /** @var list<SheetWriter> */
    private array $sheets = [];
    private ?SheetWriter $current = null;
    /** @var array<string, true> lower-cased sheet names */
    private array $names = [];
    /** @var list<array{name: string, ref: string, sheet: ?string}> */
    private array $definedNames = [];
    private DocumentProperties $properties;
    private bool $closed = false;
    private int $drawingCount = 0;
    private int $chartCount = 0;
    /** @var array<string, string> image hash => part name, so one picture used twice is stored once */
    private array $media = [];
    /** @var array<string, true> */
    private array $imageTypes = [];
    /** @var resource|null */
    private $stream;

    /**
     * @param resource $stream
     */
    private function __construct($stream, private readonly bool $ownsStream, private readonly ?string $finalPath, private readonly ?string $tempPath, private readonly WriterOptions $options)
    {
        $this->stream = $stream;
        $this->zip = new ZipStream($stream, $options->compression, $options->timestamp);
        $this->styles = new StyleRegistry($options->defaultFont, $options->defaultFontSize);
        $this->properties = new DocumentProperties();
    }

    /** Writes to a file; the file appears under its name only when {@see close()} succeeds. */
    public static function toFile(string $path, ?WriterOptions $options = null): self
    {
        $dir = dirname($path);
        if (!is_dir($dir) || !is_writable($dir)) {
            throw new RuntimeException("Cannot write to directory \"{$dir}\".");
        }
        $temp = $path . '.' . bin2hex(random_bytes(4)) . '.part';
        $stream = @fopen($temp, 'wb');
        if ($stream === false) {
            throw new RuntimeException("Cannot open \"{$temp}\" for writing.");
        }

        return new self($stream, true, $path, $temp, $options ?? new WriterOptions());
    }

    /**
     * Writes to a stream you own; it is left open. Needs no seeking, so a
     * socket or an HTTP response works.
     *
     * @param resource $stream
     */
    public static function toStream($stream, ?WriterOptions $options = null): self
    {
        if (!is_resource($stream)) {
            throw new InvalidArgumentException('toStream needs a stream resource.');
        }

        return new self($stream, false, null, null, $options ?? new WriterOptions());
    }

    /** Writes to the output buffer, for sending the file as the response. */
    public static function toOutput(?WriterOptions $options = null): self
    {
        $stream = fopen('php://output', 'wb');
        if ($stream === false) {
            throw new RuntimeException('Cannot open php://output.');
        }

        return new self($stream, true, null, null, $options ?? new WriterOptions());
    }

    /**
     * Headers for sending the file as a download.
     *
     * @return array<string, string>
     */
    public static function downloadHeaders(string $filename): array
    {
        $ascii = preg_replace('/[^A-Za-z0-9._-]+/', '_', $filename) ?? 'download.xlsx';

        return [
            'Content-Type' => self::CT_MAIN . '.sheet',
            'Content-Disposition' => 'attachment; filename="' . $ascii . '"; filename*=UTF-8\'\'' . rawurlencode($filename),
            'Cache-Control' => 'no-store',
            'X-Accel-Buffering' => 'no',
        ];
    }

    public function properties(DocumentProperties $properties): static
    {
        $this->properties = $properties;

        return $this;
    }

    /**
     * A name usable in formulas, such as "TaxRate" for "Rates!$B$2". Scope it
     * to one sheet by its name, or leave it for the whole book.
     */
    public function defineName(string $name, string $reference, ?string $sheet = null): static
    {
        if (preg_match('/^[A-Za-z_\\\\][A-Za-z0-9_.]*$/', $name) !== 1 || preg_match('/^[A-Za-z]{1,3}[0-9]+$/', $name) === 1 || preg_match('/^[RrCc]$/', $name) === 1) {
            throw new InvalidArgumentException("Invalid name \"{$name}\".");
        }
        $this->definedNames[] = ['name' => $name, 'ref' => ltrim($reference, '='), 'sheet' => $sheet];

        return $this;
    }

    /** Starts a sheet. The previous sheet is finished and cannot take more rows. */
    public function addSheet(string $name, ?SheetOptions $options = null): SheetWriter
    {
        $this->assertOpen();
        $this->checkSheetName($name);
        $this->current?->finish();
        $this->writeRelationships($this->current);

        $this->names[mb_strtolower($name)] = true;
        $sheet = new SheetWriter(
            $this->zip,
            $this->styles,
            count($this->sheets) + 1,
            $name,
            $options ?? new SheetOptions(),
            $this->sheets === [],
            $this->options->zip64,
        );
        $this->sheets[] = $sheet;

        return $this->current = $sheet;
    }

    /** Finishes the file. After this nothing can be added. */
    public function close(): void
    {
        $this->assertOpen();
        if ($this->sheets === []) {
            $this->addSheet('Sheet1');
        }
        $this->current?->finish();
        $this->writeRelationships($this->current);
        $this->current = null;

        $this->zip->addString('[Content_Types].xml', $this->contentTypes());
        $this->zip->addString('_rels/.rels', $this->rootRelationships());
        $this->zip->addString('docProps/core.xml', $this->coreXml());
        $this->zip->addString('docProps/app.xml', $this->appXml());
        $this->zip->addString('xl/workbook.xml', $this->workbookXml());
        $this->zip->addString('xl/_rels/workbook.xml.rels', $this->workbookRelationships());
        $this->zip->addString('xl/styles.xml', $this->styles->toXml());
        $this->zip->finish();
        $this->closed = true;

        if ($this->ownsStream && is_resource($this->stream)) {
            if (!fclose($this->stream)) {
                $this->discard();
                throw new RuntimeException('Closing the output failed; the data may be incomplete.');
            }
        }
        $this->stream = null;
        if ($this->tempPath !== null && $this->finalPath !== null) {
            if (!rename($this->tempPath, $this->finalPath)) {
                $this->discard();
                throw new RuntimeException("Cannot move the file to \"{$this->finalPath}\".");
            }
        }
    }

    public function __destruct()
    {
        if (!$this->closed) {
            if ($this->ownsStream && is_resource($this->stream)) {
                fclose($this->stream);
            }
            $this->discard();
        }
    }

    private function discard(): void
    {
        if ($this->tempPath !== null && is_file($this->tempPath)) {
            @unlink($this->tempPath);
        }
    }

    private function assertOpen(): void
    {
        if ($this->closed) {
            throw new LogicException('The workbook is already closed.');
        }
    }

    private function checkSheetName(string $name): void
    {
        $len = mb_strlen($name);
        if ($len < 1 || $len > 31) {
            throw new InvalidArgumentException('A sheet name is 1 to 31 characters long.');
        }
        if (preg_match('/[\[\]:*?\/\\\\]/', $name) === 1) {
            throw new InvalidArgumentException('A sheet name cannot contain [ ] : * ? / \\.');
        }
        if (str_starts_with($name, "'") || str_ends_with($name, "'")) {
            throw new InvalidArgumentException('A sheet name cannot begin or end with an apostrophe.');
        }
        if (isset($this->names[mb_strtolower($name)])) {
            throw new InvalidArgumentException("There is already a sheet named \"{$name}\".");
        }
    }

    private function writeRelationships(?SheetWriter $sheet): void
    {
        if ($sheet === null) {
            return;
        }
        $drawingNumber = $sheet->drawings() === [] ? null : $this->writeDrawing($sheet);
        $xml = $sheet->relationshipsXml($drawingNumber);
        if ($xml !== null) {
            $this->zip->addString('xl/worksheets/_rels/sheet' . $sheet->index() . '.xml.rels', $xml);
        }
    }

    private function writeDrawing(SheetWriter $sheet): int
    {
        $number = ++$this->drawingCount;
        $items = [];
        $rels = '';
        foreach ($sheet->drawings() as $i => $d) {
            $rid = 'rId' . ($i + 1);
            $object = $d['object'];
            if ($object instanceof Chart) {
                $part = 'charts/chart' . (++$this->chartCount) . '.xml';
                $this->zip->addString('xl/' . $part, $object->toXml($sheet->name()));
                $type = 'chart';
                $name = 'Chart ' . ($i + 1);
            } else {
                $hash = sha1($object->bytes());
                if (!isset($this->media[$hash])) {
                    $this->media[$hash] = 'media/image' . (count($this->media) + 1) . '.' . $object->extension;
                    $this->zip->addString('xl/' . $this->media[$hash], $object->bytes());
                    $this->imageTypes[$object->extension] = true;
                }
                $part = $this->media[$hash];
                $type = 'image';
                $name = 'Picture ' . ($i + 1);
            }
            $rels .= '<Relationship Id="' . $rid . '" Type="' . self::NS_R . '/' . $type . '" Target="../' . $part . '"/>';
            $items[] = ['kind' => $d['kind'], 'rid' => $rid, 'row' => $d['row'], 'col' => $d['col'], 'dx' => $d['dx'], 'dy' => $d['dy'], 'w' => $d['w'], 'h' => $d['h'], 'name' => $name, 'descr' => $d['descr']];
        }
        $this->zip->addString('xl/drawings/drawing' . $number . '.xml', DrawingXml::render($items));
        $this->zip->addString('xl/drawings/_rels/drawing' . $number . '.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' . "\n"
            . '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' . $rels . '</Relationships>');

        return $number;
    }

    private function contentTypes(): string
    {
        $x = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' . "\n"
            . '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            . '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            . '<Default Extension="xml" ContentType="application/xml"/>';
        foreach (array_keys($this->imageTypes) as $ext) {
            $x .= '<Default Extension="' . $ext . '" ContentType="image/' . $ext . '"/>';
        }
        $x .= '<Override PartName="/xl/workbook.xml" ContentType="' . self::CT_MAIN . '.sheet.main+xml"/>';
        foreach ($this->sheets as $s) {
            $x .= '<Override PartName="/' . $s->partName() . '" ContentType="' . self::CT_MAIN . '.worksheet+xml"/>';
        }

        for ($n = 1; $n <= $this->drawingCount; $n++) {
            $x .= '<Override PartName="/xl/drawings/drawing' . $n . '.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>';
        }
        for ($n = 1; $n <= $this->chartCount; $n++) {
            $x .= '<Override PartName="/xl/charts/chart' . $n . '.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>';
        }

        return $x . '<Override PartName="/xl/styles.xml" ContentType="' . self::CT_MAIN . '.styles+xml"/>'
            . '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
            . '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
            . '</Types>';
    }

    private function rootRelationships(): string
    {
        return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' . "\n"
            . '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            . '<Relationship Id="rId1" Type="' . self::NS_R . '/officeDocument" Target="xl/workbook.xml"/>'
            . '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
            . '<Relationship Id="rId3" Type="' . self::NS_R . '/extended-properties" Target="docProps/app.xml"/>'
            . '</Relationships>';
    }

    private function coreXml(): string
    {
        $p = $this->properties;
        $created = $p->created !== null
            ? DateTimeImmutable::createFromInterface($p->created)->setTimezone(new DateTimeZone('UTC'))
            : new DateTimeImmutable('@' . ($this->options->timestamp ?? time()));
        $date = $created->format('Y-m-d\TH:i:s\Z');
        $el = static fn (string $tag, ?string $v): string => $v === null ? '' : "<{$tag}>" . Xml::text($v) . "</{$tag}>";

        return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' . "\n"
            . '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"'
            . ' xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/"'
            . ' xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
            . $el('dc:title', $p->title) . $el('dc:subject', $p->subject) . $el('dc:creator', $p->creator)
            . $el('cp:keywords', $p->keywords) . $el('dc:description', $p->description)
            . $el('cp:lastModifiedBy', $p->lastModifiedBy) . $el('cp:category', $p->category)
            . '<dcterms:created xsi:type="dcterms:W3CDTF">' . $date . '</dcterms:created>'
            . '<dcterms:modified xsi:type="dcterms:W3CDTF">' . $date . '</dcterms:modified>'
            . '</cp:coreProperties>';
    }

    private function appXml(): string
    {
        return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' . "\n"
            . '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
            . '<Application>dskripchenko/php-excel</Application>'
            . ($this->properties->company !== null ? '<Company>' . Xml::text($this->properties->company) . '</Company>' : '')
            . '</Properties>';
    }

    private function workbookRelationships(): string
    {
        $x = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' . "\n"
            . '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">';
        foreach ($this->sheets as $s) {
            $x .= '<Relationship Id="rId' . $s->index() . '" Type="' . self::NS_R . '/worksheet" Target="worksheets/sheet' . $s->index() . '.xml"/>';
        }

        return $x . '<Relationship Id="rId' . (count($this->sheets) + 1) . '" Type="' . self::NS_R . '/styles" Target="styles.xml"/>'
            . '</Relationships>';
    }

    private function workbookXml(): string
    {
        $x = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' . "\n"
            . '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="' . self::NS_R . '">'
            . '<bookViews><workbookView activeTab="0"/></bookViews><sheets>';
        $calc = false;
        foreach ($this->sheets as $s) {
            $state = $s->options()->state() === SheetOptions::STATE_HIDDEN ? ' state="hidden"' : '';
            $x .= '<sheet name="' . Xml::attr($s->name()) . '" sheetId="' . $s->index() . '"' . $state . ' r:id="rId' . $s->index() . '"/>';
            $calc = $calc || $s->hasFormulas();
        }
        $x .= '</sheets>';

        $names = '';
        foreach ($this->sheets as $s) {
            $local = ' localSheetId="' . ($s->index() - 1) . '"';
            $q = self::quote($s->name());
            $page = $s->pageSetup();
            if ($page->printArea !== null) {
                $names .= '<definedName name="_xlnm.Print_Area"' . $local . '>' . Xml::text($q . '!' . self::absolute($page->printArea)) . '</definedName>';
            }
            if ($page->titleRows !== null || $page->titleColumns !== null) {
                $parts = [];
                if ($page->titleColumns !== null) {
                    $parts[] = $q . '!' . self::absoluteColumns($page->titleColumns);
                }
                if ($page->titleRows !== null) {
                    $parts[] = $q . '!' . self::absoluteRows($page->titleRows);
                }
                $names .= '<definedName name="_xlnm.Print_Titles"' . $local . '>' . Xml::text(implode(',', $parts)) . '</definedName>';
            }
            if ($s->autoFilterRange() !== null) {
                $names .= '<definedName name="_xlnm._FilterDatabase"' . $local . ' hidden="1">'
                    . Xml::text($q . '!' . self::absolute($s->autoFilterRange())) . '</definedName>';
            }
        }
        foreach ($this->definedNames as $n) {
            $local = '';
            if ($n['sheet'] !== null) {
                $found = null;
                foreach ($this->sheets as $s) {
                    if (strcasecmp($s->name(), $n['sheet']) === 0) {
                        $found = $s;
                    }
                }
                if ($found === null) {
                    throw new InvalidArgumentException("Name \"{$n['name']}\" is scoped to a sheet \"{$n['sheet']}\" that does not exist.");
                }
                $local = ' localSheetId="' . ($found->index() - 1) . '"';
            }
            $names .= '<definedName name="' . Xml::attr($n['name']) . '"' . $local . '>' . Xml::text($n['ref']) . '</definedName>';
        }
        if ($names !== '') {
            $x .= '<definedNames>' . $names . '</definedNames>';
        }

        return $x . '<calcPr calcId="191029"' . ($calc ? ' fullCalcOnLoad="1"' : '') . '/></workbook>';
    }

    private static function quote(string $sheet): string
    {
        return "'" . str_replace("'", "''", $sheet) . "'";
    }

    private static function absolute(string $range): string
    {
        [$r1, $c1, $r2, $c2] = Ref::parseRange($range);
        $a = '$' . Ref::column($c1) . '$' . $r1;

        return $r1 === $r2 && $c1 === $c2 ? $a : $a . ':$' . Ref::column($c2) . '$' . $r2;
    }

    private static function absoluteRows(string $rows): string
    {
        $p = explode(':', $rows);

        return '$' . $p[0] . ':$' . ($p[1] ?? $p[0]);
    }

    private static function absoluteColumns(string $columns): string
    {
        $p = explode(':', strtoupper($columns));

        return '$' . $p[0] . ':$' . ($p[1] ?? $p[0]);
    }
}
