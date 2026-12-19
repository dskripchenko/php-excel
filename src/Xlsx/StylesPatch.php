<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Xlsx;

use Dskripchenko\PhpExcel\Support\Dom;
use Dskripchenko\PhpExcel\Exception\InvalidFileException;
use Dskripchenko\PhpExcel\Style\NumberFormat;
use DOMDocument;
use DOMElement;
use DOMXPath;

/**
 * Adds cell formats to the styles.xml of an existing file: the copy of a
 * format that shows a date, for a date written into a cell that does not.
 */
final class StylesPatch
{
    private const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

    private DOMDocument $doc;
    private DOMXPath $xpath;
    private bool $changed = false;
    /** @var array<string, int> */
    private array $cache = [];

    public function __construct(string $xml)
    {
        $this->doc = new DOMDocument();
        if (!$this->doc->loadXML($xml, LIBXML_NONET) || $this->doc->doctype !== null) {
            throw new InvalidFileException('styles.xml is not valid.');
        }
        $this->xpath = new DOMXPath($this->doc);
        $this->xpath->registerNamespace('m', self::NS);
    }

    public function changed(): bool
    {
        return $this->changed;
    }

    public function toXml(): string
    {
        return (string) $this->doc->saveXML();
    }

    /** The index of a format like $base that shows a date, or a date and time. */
    public function dateFormat(int $base, bool $time): int
    {
        $key = $base . ($time ? 't' : 'd');
        if (isset($this->cache[$key])) {
            return $this->cache[$key];
        }

        $xfs = Dom::first($this->xpath, '//m:cellXfs');
        if (!$xfs instanceof DOMElement) {
            throw new InvalidFileException('styles.xml has no cell formats.');
        }
        $list = $xfs->getElementsByTagNameNS(self::NS, 'xf');
        $source = $list->item($base);
        if (!$source instanceof DOMElement) {
            $source = $list->item(0);
        }
        if (!$source instanceof DOMElement) {
            throw new InvalidFileException('styles.xml has no cell formats.');
        }

        $id = (int) $source->getAttribute('numFmtId');
        if (Reader::isDateFormat($id, $this->codeOf($id))) {
            return $this->cache[$key] = $base;
        }

        $clone = $source->cloneNode(true);
        if (!$clone instanceof DOMElement) {
            throw new InvalidFileException('Cannot copy a cell format.');
        }
        $clone->setAttribute('numFmtId', (string) $this->formatId($time ? NumberFormat::DATE_TIME : NumberFormat::DATE));
        $clone->setAttribute('applyNumberFormat', '1');
        $xfs->appendChild($clone);
        $count = $list->length;
        $xfs->setAttribute('count', (string) $count);
        $this->changed = true;

        return $this->cache[$key] = $count - 1;
    }

    private function codeOf(int $id): ?string
    {
        $n = Dom::first($this->xpath, '//m:numFmts/m:numFmt[@numFmtId="' . $id . '"]');

        return $n instanceof DOMElement ? $n->getAttribute('formatCode') : null;
    }

    private function formatId(string $code): int
    {
        $max = 163;
        foreach ($this->xpath->query('//m:numFmts/m:numFmt') ?: [] as $n) {
            if ($n instanceof DOMElement) {
                if ($n->getAttribute('formatCode') === $code) {
                    return (int) $n->getAttribute('numFmtId');
                }
                $max = max($max, (int) $n->getAttribute('numFmtId'));
            }
        }
        $container = Dom::first($this->xpath, '//m:numFmts');
        if (!$container instanceof DOMElement) {
            $container = $this->doc->createElementNS(self::NS, 'numFmts');
            $root = $this->doc->documentElement;
            $root?->insertBefore($container, $root->firstChild);
        }
        $fmt = $this->doc->createElementNS(self::NS, 'numFmt');
        $fmt->setAttribute('numFmtId', (string) ($max + 1));
        $fmt->setAttribute('formatCode', $code);
        $container->appendChild($fmt);
        $container->setAttribute('count', (string) $container->childNodes->length);
        $this->changed = true;

        return $max + 1;
    }
}
