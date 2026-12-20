<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Xlsx;

use Dskripchenko\PhpExcel\Exception\InvalidFileException;
use Dskripchenko\PhpExcel\Support\Dom;
use Dskripchenko\PhpExcel\Support\FormulaRefs;
use Dskripchenko\PhpExcel\Support\Ref;
use DOMDocument;
use DOMElement;
use DOMNode;
use DOMXPath;
use InvalidArgumentException;
use RuntimeException;

/**
 * Turns one row of a sheet into any number of rows and moves what is below it,
 * keeping every reference to the sheet true: formulas in all sheets, merged
 * cells, conditional formats, validation, links, filters, defined names,
 * charts and the anchors of pictures.
 *
 * In the template row, a reference that is relative moves with the copy, as
 * when the row is copied and pasted; a reference to a row below the template
 * row keeps pointing at the same cell. Elsewhere a reference to the template
 * row becomes a reference to all of its copies when it ends a range, and to
 * the first copy when it stands alone.
 *
 * @internal
 *
 * @phpstan-import-type Endpoint from FormulaRefs
 */
final class RowRepeat
{
    private const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

    private readonly int $delta;

    public function __construct(private readonly string $sheet, private readonly int $at, private readonly int $count)
    {
        $this->delta = $count - 1;
    }

    /**
     * The sheet itself.
     *
     * @param list<array<string, mixed>> $items
     * @param \Closure(DOMDocument, DOMElement, array<string, mixed>): void $fill replaces the placeholders in one cell
     */
    public function sheet(string $xml, array $items, \Closure $fill): string
    {
        $doc = self::load($xml);
        $x = self::xpath($doc);
        $data = Dom::first($x, '//m:sheetData');
        if (!$data instanceof DOMElement) {
            throw new InvalidFileException('A worksheet has no sheetData.');
        }
        foreach (['tableParts' => 'a table', 'legacyDrawing' => 'comments or notes'] as $tag => $what) {
            if (self::els($x, '/m:worksheet/m:' . $tag) !== []) {
                throw new InvalidArgumentException("Sheet \"{$this->sheet}\" has {$what}; rows cannot be repeated in it.");
            }
        }
        $this->unshare($x, true);

        /** @var array<int, DOMElement> $rows */
        $rows = [];
        foreach ($data->childNodes as $row) {
            if ($row instanceof DOMElement && $row->localName === 'row') {
                $rows[(int) $row->getAttribute('r')] = $row;
            }
        }
        $template = $rows[$this->at] ?? null;
        if ($template === null) {
            throw new InvalidArgumentException("Row {$this->at} of sheet \"{$this->sheet}\" has no cells, so it cannot be the template row.");
        }
        if ($rows !== [] && max(array_keys($rows)) + $this->delta > Ref::MAX_ROWS) {
            throw new RuntimeException('The sheet is full.');
        }

        $clones = [];
        foreach ($items as $i => $item) {
            $row = $template->cloneNode(true);
            if (!$row instanceof DOMElement) {
                throw new RuntimeException('Cannot copy the template row.');
            }
            $row->setAttribute('r', (string) ($this->at + $i));
            foreach (self::cells($row) as $cell) {
                $col = $this->columnOf($cell);
                $cell->setAttribute('r', Ref::cell($this->at + $i, $col));
                foreach (self::formulas($cell) as $f) {
                    self::setText($f, $this->formula($f->textContent, $i, true));
                    if ($f->hasAttribute('ref')) {
                        $f->setAttribute('ref', FormulaRefs::mapRanges($f->getAttribute('ref'), fn (array $e): array => $this->moveRows($e, $i)));
                    }
                }
                $fill($doc, $cell, $item);
            }
            $clones[] = $row;
        }

        foreach ($rows as $n => $row) {
            if ($n === $this->at) {
                continue;
            }
            foreach (self::cells($row) as $cell) {
                if ($n > $this->at) {
                    $cell->setAttribute('r', Ref::cell($n + $this->delta, $this->columnOf($cell)));
                }
                foreach (self::formulas($cell) as $f) {
                    self::setText($f, $this->formula($f->textContent, null, true));
                    if ($f->hasAttribute('ref')) {
                        $f->setAttribute('ref', FormulaRefs::mapRanges($f->getAttribute('ref'), fn (array $e): ?array => $this->outside($e)));
                    }
                }
            }
            if ($n > $this->at) {
                $row->setAttribute('r', (string) ($n + $this->delta));
            }
        }

        $anchor = $template->nextSibling;
        $data->removeChild($template);
        foreach ($clones as $clone) {
            $data->insertBefore($clone, $anchor);
        }
        foreach (self::els($x, '//m:sheetData/m:row') as $row) {
            $row->removeAttribute('spans');
        }
        $this->structures($doc, $x);
        foreach (self::els($x, '//m:dimension') as $dimension) {
            $dimension->parentNode?->removeChild($dimension);
        }

        return (string) $doc->saveXML();
    }

    /** Another sheet: only its references to this one change. Null when nothing does. */
    public function otherSheet(string $xml): ?string
    {
        if (preg_match('~<(?:\w+:)?(?:f|formula|formula1|formula2|hyperlink)[\s>/]~', $xml) !== 1) {
            return null;
        }
        $doc = self::load($xml);
        $x = self::xpath($doc);
        $this->unshare($x, false);
        $changed = false;
        foreach (self::els($x, '//m:c/m:f | //m:cfRule/m:formula | //m:dataValidation/m:formula1 | //m:dataValidation/m:formula2 | //m:extLst//*[local-name()="f"]') as $node) {
            $old = $node->textContent;
            $new = $this->formula($old, null, false);
            if ($new !== $old) {
                self::setText($node, $new);
                $changed = true;
            }
        }
        foreach (self::els($x, '//m:hyperlink[@location]') as $link) {
            $old = $link->getAttribute('location');
            $new = $this->formula($old, null, false);
            if ($new !== $old) {
                $link->setAttribute('location', $new);
                $changed = true;
            }
        }

        return $changed ? (string) $doc->saveXML() : null;
    }

    /** workbook.xml: the defined names. */
    public function workbook(string $xml): ?string
    {
        $doc = self::load($xml);
        $x = self::xpath($doc);
        $changed = false;
        foreach (self::els($x, '//m:definedName') as $name) {
            $new = $this->formula($name->textContent, null, false);
            if ($new !== $name->textContent) {
                self::setText($name, $new);
                $changed = true;
            }
        }

        return $changed ? (string) $doc->saveXML() : null;
    }

    /** A chart part: the ranges it plots. */
    public function chart(string $xml): ?string
    {
        if (!str_contains($xml, 'f>')) {
            return null;
        }
        $doc = self::load($xml);
        $x = new DOMXPath($doc);
        $changed = false;
        foreach (self::els($x, '//*[local-name()="f"]') as $f) {
            $new = $this->formula($f->textContent, null, false);
            if ($new !== $f->textContent) {
                self::setText($f, $new);
                $changed = true;
            }
        }

        return $changed ? (string) $doc->saveXML() : null;
    }

    /** The drawing of this sheet: where pictures and charts sit. */
    public function drawing(string $xml): ?string
    {
        $doc = self::load($xml);
        $x = new DOMXPath($doc);
        $changed = false;
        foreach (self::els($x, '//*[local-name()="from" or local-name()="to"]/*[local-name()="row"]') as $row) {
            $v = (int) $row->textContent;
            if ($v >= $this->at && $this->delta !== 0) {
                self::setText($row, (string) max(0, $v + $this->delta));
                $changed = true;
            }
        }

        return $changed ? (string) $doc->saveXML() : null;
    }

    private function structures(DOMDocument $doc, DOMXPath $x): void
    {
        $ranges = fn (string $s): string => FormulaRefs::mapRanges($s, fn (array $e): ?array => $this->outside($e));
        $own = fn (string $f): string => $this->formula($f, null, true);

        foreach (self::els($x, '//m:mergeCells/m:mergeCell') as $merge) {
            $ref = $merge->getAttribute('ref');
            $eps = FormulaRefs::parse($ref);
            if ($eps !== null && count($eps) === 2 && $eps[0]['r'] !== null && $eps[1]['r'] !== null) {
                $lo = min($eps[0]['r'], $eps[1]['r']);
                $hi = max($eps[0]['r'], $eps[1]['r']);
                if ($lo === $this->at && $hi === $this->at) {
                    for ($i = 0; $i < $this->count; $i++) {
                        $copy = $merge->cloneNode(true);
                        if ($copy instanceof DOMElement) {
                            $copy->setAttribute('ref', FormulaRefs::build($this->moveRows($eps, $i)));
                            $merge->parentNode?->insertBefore($copy, $merge);
                        }
                    }
                    $merge->parentNode?->removeChild($merge);
                    continue;
                }
                if ($lo <= $this->at && $this->at <= $hi) {
                    throw new InvalidArgumentException("A merged range ({$ref}) includes the template row and other rows; rows cannot be repeated through it.");
                }
            }
            $new = $ranges($ref);
            if ($new === '') {
                $merge->parentNode?->removeChild($merge);
            } else {
                $merge->setAttribute('ref', $new);
            }
        }
        $this->recount($x, '//m:mergeCells', 'm:mergeCell');

        foreach (self::els($x, '//m:conditionalFormatting') as $cf) {
            $new = $ranges($cf->getAttribute('sqref'));
            if ($new === '') {
                $cf->parentNode?->removeChild($cf);
                continue;
            }
            $cf->setAttribute('sqref', $new);
            foreach (self::els($x, 'm:cfRule/m:formula', $cf) as $f) {
                self::setText($f, $own($f->textContent));
            }
        }

        foreach (self::els($x, '//m:dataValidations/m:dataValidation') as $dv) {
            $new = $ranges($dv->getAttribute('sqref'));
            if ($new === '') {
                $dv->parentNode?->removeChild($dv);
                continue;
            }
            $dv->setAttribute('sqref', $new);
            foreach (self::els($x, 'm:formula1 | m:formula2', $dv) as $f) {
                self::setText($f, $own($f->textContent));
            }
        }
        $this->recount($x, '//m:dataValidations', 'm:dataValidation');

        foreach (self::els($x, '//m:hyperlinks/m:hyperlink') as $link) {
            if ($link->hasAttribute('location')) {
                $link->setAttribute('location', $own($link->getAttribute('location')));
            }
            $ref = $link->getAttribute('ref');
            $eps = FormulaRefs::parse($ref);
            if ($eps !== null && count($eps) === 1 && $eps[0]['r'] === $this->at && $eps[0]['c'] !== null) {
                for ($i = 0; $i < $this->count; $i++) {
                    $copy = $link->cloneNode(true);
                    if ($copy instanceof DOMElement) {
                        $copy->setAttribute('ref', Ref::cell($this->at + $i, $eps[0]['c']));
                        $link->parentNode?->insertBefore($copy, $link);
                    }
                }
                $link->parentNode?->removeChild($link);
                continue;
            }
            $new = $ranges($ref);
            if ($new === '') {
                $link->parentNode?->removeChild($link);
            } else {
                $link->setAttribute('ref', $new);
            }
        }
        foreach (self::els($x, '//m:hyperlinks[not(m:hyperlink)]') as $empty) {
            $empty->parentNode?->removeChild($empty);
        }

        foreach (['//m:autoFilter' => 'ref', '//m:sortState' => 'ref', '//m:sortCondition' => 'ref', '//m:ignoredError' => 'sqref', '//m:protectedRange' => 'sqref'] as $query => $attr) {
            foreach (iterator_to_array($x->query($query) ?: []) as $el) {
                if ($el instanceof DOMElement && $el->hasAttribute($attr)) {
                    $new = $ranges($el->getAttribute($attr));
                    if ($new === '') {
                        $el->parentNode?->removeChild($el);
                    } else {
                        $el->setAttribute($attr, $new);
                    }
                }
            }
        }
        foreach (self::els($x, '//m:sheetView/m:selection') as $sel) {
            foreach (['sqref', 'activeCell'] as $attr) {
                if ($sel->hasAttribute($attr)) {
                    $sel->setAttribute($attr, $ranges($sel->getAttribute($attr)) ?: 'A1');
                }
            }
        }
        foreach (self::els($x, '//m:rowBreaks/m:brk') as $brk) {
            $id = $this->outsideRow((int) $brk->getAttribute('id'), 'end');
            if ($id === null || $id < 1) {
                $brk->parentNode?->removeChild($brk);
            } else {
                $brk->setAttribute('id', (string) $id);
            }
        }
        foreach (self::els($x, '//m:rowBreaks') as $breaks) {
            $n = count(self::els($x, 'm:brk', $breaks));
            $breaks->setAttribute('count', (string) $n);
            $breaks->setAttribute('manualBreakCount', (string) $n);
        }

        foreach (self::els($x, '//m:extLst//*[local-name()="sqref"]') as $el) {
            self::setText($el, $ranges($el->textContent));
        }
    }

    private function recount(DOMXPath $x, string $container, string $child): void
    {
        foreach (self::els($x, $container) as $el) {
            $n = count(self::els($x, $child, $el));
            if ($n === 0) {
                $el->parentNode?->removeChild($el);
            } else {
                $el->setAttribute('count', (string) $n);
            }
        }
    }

    /**
     * @param int|null $copy index of the copy of the template row that holds the formula, null for any other place
     * @param bool $here whether unqualified references are to this sheet
     */
    private function formula(string $text, ?int $copy, bool $here): string
    {
        return FormulaRefs::map($text, function (?string $q, array $eps) use ($copy, $here): ?array {
            $own = $q === null ? $here : strcasecmp($q, $this->sheet) === 0;
            if ($copy === null) {
                return $own ? $this->outside($eps) : $eps;
            }

            return $this->inCopy($eps, $copy, $own);
        });
    }

    /**
     * @param list<Endpoint> $eps
     * @return list<Endpoint>|null
     */
    private function outside(array $eps): ?array
    {
        $n = count($eps);
        if ($n === 2 && $eps[0]['r'] !== null && $eps[1]['r'] !== null && $eps[0]['r'] > $eps[1]['r']) {
            $eps = [$eps[1], $eps[0]];
        }
        $out = [];
        foreach ($eps as $k => $e) {
            if ($e['r'] !== null) {
                $r = $this->outsideRow($e['r'], $n === 1 ? 'single' : ($k === 0 ? 'start' : 'end'));
                if ($r === null) {
                    return null;
                }
                $e['r'] = $r;
            }
            $out[] = $e;
        }
        if ($n === 2 && $out[0]['r'] !== null && $out[1]['r'] !== null && $out[0]['r'] > $out[1]['r']) {
            return null;
        }

        return $out;
    }

    private function outsideRow(int $r, string $role): ?int
    {
        if ($r < $this->at) {
            return $r;
        }
        if ($r > $this->at) {
            return $r + $this->delta;
        }
        if ($role === 'end') {
            return $this->at + $this->count - 1;
        }

        return $role === 'single' && $this->count === 0 ? null : $this->at;
    }

    /**
     * @param list<Endpoint> $eps
     * @return list<Endpoint>|null
     */
    private function inCopy(array $eps, int $copy, bool $own): ?array
    {
        $out = [];
        foreach ($eps as $e) {
            if ($e['r'] !== null) {
                $r = $e['r'];
                if ($own && $r > $this->at) {
                    $r += $this->delta;
                } elseif (!$e['ra']) {
                    $r += $copy;
                }
                if ($r < 1 || $r > Ref::MAX_ROWS) {
                    return null;
                }
                $e['r'] = $r;
            }
            $out[] = $e;
        }

        return $out;
    }

    /**
     * @param list<Endpoint> $eps
     * @return list<Endpoint>
     */
    private function moveRows(array $eps, int $by): array
    {
        foreach ($eps as $k => $e) {
            if ($e['r'] !== null) {
                $eps[$k]['r'] = $e['r'] + $by;
            }
        }

        return $eps;
    }

    /** Formulas that share their text become one formula for each cell, so each can be moved on its own. */
    private function unshare(DOMXPath $x, bool $always): void
    {
        $masters = [];
        $nodes = self::els($x, '//m:c/m:f[@t="shared"]');
        foreach ($nodes as $f) {
            if ($f->textContent !== '' && $f->hasAttribute('si') && $f->parentNode instanceof DOMElement) {
                [$r, $c] = Ref::parseCell($f->parentNode->getAttribute('r'));
                $masters[$f->getAttribute('si')] = [$f->textContent, $r, $c];
            }
        }
        if ($masters === []) {
            return;
        }
        if (!$always) {
            $mentioned = false;
            foreach ($masters as [$text]) {
                $mentioned = $mentioned || stripos($text, $this->sheet) !== false;
            }
            if (!$mentioned) {
                return;
            }
        }
        foreach ($nodes as $f) {
            if (!$f->parentNode instanceof DOMElement) {
                continue;
            }
            $master = $masters[$f->getAttribute('si')] ?? null;
            if ($master !== null && $f->textContent === '') {
                [$r, $c] = Ref::parseCell($f->parentNode->getAttribute('r'));
                $dr = $r - $master[1];
                $dc = $c - $master[2];
                self::setText($f, FormulaRefs::map($master[0], static function (?string $q, array $eps) use ($dr, $dc): ?array {
                    foreach ($eps as $k => $e) {
                        if ($e['r'] !== null && !$e['ra']) {
                            $eps[$k]['r'] = $e['r'] + $dr;
                        }
                        if ($e['c'] !== null && !$e['ca']) {
                            $eps[$k]['c'] = $e['c'] + $dc;
                        }
                        if (($eps[$k]['r'] ?? 1) < 1 || ($eps[$k]['r'] ?? 1) > Ref::MAX_ROWS || ($eps[$k]['c'] ?? 1) < 1 || ($eps[$k]['c'] ?? 1) > Ref::MAX_COLUMNS) {
                            return null;
                        }
                    }

                    return $eps;
                }));
            }
            foreach (['t', 'si', 'ref'] as $attr) {
                $f->removeAttribute($attr);
            }
        }
    }

    private function columnOf(DOMElement $cell): int
    {
        return Ref::parseCell($cell->getAttribute('r'))[1];
    }

    /** @return list<DOMElement> */
    private static function cells(DOMElement $row): array
    {
        $out = [];
        foreach ($row->childNodes as $c) {
            if ($c instanceof DOMElement && $c->localName === 'c') {
                $out[] = $c;
            }
        }

        return $out;
    }

    /** @return list<DOMElement> */
    private static function formulas(DOMElement $cell): array
    {
        $out = [];
        foreach ($cell->childNodes as $c) {
            if ($c instanceof DOMElement && $c->localName === 'f') {
                $out[] = $c;
            }
        }

        return $out;
    }

    private static function setText(DOMNode $node, string $text): void
    {
        while ($node->firstChild !== null) {
            $node->removeChild($node->firstChild);
        }
        $node->appendChild(($node->ownerDocument ?? throw new RuntimeException('Detached node.'))->createTextNode($text));
    }

    /** @return list<DOMElement> */
    private static function els(DOMXPath $x, string $query, ?DOMNode $context = null): array
    {
        $out = [];
        foreach ($x->query($query, $context) ?: [] as $node) {
            if ($node instanceof DOMElement) {
                $out[] = $node;
            }
        }

        return $out;
    }

    private static function load(string $xml): DOMDocument
    {
        $doc = new DOMDocument();
        if (!$doc->loadXML($xml, LIBXML_NONET) || $doc->doctype !== null) {
            throw new InvalidFileException('A part of the workbook is not valid XML.');
        }

        return $doc;
    }

    private static function xpath(DOMDocument $doc): DOMXPath
    {
        $x = new DOMXPath($doc);
        $x->registerNamespace('m', self::NS);

        return $x;
    }
}
