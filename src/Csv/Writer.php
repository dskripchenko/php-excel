<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Csv;

use DateTimeInterface;
use Dskripchenko\PhpExcel\Support\ExcelDate;
use InvalidArgumentException;
use RuntimeException;

/**
 * Writes CSV as a stream. Text that a spreadsheet would run as a formula
 * (it starts with = + - @, a tab or a carriage return) is prefixed with an
 * apostrophe by default, the guard against CSV injection; numbers and dates
 * are not touched.
 */
final class Writer
{
    /** @var resource|null */
    private $stream;
    private bool $closed = false;

    /**
     * @param resource $stream
     */
    private function __construct($stream, private readonly bool $ownsStream, private readonly CsvOptions $options)
    {
        $this->stream = $stream;
        if ($options->bom) {
            $this->put("\xEF\xBB\xBF");
        }
    }

    public static function toFile(string $path, ?CsvOptions $options = null): self
    {
        $stream = @fopen($path, 'wb');
        if ($stream === false) {
            throw new RuntimeException("Cannot open \"{$path}\" for writing.");
        }

        return new self($stream, true, $options ?? new CsvOptions());
    }

    /**
     * @param resource $stream
     */
    public static function toStream($stream, ?CsvOptions $options = null): self
    {
        if (!is_resource($stream)) {
            throw new InvalidArgumentException('toStream needs a stream resource.');
        }

        return new self($stream, false, $options ?? new CsvOptions());
    }

    public static function toOutput(?CsvOptions $options = null): self
    {
        $stream = fopen('php://output', 'wb');
        if ($stream === false) {
            throw new RuntimeException('Cannot open php://output.');
        }

        return new self($stream, true, $options ?? new CsvOptions());
    }

    /**
     * @param array<array-key, mixed> $cells
     */
    public function addRow(array $cells): static
    {
        if ($this->closed) {
            throw new \LogicException('The writer is closed.');
        }
        $out = [];
        foreach ($cells as $v) {
            $out[] = $this->cell($v);
        }
        $o = $this->options;
        $line = '';
        foreach ($out as $i => $s) {
            $line .= ($i > 0 ? $o->delimiter : '') . $this->quote($s);
        }
        $this->put($line . $o->eol);

        return $this;
    }

    /**
     * @param iterable<array<array-key, mixed>> $rows
     */
    public function addRows(iterable $rows): static
    {
        foreach ($rows as $r) {
            $this->addRow($r);
        }

        return $this;
    }

    public function close(): void
    {
        if ($this->closed) {
            return;
        }
        $this->closed = true;
        if ($this->ownsStream && is_resource($this->stream) && !fclose($this->stream)) {
            throw new RuntimeException('Closing the output failed.');
        }
        $this->stream = null;
    }

    public function __destruct()
    {
        if (!$this->closed && $this->ownsStream && is_resource($this->stream)) {
            fclose($this->stream);
        }
    }

    private function cell(mixed $v): string
    {
        $s = match (true) {
            $v === null => '',
            is_string($v) => $v,
            is_int($v) => (string) $v,
            is_float($v) => is_finite($v) ? (string) json_encode($v) : '',
            is_bool($v) => $v ? 'TRUE' : 'FALSE',
            $v instanceof DateTimeInterface => $v->format(ExcelDate::hasTime($v) ? 'Y-m-d H:i:s' : 'Y-m-d'),
            $v instanceof \Stringable => (string) $v,
            default => throw new InvalidArgumentException('A CSV cell cannot hold a value of type ' . get_debug_type($v) . '.'),
        };
        if ($this->options->escapeFormulas && is_string($v) && $s !== '' && strpbrk($s[0], "=+-@\t\r") !== false) {
            return "'" . $s;
        }

        return $s;
    }

    private function quote(string $s): string
    {
        $o = $this->options;
        if ($s === '') {
            return '';
        }
        if (strpbrk($s, $o->delimiter . $o->enclosure . "\r\n") === false && $s === trim($s)) {
            return $s;
        }

        return $o->enclosure . str_replace($o->enclosure, $o->enclosure . $o->enclosure, $s) . $o->enclosure;
    }

    private function put(string $data): void
    {
        if ($this->stream === null || fwrite($this->stream, $data) === false) {
            throw new RuntimeException('Writing the CSV failed.');
        }
    }
}
