<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Zip;

use InvalidArgumentException;
use LogicException;
use RuntimeException;

/**
 * Writes a ZIP archive to a stream that cannot seek (a socket, php://output),
 * one entry at a time and without keeping an entry in memory: sizes and the
 * CRC-32 follow the data in a data descriptor.
 */
final class ZipStream
{
    private const SIG_LOCAL = 0x04034b50;
    private const SIG_DESCRIPTOR = 0x08074b50;
    private const SIG_CENTRAL = 0x02014b50;
    private const SIG_EOCD = 0x06054b50;
    private const SIG_ZIP64_EOCD = 0x06064b50;
    private const SIG_ZIP64_LOCATOR = 0x07064b50;
    private const MAX32 = 0xFFFFFFFF;

    /** @var resource */
    private $out;
    private int $offset = 0;
    /** @var list<array{name: string, method: int, crc: int, csize: int, usize: int, offset: int, zip64: bool, dosTime: int, dosDate: int}> */
    private array $entries = [];
    private bool $finished = false;

    private ?string $name = null;
    private int $method = 8;
    private bool $zip64 = false;
    private int $entryOffset = 0;
    private int $usize = 0;
    private int $csize = 0;
    private int $entryTime = 0;
    private int $entryDate = 0;
    private ?\HashContext $crc = null;
    private ?\DeflateContext $deflate = null;

    /**
     * @param resource $out
     * @param int $level Deflate level 1-9, or 0 to store without compressing.
     * @param int|null $timestamp Entry modification time; a fixed value makes the archive reproducible.
     */
    public function __construct($out, private readonly int $level = 6, private readonly ?int $timestamp = null)
    {
        if (!is_resource($out)) {
            throw new InvalidArgumentException('ZipStream needs a stream resource.');
        }
        if ($level < 0 || $level > 9) {
            throw new InvalidArgumentException('Compression level must be between 0 and 9.');
        }
        $this->out = $out;
    }

    /**
     * Opens an entry. An entry whose data may exceed 4 GiB must be opened with
     * $zip64, which cannot be decided after the header is written.
     */
    public function beginEntry(string $name, bool $zip64 = false): void
    {
        $this->assertOpen();
        if ($this->name !== null) {
            throw new LogicException('The previous entry is not finished.');
        }
        if ($name === '' || strlen($name) > 0xFFFF) {
            throw new InvalidArgumentException('Invalid entry name.');
        }

        $this->name = $name;
        $this->zip64 = $zip64;
        $this->method = $this->level === 0 ? 0 : 8;
        $this->usize = 0;
        $this->csize = 0;
        $this->entryOffset = $this->offset;
        [$this->entryTime, $this->entryDate] = self::dosDateTime($this->timestamp ?? time());
        $this->crc = hash_init('crc32b');
        $this->deflate = $this->method === 8
            ? (deflate_init(ZLIB_ENCODING_RAW, ['level' => $this->level]) ?: throw new RuntimeException('deflate_init failed.'))
            : null;

        $extra = $zip64 ? pack('vvPP', 0x0001, 16, 0, 0) : '';
        $this->emit(pack(
            'VvvvvvVVVvv',
            self::SIG_LOCAL,
            $zip64 ? 45 : 20,
            0x0808,
            $this->method,
            $this->entryTime,
            $this->entryDate,
            0,
            0,
            0,
            strlen($name),
            strlen($extra),
        ) . $name . $extra);
    }

    public function write(string $data): void
    {
        if ($this->name === null) {
            throw new LogicException('No entry is open.');
        }
        if ($data === '') {
            return;
        }
        hash_update($this->crc ?? throw new LogicException('No entry is open.'), $data);
        $this->usize += strlen($data);
        if ($this->deflate !== null) {
            $packed = deflate_add($this->deflate, $data, ZLIB_NO_FLUSH);
            if ($packed === false) {
                throw new RuntimeException('deflate_add failed.');
            }
            $this->emitData($packed);
        } else {
            $this->emitData($data);
        }
    }

    public function endEntry(): void
    {
        if ($this->name === null) {
            throw new LogicException('No entry is open.');
        }
        if ($this->deflate !== null) {
            $tail = deflate_add($this->deflate, '', ZLIB_FINISH);
            if ($tail === false) {
                throw new RuntimeException('deflate_add failed.');
            }
            $this->emitData($tail);
        }
        if (!$this->zip64 && ($this->usize >= self::MAX32 || $this->csize >= self::MAX32)) {
            throw new RuntimeException(
                "Entry \"{$this->name}\" exceeds 4 GiB; open it with zip64.",
            );
        }

        $crc = (int) hexdec(hash_final($this->crc ?? throw new LogicException('No entry is open.')));
        $this->emit($this->zip64
            ? pack('VVPP', self::SIG_DESCRIPTOR, $crc, $this->csize, $this->usize)
            : pack('VVVV', self::SIG_DESCRIPTOR, $crc, $this->csize, $this->usize));

        $this->entries[] = [
            'name' => $this->name,
            'method' => $this->method,
            'crc' => $crc,
            'csize' => $this->csize,
            'usize' => $this->usize,
            'offset' => $this->entryOffset,
            'zip64' => $this->zip64,
            'dosTime' => $this->entryTime,
            'dosDate' => $this->entryDate,
        ];
        $this->name = null;
        $this->crc = null;
        $this->deflate = null;
    }

    public function addString(string $name, string $data): void
    {
        $this->beginEntry($name);
        $this->write($data);
        $this->endEntry();
    }

    /** Writes the central directory. The underlying stream stays open. */
    public function finish(): void
    {
        $this->assertOpen();
        if ($this->name !== null) {
            throw new LogicException('The last entry is not finished.');
        }

        $start = $this->offset;
        foreach ($this->entries as $e) {
            $extra = '';
            $usize = $e['usize'];
            $csize = $e['csize'];
            $offset = $e['offset'];
            $z = [];
            if ($e['zip64'] || $usize >= self::MAX32) {
                $z[] = $usize;
                $usize = self::MAX32;
            }
            if ($e['zip64'] || $csize >= self::MAX32) {
                $z[] = $csize;
                $csize = self::MAX32;
            }
            if ($offset >= self::MAX32) {
                $z[] = $offset;
                $offset = self::MAX32;
            }
            if ($z !== []) {
                $extra = pack('vv', 0x0001, 8 * count($z)) . pack('P*', ...$z);
            }
            $this->emit(pack(
                'VvvvvvvVVVvvvvvVV',
                self::SIG_CENTRAL,
                (3 << 8) | 63,
                $z !== [] ? 45 : 20,
                0x0808,
                $e['method'],
                $e['dosTime'],
                $e['dosDate'],
                $e['crc'],
                $csize,
                $usize,
                strlen($e['name']),
                strlen($extra),
                0,
                0,
                0,
                0o100644 << 16 & 0xFFFFFFFF,
                $offset,
            ) . $e['name'] . $extra);
        }

        $size = $this->offset - $start;
        $count = count($this->entries);
        if ($count >= 0xFFFF || $start >= self::MAX32 || $size >= self::MAX32) {
            $zip64End = $this->offset;
            $this->emit(pack('VPvvVVPPPP', self::SIG_ZIP64_EOCD, 44, 45, 45, 0, 0, $count, $count, $size, $start));
            $this->emit(pack('VVPV', self::SIG_ZIP64_LOCATOR, 0, $zip64End, 1));
            $this->emit(pack('VvvvvVVv', self::SIG_EOCD, 0, 0, min($count, 0xFFFF), min($count, 0xFFFF), min($size, self::MAX32), min($start, self::MAX32), 0));
        } else {
            $this->emit(pack('VvvvvVVv', self::SIG_EOCD, 0, 0, $count, $count, $size, $start, 0));
        }
        $this->finished = true;
    }

    /** @return array{0: int, 1: int} */
    private static function dosDateTime(int $timestamp): array
    {
        $t = getdate(max($timestamp, 315532800));

        return [
            ($t['hours'] << 11) | ($t['minutes'] << 5) | intdiv($t['seconds'], 2),
            (($t['year'] - 1980) << 9) | ($t['mon'] << 5) | $t['mday'],
        ];
    }

    private function assertOpen(): void
    {
        if ($this->finished) {
            throw new LogicException('The archive is already finished.');
        }
    }

    private function emitData(string $data): void
    {
        if ($data === '') {
            return;
        }
        $this->csize += strlen($data);
        $this->emit($data);
    }

    private function emit(string $data): void
    {
        $length = strlen($data);
        $written = 0;
        while ($written < $length) {
            $n = @fwrite($this->out, $written === 0 ? $data : substr($data, $written));
            if ($n === false || $n === 0) {
                throw new RuntimeException('Writing the archive failed.');
            }
            $written += $n;
        }
        $this->offset += $length;
    }
}
