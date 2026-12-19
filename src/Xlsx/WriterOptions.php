<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Xlsx;

use InvalidArgumentException;

final readonly class WriterOptions
{
    /**
     * @param int $compression Deflate level 1-9, or 0 to store; lower is faster and larger.
     * @param bool $zip64 Allow one sheet to pass 4 GiB uncompressed. Off by default: some older readers do not know the extension.
     * @param int|null $timestamp Modification time stamped on the entries; a fixed value gives byte-identical files.
     */
    public function __construct(
        public int $compression = 6,
        public bool $zip64 = false,
        public ?int $timestamp = null,
        public string $defaultFont = 'Calibri',
        public float $defaultFontSize = 11.0,
    ) {
        if ($compression < 0 || $compression > 9) {
            throw new InvalidArgumentException('Compression must be between 0 and 9.');
        }
    }
}
