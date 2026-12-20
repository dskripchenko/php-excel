<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Drawing;

use InvalidArgumentException;

/** A picture to place on a sheet: PNG, JPEG or GIF. */
final class Image
{
    private const TYPES = [
        IMAGETYPE_PNG => ['png', 'image/png'],
        IMAGETYPE_JPEG => ['jpeg', 'image/jpeg'],
        IMAGETYPE_GIF => ['gif', 'image/gif'],
    ];

    public const MAX_BYTES = 20 * 1024 * 1024;

    private function __construct(
        public readonly string $extension,
        public readonly string $contentType,
        public readonly int $width,
        public readonly int $height,
        private readonly ?string $path,
        private readonly ?string $data,
    ) {
    }

    /** Reads only the file's header now; the file is read again when the workbook is closed. */
    public static function fromFile(string $path): self
    {
        if (!is_file($path) || !is_readable($path)) {
            throw new InvalidArgumentException("\"{$path}\" is not a readable file.");
        }
        if ((int) filesize($path) > self::MAX_BYTES) {
            throw new InvalidArgumentException('An image is at most 20 MB.');
        }
        $info = @getimagesize($path);

        return self::make($info, $path, null);
    }

    public static function fromBytes(string $bytes): self
    {
        if (strlen($bytes) > self::MAX_BYTES) {
            throw new InvalidArgumentException('An image is at most 20 MB.');
        }

        return self::make(@getimagesizefromstring($bytes), null, $bytes);
    }

    /** @param array<int|string, mixed>|false $info */
    private static function make(array|false $info, ?string $path, ?string $data): self
    {
        $type = is_array($info) ? ($info[2] ?? null) : null;
        if (!is_array($info) || !is_int($type) || !isset(self::TYPES[$type]) || (int) $info[0] < 1 || (int) $info[1] < 1) {
            throw new InvalidArgumentException('An image has to be a PNG, JPEG or GIF.');
        }

        return new self(self::TYPES[$type][0], self::TYPES[$type][1], (int) $info[0], (int) $info[1], $path, $data);
    }

    public function bytes(): string
    {
        if ($this->data !== null) {
            return $this->data;
        }
        $bytes = $this->path === null ? false : file_get_contents($this->path);
        if ($bytes === false) {
            throw new \RuntimeException("Cannot read the image \"{$this->path}\".");
        }

        return $bytes;
    }
}
