<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Value;

use InvalidArgumentException;

/** A link in a cell: to an address, or to a place in the book ("Sheet2!A1"). */
final readonly class Hyperlink
{
    public function __construct(
        public string $target,
        public ?string $text = null,
        public ?string $tooltip = null,
        public bool $internal = false,
    ) {
        if ($target === '') {
            throw new InvalidArgumentException('A link needs a target.');
        }
        if (!$internal && preg_match('/^(https?|ftp|mailto|tel):/i', $target) !== 1) {
            throw new InvalidArgumentException('An external link must start with http:, https:, ftp:, mailto: or tel:.');
        }
    }

    public static function internal(string $location, ?string $text = null, ?string $tooltip = null): self
    {
        return new self($location, $text, $tooltip, true);
    }
}
