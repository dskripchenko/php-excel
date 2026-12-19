<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Csv;

use InvalidArgumentException;

final readonly class CsvOptions
{
    /**
     * @param string $delimiter One character; ";" is what Excel expects in many European locales.
     * @param bool $bom Start with a UTF-8 byte order mark, which makes Excel read the file as UTF-8.
     * @param bool $escapeFormulas Prefix text that starts like a formula with an apostrophe.
     * @param string $eol The line ending.
     */
    public function __construct(
        public string $delimiter = ',',
        public string $enclosure = '"',
        public bool $bom = false,
        public bool $escapeFormulas = true,
        public string $eol = "\r\n",
    ) {
        if (strlen($delimiter) !== 1 || strlen($enclosure) !== 1) {
            throw new InvalidArgumentException('The delimiter and the enclosure are single characters.');
        }
        if ($delimiter === $enclosure) {
            throw new InvalidArgumentException('The delimiter and the enclosure must differ.');
        }
    }
}
