<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Xlsx;

use DateTimeInterface;

/** The document's own details, as File > Info shows them. */
final readonly class DocumentProperties
{
    public function __construct(
        public ?string $title = null,
        public ?string $subject = null,
        public ?string $creator = null,
        public ?string $lastModifiedBy = null,
        public ?string $keywords = null,
        public ?string $description = null,
        public ?string $category = null,
        public ?string $company = null,
        public ?DateTimeInterface $created = null,
    ) {
    }
}
