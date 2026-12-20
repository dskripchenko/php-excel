<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Pdf;

/** A cell format as the sheet printed: font, fill, borders, alignment and number format. */
final readonly class Xf
{
    /**
     * @param array{top: ?array{string, ?string}, right: ?array{string, ?string}, bottom: ?array{string, ?string}, left: ?array{string, ?string}} $borders Each side is [line style, RRGGBB].
     */
    public function __construct(
        public string $font = 'Calibri',
        public float $size = 11.0,
        public bool $bold = false,
        public bool $italic = false,
        public bool $underline = false,
        public bool $strike = false,
        public ?string $color = null,
        public ?string $fill = null,
        public array $borders = ['top' => null, 'right' => null, 'bottom' => null, 'left' => null],
        public ?string $horizontal = null,
        public ?string $vertical = null,
        public bool $wrap = false,
        public int $indent = 0,
        public string $format = 'General',
    ) {
    }

    /**
     * A copy with the changes a conditional format makes.
     *
     * @param array{fill?: string, color?: string, bold?: bool, italic?: bool, underline?: bool, strike?: bool} $changes
     */
    public function with(array $changes): self
    {
        return new self(
            $this->font,
            $this->size,
            $changes['bold'] ?? $this->bold,
            $changes['italic'] ?? $this->italic,
            $changes['underline'] ?? $this->underline,
            $changes['strike'] ?? $this->strike,
            $changes['color'] ?? $this->color,
            $changes['fill'] ?? $this->fill,
            $this->borders,
            $this->horizontal,
            $this->vertical,
            $this->wrap,
            $this->indent,
            $this->format,
        );
    }
}
