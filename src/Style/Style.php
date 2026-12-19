<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Style;

use InvalidArgumentException;

/**
 * An immutable cell style. Every method returns a changed copy, so a style
 * built once can be shared by any number of cells; the file stores each
 * distinct style once.
 */
final readonly class Style
{
    public ?string $color;
    public ?string $fill;

    public function __construct(
        public ?string $fontName = null,
        public ?float $fontSize = null,
        public bool $bold = false,
        public bool $italic = false,
        public ?Underline $underline = null,
        public bool $strike = false,
        ?string $color = null,
        ?string $fill = null,
        public ?Border $borderLeft = null,
        public ?Border $borderRight = null,
        public ?Border $borderTop = null,
        public ?Border $borderBottom = null,
        public ?HAlign $horizontal = null,
        public ?VAlign $vertical = null,
        public bool $wrap = false,
        public int $indent = 0,
        public ?int $rotation = null,
        public bool $shrink = false,
        public ?string $numberFormat = null,
        public bool $locked = true,
        public bool $hiddenFormula = false,
    ) {
        if ($fontSize !== null && ($fontSize <= 0 || $fontSize > 409)) {
            throw new InvalidArgumentException('Font size must be between 0 and 409.');
        }
        if ($indent < 0 || $indent > 250) {
            throw new InvalidArgumentException('Indent must be between 0 and 250.');
        }
        if ($rotation !== null && (($rotation < -90 || $rotation > 90) && $rotation !== 255)) {
            throw new InvalidArgumentException('Rotation must be -90..90, or 255 for vertical text.');
        }
        $this->color = $color === null ? null : Color::normalize($color);
        $this->fill = $fill === null ? null : Color::normalize($fill);
    }

    public static function new(): self
    {
        return new self();
    }

    public function bold(bool $on = true): self
    {
        return $this->with(bold: $on);
    }

    public function italic(bool $on = true): self
    {
        return $this->with(italic: $on);
    }

    public function underline(?Underline $kind = Underline::Single): self
    {
        return $this->with(underline: $kind);
    }

    public function strike(bool $on = true): self
    {
        return $this->with(strike: $on);
    }

    public function font(string $name, ?float $size = null): self
    {
        return $this->with(fontName: $name, fontSize: $size ?? $this->fontSize);
    }

    public function size(float $points): self
    {
        return $this->with(fontSize: $points);
    }

    public function color(?string $color): self
    {
        return $this->with(color: $color);
    }

    public function background(?string $color): self
    {
        return $this->with(fill: $color);
    }

    /** Draws a border on the chosen sides, all four by default. */
    public function border(
        BorderStyle $style = BorderStyle::Thin,
        string $color = '000000',
        bool $left = true,
        bool $right = true,
        bool $top = true,
        bool $bottom = true,
    ): self {
        $border = new Border($style, $color);

        return $this->with(
            borderLeft: $left ? $border : $this->borderLeft,
            borderRight: $right ? $border : $this->borderRight,
            borderTop: $top ? $border : $this->borderTop,
            borderBottom: $bottom ? $border : $this->borderBottom,
        );
    }

    public function align(?HAlign $horizontal = null, ?VAlign $vertical = null): self
    {
        return $this->with(
            horizontal: $horizontal ?? $this->horizontal,
            vertical: $vertical ?? $this->vertical,
        );
    }

    public function wrap(bool $on = true): self
    {
        return $this->with(wrap: $on);
    }

    public function indent(int $levels): self
    {
        return $this->with(indent: $levels);
    }

    public function rotate(?int $degrees): self
    {
        return $this->with(rotation: $degrees);
    }

    public function shrinkToFit(bool $on = true): self
    {
        return $this->with(shrink: $on);
    }

    /** A number format code, or one of the {@see NumberFormat} constants. */
    public function format(?string $code): self
    {
        return $this->with(numberFormat: $code);
    }

    /** Takes effect only when the sheet is protected. */
    public function locked(bool $on = true): self
    {
        return $this->with(locked: $on);
    }

    public function hideFormula(bool $on = true): self
    {
        return $this->with(hiddenFormula: $on);
    }

    private function with(mixed ...$changes): self
    {
        return new self(...[...get_object_vars($this), ...$changes]);
    }
}
