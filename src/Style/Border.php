<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Style;

final readonly class Border
{
    public string $color;

    public function __construct(public BorderStyle $style = BorderStyle::Thin, string $color = '000000')
    {
        $this->color = Color::normalize($color);
    }
}
