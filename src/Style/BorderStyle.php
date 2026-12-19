<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Style;

enum BorderStyle: string
{
    case Thin = 'thin';
    case Medium = 'medium';
    case Thick = 'thick';
    case Dashed = 'dashed';
    case Dotted = 'dotted';
    case Double = 'double';
    case Hair = 'hair';
    case MediumDashed = 'mediumDashed';
    case DashDot = 'dashDot';
    case MediumDashDot = 'mediumDashDot';
    case DashDotDot = 'dashDotDot';
    case MediumDashDotDot = 'mediumDashDotDot';
    case SlantDashDot = 'slantDashDot';
}
