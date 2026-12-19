<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Style;

enum Underline: string
{
    case Single = 'single';
    case Double = 'double';
    case SingleAccounting = 'singleAccounting';
    case DoubleAccounting = 'doubleAccounting';
}
