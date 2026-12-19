<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Style;

enum VAlign: string
{
    case Top = 'top';
    case Center = 'center';
    case Bottom = 'bottom';
    case Justify = 'justify';
    case Distributed = 'distributed';
}
