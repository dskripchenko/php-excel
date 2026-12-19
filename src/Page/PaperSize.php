<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Page;

/** Paper sizes by the number the file format gives them. */
enum PaperSize: int
{
    case Letter = 1;
    case Legal = 5;
    case A3 = 8;
    case A4 = 9;
    case A5 = 11;
    case B4 = 12;
    case B5 = 13;
    case Executive = 7;
    case Tabloid = 3;
}
