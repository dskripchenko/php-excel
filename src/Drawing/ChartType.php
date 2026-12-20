<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Drawing;

enum ChartType: string
{
    case Column = 'column';
    case Bar = 'bar';
    case Line = 'line';
    case Area = 'area';
    case Pie = 'pie';
    case Doughnut = 'doughnut';
    case Scatter = 'scatter';
}
