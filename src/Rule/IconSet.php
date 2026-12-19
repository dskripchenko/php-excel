<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Rule;

enum IconSet: string
{
    case Arrows3 = '3Arrows';
    case ArrowsGray3 = '3ArrowsGray';
    case Flags3 = '3Flags';
    case TrafficLights3 = '3TrafficLights1';
    case Signs3 = '3Signs';
    case Symbols3 = '3Symbols';
    case Arrows4 = '4Arrows';
    case Rating4 = '4Rating';
    case Arrows5 = '5Arrows';
    case Rating5 = '5Rating';
    case Quarters5 = '5Quarters';

    public function count(): int
    {
        return (int) $this->value[0];
    }
}
