<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Rule;

enum Operator: string
{
    case Between = 'between';
    case NotBetween = 'notBetween';
    case Equal = 'equal';
    case NotEqual = 'notEqual';
    case LessThan = 'lessThan';
    case LessThanOrEqual = 'lessThanOrEqual';
    case GreaterThan = 'greaterThan';
    case GreaterThanOrEqual = 'greaterThanOrEqual';

    public function needsTwo(): bool
    {
        return $this === self::Between || $this === self::NotBetween;
    }
}
