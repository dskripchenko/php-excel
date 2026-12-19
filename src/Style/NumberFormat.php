<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Style;

/** Common number formats. Any other format code can be passed as a string. */
final class NumberFormat
{
    public const GENERAL = 'General';
    public const TEXT = '@';
    public const INTEGER = '0';
    public const DECIMAL = '0.00';
    public const THOUSANDS = '#,##0';
    public const THOUSANDS_DECIMAL = '#,##0.00';
    public const PERCENT = '0%';
    public const PERCENT_DECIMAL = '0.00%';
    public const DATE = 'yyyy-mm-dd';
    public const DATE_TIME = 'yyyy-mm-dd hh:mm:ss';
    public const TIME = 'hh:mm:ss';
    public const DURATION = '[h]:mm:ss';
    public const SCIENTIFIC = '0.00E+00';
}
