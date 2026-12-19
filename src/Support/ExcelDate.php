<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Support;

use DateTimeInterface;
use InvalidArgumentException;

/** Conversion between dates and Excel serial numbers (the 1900 system, with Excel's leap-year quirk). */
final class ExcelDate
{
    /** Wall-clock time of the value is kept: a sheet has no time zone. */
    public static function toSerial(DateTimeInterface $date): int|float
    {
        $y = (int) $date->format('Y');
        $days = self::daysFromCivil($y, (int) $date->format('n'), (int) $date->format('j')) - self::daysFromCivil(1899, 12, 30);
        if ($days < 2) {
            throw new InvalidArgumentException('Dates before 1900-01-01 cannot be stored in a sheet.');
        }
        if ($days < 61) {
            // Excel counts a 1900-02-29 that never existed, so the days before March shift down.
            $days--;
        }
        $seconds = (int) $date->format('G') * 3600 + (int) $date->format('i') * 60 + (int) $date->format('s');
        $micro = (int) $date->format('u');
        if ($seconds === 0 && $micro === 0) {
            return $days;
        }

        return $days + ($seconds + $micro / 1_000_000) / 86400;
    }

    public static function hasTime(DateTimeInterface $date): bool
    {
        return $date->format('H:i:s.u') !== '00:00:00.000000';
    }

    /** Days since 1970-01-01 of a proleptic Gregorian date. */
    private static function daysFromCivil(int $y, int $m, int $d): int
    {
        $y -= $m <= 2 ? 1 : 0;
        $era = intdiv($y >= 0 ? $y : $y - 399, 400);
        $yoe = $y - $era * 400;
        $doy = intdiv(153 * ($m + ($m > 2 ? -3 : 9)) + 2, 5) + $d - 1;
        $doe = $yoe * 365 + intdiv($yoe, 4) - intdiv($yoe, 100) + $doy;

        return $era * 146097 + $doe - 719468;
    }
}
