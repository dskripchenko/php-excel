<?php

declare(strict_types=1);

namespace DskripchenkoPhpExcel\Tests\Pdf;

use Dskripchenko\PhpExcel\Pdf\Format;
use PHPUnit\Framework\Attributes\DataProvider;
use PHPUnit\Framework\TestCase;

final class FormatTest extends TestCase
{
    /** @return iterable<string, array{int|float|string, string, string}> */
    public static function cases(): iterable
    {
        yield 'general int' => [42, 'General', '42'];
        yield 'general decimal' => [0.1 + 0.2, 'General', '0.3'];
        yield 'general negative' => [-3.5, 'General', '-3.5'];
        yield 'general large' => [1.234567e15, 'General', '1.23457E+15'];
        yield 'integer' => [1234.5, '0', '1235'];
        yield 'two decimals' => [3.14159, '0.00', '3.14'];
        yield 'thousands' => [1234567.891, '#,##0.00', '1,234,567.89'];
        yield 'thousands zero' => [0, '#,##0', '0'];
        yield 'thousands negative' => [-1234.5, '#,##0.0', '-1,234.5'];
        yield 'hash drops zero' => [0.5, '#.##', '.5'];
        yield 'hash trailing' => [5, '#.##', '5.'];
        yield 'padded zeros' => [7, '000', '007'];
        yield 'phone' => [5551234, '000-0000', '555-1234'];
        yield 'percent' => [0.256, '0%', '26%'];
        yield 'percent decimals' => [0.2567, '0.00%', '25.67%'];
        yield 'scientific' => [12345.678, '0.00E+00', '1.23E+04'];
        yield 'scientific small' => [0.00012, '0.0E+00', '1.2E-04'];
        yield 'scaled by commas' => [1234567, '0.0,,"M"', '1.2M'];
        yield 'currency literal' => [1234.5, '"$"#,##0.00', '$1,234.50'];
        yield 'locale currency' => [1234.5, '[$€-407] #,##0.00', '€ 1,234.50'];
        yield 'two sections' => [-5, '0.0;(0.0)', '(5.0)'];
        yield 'three sections zero' => [0, '0.0;-0.0;"zero"', 'zero'];
        yield 'accounting' => [-1234.5, '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)', ' (1,234.50)'];
        yield 'condition' => [150, '[>100]"big";"small"', 'big'];
        yield 'condition else' => [50, '[>100]"big";"small"', 'small'];
        yield 'negative zero' => [-0.001, '0.0', '0.0'];
        yield 'text format' => ['abc', '@', 'abc'];
        yield 'text section' => ['abc', '0;0;0;"[" @ "]"', '[ abc ]'];
        yield 'fraction' => [1.5, '# ?/?', '1 1/2'];
        yield 'fraction proper' => [0.25, '?/?', '1/4'];
        yield 'fraction whole' => [2, '# ?/?', '2'];
        yield 'fraction fixed' => [0.5, '?/8', '4/8'];
        yield 'date iso' => [45292, 'yyyy-mm-dd', '2024-01-01'];
        yield 'date long' => [45292, 'dddd, mmmm d, yyyy', 'Monday, January 1, 2024'];
        yield 'date short' => [45292, 'd-mmm-yy', '1-Jan-24'];
        yield 'date time' => [45292.5625, 'yyyy-mm-dd hh:mm:ss', '2024-01-01 13:30:00'];
        yield 'time 12h' => [0.5625, 'h:mm AM/PM', '1:30 PM'];
        yield 'minutes after hours' => [0.0625, 'h:mm', '1:30'];
        yield 'minutes before seconds' => [0.0006944444, 'mm:ss', '01:00'];
        yield 'elapsed hours' => [1.5, '[h]:mm', '36:00'];
        yield 'sub-seconds' => [0.000011574, 'ss.00', '01.00'];
        yield 'leap bug' => [60, 'yyyy-mm-dd', '1900-02-29'];
        yield 'before leap bug' => [59, 'yyyy-mm-dd', '1900-02-28'];
        yield 'after leap bug' => [61, 'yyyy-mm-dd', '1900-03-01'];
        yield 'month letter' => [45292, 'mmmmm', 'J'];
        yield 'quoted letters are text' => [5, '0" days"', '5 days'];
    }

    #[DataProvider('cases')]
    public function testRenders(int|float|string $value, string $code, string $expected): void
    {
        self::assertSame($expected, Format::render($value, $code)[0]);
    }

    public function testColour(): void
    {
        self::assertSame(['5', 'FF0000'], Format::render(5, '[Red]0'));
        self::assertSame(['5', null], Format::render(5, '0'));
    }

    public function test1904System(): void
    {
        self::assertSame('1904-01-01', Format::render(0, 'yyyy-mm-dd', true)[0]);
        self::assertSame('2024-01-01', Format::render(43830, 'yyyy-mm-dd', true)[0]);
    }
}
