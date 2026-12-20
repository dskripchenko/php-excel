<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Tests\Pdf;

use Dskripchenko\PhpExcel\Pdf\Book;
use Dskripchenko\PhpExcel\Pdf\ConditionalFormats;
use Dskripchenko\PhpExcel\Rule\Conditional;
use Dskripchenko\PhpExcel\Rule\Operator;
use Dskripchenko\PhpExcel\Style\Style;
use Dskripchenko\PhpExcel\Value\CellError;
use Dskripchenko\PhpExcel\Xlsx\Writer;
use PHPUnit\Framework\TestCase;

final class ConditionalFormatsTest extends TestCase
{
    use MakesWorkbooks;

    /**
     * @param list<list<mixed>> $rows
     * @return array<int, array<int, array<string, mixed>>>
     */
    private function changes(array $rows, string $range, Conditional ...$rules): array
    {
        $path = $this->workbook(function (Writer $book) use ($rows, $range, $rules): void {
            $sheet = $book->addSheet('S');
            foreach ($rows as $row) {
                $sheet->addRow($row);
            }
            foreach ($rules as $rule) {
                $sheet->conditionalFormat($range, $rule);
            }
        });
        $book = Book::open($path);

        return ConditionalFormats::overrides($book->sheets()[0], $book->styles());
    }

    private static function red(): Style
    {
        return Style::new()->background('FF0000')->color('FFFFFF')->bold();
    }

    public function testCellRuleMarksTheMatchingCells(): void
    {
        $c = $this->changes([[1], [5], [10]], 'A1:A3', Conditional::cell(Operator::GreaterThan, 4, null, self::red()));

        self::assertArrayNotHasKey(1, $c);
        self::assertSame('FF0000', $c[2][1]['fill']);
        self::assertSame('FFFFFF', $c[3][1]['color']);
        self::assertTrue($c[3][1]['bold']);
    }

    public function testBetweenIsInclusive(): void
    {
        $c = $this->changes([[1], [5], [10], [11]], 'A1:A4', Conditional::cell(Operator::Between, 5, 10, self::red()));

        self::assertSame([2, 3], array_keys($c));
    }

    public function testTextEqualityIgnoresCase(): void
    {
        $c = $this->changes([['Done'], ['open']], 'A1:A2', Conditional::cell(Operator::Equal, 'done', null, self::red()));

        self::assertSame([1], array_keys($c));
    }

    public function testTopAndBottom(): void
    {
        $rows = [[3], [9], [1], [7], [5]];

        self::assertSame([2, 4], array_keys($this->changes($rows, 'A1:A5', Conditional::top(2, self::red()))));
        self::assertSame([1, 3], array_keys($this->changes($rows, 'A1:A5', Conditional::bottom(2, self::red()))));
    }

    public function testAboveAndBelowAverage(): void
    {
        $rows = [[1], [2], [9]];

        self::assertSame([3], array_keys($this->changes($rows, 'A1:A3', Conditional::aboveAverage(self::red()))));
        self::assertSame([1, 2], array_keys($this->changes($rows, 'A1:A3', Conditional::aboveAverage(self::red(), true))));
    }

    public function testDuplicatesAndUniques(): void
    {
        $rows = [['a'], ['A'], ['b'], [2], [2]];

        self::assertSame([1, 2, 4, 5], array_keys($this->changes($rows, 'A1:A5', Conditional::duplicates(self::red()))));
        self::assertSame([3], array_keys($this->changes($rows, 'A1:A5', Conditional::unique(self::red()))));
    }

    public function testContainsTextIgnoresCase(): void
    {
        $c = $this->changes([['Late payment'], ['on time'], [12]], 'A1:A3', Conditional::containsText('LATE', self::red()));

        self::assertSame([1], array_keys($c));
    }

    public function testBlanksIncludeCellsTheFileDoesNotStore(): void
    {
        $c = $this->changes([['x', null, 'y']], 'A1:C1', Conditional::blanks(self::red()));

        self::assertSame([2], array_keys($c[1]));
    }

    public function testErrors(): void
    {
        $c = $this->changes([[new CellError('#N/A'), 1]], 'A1:B1', Conditional::errors(self::red()));

        self::assertSame([1], array_keys($c[1]));
    }

    public function testColorScaleBlendsBetweenTheEnds(): void
    {
        $c = $this->changes([[0], [50], [100]], 'A1:A3', Conditional::colorScale('000000', 'FFFFFF'));

        self::assertSame('000000', $c[1][1]['fill']);
        self::assertSame('808080', $c[2][1]['fill']);
        self::assertSame('FFFFFF', $c[3][1]['fill']);
    }

    public function testThreeColourScaleHasAMiddle(): void
    {
        $c = $this->changes([[0], [5], [10]], 'A1:A3', Conditional::colorScale('FF0000', '00FF00', '0000FF'));

        self::assertSame('00FF00', $c[2][1]['fill']);
    }

    public function testHigherPriorityRuleWinsAProperty(): void
    {
        $c = $this->changes(
            [[10]],
            'A1',
            Conditional::cell(Operator::GreaterThan, 1, null, Style::new()->background('00FF00')),
            Conditional::cell(Operator::GreaterThan, 1, null, Style::new()->background('FF0000')->bold()),
        );

        self::assertSame('00FF00', $c[1][1]['fill']);
        self::assertTrue($c[1][1]['bold']);
    }

    public function testExpressionsAreNotEvaluated(): void
    {
        self::assertSame([], $this->changes([[1]], 'A1', Conditional::formula('A1>0', self::red())));
    }
}
