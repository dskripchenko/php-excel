<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Drawing;

use Dskripchenko\PhpExcel\Support\Xml;

/**
 * The DrawingML of a chart (ECMA-376 part 1, chapter 21).
 *
 * @internal
 */
final class ChartXml
{
    public const NS_C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
    public const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
    public const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

    private const PALETTE = ['4E79A7', 'F28E2B', 'E15759', '76B7B2', '59A14F', 'EDC948', 'B07AA1', 'FF9DA7', '9C755F', 'BAB0AC'];
    private const AX_CAT = 111111111;
    private const AX_VAL = 222222222;

    /**
     * @param list<array{values: string, name: ?string, nameRef: ?string, categories: ?string, color: ?string, cache: ?list<float|int|null>, categoryCache: ?list<string>}> $series
     */
    public static function render(
        ChartType $type,
        ?string $title,
        bool $stacked,
        bool $smooth,
        string $legend,
        ?string $xTitle,
        ?string $yTitle,
        array $series,
        string $sheet,
    ): string {
        $sers = '';
        foreach ($series as $i => $s) {
            $sers .= self::series($type, $s, $i, $smooth, $sheet);
        }
        $ax = '<c:axId val="' . self::AX_CAT . '"/><c:axId val="' . self::AX_VAL . '"/>';
        $axes = '';
        $grouping = $stacked ? 'stacked' : 'clustered';

        switch ($type) {
            case ChartType::Column:
            case ChartType::Bar:
                $horizontal = $type === ChartType::Bar;
                $plot = '<c:barChart><c:barDir val="' . ($horizontal ? 'bar' : 'col') . '"/><c:grouping val="' . $grouping . '"/><c:varyColors val="0"/>'
                    . $sers . '<c:gapWidth val="60"/>' . ($stacked ? '<c:overlap val="100"/>' : '') . $ax . '</c:barChart>';
                $axes = self::axis('cat', self::AX_CAT, self::AX_VAL, $horizontal ? 'l' : 'b', $horizontal ? $yTitle : $xTitle, false)
                    . self::axis('val', self::AX_VAL, self::AX_CAT, $horizontal ? 'b' : 'l', $horizontal ? $xTitle : $yTitle, true);
                break;
            case ChartType::Line:
                $plot = '<c:lineChart><c:grouping val="' . ($stacked ? 'stacked' : 'standard') . '"/><c:varyColors val="0"/>' . $sers . '<c:marker val="1"/>' . $ax . '</c:lineChart>';
                $axes = self::axis('cat', self::AX_CAT, self::AX_VAL, 'b', $xTitle, false) . self::axis('val', self::AX_VAL, self::AX_CAT, 'l', $yTitle, true);
                break;
            case ChartType::Area:
                $plot = '<c:areaChart><c:grouping val="' . ($stacked ? 'stacked' : 'standard') . '"/><c:varyColors val="0"/>' . $sers . $ax . '</c:areaChart>';
                $axes = self::axis('cat', self::AX_CAT, self::AX_VAL, 'b', $xTitle, false) . self::axis('val', self::AX_VAL, self::AX_CAT, 'l', $yTitle, true);
                break;
            case ChartType::Pie:
                $plot = '<c:pieChart><c:varyColors val="1"/>' . $sers . '<c:firstSliceAng val="0"/></c:pieChart>';
                break;
            case ChartType::Doughnut:
                $plot = '<c:doughnutChart><c:varyColors val="1"/>' . $sers . '<c:firstSliceAng val="0"/><c:holeSize val="55"/></c:doughnutChart>';
                break;
            case ChartType::Scatter:
                $plot = '<c:scatterChart><c:scatterStyle val="' . ($smooth ? 'smoothMarker' : 'lineMarker') . '"/><c:varyColors val="0"/>' . $sers . $ax . '</c:scatterChart>';
                $axes = self::axis('val', self::AX_CAT, self::AX_VAL, 'b', $xTitle, true) . self::axis('val', self::AX_VAL, self::AX_CAT, 'l', $yTitle, true);
                break;
        }

        $pos = ['right' => 'r', 'bottom' => 'b', 'top' => 't', 'none' => 'r'][$legend];

        return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' . "\n"
            . '<c:chartSpace xmlns:c="' . self::NS_C . '" xmlns:a="' . self::NS_A . '" xmlns:r="' . self::NS_R . '"><c:roundedCorners val="0"/><c:chart>'
            . ($title !== null && $title !== '' ? self::title($title, 1400, true) . '<c:autoTitleDeleted val="0"/>' : '<c:autoTitleDeleted val="1"/>')
            . '<c:plotArea><c:layout/>' . $plot . $axes . '</c:plotArea>'
            . ($legend === 'none' ? '' : '<c:legend><c:legendPos val="' . $pos . '"/><c:overlay val="0"/></c:legend>')
            . '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>';
    }

    /**
     * @param array{values: string, name: ?string, nameRef: ?string, categories: ?string, color: ?string, cache: ?list<float|int|null>, categoryCache: ?list<string>} $s
     */
    private static function series(ChartType $type, array $s, int $i, bool $smooth, string $sheet): string
    {
        $color = $s['color'] ?? self::PALETTE[$i % count(self::PALETTE)];
        $p = '<c:idx val="' . $i . '"/><c:order val="' . $i . '"/>';
        if ($s['nameRef'] !== null) {
            $p .= '<c:tx><c:strRef><c:f>' . Xml::text(self::absolute($s['nameRef'], $sheet)) . '</c:f>'
                . ($s['name'] !== null ? self::strCache([$s['name']]) : '') . '</c:strRef></c:tx>';
        } elseif ($s['name'] !== null) {
            $p .= '<c:tx><c:v>' . Xml::text($s['name']) . '</c:v></c:tx>';
        }

        $line = $type === ChartType::Line || $type === ChartType::Scatter;
        $pie = $type === ChartType::Pie || $type === ChartType::Doughnut;
        if ($line) {
            $p .= '<c:spPr><a:ln w="28575" cap="rnd">' . self::fill($color) . '<a:round/></a:ln></c:spPr>';
        } elseif (!$pie) {
            $p .= '<c:spPr>' . self::fill($color) . '</c:spPr>';
        }
        if ($type === ChartType::Column || $type === ChartType::Bar) {
            $p .= '<c:invertIfNegative val="0"/>';
        }
        if ($line) {
            $p .= '<c:marker><c:symbol val="circle"/><c:size val="' . ($type === ChartType::Line ? 5 : 6) . '"/><c:spPr>' . self::fill($color) . '</c:spPr></c:marker>';
        }
        if ($pie) {
            $slices = max(count($s['cache'] ?? []), count($s['categoryCache'] ?? []));
            for ($k = 0; $k < $slices; $k++) {
                $p .= '<c:dPt><c:idx val="' . $k . '"/><c:bubble3D val="0"/><c:spPr>' . self::fill(self::PALETTE[$k % count(self::PALETTE)]) . '</c:spPr></c:dPt>';
            }
        }

        $values = '<c:f>' . Xml::text(self::absolute($s['values'], $sheet)) . '</c:f>' . ($s['cache'] !== null ? self::numCache($s['cache']) : '');
        $cats = $s['categories'] === null ? null : '<c:f>' . Xml::text(self::absolute($s['categories'], $sheet)) . '</c:f>';
        if ($type === ChartType::Scatter) {
            if ($cats !== null) {
                $p .= '<c:xVal><c:numRef>' . $cats . '</c:numRef></c:xVal>';
            }
            $p .= '<c:yVal><c:numRef>' . $values . '</c:numRef></c:yVal><c:smooth val="' . ($smooth ? 1 : 0) . '"/>';
        } else {
            if ($cats !== null) {
                $p .= '<c:cat><c:strRef>' . $cats . ($s['categoryCache'] !== null ? self::strCache($s['categoryCache']) : '') . '</c:strRef></c:cat>';
            }
            $p .= '<c:val><c:numRef>' . $values . '</c:numRef></c:val>';
            if ($type === ChartType::Line) {
                $p .= '<c:smooth val="' . ($smooth ? 1 : 0) . '"/>';
            }
        }

        return '<c:ser>' . $p . '</c:ser>';
    }

    private static function axis(string $kind, int $id, int $cross, string $pos, ?string $title, bool $grid): string
    {
        $tail = $kind === 'cat'
            ? '<c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/>'
            : '<c:crosses val="autoZero"/><c:crossBetween val="' . ($pos === 'b' ? 'midCat' : 'between') . '"/>';

        return '<c:' . $kind . 'Ax><c:axId val="' . $id . '"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="' . $pos . '"/>'
            . ($grid ? '<c:majorGridlines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>' : '')
            . ($title !== null && $title !== '' ? self::title($title, 1000, false) : '')
            . '<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>'
            . '<c:crossAx val="' . $cross . '"/>' . $tail . '</c:' . $kind . 'Ax>';
    }

    private static function title(string $text, int $size, bool $bold): string
    {
        $b = $bold ? 1 : 0;

        return '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="' . $size . '" b="' . $b . '"/></a:pPr>'
            . '<a:r><a:rPr lang="en-US" sz="' . $size . '" b="' . $b . '"/><a:t>' . Xml::text($text) . '</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>';
    }

    private static function fill(string $hex): string
    {
        return '<a:solidFill><a:srgbClr val="' . $hex . '"/></a:solidFill>';
    }

    /** @param list<float|int|null> $values */
    private static function numCache(array $values): string
    {
        $pts = '';
        foreach ($values as $i => $v) {
            if ($v !== null && is_finite((float) $v)) {
                $pts .= '<c:pt idx="' . $i . '"><c:v>' . $v . '</c:v></c:pt>';
            }
        }

        return '<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="' . count($values) . '"/>' . $pts . '</c:numCache>';
    }

    /** @param list<string> $values */
    private static function strCache(array $values): string
    {
        $pts = '';
        foreach ($values as $i => $v) {
            $pts .= '<c:pt idx="' . $i . '"><c:v>' . Xml::text((string) $v) . '</c:v></c:pt>';
        }

        return '<c:strCache><c:ptCount val="' . count($values) . '"/>' . $pts . '</c:strCache>';
    }

    /** "B2:B5" on $sheet becomes 'Sheet'!$B$2:$B$5. */
    private static function absolute(string $ref, string $sheet): string
    {
        $name = $sheet;
        if (($bang = strrpos($ref, '!')) !== false) {
            $name = substr($ref, 0, $bang);
            $name = str_starts_with($name, "'") ? str_replace("''", "'", substr($name, 1, -1)) : $name;
            $ref = substr($ref, $bang + 1);
        }
        $cells = array_map(
            static fn (string $c): string => (string) preg_replace('/^\$?([A-Za-z]{1,3})\$?([0-9]+)$/', '\$$1\$$2', strtoupper($c)),
            explode(':', $ref),
        );

        return "'" . str_replace("'", "''", $name) . "'!" . implode(':', $cells);
    }
}
