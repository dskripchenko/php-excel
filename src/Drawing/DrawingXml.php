<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Drawing;

use Dskripchenko\PhpExcel\Support\Xml;

/**
 * The drawing part of a sheet: where each picture and chart sits.
 *
 * @internal
 */
final class DrawingXml
{
    public const NS_XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
    private const EMU = 9525;

    /**
     * @param list<array{kind: string, rid: string, row: int, col: int, dx: int, dy: int, w: int, h: int, name: string, descr: ?string}> $items
     */
    public static function render(array $items): string
    {
        $x = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' . "\n"
            . '<xdr:wsDr xmlns:xdr="' . self::NS_XDR . '" xmlns:a="' . ChartXml::NS_A . '">';
        foreach ($items as $i => $it) {
            $cx = $it['w'] * self::EMU;
            $cy = $it['h'] * self::EMU;
            $id = $i + 2;
            $x .= '<xdr:oneCellAnchor><xdr:from><xdr:col>' . $it['col'] . '</xdr:col><xdr:colOff>' . $it['dx'] * self::EMU
                . '</xdr:colOff><xdr:row>' . $it['row'] . '</xdr:row><xdr:rowOff>' . $it['dy'] * self::EMU . '</xdr:rowOff></xdr:from>'
                . '<xdr:ext cx="' . $cx . '" cy="' . $cy . '"/>';
            if ($it['kind'] === 'image') {
                $x .= '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="' . $id . '" name="' . Xml::attr($it['name']) . '"'
                    . ($it['descr'] !== null ? ' descr="' . Xml::attr($it['descr']) . '"' : '') . '/>'
                    . '<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>'
                    . '<xdr:blipFill><a:blip xmlns:r="' . ChartXml::NS_R . '" r:embed="' . $it['rid'] . '"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>'
                    . '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' . $cx . '" cy="' . $cy . '"/></a:xfrm>'
                    . '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>';
            } else {
                $x .= '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="' . $id . '" name="' . Xml::attr($it['name']) . '"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>'
                    . '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="' . $cx . '" cy="' . $cy . '"/></xdr:xfrm>'
                    . '<a:graphic><a:graphicData uri="' . ChartXml::NS_C . '"><c:chart xmlns:c="' . ChartXml::NS_C . '" xmlns:r="' . ChartXml::NS_R . '" r:id="' . $it['rid'] . '"/></a:graphicData></a:graphic></xdr:graphicFrame>';
            }
            $x .= '<xdr:clientData/></xdr:oneCellAnchor>';
        }

        return $x . '</xdr:wsDr>';
    }
}
