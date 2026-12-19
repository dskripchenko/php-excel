<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Support;

final class Xml
{
    /** Escapes element text. Characters XML cannot carry are dropped; CR is kept as the escape Excel reads back. */
    public static function text(string $s): string
    {
        if ($s === '' || preg_match('/^[\x20-\x7E]*$/', $s) === 1 && strpbrk($s, '&<>_') === false) {
            return $s;
        }
        $s = self::clean($s);
        $s = str_replace(['&', '<', '>'], ['&amp;', '&lt;', '&gt;'], $s);
        // Excel reads "_x0041_" as an escape, so a literal one has to be escaped itself.
        $s = preg_replace('/_x(?=[0-9A-Fa-f]{4}_)/', '_x005F_x', $s) ?? $s;

        return str_replace("\r", '_x000D_', $s);
    }

    public static function attr(string $s): string
    {
        $s = self::clean($s);

        return str_replace(
            ['&', '<', '>', '"', "\n", "\r", "\t"],
            ['&amp;', '&lt;', '&gt;', '&quot;', '&#10;', '&#13;', '&#9;'],
            $s,
        );
    }

    private static function clean(string $s): string
    {
        if (!mb_check_encoding($s, 'UTF-8')) {
            $s = mb_scrub($s);
        }

        return preg_replace('/[^\x{9}\x{A}\x{D}\x{20}-\x{D7FF}\x{E000}-\x{FFFD}\x{10000}-\x{10FFFF}]/u', '', $s) ?? '';
    }
}
