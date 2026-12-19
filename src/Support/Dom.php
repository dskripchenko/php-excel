<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Support;

use DOMNode;
use DOMXPath;

final class Dom
{
    /** The first node an XPath query finds, or null. */
    public static function first(DOMXPath $x, string $query): ?DOMNode
    {
        $found = $x->query($query);
        if ($found === false) {
            return null;
        }
        $node = $found->item(0);

        return $node instanceof DOMNode ? $node : null;
    }
}
