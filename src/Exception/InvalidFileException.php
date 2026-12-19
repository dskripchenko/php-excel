<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Exception;

use RuntimeException;

/** The file is not a workbook this library can read. */
final class InvalidFileException extends RuntimeException
{
}
