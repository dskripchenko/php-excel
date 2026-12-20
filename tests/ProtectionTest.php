<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Tests;

use Dskripchenko\PhpExcel\Style\Style;
use Dskripchenko\PhpExcel\Xlsx\SheetOptions;
use Dskripchenko\PhpExcel\Xlsx\SheetProtection;
use Dskripchenko\PhpExcel\Xlsx\Writer;
use PHPUnit\Framework\TestCase;

final class ProtectionTest extends TestCase
{
    private function sheetXml(SheetProtection $p): string
    {
        $path = tempnam(sys_get_temp_dir(), 'pxp') ?: '';
        $book = Writer::toFile($path);
        $book->addSheet('S', SheetOptions::new()->protect($p))->addRow(['locked', new \Dskripchenko\PhpExcel\Value\Cell('open', Style::new()->locked(false))]);
        $book->close();
        $zip = new \ZipArchive();
        $zip->open($path);
        $xml = (string) $zip->getFromName('xl/worksheets/sheet1.xml');
        $styles = (string) $zip->getFromName('xl/styles.xml');
        $zip->close();
        unlink($path);

        return $xml . $styles;
    }

    public function testLocksTheSheetAndItsObjects(): void
    {
        $xml = $this->sheetXml(SheetProtection::new());

        self::assertStringContainsString('<sheetProtection sheet="1" objects="1" scenarios="1"/>', $xml);
    }

    public function testAllowedActionsAreWrittenAsZero(): void
    {
        $xml = $this->sheetXml(SheetProtection::new()->allow('sort', 'autoFilter', 'objects')->deny('selectLockedCells'));

        self::assertStringContainsString('autoFilter="0"', $xml);
        self::assertStringContainsString('sort="0"', $xml);
        self::assertStringContainsString('selectLockedCells="1"', $xml);
        self::assertStringContainsString('objects="0"', $xml);
        self::assertStringNotContainsString('formatCells', $xml);
    }

    public function testPasswordIsStoredAsASaltedHash(): void
    {
        $salt = str_repeat("\x01", 16);
        $xml = $this->sheetXml(SheetProtection::new()->password('secret', $salt));

        self::assertStringContainsString('algorithmName="SHA-512"', $xml);
        self::assertStringContainsString('saltValue="' . base64_encode($salt) . '"', $xml);
        self::assertStringContainsString('spinCount="100000"', $xml);
        self::assertStringNotContainsString('secret', $xml);
        self::assertSame($xml, $this->sheetXml(SheetProtection::new()->password('secret', $salt)));
    }

    public function testUnlockedCellsKeepTheirOwnStyle(): void
    {
        self::assertStringContainsString('<protection locked="0"', $this->sheetXml(SheetProtection::new()));
    }

    public function testUnknownActionIsRejected(): void
    {
        $this->expectException(\InvalidArgumentException::class);
        SheetProtection::new()->allow('fly');
    }

    public function testPasswordLimits(): void
    {
        $this->expectException(\InvalidArgumentException::class);
        SheetProtection::new()->password('');
    }
}
