<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Tests;

use Dskripchenko\PhpExcel\Zip\ZipStream;
use PHPUnit\Framework\TestCase;
use ZipArchive;

final class ZipStreamTest extends TestCase
{
    private string $path;

    protected function setUp(): void
    {
        $this->path = tempnam(sys_get_temp_dir(), 'zs') ?: throw new \RuntimeException('tempnam');
    }

    protected function tearDown(): void
    {
        @unlink($this->path);
    }

    public function testEntriesRoundTripThroughZipArchive(): void
    {
        $out = fopen($this->path, 'wb');
        $zip = new ZipStream($out);
        $zip->addString('a.txt', 'hello');
        $zip->beginEntry('dir/b.bin');
        $big = random_bytes(1000) . str_repeat('x', 200000);
        $zip->write(substr($big, 0, 70000));
        $zip->write(substr($big, 70000));
        $zip->endEntry();
        $zip->addString('empty.txt', '');
        $zip->addString('имя.txt', 'юникод');
        $zip->finish();
        fclose($out);

        $a = new ZipArchive();
        $this->assertTrue($a->open($this->path, ZipArchive::CHECKCONS));
        $this->assertSame(4, $a->numFiles);
        $this->assertSame('hello', $a->getFromName('a.txt'));
        $this->assertSame($big, $a->getFromName('dir/b.bin'));
        $this->assertSame('', $a->getFromName('empty.txt'));
        $this->assertSame('юникод', $a->getFromName('имя.txt'));
    }

    public function testStoredMode(): void
    {
        $out = fopen($this->path, 'wb');
        $zip = new ZipStream($out, 0);
        $zip->addString('a.txt', str_repeat('abc', 1000));
        $zip->finish();
        fclose($out);

        $a = new ZipArchive();
        $this->assertTrue($a->open($this->path, ZipArchive::CHECKCONS));
        $this->assertSame(str_repeat('abc', 1000), $a->getFromName('a.txt'));
        $this->assertSame(ZipArchive::CM_STORE, $a->statName('a.txt')['comp_method']);
    }

    public function testZip64Entry(): void
    {
        $out = fopen($this->path, 'wb');
        $zip = new ZipStream($out);
        $zip->beginEntry('big.xml', true);
        $zip->write(str_repeat('<a/>', 5000));
        $zip->endEntry();
        $zip->addString('small.txt', 'x');
        $zip->finish();
        fclose($out);

        $a = new ZipArchive();
        $this->assertTrue($a->open($this->path, ZipArchive::CHECKCONS));
        $this->assertSame(str_repeat('<a/>', 5000), $a->getFromName('big.xml'));
        $this->assertSame('x', $a->getFromName('small.txt'));
    }

    public function testMoreThan65535Entries(): void
    {
        $out = fopen($this->path, 'wb');
        $zip = new ZipStream($out, 0);
        for ($i = 0; $i < 66000; $i++) {
            $zip->addString("f{$i}", '');
        }
        $zip->finish();
        fclose($out);

        $a = new ZipArchive();
        $this->assertTrue($a->open($this->path, ZipArchive::CHECKCONS));
        $this->assertSame(66000, $a->numFiles);
    }

    public function testFixedTimestampIsReproducible(): void
    {
        $make = function (): string {
            $out = fopen('php://memory', 'w+b');
            $zip = new ZipStream($out, 6, 1_700_000_000);
            $zip->addString('a', 'data');
            $zip->finish();
            rewind($out);

            return (string) stream_get_contents($out);
        };
        $this->assertSame($make(), $make());
    }

    public function testMisuseIsRejected(): void
    {
        $zip = new ZipStream(fopen('php://memory', 'w+b'));
        $this->expectException(\LogicException::class);
        $zip->write('x');
    }
}
