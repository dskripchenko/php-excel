<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Xlsx;

use InvalidArgumentException;

/**
 * Locks a sheet: cells whose style says "locked" (the default) cannot be
 * edited, and what a user may still do is listed with {@see allow()}. A
 * password is optional. This is a guard against accidents, not against people:
 * the file can be edited without Excel and the lock removed.
 *
 *     SheetOptions::new()->protect(SheetProtection::new()->password('s3cret')->allow('sort', 'autoFilter'));
 *
 * Unlock the cells people may fill in with Style::new()->locked(false).
 */
final class SheetProtection
{
    /** What can be allowed on a locked sheet. */
    public const ACTIONS = [
        'formatCells', 'formatColumns', 'formatRows', 'insertColumns', 'insertRows', 'insertHyperlinks',
        'deleteColumns', 'deleteRows', 'sort', 'autoFilter', 'pivotTables',
        'selectLockedCells', 'selectUnlockedCells', 'objects', 'scenarios',
    ];

    /** Allowed on every locked sheet unless forbidden with deny(). */
    private const DEFAULT_ALLOWED = ['selectLockedCells', 'selectUnlockedCells'];

    private const SPIN_COUNT = 100_000;

    /** @var array<string, bool> */
    private array $allowed;
    private ?string $password = null;
    private ?string $salt = null;

    public function __construct()
    {
        $this->allowed = array_fill_keys(self::DEFAULT_ALLOWED, true);
    }

    public static function new(): self
    {
        return new self();
    }

    /**
     * Asks for a password to unprotect the sheet. It is stored as a salted SHA-512 hash; pass a 16 byte $salt to
     * get the same file every time.
     */
    public function password(string $password, ?string $salt = null): self
    {
        if ($password === '' || mb_strlen($password) > 255) {
            throw new InvalidArgumentException('A password is 1 to 255 characters long.');
        }
        if ($salt !== null && strlen($salt) !== 16) {
            throw new InvalidArgumentException('The salt is 16 bytes.');
        }
        $c = clone $this;
        $c->password = $password;
        $c->salt = $salt;

        return $c;
    }

    /** Lets users do these things on the locked sheet; see {@see ACTIONS}. */
    public function allow(string ...$actions): self
    {
        $c = clone $this;
        foreach ($actions as $a) {
            $c->allowed[self::check($a)] = true;
        }

        return $c;
    }

    /** Forbids these things, for the ones allowed by default: selecting locked or unlocked cells. */
    public function deny(string ...$actions): self
    {
        $c = clone $this;
        foreach ($actions as $a) {
            $c->allowed[self::check($a)] = false;
        }

        return $c;
    }

    /** @internal */
    public function toXml(): string
    {
        $x = '<sheetProtection sheet="1"';
        if ($this->password !== null) {
            $salt = $this->salt ?? random_bytes(16);
            $x .= ' algorithmName="SHA-512" hashValue="' . base64_encode(self::hash($this->password, $salt))
                . '" saltValue="' . base64_encode($salt) . '" spinCount="' . self::SPIN_COUNT . '"';
        }
        foreach (self::ACTIONS as $a) {
            $allowed = $this->allowed[$a] ?? false;
            if ($a === 'objects' || $a === 'scenarios') {
                // These two default to unprotected, the others to protected; Excel writes "1" for what is locked.
                $x .= ' ' . $a . '="' . ($allowed ? '0' : '1') . '"';
                continue;
            }
            $default = in_array($a, self::DEFAULT_ALLOWED, true);
            if ($allowed !== $default) {
                $x .= ' ' . $a . '="' . ($allowed ? '0' : '1') . '"';
            }
        }

        return $x . '/>';
    }

    private static function check(string $action): string
    {
        if (!in_array($action, self::ACTIONS, true)) {
            throw new InvalidArgumentException('Unknown action "' . $action . '"; use one of ' . implode(', ', self::ACTIONS) . '.');
        }

        return $action;
    }

    /** The hash of ECMA-376 part 1, 18.2.28: SHA-512 over the salt and the UTF-16LE password, then spun. */
    private static function hash(string $password, string $salt): string
    {
        $h = hash('sha512', $salt . mb_convert_encoding($password, 'UTF-16LE', 'UTF-8'), true);
        for ($i = 0; $i < self::SPIN_COUNT; $i++) {
            $h = hash('sha512', $h . pack('V', $i), true);
        }

        return $h;
    }
}
