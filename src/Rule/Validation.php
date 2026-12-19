<?php

declare(strict_types=1);

namespace Dskripchenko\PhpExcel\Rule;

use Dskripchenko\PhpExcel\Support\Xml;
use InvalidArgumentException;

/**
 * What a cell may hold, enforced by Excel as the user types.
 *
 *     $sheet->validate('C2:C500', Validation::list(['Open', 'Closed'])->error('Status', 'Pick from the list.'));
 *     $sheet->validate('D2:D500', Validation::whole(Operator::Between, 1, 100));
 */
final readonly class Validation
{
    public const STOP = 'stop';
    public const WARNING = 'warning';
    public const INFORMATION = 'information';

    private function __construct(
        private string $type,
        private ?Operator $operator,
        private string $formula1,
        private ?string $formula2 = null,
        private bool $allowBlank = true,
        private bool $dropdown = true,
        private ?string $errorTitle = null,
        private ?string $error = null,
        private string $errorStyle = self::STOP,
        private ?string $promptTitle = null,
        private ?string $prompt = null,
    ) {
    }

    /**
     * A drop-down of fixed choices. Excel keeps the list in 255 characters, and
     * a choice cannot contain a comma; use {@see listFromRange()} past that.
     *
     * @param list<string> $items
     */
    public static function list(array $items): self
    {
        if ($items === []) {
            throw new InvalidArgumentException('A list needs at least one item.');
        }
        foreach ($items as $item) {
            if (str_contains($item, ',')) {
                throw new InvalidArgumentException("The list item \"{$item}\" contains a comma; take the items from a range instead.");
            }
        }
        $joined = implode(',', $items);
        if (mb_strlen($joined) > 255) {
            throw new InvalidArgumentException('An inline list is limited to 255 characters; take the items from a range instead.');
        }

        return new self('list', null, '"' . str_replace('"', '""', $joined) . '"');
    }

    /** A drop-down whose choices are the cells of a range, such as "Lists!$A$1:$A$20" or a defined name. */
    public static function listFromRange(string $range): self
    {
        return new self('list', null, ltrim($range, '='));
    }

    public static function whole(Operator $operator, mixed $a, mixed $b = null): self
    {
        return self::compared('whole', $operator, $a, $b);
    }

    public static function decimal(Operator $operator, mixed $a, mixed $b = null): self
    {
        return self::compared('decimal', $operator, $a, $b);
    }

    public static function date(Operator $operator, mixed $a, mixed $b = null): self
    {
        return self::compared('date', $operator, $a, $b);
    }

    public static function time(Operator $operator, mixed $a, mixed $b = null): self
    {
        return self::compared('time', $operator, $a, $b);
    }

    public static function textLength(Operator $operator, mixed $a, mixed $b = null): self
    {
        return self::compared('textLength', $operator, $a, $b);
    }

    /** Allows the cell when the formula is true; refer to the first cell of the range, such as "=COUNTIF($A:$A,A2)=1". */
    public static function custom(string $formula): self
    {
        return new self('custom', null, ltrim($formula, '='));
    }

    public function allowBlank(bool $allow = true): self
    {
        return $this->with(allowBlank: $allow);
    }

    public function dropdown(bool $show = true): self
    {
        return $this->with(dropdown: $show);
    }

    /** The message shown for a refused value; $style is stop, warning or information. */
    public function error(string $title, string $message, string $style = self::STOP): self
    {
        if (!in_array($style, [self::STOP, self::WARNING, self::INFORMATION], true)) {
            throw new InvalidArgumentException('The style is stop, warning or information.');
        }
        if (mb_strlen($title) > 32 || mb_strlen($message) > 255) {
            throw new InvalidArgumentException('An error title takes 32 characters and its message 255.');
        }

        return $this->with(errorTitle: $title, error: $message, errorStyle: $style);
    }

    /** A hint shown when the cell is selected. */
    public function prompt(string $title, string $message): self
    {
        if (mb_strlen($title) > 32 || mb_strlen($message) > 255) {
            throw new InvalidArgumentException('A prompt title takes 32 characters and its message 255.');
        }

        return $this->with(promptTitle: $title, prompt: $message);
    }

    /** @internal */
    public function toXml(string $sqref): string
    {
        $x = '<dataValidation type="' . $this->type . '"';
        if ($this->errorStyle !== self::STOP) {
            $x .= ' errorStyle="' . $this->errorStyle . '"';
        }
        if ($this->operator !== null && $this->operator !== Operator::Between) {
            $x .= ' operator="' . $this->operator->value . '"';
        }
        if ($this->allowBlank) {
            $x .= ' allowBlank="1"';
        }
        if ($this->type === 'list' && !$this->dropdown) {
            $x .= ' showDropDown="1"';
        }
        $x .= ' showInputMessage="' . ($this->prompt !== null ? 1 : 0) . '" showErrorMessage="1"';
        if ($this->errorTitle !== null) {
            $x .= ' errorTitle="' . Xml::attr($this->errorTitle) . '" error="' . Xml::attr((string) $this->error) . '"';
        }
        if ($this->promptTitle !== null) {
            $x .= ' promptTitle="' . Xml::attr($this->promptTitle) . '" prompt="' . Xml::attr((string) $this->prompt) . '"';
        }
        $x .= ' sqref="' . $sqref . '"><formula1>' . Xml::text($this->formula1) . '</formula1>';
        if ($this->formula2 !== null) {
            $x .= '<formula2>' . Xml::text($this->formula2) . '</formula2>';
        }

        return $x . '</dataValidation>';
    }

    private static function compared(string $type, Operator $operator, mixed $a, mixed $b): self
    {
        if ($operator->needsTwo() !== ($b !== null)) {
            throw new InvalidArgumentException($operator->needsTwo()
                ? 'between and notBetween need two values.'
                : 'This operator takes one value.');
        }

        return new self($type, $operator, Operand::toFormula($a), $b === null ? null : Operand::toFormula($b));
    }

    private function with(mixed ...$changes): self
    {
        $current = [
            'type' => $this->type,
            'operator' => $this->operator,
            'formula1' => $this->formula1,
            'formula2' => $this->formula2,
            'allowBlank' => $this->allowBlank,
            'dropdown' => $this->dropdown,
            'errorTitle' => $this->errorTitle,
            'error' => $this->error,
            'errorStyle' => $this->errorStyle,
            'promptTitle' => $this->promptTitle,
            'prompt' => $this->prompt,
        ];

        return new self(...[...$current, ...$changes]);
    }
}
