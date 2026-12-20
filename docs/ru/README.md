# dskripchenko/php-excel

> 🌐 [English](../../README.md) · [Deutsch](../de/README.md) · **Русский** · [中文](../zh/README.md)

[![Tests](https://img.shields.io/github/actions/workflow/status/dskripchenko/php-excel/tests.yml?branch=main&label=tests&logo=github)](https://github.com/dskripchenko/php-excel/actions/workflows/tests.yml)
[![Conformance](https://img.shields.io/github/actions/workflow/status/dskripchenko/php-excel/conformance.yml?branch=main&label=ECMA-376%20%C2%B7%20LibreOffice&logo=github)](https://github.com/dskripchenko/php-excel/actions/workflows/conformance.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](../../LICENSE)
[![PHP](https://img.shields.io/badge/PHP-8.2%2B-purple.svg)](https://www.php.net)

**Excel в PHP без счёта за память.** Пишите `.xlsx` любого размера потоком, читайте построчно, заполняйте шаблоны и сохраняйте стили, формулы, фильтры, проверку данных, условное форматирование и настройки печати. Чистый PHP, MIT, без зависимостей кроме стандартных расширений.

## Возможности

- **Потоковая запись.** Строки сразу уходят в zip, память не растёт с числом строк. Zip-писатель не перематывает поток, поэтому результат можно отдавать в файл, поток или HTTP-ответ, при необходимости с zip64.
- **Оформление.** Шрифты, цвета, заливка, границы, выравнивание, поворот, форматы чисел, объединение ячеек, ширина столбцов, закрепление областей, группировка строк, гиперссылки, именованные диапазоны.
- **Правила.** Проверка данных (списки, числа, даты, длина текста, формулы) и условное форматирование (правила для ячеек, дубликаты, наибольшие и наименьшие, цветовые шкалы, гистограммы, наборы значков).
- **Печать.** Ориентация, размер бумаги, вписывание в страницы, поля, колонтитулы, область печати, повторяющиеся строки и столбцы.
- **PDF.** Печать книги через php-pdf: бумага, ориентация, масштаб, повторяющиеся строки, колонтитулы, форматы чисел, условные форматы.
- **Изображения, диаграммы, защита.** Изображения PNG, JPEG и GIF; столбчатые, линейчатые, линейные, с областями, круговые, кольцевые и точечные диаграммы; защита листа с посоленным хешем пароля.
- **Потоковое чтение.** Листы, строки, общие и встроенные строки, форматированный текст, даты, ошибки, формулы с кэшированными значениями; защита от zip-бомб и внешних сущностей XML.
- **Шаблоны.** Подстановка `{{плейсхолдеров}}`, запись в ячейки, добавление и повтор строк в стиле образцовой строки в готовой книге; остальные части пакета копируются как есть.
- **CSV.** Потоковые чтение и запись, определение разделителя, BOM, старые кодировки, защита от инъекции формул.
- **Проверка по стандарту.** Результат проверяется по схеме ECMA-376 и открывается в LibreOffice и openpyxl в CI.

## Требования

PHP 8.2 и новее с расширениями `dom`, `libxml`, `mbstring`, `xmlreader`, `zip` и `zlib`. Зависимостей Composer нет.

## Установка

```bash
composer require dskripchenko/php-excel
```

## Быстрый старт

### Записать файл

```php
use Dskripchenko\PhpExcel\Style\{NumberFormat, Style};
use Dskripchenko\PhpExcel\Value\Formula;
use Dskripchenko\PhpExcel\Xlsx\{SheetOptions, Writer};

$book = Writer::toFile('report.xlsx');

$sheet = $book->addSheet('Sales', SheetOptions::new()
    ->freeze(1)
    ->column('A', 24)
    ->column('B', 14, Style::new()->format(NumberFormat::THOUSANDS_DECIMAL)));

$sheet->addRow(['Region', 'Total'], Style::new()->bold()->background('DDEBF7'));
foreach ($rows as $row) {
    $sheet->addRow($row);          // written to the file at once, not kept
}
$sheet->addRow(['Sum', new Formula('SUM(B2:B3)')]);
$sheet->autoFilter('A1:B3');

$book->close();                    // the file appears here, atomically
```

Каждый `addRow` сразу пишет в файл. Стили общие и хранятся один раз; стиль строки, столбца и ячейки применяется в таком порядке приоритета.

### Отдать скачивание потоком

```php
foreach (Writer::downloadHeaders('report.xlsx') as $name => $value) {
    header("{$name}: {$value}");
}

$book = Writer::toOutput();        // Writer::toStream($resource) works too
$sheet = $book->addSheet('Export');
foreach ($query->cursor() as $record) {
    $sheet->addRow([$record->id, $record->name, $record->created_at]);
}
$book->close();
```

Ничего не буферизуется: миллион строк занимает столько же памяти, сколько десять.

### Проверка данных, условные форматы, ссылки, объединение

```php
use Dskripchenko\PhpExcel\Rule\{Conditional, Operator, Validation};
use Dskripchenko\PhpExcel\Value\Hyperlink;

$sheet->validate('B2:B100', Validation::list(['new', 'paid', 'shipped'])
    ->error('Status', 'Pick a status from the list.'));

$sheet->conditionalFormat('C2:C100', Conditional::colorScale('F8696B', 'FFEB84', '63BE7B'));
$sheet->conditionalFormat('C2:C100', Conditional::cell(
    Operator::LessThan, 10, null,
    Style::new()->color('9C0006')->background('FFC7CE'),
));

$sheet->addRow([1, 'new', 42, new Hyperlink('https://example.com/orders/1', 'open')]);
$sheet->mergeCells('A5:D5');
```

### Настройки печати

```php
use Dskripchenko\PhpExcel\Page\{PageSetup, PaperSize};

$book->addSheet('Report', SheetOptions::new()->page(
    PageSetup::new()
        ->landscape()
        ->paper(PaperSize::A4)
        ->fitTo(1, 0)              // one page wide, as many tall as needed
        ->repeat('1:1')            // header row on every page
        ->footer('&P / &N')
        ->printArea('A1:F200'),
));
```

Настройки сохраняются в файле; Excel и LibreOffice учитывают их при печати.

### Изображения и диаграммы

```php
use Dskripchenko\PhpExcel\Drawing\{Chart, Image};

$sheet = $book->addSheet('Sales');
$sheet->addRow(['Region', 'Q1', 'Q2']);
$sheet->addRow(['North', 10, 14]);
$sheet->addRow(['South', 20, 18]);

$sheet->addImage(Image::fromFile('logo.png'), 'F1', width: 120);   // высота сохраняет пропорции
$sheet->addChart(
    Chart::column()
        ->title('По регионам')
        ->axisTitles('Регион', 'Штуки')
        ->series('B2:B3', 'Q1', categories: 'A2:A3')
        ->series('C2:C3', 'Q2', categories: 'A2:A3'),
    'F8',
    width: 480,
    height: 288,
);
```

Изображения бывают PNG, JPEG и GIF; одна картинка, использованная дважды, хранится один раз. Диаграммы: столбчатая, линейчатая, линейный график, с областями, круговая, кольцевая и точечная; есть заголовок, подписи осей, легенда, варианты с накоплением и сглаживанием, цвет каждого ряда. Диаграмма берёт числа из диапазонов ячеек, в том числе с другого листа (`'Other'!B2:B9`). Если файл покажет просмотрщик без пересчёта, передайте ряду `cache:` и `categoryCache:`. Оба метода работают с листом, который сейчас пишется, поэтому вызывайте их до следующего `addSheet`.

### Защита листа

```php
use Dskripchenko\PhpExcel\Xlsx\SheetProtection;

$book->addSheet('Form', SheetOptions::new()->protect(
    SheetProtection::new()
        ->password('secret')
        ->allow('sort', 'autoFilter', 'formatColumns'),
));
$sheet->addRow(['Locked', new Cell('Editable', Style::new()->locked(false))]);
```

Пароль хранится как посоленный хеш SHA-512, как это делает Excel; без `password()` лист защищён, но снять защиту может любой. Защита от случайных правок, а не шифрование: данные в файле остаются читаемыми.
### Печать в PDF

`Pdf\Printer` печатает книгу через [php-pdf](https://github.com/dskripchenko/php-pdf). Каждый видимый лист становится разделом со своей бумагой, ориентацией, полями, масштабом, повторяющимися строками, верхним и нижним колонтитулом. Ячейки показывают значения так, как их форматирует Excel (форматы чисел с секциями, условиями, цветами, даты, дроби, экспоненциальная запись и затраченное время), со шрифтами, заливкой, границами, выравниванием, объединёнными ячейками и линиями сетки при печати.

```php
use Dskripchenko\PhpExcel\Pdf\Printer;

Printer::open('report.xlsx')->toFile('report.pdf');

Printer::open('report.xlsx')
    ->sheets('Sales', 2)              // by name or position; hidden sheets only when named
    ->defaultPaper('Letter')          // for sheets that do not set a paper size
    ->title('Sales report')
    ->toStream($response);
```

Установите `dskripchenko/php-pdf`, а для кириллицы, греческого и расширенной латиницы ещё `dskripchenko/php-pdf-fonts-liberation`; без него движку PDF нужны шрифты, которые вы регистрируете сами (`->engine($engine)`).

Ограничения: книга целиком загружается в память (до 5 миллионов ячеек), поэтому печать не потоковая. Столбцы не делятся между страницами: лист шире страницы уменьшается. Условные форматы рисуются для правил по ячейкам, наибольших и наименьших значений, среднего, дубликатов, текста, пустых ячеек, ошибок и цветовых шкал; правила-выражения, гистограммы и наборы значков не рисуются. Изображения, диаграммы, повёрнутый текст, ручные разрывы страниц, кликабельные ссылки и повторяющиеся столбцы пока не поддерживаются. Названия месяцев и дней английские; система дат 1900, если файл не задаёт 1904.

### Прочитать файл

```php
use Dskripchenko\PhpExcel\Xlsx\{ReadOptions, Reader};

$reader = Reader::open('report.xlsx', new ReadOptions(formulas: true));

foreach ($reader->sheets() as $info) {
    echo $info->index, ' ', $info->name, "\n";
}

foreach ($reader->rows('Sales') as $number => $cells) {
    // $cells[0] is column A; a gap in the row is null
    // dates arrive as DateTimeImmutable, formulas as Formula with the cached value
}
```

Читатель разбирает XML листа потоком и никогда не загружает лист целиком.

### Заполнить шаблон

```php
use Dskripchenko\PhpExcel\Xlsx\Template;

Template::open('invoice-template.xlsx')
    ->replace(['customer' => 'ACME', 'total' => 1234.5])   // {{customer}}, {{total}}
    ->set('Items', 'B2', 'Paid')                           // keeps the cell style
    ->appendRows('Items', $lines, styleFromRow: 5)         // copies the style of a model row
    ->save('invoice.xlsx');
```

`Template` правит по одному листу в памяти (до 64 МБ XML на лист). `calcChain` удаляется, книга пересчитывается при открытии.

#### Повтор строки

```php
Template::open('invoice-template.xlsx')
    ->repeat('Items', 5, $lines)    // строка 5 - образец: {{name}}, {{qty}}, {{price}}, {{customer.city}}, {{_index}}
    ->save('invoice.xlsx');
```

Строка 5 превращается в строку на каждый элемент, а нижние строки сдвигаются; без элементов строка-образец удаляется. За сдвигом следует всё, что ссылается на лист: формулы на всех листах, объединённые ячейки, условное форматирование, проверка данных, ссылки, фильтры, имена, диапазоны диаграмм и положение картинок. Относительная ссылка в строке-образце смещается вместе с копией, как при копировании и вставке строки (`=B5*C5` становится `=B6*C6`); в итоговой строке ниже `SUM(D5:D5)` растёт и охватывает все копии. Повтор выполняется до `replace`, `set` и `appendRows`, поэтому их адреса ячеек относятся к готовой раскладке. Лист с таблицей или примечаниями повторять нельзя, как и объединённый диапазон, в который входят строка-образец и другая строка. Числа, кэшированные внутри диаграммы, обновляются при открытии файла.

### CSV

```php
use Dskripchenko\PhpExcel\Csv;

$csv = Csv\Writer::toFile('export.csv', new Csv\CsvOptions(delimiter: ';', bom: true));
$csv->addRow(['name', '=HYPERLINK("http://evil")'])->close();   // second cell is stored as text

foreach (Csv\Reader::rows('export.csv') as $row) {             // delimiter and encoding are guessed
    // ...
}
```

## php-excel и другие библиотеки

php-excel нужен там, где файл создаёт или разбирает сервер: выгрузки, отчёты, импорт, шаблоны. Если нужно загрузить всю книгу в объектную модель и править её по ячейкам, с картинками и диаграммами, для этого создан [PhpSpreadsheet](https://github.com/PHPOffice/PhpSpreadsheet), ценой памяти. Одно другому не мешает.

## Состояние и планы

Пакет в разработке и ещё не выпущен. Адаптер для Laravel — отдельный пакет [`laravel-php-excel`](https://github.com/dskripchenko/laravel-php-excel). Виджет [`sheet`](https://github.com/dskripchenko/sheet) редактирует те же книги в браузере.

## Разработка

```bash
composer install
composer test     # PHPUnit
composer stan     # PHPStan, level 8
bash scripts/fetch-ooxml-schemas.sh && php scripts/conformance/generate.php && bash scripts/conformance/xsd-check.sh
```

## Лицензия

[MIT](../../LICENSE)
