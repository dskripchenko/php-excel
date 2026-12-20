# dskripchenko/php-excel

> 🌐 [English](../../README.md) · [Deutsch](../de/README.md) · [Русский](../ru/README.md) · **中文**

[![Tests](https://img.shields.io/github/actions/workflow/status/dskripchenko/php-excel/tests.yml?branch=main&label=tests&logo=github)](https://github.com/dskripchenko/php-excel/actions/workflows/tests.yml)
[![Conformance](https://img.shields.io/github/actions/workflow/status/dskripchenko/php-excel/conformance.yml?branch=main&label=ECMA-376%20%C2%B7%20LibreOffice&logo=github)](https://github.com/dskripchenko/php-excel/actions/workflows/conformance.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](../../LICENSE)
[![PHP](https://img.shields.io/badge/PHP-8.2%2B-purple.svg)](https://www.php.net)

**在 PHP 中处理 Excel，不再为内存买单。** 以流方式写入任意大小的 `.xlsx` 文件，逐行读取，填充模板，并保留样式、公式、筛选、数据验证、条件格式和打印设置。纯 PHP，MIT 许可，除标准扩展外无其他依赖。

## 功能

- **流式写入。** 行直接写入 zip，内存不随行数增长。zip 写入器从不回溯，因此输出可以写到文件、流或 HTTP 响应，必要时支持 zip64。
- **丰富的格式。** 字体、颜色、填充、边框、对齐、旋转、数字格式、合并单元格、列宽、冻结窗格、分组层级、超链接、定义名称。
- **规则。** 数据验证（列表、数字、日期、文本长度、公式）和条件格式（单元格规则、重复值、最大和最小值、色阶、数据条、图标集）。
- **打印设置。** 方向、纸张大小、缩放到页数、页边距、页眉页脚、打印区域、重复的行和列。
- **PDF。** 通过 php-pdf 打印工作簿：纸张、方向、缩放、标题行、页眉页脚、数字格式、条件格式。
- **图片、图表、保护。** PNG、JPEG 和 GIF 图片；柱形、条形、折线、面积、饼图、圆环和散点图表；带加盐密码哈希的工作表保护。
- **流式读取。** 工作表、行、共享和内联字符串、富文本、日期、错误、带缓存值的公式；防御 zip 炸弹和 XML 实体。
- **模板。** 在现有工作簿中替换 `{{占位符}}`、设置单元格、按样板行样式追加或重复行；包中其余部分原样复制。
- **CSV。** 流式读写，自动识别分隔符、BOM、旧编码，防止公式注入。
- **按标准检查。** 输出在 CI 中按 ECMA-376 架构验证，并由 LibreOffice 和 openpyxl 打开。

## 要求

PHP 8.2 或更高版本，需要 `dom`、`libxml`、`mbstring`、`xmlreader`、`zip` 和 `zlib` 扩展。无 Composer 依赖。

## 安装

```bash
composer require dskripchenko/php-excel
```

## 快速开始

### 写入文件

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

每次 `addRow` 都会立即写入文件。样式共享且只存储一次；行、列和单元格上的样式按此优先级生效。

### 以流方式提供下载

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

不做任何缓冲：一百万行与十行占用的内存相同。

### 数据验证、条件格式、链接、合并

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

### 打印设置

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

设置保存在文件中；Excel 和 LibreOffice 打印时会使用。

### 图片和图表

```php
use Dskripchenko\PhpExcel\Drawing\{Chart, Image};

$sheet = $book->addSheet('Sales');
$sheet->addRow(['Region', 'Q1', 'Q2']);
$sheet->addRow(['North', 10, 14]);
$sheet->addRow(['South', 20, 18]);

$sheet->addImage(Image::fromFile('logo.png'), 'F1', width: 120);   // 高度按比例计算
$sheet->addChart(
    Chart::column()
        ->title('按地区')
        ->axisTitles('地区', '数量')
        ->series('B2:B3', 'Q1', categories: 'A2:A3')
        ->series('C2:C3', 'Q2', categories: 'A2:A3'),
    'F8',
    width: 480,
    height: 288,
);
```

图片支持 PNG、JPEG 和 GIF；同一张图片使用两次只存储一份。图表支持柱形图、条形图、折线图、面积图、饼图、圆环图和散点图，可设置标题、坐标轴标题、图例、堆积和平滑变体以及每个系列的颜色。图表从单元格区域读取数据，区域可以在另一个工作表上（`'Other'!B2:B9`）。如果文件会在不重新计算的查看器中显示，请给系列传入 `cache:` 和 `categoryCache:`。两个方法都作用于正在写入的工作表，因此要在下一次 `addSheet` 之前调用。

### 工作表保护

```php
use Dskripchenko\PhpExcel\Xlsx\SheetProtection;

$book->addSheet('Form', SheetOptions::new()->protect(
    SheetProtection::new()
        ->password('secret')
        ->allow('sort', 'autoFilter', 'formatColumns'),
));
$sheet->addRow(['Locked', new Cell('Editable', Style::new()->locked(false))]);
```

密码与 Excel 一样以加盐的 SHA-512 哈希保存；不调用 `password()` 时工作表仍被锁定，但任何人都可以取消保护。保护用于防止误改，不是加密：数据在文件中仍可读取。
### 打印为 PDF

`Pdf\Printer` 通过 [php-pdf](https://github.com/dskripchenko/php-pdf) 打印工作簿。每个可见工作表成为一个分节，带有各自的纸张、方向、页边距、缩放、重复标题行、页眉和页脚。单元格按 Excel 的格式显示数值（带分节、条件、颜色的数字格式，日期、分数、科学计数和经过时间），并包含字体、填充、边框、对齐、合并单元格和打印网格线。

```php
use Dskripchenko\PhpExcel\Pdf\Printer;

Printer::open('report.xlsx')->toFile('report.pdf');

Printer::open('report.xlsx')
    ->sheets('Sales', 2)              // by name or position; hidden sheets only when named
    ->defaultPaper('Letter')          // for sheets that do not set a paper size
    ->title('Sales report')
    ->toStream($response);
```

请安装 `dskripchenko/php-pdf`；若需要西里尔、希腊和扩展拉丁文字，再安装 `dskripchenko/php-pdf-fonts-liberation`，否则 PDF 引擎需要您自行注册字体（`->engine($engine)`）。

限制：工作簿会整体载入内存（最多 500 万个单元格），因此打印不是流式的。列不会跨页拆分，比页面更宽的工作表会被缩小。条件格式支持单元格规则、前几名与后几名、平均值、重复值、文本、空白、错误和色阶；表达式规则、数据条和图标集不会绘制。图片、图表、旋转文本、手动分页符、可点击链接和重复标题列暂不绘制。月份和星期名称为英文；除非文件指定 1904，否则使用 1900 日期系统。

### 读取文件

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

读取器以流方式解析工作表 XML，从不整体加载工作表。

### 填充模板

```php
use Dskripchenko\PhpExcel\Xlsx\Template;

Template::open('invoice-template.xlsx')
    ->replace(['customer' => 'ACME', 'total' => 1234.5])   // {{customer}}, {{total}}
    ->set('Items', 'B2', 'Paid')                           // keeps the cell style
    ->appendRows('Items', $lines, styleFromRow: 5)         // copies the style of a model row
    ->save('invoice.xlsx');
```

`Template` 每次在内存中编辑一个工作表（每表最多 64 MB XML）。`calcChain` 会被丢弃，工作簿在打开时重新计算。

#### 重复一行

```php
Template::open('invoice-template.xlsx')
    ->repeat('Items', 5, $lines)    // 第 5 行是样板：{{name}}、{{qty}}、{{price}}、{{customer.city}}、{{_index}}
    ->save('invoice.xlsx');
```

第 5 行会为每个元素生成一行，下面的行随之下移；没有元素时样板行会被删除。所有指向该工作表的内容都会跟着移动：所有工作表中的公式、合并单元格、条件格式、数据验证、链接、筛选、定义名称、图表区域和图片位置。样板行中的相对引用随每个副本移动，与复制粘贴该行时一样（`=B5*C5` 变为 `=B6*C6`）；下方合计行中的 `SUM(D5:D5)` 会扩展到所有副本。重复在 `replace`、`set` 和 `appendRows` 之前执行，因此它们的单元格地址指的是最终布局。带表格或批注的工作表不能重复，包含样板行和其他行的合并区域也不行。图表中缓存的数字在打开文件时刷新。

### CSV

```php
use Dskripchenko\PhpExcel\Csv;

$csv = Csv\Writer::toFile('export.csv', new Csv\CsvOptions(delimiter: ';', bom: true));
$csv->addRow(['name', '=HYPERLINK("http://evil")'])->close();   // second cell is stored as text

foreach (Csv\Reader::rows('export.csv') as $row) {             // delimiter and encoding are guessed
    // ...
}
```

## php-excel 与其他库

php-excel 适用于由服务器生成或解析文件的场景：导出、报表、导入、模板。如果需要把整个工作簿载入对象模型并逐单元格编辑，包括图片和图表，[PhpSpreadsheet](https://github.com/PHPOffice/PhpSpreadsheet) 正是为此而建，代价是内存。两者并不冲突。

## 状态与计划

本包正在开发中，尚未发布。Laravel 适配器是独立包 [`laravel-php-excel`](https://github.com/dskripchenko/laravel-php-excel)。[`sheet`](https://github.com/dskripchenko/sheet) 组件可在浏览器中编辑同样的工作簿。

## 开发

```bash
composer install
composer test     # PHPUnit
composer stan     # PHPStan, level 8
bash scripts/fetch-ooxml-schemas.sh && php scripts/conformance/generate.php && bash scripts/conformance/xsd-check.sh
```

## 许可

[MIT](../../LICENSE)
