# Security policy

A spreadsheet is a file that people send each other, and a library that reads
or writes it is a way into the server. php-excel is written with that in mind.

## What is guaranteed

- **Reading is bounded.** The reader refuses a part that unpacks larger than
  `ReadOptions::$maxPartBytes` (a guard against zip bombs), and refuses XML that
  carries a `DOCTYPE`, so entities and external resources are never resolved.
  Parts are read with `XMLReader` and no network access.
- **Templates are bounded.** `Template` edits one sheet as a DOM and refuses a
  sheet over 64 MB.
- **Text is text.** Every value is escaped for XML, including control
  characters. A string that starts like a formula is stored as a string, not a
  formula; only `Formula` objects become formulas.
- **CSV formula injection.** `Csv\Writer` prefixes text that starts with `=`,
  `+`, `-`, `@`, a tab or a carriage return with an apostrophe unless you turn
  `escapeFormulas` off.
- **Links.** `Hyperlink` accepts only `http`, `https`, `ftp`, `mailto` and `tel`
  targets, or an internal location. `javascript:` and `file:` are refused.
- **No requests of its own.** The library never fetches anything and never
  runs macros. It does not write `.xlsm` or external-link parts.
- **Writes are atomic.** `toFile` writes a temporary file and renames it on
  `close()`; an abandoned workbook leaves nothing behind.

## What the host is responsible for

- Limit upload size and the number of rows you accept before you call `rows()`.
- Check the file type and the user's right to the file before you read it or
  fill a template from it.
- Sanitise file names you put in `Content-Disposition`; `Writer::downloadHeaders`
  does it for the ASCII fallback.
- Cell text is user content. Escape it where you show it in HTML.

## Reporting a vulnerability

Please report privately through GitHub's
[security advisories](https://github.com/dskripchenko/php-excel/security/advisories/new)
rather than an issue.
