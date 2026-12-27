# ADR 0051: Input Excel Cannot Open Is Rejected Where It Is Given

* Status: Accepted
* Date: 2026-12-27
* Deciders: xlsxrb maintainers
* Relevant Components: [`Xlsxrb::WorkbookBuilder`](../../lib/xlsxrb/workbook_builder.rb), [`Xlsxrb::WorksheetBuilder`](../../lib/xlsxrb/worksheet_builder.rb), [`Xlsxrb::StreamWriter`](../../lib/xlsxrb/stream_writer.rb)

---

## Context

With `strict_excel_mode`, which is on by default, `Xlsxrb.build` and a stream raise `ArgumentError` for input over the limits of Excel, such as a sheet name of 32 characters. Other input was written as given, and gave a file that Excel does not open. Excel says only that the file cannot be opened, so the caller has to find the cause among everything they wrote.

Files were written for inputs like that and opened in Excel for Mac 16.118. Some of what made Excel refuse the file is easy to write by accident: a formula with a semicolon between its arguments, as Excel shows it in some languages; the number format `0 kg`; a table whose header cell holds the number 2024 where the column is named "2024"; an `auto_filter` on the range of a table; a sparkline for `A1:E1` without the name of the sheet.

[ADR 0023](0023-workbook-write-serialization-and-on-demand-validation.md) decides where limits are checked: the builders and a stream check them, writing an `Elements::Workbook` does not, and `Workbook#errors` reports what the builders reject.

## Options Considered

### Option A: Leave it to Excel

Rejected. The error appears for the person who opens the file, who is often not the one who wrote the program, and does not say where the mistake is.

### Option B: Check a formula completely

A parser for the grammar of formulas, with the functions and their arguments, would find every mistake.

Rejected. It would have to follow each new version of Excel, and where it is behind, it rejects a formula that is right. That is worse for the caller than a mistake that is not found.

### Option C: Report only in `Workbook#errors`

Rejected as the only place. A stream has no workbook to ask, and a caller who does not know of the method gets no help.

### Option D: Reject what is a mistake for certain, where it is given (Selected)

## Principles and Rules

1. With `strict_excel_mode`, `Xlsxrb.build` and a stream raise `ArgumentError` for input that makes Excel refuse the file:
   The error comes from the call that gives the input. Where a mistake shows only from two calls together, as a table and its header cells do, it comes from the later one or from the end of the sheet.
2. Only what was seen in Excel is checked:
   A check is added after a file with the input was refused by Excel and the same file without the mistake was opened. A limit is the one that Excel was measured to have, also where the documentation gives another one.
3. A check finds mistakes that are certain, and says nothing about the rest:
   Input that passes can still be wrong. When it is not certain that Excel refuses the input, it is written.
4. A formula is read for its form and not for its meaning:
   Its length, its parentheses, quotation marks and brackets, its separators, and its operators are checked. Whether a function or a sheet exists is not: Excel opens a file that names one that does not.
5. Lengths are counted in UTF-16 code units, as in [ADR 0011](0011-count-excel-text-limits-as-excel-does.md):
   The length of a formula is the one it has in the file, with the prefixes of its functions ([ADR 0049](0049-formulas-have-the-function-names-excel-shows.md)).
6. A stream checks what it still knows:
   It does not keep the rows it has written, apart from a small fixed number at the top of a sheet. A table further down is checked when it is given before its header row.
7. `strict_excel_mode: false` turns these checks off, for a caller who writes for another program.
8. `Workbook#errors` reports the same input from the version in which the builders raise for it, as ADR 0023 says.
9. Until version 0.4.0 the builders and a stream warn, and write the file as before.
