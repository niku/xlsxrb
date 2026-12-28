# ADR 0053: A Value That Is Given Is Written or Rejected

* Status: Accepted
* Date: 2026-12-28
* Deciders: xlsxrb maintainers
* Relevant Components: [`Xlsxrb::WorkbookBuilder`](../../lib/xlsxrb/workbook_builder.rb), [`Xlsxrb::WorksheetBuilder`](../../lib/xlsxrb/worksheet_builder.rb), [`Xlsxrb::StreamWriter`](../../lib/xlsxrb/stream_writer.rb)

---

## Context

Some calls gave a file without what the caller had asked for, and without a message:

* `data_validation("A1", list: %w[a b], formula1: "S!$A$1:$A$9")` wrote the formula and left the list out. `list: "a,b"`, a String, wrote no list at all.
* `data_validation("A1", list: ["Tokyo, Japan", "Paris"])` gave three choices: a file holds the items as one text with commas between them.
* `sparkline_group(sparklines: [{ sqref: "F1" }])` wrote a sparkline without data, `ignored_error("A1")` one that ignores nothing, `row_break(-1)` a break outside the sheet, and `comment("A1", nil)` an empty comment.
* A second `hyperlink` on a cell, and a second `style` or `custom_property` of a name, took the place of the first. For the custom property a stream wrote both, and Excel did not open the file.

A keyword that is misspelled raises, and so does a setting given twice from 0.4.0 on ([ADR 0050](0050-a-setting-is-given-once-and-an-assignment-replaces-it.md)). The calls above are mistakes of the same kind: the program runs, and the difference shows only to someone who looks at the file.

## Options Considered

### Option A: Write what can be written and document the rest

Rejected. The caller would have to know which combinations lose a value, and the documentation is read after the loss is noticed.

### Option B: Choose for the caller

The library could write a list with commas to cells of a hidden sheet, or add a second link next to the first.

Rejected. It writes parts to the file that the caller did not ask for, and for two links on one cell there is nothing to write that holds both.

### Option C: Log a message and go on

Rejected. Ruby programs have no place where a library reports this that the caller is sure to see, and a file that is wrong is written all the same.

### Option D: Raise where the value is given (Selected)

## Principles and Rules

1. A call writes every value it is given, or raises `ArgumentError`:
   The message names the value and how to write what was meant.
2. Two options of one call that exclude each other raise:
   None of the two is preferred.
3. A call that gives a part without what the part is for raises:
   A comment without a text, a sparkline without data, an ignored error without an error, and a page break outside the sheet are such parts. An empty String is a text.
4. A value that the file format would change is not written:
   An item of a list with a comma is one.
5. A cell has one hyperlink, and a name has one style and one custom property:
   Giving a second one raises. A style of the same name with the same format is not a second one, so that code that sets up each sheet can give it each time.
6. These rules hold with `strict_excel_mode: false` too:
   They protect what the caller gave and not what Excel opens.
7. `Xlsxrb.build` and a stream follow the same rules.
8. Until version 0.4.0 these calls write what they did, with a deprecation warning.
