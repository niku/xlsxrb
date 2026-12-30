# ADR 0064: `rename_sheet` Changes the References to the Sheet, and `with(name:)` Does Not

* Status: Accepted
* Date: 2026-12-30
* Deciders: xlsxrb maintainers
* Relevant Components: [`Xlsxrb::Elements::Workbook#rename_sheet`](../../lib/xlsxrb/elements/workbook.rb), `Xlsxrb::Elements::Workbook#with`, `Xlsxrb::Elements::Worksheet#with`

---

## Context

A sheet has a name, and everything that refers to it holds the name in a text: formulas, defined names, data validations, conditional formats, charts, pivot tables, sparklines, links, and shapes that show a cell. When a user renames a sheet in Excel, Excel changes these texts.

A caller of xlsxrb renames a sheet with `sheet.with(name: "Sales")` and puts it into the workbook with `workbook.with(sheets:)`. The references stay as they were. Excel opens the new file without a message and shows `#REF!`, or a chart without values. The README says so, but a caller who does not read that part finds out from the reader of the file. To do it by hand, a caller has to go through a dozen classes and to find the names in the formulas, where a name can stand in quotes, in a text, or before a sheet of another workbook. What a loaded chart holds beside its attributes ([ADR 0063](0063-a-loaded-drawing-that-is-only-moved-keeps-what-was-read.md)) cannot be reached at all.

## Options Considered

### Option A: `with(name:)` and `with(sheets:)` change the references

Rejected. A sheet does not know the workbook that it is in, so `Worksheet#with` has nothing to change. `Workbook#with(sheets:)` sees the old and the new sheets, but it would have to guess whether a sheet with a new name is the old one renamed, another one, or a copy. `with` replaces the attributes that it is given and nothing else, in every class.

### Option B: `rename_sheet!`, which changes the workbook in place

Rejected. A workbook, its sheets, and its cells are frozen, can be shared between Ractors, and are changed by making a new one. One method that changes the receiver would end that for all of them.

### Option C: A method of the workbook that returns a new one (Selected)

`workbook.rename_sheet(sheet, new_name)`. The workbook has every place that can name a sheet, and the name of the method says that more than an attribute changes. These choices were made within this option:

* A sheet that is not there raises `ArgumentError`. `Workbook#sheet` returns nil for one, but a command that does nothing hides a typing error.
* A text that a formula makes a reference of (`INDIRECT("Data!A1")`) stays, and is not reported. Whether a text is a reference is known only when the formula is calculated. Excel leaves it too.
* The method is not in `Xlsxrb.build` and in a stream. A builder is given the name of a sheet before anything refers to it, and a stream has written the sheets that refer to it.

### Option D: Only report a reference to a sheet that is not in the workbook

Not a replacement for Option C: it tells the caller that something is wrong and leaves the work.

## Principles and Rules

1. `rename_sheet` returns a workbook in which the sheet has the new name wherever the workbook refers to it:
   This holds for the attributes of its elements and for what a loaded object holds beside them. An object that is written as it was read is still written so, with the new name in it.
2. Only the name changes:
   A reference that has the name in quotes keeps them, and one without gets them if the new name needs them. The cells have the values that they had, and the cache of a pivot table is not marked to be read again. What does not name the sheet is the same object as before.
3. A name is compared as Excel compares it ([ADR 0033](0033-names-compare-as-excel-compares-them.md)):
   `data!A1` refers to the sheet `Data`. Of two sheets whose names are the same for Excel, a reference with exactly the name of one stands for that one.
4. Some texts are no references of the workbook, and stay:
   the text of a cell or a comment, a text in a formula, the text that a link shows, the name of a series that is a text, and a sheet of another workbook.
5. A sheet that is not there, a name that Excel does not take, and the name of another sheet raise `ArgumentError`:
   The name that the sheet has already gives the same workbook. A name that differs only in case is a new one.
6. `with(name:)` changes the name of the sheet and no reference to it:
   That is what a copy of a sheet needs, and what every other `with` does.

## Consequences

* A caller can rename a sheet of a template and keep its formulas, charts, and pivot tables.
* A new place in the model that can name a sheet has to be added to the one list of them, `Ooxml::SheetReferences`, or `rename_sheet` leaves it at the old name.
* `rename_sheet` goes through every formula of the workbook, so its time grows with their number.
* A formula that builds the name of a sheet from texts has to be changed by the caller.
