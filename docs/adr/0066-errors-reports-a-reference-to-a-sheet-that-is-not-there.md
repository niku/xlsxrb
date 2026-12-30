# ADR 0066: `errors` Reports a Reference to a Sheet That the Workbook Does Not Have

* Status: Accepted
* Date: 2026-12-30
* Deciders: xlsxrb maintainers
* Relevant Components: [`Xlsxrb::Elements::Workbook#errors`](../../lib/xlsxrb/elements/workbook.rb), `Xlsxrb::Elements::Workbook#valid?`

---

## Context

A formula, a chart, or a link can name a sheet that is not in the workbook. This happens when a sheet is taken out with `workbook.with(sheets:)`, when it gets another name with `sheet.with(name:)`, or when the name is typed wrong. `rename_sheet` ([ADR 0064](0064-rename-sheet-changes-the-references-to-the-sheet.md)) avoids the second case for a caller who knows it. In the others nothing says that something is wrong before a person looks at the file.

Workbooks with one such reference each were opened and saved in Excel for Mac. Excel opens all of them without a message:

| Place | What Excel does |
|---|---|
| Formula of a cell | Shows `#REF!`, and saves a link to another workbook that is missing (`[1]Nope!B2:B3`) |
| Defined name, series of a chart, sparkline, text of a shape | Saves a link to another workbook that is missing |
| Data validation, conditional format | Saves `Nope!#REF!`, so the original reference is gone |
| Link, source of a pivot table | Keeps the name |

`Workbook#errors` had until now what makes Excel refuse a file, or repair it. The builders reject the same input, and by rule 4 of [ADR 0051](0051-input-excel-cannot-open-is-rejected-where-it-is-given.md) they do not reject the name of a sheet that does not exist, because Excel opens the file.

## Options Considered

### Option A: `errors` reports it (Selected)

A caller who asks whether a workbook is in order wants to know this, and asks with `errors` or `valid?` already. An error has the sheet and, for a cell, the row and the column. The cost is that `valid?` returns false for a workbook that Excel opens.

### Option B: A separate reader for problems that Excel tolerates, such as `warnings`

Rejected. Every class with `errors` would need the second reader, and a caller would have to know which of the two has which rule. The rule is the only one of its kind so far.

### Option C: The builders raise `ArgumentError`

Rejected. While a workbook is built, a formula may name a sheet that comes later, so the call that gives the formula cannot tell. An exception at the end would refuse a file that Excel opens, against ADR 0051, and would stop programs that work today. A stream has written the sheet by then.

### Option D: `Xlsxrb.write` or `with(sheets:)` warns

Rejected. Writing does not check a workbook ([ADR 0023](0023-workbook-write-serialization-and-on-demand-validation.md)). `with(sheets:)` can be one of several steps, and the references can be in order after the last one.

## Principles and Rules

1. `Workbook#errors` has an error for each place that refers to a sheet the workbook does not have:
   The places are those that `rename_sheet` changes. A cell, a defined name, or a part of a sheet has one error for each missing sheet, however often it names it. Several parts of one kind on a sheet, such as two data validations, have one error together.
2. The error says what refers to which sheet, and where:
   It has the sheet for everything on one, and the row and the column for the formula of a cell. An error about a defined name has no place.
3. A name is compared as Excel compares it ([ADR 0033](0033-names-compare-as-excel-compares-them.md)):
   `data!A1` refers to the sheet `Data`. Both ends of a run of sheets (`Jan:Mar!A1`) have to be there.
4. What is not a reference to a sheet of the workbook is not reported:
   This is a text in a formula, also in `INDIRECT`, a sheet of another workbook, a column of a table, and `#REF!`. The same holds for a reference in the parts of a file that the model does not hold.
5. The builders, streams, and `Xlsxrb.write` do not check this:
   `strict_excel_mode` still rejects only what Excel does not open. A workbook with this error can be written.

## Consequences

* `valid?` can return false for a workbook for which it returned true. A caller that refuses a workbook because of `errors` refuses more of them. To accept these, compare the messages; errors have no code ([ADR 0034](0034-validation-errors-carry-their-location.md)).
* A loaded workbook with a chart sheet or a macro sheet has the error if a formula refers to it, as the model does not hold these sheets and `Xlsxrb.write` does not write them.
* `errors` reads each formula for the names in it. For 100,000 formulas that all name a sheet this adds about 0.3 seconds. A formula without `!` adds almost nothing.
