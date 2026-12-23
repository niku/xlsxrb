# ADR 0036: Date and Time Conversion Is Chosen Where a Value Is Read

* Status: Accepted
* Date: 2026-12-23
* Deciders: xlsxrb maintainers
* Supersedes: [ADR 0017](0017-raw-serial-cell-values-with-explicit-temporal-typing.md)

---

## Context

In ECMA-376 SpreadsheetML a date, a date with a time, and a time are stored as a serial number. That the number is a date is conveyed only by the number format of the cell, together with the date system of the workbook (`date1900` or `date1904`).

[ADR 0017](0017-raw-serial-cell-values-with-explicit-temporal-typing.md) decided that a cell exposes the serial number by default and gave two ways to get a `Date` or a `Time`:

1. On demand, from the cell or from the call that returns the values of a row.
2. As a mode of the reader: `type_cast: true` given to `Xlsxrb.load` or `Xlsxrb.read` made every value of that read a `Date` or a `Time`.

The mode was taken up again for these reasons:

* ADR 0017 did not say what a call does when the mode is on and the call is given `type_cast:` as well. The implementations answered differently. After `Xlsxrb.read(source, type_cast: true)`, `type_cast: false` given to `each_row_values` yielded serial numbers. On a worksheet from `Xlsxrb.load(source, type_cast: true)` the same argument yielded dates. On a streamed row the result depended on whether the cells of the row had been read before the call.
* `value` of a cell had two meanings, selected in another place. A method that received a cell or a worksheet could not tell which one it had, because a loaded worksheet does not record the mode.
* The mode changed the loaded data. Two loads of one file, one with the mode and one without, did not compare equal, although both wrote the same file.
* `Xlsxrb.build` has no mode. ADR 0017 aligns a built cell with a loaded one, so that it exposes the serial number ([ADR 0010](0010-one-dsl-for-built-and-streamed-workbooks.md)). A workbook that a test builds and a workbook that the code under test reads with the mode would then return different classes from `value` for the same cell, and nothing given to `Xlsxrb.build` could make them agree.
* On `StreamSheet` the mode was a setting that the sheet stored and reported, which is the kind of state [ADR 0035](0035-row-iteration-options-belong-to-the-iteration.md) removed.

Ruby's `csv` library returns each field as the text in the file unless `converters:` asks for a conversion, and can keep the text next to the converted value. A field there is a bare `String`, so the conversion can only be chosen when the file is opened. A cell is an object with methods, so the method that reads the value can make the choice.

## Options Considered

### Option A: Convert formatted serial numbers by default

Return a `Date` or a `Time` from `value` whenever a numeric cell has a date or time format.

Rejected. A number format is a hint, not a type: a custom or misapplied format silently turns a number into a date. A serial number where a date was expected is seen the first time the value is read; a number that became a date is not.

### Option B: Convert by default, with an option to turn the conversion off

Rejected. The option helps only a caller who knows that the conversion exists. The silent change of Option A remains the default.

### Option C: Serial numbers only, with standalone conversion helpers

Rejected. For every cell the caller has to resolve the style, classify the number format as a date, a date with a time, or a time, and pass the date system of the workbook.

### Option D: Keep the reader mode and state that a call cannot turn it off

`type_cast: false` given to a call would leave the values as the read produced them.

Rejected. The implementations would agree, and the other four points of the context would remain. Under the mode the argument would be accepted and have no effect.

### Option E: Keep the reader mode and let a call override it in both directions

Rejected. This is a stored default with an override at each call, the arrangement ADR 0035 removed for the row iteration options. A serial number can always be converted, so a caller that needs both forms can read without the mode and convert where a date is wanted; the opposite direction serves no further case.

### Option F: Keep only the reader mode

Remove `type_cast:` from the calls that return the values of a row.

Rejected. `value` keeps two meanings, and the row values of a built workbook, which has no reader, could be converted only cell by cell.

### Option G: Serial numbers by default, with the conversion chosen by the call that reads the value (Chosen)

Remove the reader mode and keep the on-demand path of ADR 0017.

Every accessor has one meaning on a built, a loaded, and a streamed workbook. No object stores a setting, so no rule is needed for how a setting and an argument combine. The cost is that a caller who wants dates everywhere says so at each place where values are read, not once.

## Principles and Rules

1. Serial numbers by default:
   A numeric cell that is formatted as a date or a time exposes the serial number as its value, in a loaded, a streamed, and a built workbook, so that a built workbook matches what is read back (ADR 0010).
2. The conversion is chosen where the value is read:
   A cell returns its `Date` or `Time` on request (`typed_value`), and the calls that return the values of a row (`values` on a row, `each_row_values` on a sheet) take `type_cast: true`. The caller does not resolve styles or the date system. A cell without a date or time format returns its value unchanged.
3. There is no reader-wide mode:
   `Xlsxrb.load` and `Xlsxrb.read` have no `type_cast:` keyword, and no object stores or reports one. The same call returns the same result on a built, a loaded, and a streamed workbook, in any order of calls. Two loads of one file are equal.
4. Date boundaries:
   The choice of epoch (`date1900` or `date1904`), serial 60, and time-only fractions of day 0 follow [ADR 0001](0001-excel-date-system-boundary-handling.md).
5. Transition:
   `type_cast:` on the entry points and the predicate that reports it warn from 0.3.0 and are removed in 0.4.0. No 0.2.x release gives the warnings, so the removal waits for the minor release after the one that first gives them. The alignment of built cells with rule 1 was announced in 0.2.x and is made in 0.3.0. Both follow the deprecation policy in [docs/ARCHITECTURE.md](../ARCHITECTURE.md).

## Consequences

* `Xlsxrb.load(source, type_cast: true)` becomes `Xlsxrb.load(source)` with `cell.typed_value` in place of `cell.value`, and with `type_cast: true` on `values` and `each_row_values`, and the same for `Xlsxrb.read`. The calls that work on 0.4.0 also work on 0.2.x and on 0.3.x.
* Code that reads values in several places repeats the choice.
* `type_cast: false` is the default of every call that takes it and turns nothing off, because nothing is turned on elsewhere.
* A read that does not ask for the conversion does not classify number formats.
* A caller that expects a `Date` or a `Time` from `value` uses the typed accessor.
