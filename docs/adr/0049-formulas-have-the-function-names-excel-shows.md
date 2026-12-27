# ADR 0049: Formulas Have the Function Names Excel Shows

* Status: Accepted
* Date: 2026-12-27
* Deciders: xlsxrb maintainers
* Relevant Components: [`Xlsxrb::Ooxml::FormulaNames`](../../lib/xlsxrb/ooxml/formula_names.rb), [`Xlsxrb::Elements::Formula`](../../lib/xlsxrb/elements/formula.rb)

---

## Context

A file stores a function that was added to Excel after the file format was fixed with a prefix: `XLOOKUP` is `_xlfn.XLOOKUP`, `FILTER` is `_xlfn._xlws.FILTER`, and the names that `LET` and `LAMBDA` declare have `_xlpm.` before them. Excel shows none of these prefixes, and its documentation does not use them in the syntax of a function.

xlsxrb wrote a formula as it was given. Excel for Mac opens a file with `XLOOKUP(...)` in it and shows `#NAME?`; a file with `FILTER(...)` or `SORT(...)` in it does not open. Neither the writer nor the schema reports anything. The caller has to know which functions need which prefix, and a formula read from a file has names that the caller did not write.

## Options Considered

### Option A: Leave the prefixes to the caller

The formula in the file is exactly the one that was given.

Rejected. A formula copied from the formula bar of Excel gives an error value or a file that does not open, and the caller finds out only by opening it.

### Option B: Reject or warn about a function without its prefix

Rejected. The library would know the correct spelling and ask the caller to type it. The spelling is a detail of the file.

### Option C: Write the prefixes, and read a formula as the file has it

Rejected as the final form. What is read is then not what was written, and a caller who searches loaded formulas for `XLOOKUP(` has to know both spellings.

### Option D: Write the prefixes, and drop them on reading (Selected)

A formula has the names Excel shows on both sides, and the prefixes appear in the file only.

## Principles and Rules

1. A formula is given with the names Excel shows:
   The writer adds the prefix a file needs to a function, to a name that `LET` or `LAMBDA` declares, and to a function given by its name alone (`BYROW(A1:B9,SUM)`).
2. This holds for every formula a caller writes:
   A cell, a conditional format, a data validation, a defined name, and a column of a table follow the same rule.
3. A prefix that is already there is kept:
   A formula written with its prefixes gives the same file, so code that adds them keeps working.
4. Text is not a formula:
   A string in quotation marks, the name of a sheet, and the name of a table column are left as they are, whatever they contain.
5. The model keeps the formula as it was given:
   The prefixes are added while the file is written. A built workbook returns the formula that was passed to it.
6. A formula is read with the names Excel shows:
   From version 0.4.0 the readers drop the prefixes. Until then they return the formula as the file has it, because a caller may compare it with a prefixed name, and the change cannot be warned about at the call.
7. A name the library does not know is left as it is:
   A function newer than the release has to be written with its prefix. The result is the same as before this decision.
