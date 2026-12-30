# ADR 0062: A List With Nothing in It Is an Empty Array

* Status: Accepted
* Date: 2026-12-30
* Deciders: xlsxrb maintainers
* Relevant Components: [`Xlsxrb::Elements`](../../lib/xlsxrb/elements.rb)

---

## Context

The elements of a workbook return their lists in three ways when there is nothing in them. A worksheet returns `[]` for its charts, its tables, and its other lists. A chart series returns nil for its trendlines, its error bars, and its data points. Some attributes return what they were given, nil or `[]`, and the two elements are not equal, although the same file is written for both.

A caller who goes through a list has to know which kind it is: `sheet.charts.each` always works, and `series.trendlines.each` raises `NoMethodError` for a series without a trendline. The error comes with the first file that has none, not when the program is written.

For some lists nil says something that `[]` does not. The values that a chart holds of its cells are nil when the file has none of them, which is not the same as a range without cells. A paragraph without tab stops takes those of its style, and one with an empty list has none.

## Options Considered

### Option A: nil for every list with nothing in it

Rejected. Each caller needs a check or `&.` before each list, and the lists of a worksheet, which are used most, would change.

### Option B: Leave each list as it is and document it

Rejected. The documentation of about 35 attributes would state the difference, and a caller finds it when the error comes.

### Option C: `[]` for every list, without an exception

Rejected. A workbook that is read and written again would lose the difference between "none" and "not said" where the file has it.

### Option D: `[]`, except where nil says something else (Selected)

A list is `[]` when there is nothing in it. nil is returned only where a file can hold both and means two things by them.

## Principles and Rules

1. A reader that returns a list returns an Array:
   It is frozen, and empty when there is nothing in it. This holds for elements that are made directly, for those of a built workbook, and for those that are read from a file.
2. nil and `[]` that are given for such a list make equal elements:
   Both are held as `[]`, and `to_h` has the same for both.
3. nil stays where the file says two things:
   Where an empty list and a list that is left out have a different meaning in the file, or where the list is a copy of something that the file may not have, the reader returns nil for the one that is left out. The documentation of the attribute says what nil means there.
4. The change is announced in the changelog of the minor series before it:
   No call can be warned about, because a program that checks for nil gives no sign of it.
5. A list that does not follow the rule yet is behind, not exempt.

## Consequences

* `chart.series.first.trendlines.each` and `shape.paragraphs.map` work for every chart and every shape.
* A program that asks `if series.trendlines` takes the branch for a series without trendlines too, and has to ask `series.trendlines.any?`.
* Two elements that write the same file are equal in this respect, so a built element can be compared with one that was read.
