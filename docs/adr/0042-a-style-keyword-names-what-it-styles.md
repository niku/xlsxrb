# ADR 0042: A Style Keyword Names What It Styles

* Status: Accepted
* Date: 2026-12-27
* Deciders: xlsxrb maintainers
* Supersedes: [ADR 0003](0003-row-style-and-cell-styles-disambiguation.md)
* Relevant Components: [`Xlsxrb::WorksheetBuilder`](../../lib/xlsxrb/worksheet_builder.rb), [`Xlsxrb::StreamWriter`](../../lib/xlsxrb/stream_writer.rb), [`Xlsxrb::Elements::Column`](../../lib/xlsxrb/elements/column.rb), [`Xlsxrb::Elements::Row`](../../lib/xlsxrb/elements/row.rb), [`Xlsxrb::Elements::Cell`](../../lib/xlsxrb/elements/cell.rb)

---

## Context

[ADR 0003](0003-row-style-and-cell-styles-disambiguation.md) took up the two keywords of a row that differed by one letter. `style:` set the format of the `<row>` element and `styles:` the formats of its cells, and a caller who wrote `row(data, style: :header)` to style the cells got a file whose cells had no style in the applications that do not apply the format of a row to cells that are present. The keywords became `row_style:` and `cell_styles:`, and the elements kept the index into the stylesheet apart from a declared style, as `style_index`.

A column was left as it was. `column` and `group_columns` take the format of the `<col>` element as `style:`, and `Elements::Column` reads it as `style` and as `style_index`. Three things have changed since ADR 0003:

* Every other place where a sheet takes a cell format names its target. A reader of `column(1, width: 16, style: :date)` cannot tell from the call whether the cells of the column or the column element get the format, which is the question ADR 0003 answered for a row.
* `style` has other meanings on a sheet: a workbook defines a style with `style`, a chart and a border side have a `style`, and a table took its style name as `style:`. The bare word says the least where the three targets of a cell format meet.
* The elements hold an index. A cell, a row, and a column of a built or loaded workbook have `style_index`, the Integer index of a cell format in the styles of the workbook. `Elements::Column#style` returns that same index under a name that elsewhere means a definition.

This ADR adds the column to the rule of ADR 0003 and restates what is still in force.

## Options Considered

### Option A: Keep `style:` for a column

Rejected. It is the one keyword for a cell format that does not say what it formats, and it sits next to `row_style:` and `cell_styles:` in the same block of a sheet.

### Option B: `style_index:` for a column, as the element has

Rejected. The methods of a sheet take the name of a style or a Hash of its attributes, and resolve it to an index when the file is written. A keyword that says index would describe the least common value it takes.

### Option C: `cell_styles:` for a column

Rejected. The format of a column is the format of the `<col>` element: it applies to the cells of the column that have no format of their own. `cell_styles:` gives each cell its format, and a caller would expect the same of a column.

### Option D: `column_style:` (Chosen)

The keyword is formed as `row_style:` is, and it styles the same kind of thing: the element of the column, which is the default for its cells.

## Principles and Rules

1. A keyword that takes a cell format names what it formats:
   `cell_styles:` formats the cells of a row, `row_style:` the row, and `column_style:` a column or a group of columns. The methods of a sheet take no bare `style:` for a cell format.
2. `cell_styles:` takes one style for every cell, or an Array with a style for each cell. `row_style:` and `column_style:` take one style.
3. A style in these keywords is declared: the name of a style that the workbook defines, or a Hash of the attributes of a style. The index of a cell format is taken as well.
4. An element holds the index:
   `style_index` of a cell, a row, and a column is the Integer index of a cell format in the styles of the workbook, or nil. An element has no reader named `style` for it.
5. `Xlsxrb.build` and `Xlsxrb.write` take the same keywords ([ADR 0010](0010-one-dsl-for-built-and-streamed-workbooks.md)).

## Consequences

* `column(1, style: :date)` becomes `column(1, column_style: :date)`, and `group_columns` follows. The old keyword warns for one minor series before it is rejected.
* `Elements::Column#style` is read as `style_index`.
* A call says where its format goes without a look at the documentation: a format for the cells that are written is in `cell_styles:`, and a default for the cells of a row or a column is in `row_style:` or `column_style:`.
* The deprecated `style:` and `styles:` of a row that ADR 0003 kept for one series are gone, and this ADR does not bring them back.
