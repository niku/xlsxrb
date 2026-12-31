# ADR 0067: A Table and a Chart Have the Look That They Are Written With

* Status: Accepted
* Date: 2026-12-31
* Deciders: xlsxrb maintainers
* Relevant Components: [`Xlsxrb::Elements::Table`](../../lib/xlsxrb/elements/table.rb), [`Xlsxrb::Elements::Chart`](../../lib/xlsxrb/elements/chart.rb)

---

## Context

A table and a chart that are made with `Elements::Table.new` and `Elements::Chart.new` get what the caller did not give when they are written. Until 0.4.8 three readers returned nil for two different looks:

| Call | Reader | File |
|---|---|---|
| `Table.new(ref:, columns:)` | `style_info` and `auto_filter` are nil | Default style, filter |
| `Table.new(ref:, columns:, id: 1)` | The same | No style, no filter |
| `Chart.new(type: :line)` | `legend` is nil | Legend at the right |
| `Chart.new(type: :line, legend: false)` | The same | No legend |

A number, which names a table in the file, changed how the table looks. This came from the readers: a table of a file has an id, and one without a style in the file must not get one. And a caller who reads nil could not tell whether the chart has a legend.

`data_labels` of a chart series returns nil in two cases as well: for a series that shows the labels of its chart, and for one with `false`. What the first shows depends on the chart, so the series alone cannot answer.

## Options Considered

### Option A: `new` gives these three their default (Selected)

What is read is what is written. The id has no influence on the look. The files of charts stay the same, and those of tables change for one case, which 0.4.8 warns about.

### Option B: `new` gives everything that the builders give

The axes, the place on the sheet, the grouping, and the names would be there too, so a made object would be nearer to a loaded one. Rejected. It would not be equal to it either: the cached values of a series come from the cells, and names and numbers from the other elements of the sheet. Defaults that belong to a type would stay when `with(type:)` changes it. The value of nil has one look for each of these attributes, so nobody is misled by it.

### Option C: Describe it, and change nothing

Rejected. The look of a table would depend on its id in 1.0.

## Principles and Rules

1. `Elements::Table.new` without `style_info:` has the style that Excel gives a new table, and without `auto_filter:` a filter on its range. `id:` changes neither.
   A table without a header row has no filter by default, as Excel has none there, and gets one when `with` gives it a header row.
2. `Elements::Chart.new` without `legend:` has a legend at the right.
3. `false` for one of the three is an element without it, and the reader returns nil. nil is the same as not given, also in `with`.
4. What a file does not have is not added when it is loaded. `to_h` of a loaded table or chart has `false` for it, so an object made from this Hash is equal to the loaded one.
5. An attribute whose nil has one look stays nil until the element is written, such as the axes of a chart and the name of a table.

## Consequences

* `with(style_info: nil)` and `with(auto_filter: nil)` of a loaded table give the default. They took the style and the filter away. `false` does so in all versions.
* `==` and `to_h` see the defaults: a chart without `legend:` is equal to one with a legend at the right.
* A style that is given without a name still depends on the id: the table gets the name of the default style without an id, and shows no style with one. A file can hold such a style, so a loaded table has to keep it.
