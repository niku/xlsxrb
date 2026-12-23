# ADR 0035: Row Iteration Options Belong to the Iteration

* Status: Accepted
* Date: 2026-12-23
* Deciders: xlsxrb maintainers

---

## Context

A worksheet file stores only the rows and cells that have content or formatting. Three options change what iterating a sheet yields, without changing what the sheet holds:

| Option | Effect on iteration |
| :--- | :--- |
| `trim_empty_rows` | Leaves out the empty rows at the end of the sheet |
| `pad_empty_rows` | Yields an empty row for each row index the sheet skips |
| `pad_empty_cells` | Yields an empty cell for each column a row skips |

They could be given in three kinds of place:

1. To the entry points `Xlsxrb.load` and `Xlsxrb.read`.
2. To `Elements::Worksheet.new`, and through it to `with`.
3. To the methods that iterate (`each`, `each_row`, `each_cell`, `each_row_values`) on `Elements::Worksheet` and `StreamSheet`.

An option given in the first two places was stored on the sheet and used as the default of the third. The stored value was public state: `trim_empty_rows?`, `pad_empty_rows?`, and `pad_empty_cells?` on both sheet classes, `pad_empty_cells?` on `StreamRow`, and three keys in `Elements::Worksheet#to_h`, `with`, and pattern matching.

On `Elements::Worksheet`, which is a value object ([ADR 0019](0019-immutable-frozen-classes-for-elements.md)), the stored options behaved unlike every other attribute:

* They applied to `each` and to everything built on it, including `Enumerable`, and did not apply to `rows`, `row_at`, or `[]`. A sheet that holds rows 0 and 3 and an empty row 5, loaded with `trim_empty_rows: true, pad_empty_rows: true`, had a `rows.size` of 3 and a `count` of 4. Under `pad_empty_cells: true`, `sheet.first` had more cells than `sheet.rows.first`.
* `==` and `hash` did not look at them. Two worksheets that compared equal yielded different rows. Comparing them instead would make two loads of one file unequal, and a workbook unequal to itself after it is written and loaded, because a file does not store them.
* They were attributes that no file has, that `Xlsxrb.build` cannot set, and that `Xlsxrb.write` ignores.
* A method that received a worksheet could not tell what `each` yields without asking three predicates.

On `StreamSheet` the options could be given to `Xlsxrb.read` and to each iteration method, where the value given to the method took precedence. `StreamSheet#load` passed the stored options on to the worksheet it returned. A `StreamSheet` is not compared by value and has no `rows`, so the differences listed above did not occur there.

In Ruby an option that shapes iteration is given to the call that iterates: `IO#each_line(chomp: true)`, `String#each_line(chomp: true)`. `File.open` does not take `chomp:`. `Xlsxrb.load` and `Xlsxrb.read` return or yield sheets, as `File.open` returns or yields a file; the sheet methods are the calls that iterate.

## Options Considered

### Option A: Keep the stored defaults

Rejected. The differences between `each` and `rows`, and between equal worksheets, remain, and a caller keeps three places to learn.

### Option B: Make the stored options part of a worksheet's value

Compare them in `==` and `hash`.

Rejected. A worksheet would then differ from the one read back from the file it was written to, which breaks `Read(Write(X)) = X`. The options describe a reader's preference, not the workbook.

### Option C: Apply the options to the data when loading

`Xlsxrb.load(source, pad_empty_rows: true)` would create the missing rows and cells, and `trim_empty_rows: true` would drop rows, so that `rows`, `[]`, and `each` agree.

Rejected. The loaded workbook would no longer be the one in the file: writing it back adds or removes rows, and a trailing row without cells can carry a height or a style. Padding at load time also allocates in proportion to the gaps: one cell in the last row of a sheet would create 1,048,576 rows, which the cell-count limit of [ADR 0018](0018-archive-wide-decompression-and-cell-count-limits.md) does not bound because it counts the cells in the file. Padding during iteration yields one placeholder at a time.

### Option D: Remove them from `Elements::Worksheet` only

Keep the keywords on `Xlsxrb.read` and the stored defaults on `StreamSheet`, on the ground that a stream sheet is a read in progress and not a value.

Rejected. `Xlsxrb.read` and `Xlsxrb.load` would then accept different keywords for the same effect, so code moved from one to the other (the usual step when files grow) has to be rearranged. `StreamSheet#load` would also return a worksheet that iterates differently from the sheet it came from, because the worksheet no longer keeps the options.

This option breaks less code, and nothing was wrong with the streaming side on its own. It lost to the agreement of the two entry points.

### Option E: Give the options only to the methods that iterate (Chosen)

The iteration methods of both sheet classes already take the three options with the same meaning. They become the only place.

### Option F: A separate view object

A method such as `sheet.rows_view(pad_empty_cells: true)` that returns an object to iterate.

Rejected. `each_row` without a block already returns an `Enumerator`, which is that object: `sheet.each_row(pad_empty_cells: true).lazy`, `.each_slice(1000)`, `.first(10)`.

## Principles and Rules

1. The options are arguments of the iteration:
   `each`, `each_row`, `each_cell`, and `each_row_values` on `Elements::Worksheet` and `StreamSheet` take `trim_empty_rows:`, `pad_empty_rows:`, and `pad_empty_cells:`. Each defaults to `false`. They mean the same on both classes, so the same call gives the same rows from a loaded sheet and from a streamed one.
2. Entry points do not take them:
   `Xlsxrb.load` and `Xlsxrb.read` have no `trim_empty_rows:`, `pad_empty_rows:`, or `pad_empty_cells:` keyword.
3. No object stores or reports them:
   They are not attributes of `Elements::Worksheet` (constructor, `with`, `to_h`, pattern matching), and `Elements::Worksheet`, `StreamSheet`, and `StreamRow` have no predicates for them. A worksheet returned by `StreamSheet#load` is the same as one returned by `Xlsxrb.load`.
4. A worksheet yields what it holds unless the call says otherwise:
   `rows`, lookups by position, and iteration without options give the rows and cells of the sheet. Two worksheets that are `==` yield the same rows for the same call.
5. Type casting is not one of these options:
   `type_cast:` is about the value of a cell, not about which rows and cells an iteration yields. This ADR does not decide where it is given.
6. Transition:
   The entry-point keywords, the constructor keywords, and the predicates warn from 0.3.0 and are removed in 0.4.0, following the deprecation policy in [docs/ARCHITECTURE.md](../ARCHITECTURE.md). No 0.2.x release gives the warnings, so the removal waits for the minor release after the one that first gives them.

## Consequences

* `Xlsxrb.load(source, pad_empty_cells: true)` becomes `Xlsxrb.load(source)` with `sheet.each_row(pad_empty_cells: true)` where the rows are read, and the same for `Xlsxrb.read`. The call that works on 0.4.0 also works on 0.3.x.
* Code that iterates one sheet in several places repeats the options, or keeps them in a `Hash` and passes it with `**`.
* `Enumerable` methods called on a sheet (`sheet.map`, `sheet.first`, `sheet.count`) iterate without options. With options they are called on the `Enumerator`: `sheet.each_row(pad_empty_rows: true).map { ... }`.
* `Elements::Worksheet#to_h` and pattern matching lose the three keys. Reading a key of a `Hash` cannot warn, so this part of the change is listed in the upgrade guide only.
* The streaming side changes for the agreement of `Xlsxrb.load` and `Xlsxrb.read` only. Callers of `Xlsxrb.read` move the options without gaining a fix.
