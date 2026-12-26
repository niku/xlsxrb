# ADR 0045: A Shortcut Reader on a Worksheet Has a Writer of the Same Name

* Status: Accepted
* Date: 2026-12-27
* Deciders: xlsxrb maintainers
* Relevant Components: [`Xlsxrb::Elements::Worksheet`](../../lib/xlsxrb/elements/worksheet.rb), [`Xlsxrb::StreamSheet`](../../lib/xlsxrb/stream_sheet.rb), [`Xlsxrb::WorksheetBuilder`](../../lib/xlsxrb/worksheet_builder.rb), [`Xlsxrb::StreamWriter`](../../lib/xlsxrb/stream_writer.rb)

---

## Context

A worksheet holds most of its settings in parts, as the file does: the sheet properties, the page setup, the sheet format, the views. Each part is a value object ([ADR 0037](0037-structured-attributes-of-elements-are-value-objects.md)) with a reader on the worksheet, and a value is read through its part: `sheet.sheet_properties.tab_color`.

Four values can also be read from the worksheet itself: the tab color, the code name, whether the sheet is fitted to a page, and the outline settings. Nothing said why these four have a second reader and the other values of the same part do not. Two questions followed from that.

* When the API was reviewed for the next minor release, the four readers were candidates for removal as duplicates of the readers of the part, and there was no rule to decide by.
* A table had the opposite case: readers directly on the table for values that the table keeps in its style information, next to the reader of the style information. A rule was needed that gives the same answer in both places.

The methods of `Xlsxrb.build` and of a stream are not arranged by part. A sheet takes `tab_color =`, `code_name =`, `fit_to_page =`, and `outline_properties` directly, because the caller thinks of them as settings of the sheet. The builder and the reader are meant to use the same names ([ADR 0004](0004-zero-based-indexing-and-builder-reader-symmetry.md)).

## Options Considered

### Option A: No shortcut readers

Every value is read through its part only.

Not selected. A caller who wrote `sheet.tab_color = "FF0000"` would not find the value under the name it was written with, and would have to learn in which part the file keeps it. The names of the builder and the reader would differ for exactly the settings that are written most directly.

### Option B: A shortcut reader for every value of every part

Not selected. A worksheet would carry the readers of all its parts, each value would have two readers, and every value added to a part would add a method to the worksheet. A reader on the worksheet would no longer say anything about where a value is written.

### Option C: Shortcut readers chosen case by case

A value gets a second reader when it is judged to be read often.

Not selected. This is what produced the four readers, and it gives no answer when the next one is proposed or an existing one is questioned.

### Option D: A shortcut reader where the sheet has a writer of the same name

Selected. The names a caller writes with are the names the caller reads with, and the question whether a shortcut belongs on the worksheet is answered by looking at the methods of the sheet in `Xlsxrb.build`.

## Principles and Rules

1. A value is read through the part that holds it. That reader is always there, whether or not the value has a shortcut.
2. A worksheet has a shortcut reader for a value of one of its parts when the sheet in `Xlsxrb.build` and in a stream has a method of the same name that writes that value. A writer `name =` of a boolean value has the reader `name?`.
3. A value without such a writer has no shortcut reader on the worksheet, however often it is read.
4. A shortcut reads its value from the part and holds none of its own. The two cannot disagree, and `to_h` and equality of the worksheet are those of its parts.
5. A worksheet loaded from a file and a sheet read from a stream have the same shortcut readers.
6. A shortcut reader that has no writer of its name is behind this rule, not an exception to it. It is not removed by this ADR; removing a reader goes through the deprecation policy. The same holds for a writer whose value has no shortcut yet.

## Consequences

* The readers of the tab color, the code name, the fit-to-page setting, and the outline settings stay on the worksheet, next to the readers of the sheet properties that hold them.
* Adding a method to the sheet of the builder that writes a value of a part also adds the shortcut reader of that name to the worksheet and to the sheet of a stream; adding a value to a part does not.
* A setting that the builder takes only inside the keywords of a part, as it takes the values of the sheet format or of the page setup, is read through the part.
* A caller can write a setting and read it back under one name without knowing the part, and a caller who knows the file format finds every value under its part.
