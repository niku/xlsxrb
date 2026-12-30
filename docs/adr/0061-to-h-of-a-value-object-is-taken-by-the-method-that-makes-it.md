# ADR 0061: `to_h` of a Value Object Is Taken by the Method That Makes It

* Status: Accepted
* Date: 2026-12-30
* Deciders: xlsxrb maintainers
* Supersedes: [ADR 0057](0057-to-h-of-a-value-object-is-taken-by-the-method-that-makes-it.md)
* Relevant Components: [`Xlsxrb::Elements`](../../lib/xlsxrb/elements.rb), [`Xlsxrb::WorksheetBuilder`](../../lib/xlsxrb/worksheet_builder.rb), [`Xlsxrb::StreamWriter`](../../lib/xlsxrb/stream_writer.rb)

---

## Context

[ADR 0044](0044-structured-attributes-are-value-objects-and-their-collections-are-arrays.md) made each attribute with named parts a value object and each collection of them an Array. Its rule 7 says what `to_h` of an element is for: the constructor of the element takes it. It says nothing about the methods of `Xlsxrb.build` and `Xlsxrb.write`, to which rule 5 leaves "their own options".

Copying a part of a workbook that was read into one that is written is the common use of both sides: a program reads the shapes, charts, or conditional formats of a template and gives them to a stream. In 0.3.x that failed in ways that the caller could not foresee:

* An element that was read held other keys than the method takes. A shape that was read had `line_dash: "dashDot"`, and `shape` takes `line: { dash: :dash_dot }`.
* An element had parts that the method did not know, such as the `id` of a shape and the `filename` of an image, and raised for them.
* The same part had one form in a built workbook and another one in a workbook that was read, so that a program that worked with the first failed with the second.

ADR 0057 added rule 8 for this to the rules of ADR 0044. Its rule 6 says that a built, a streamed, and a loaded workbook agree. A chart of a stream does not: a chart holds the values of the cells that it names, and a stream does not keep the cells that it has written, so its charts are written without these values. Excel and LibreOffice read them from the cells. To keep the cells for the charts was weighed and not chosen, because the memory of a stream would grow with its rows ([ADR 0055](0055-streamed-shared-strings-are-held-in-bounded-memory.md)).

This ADR restates the rules of ADR 0057, and rule 6 names this difference.

## Options Considered

### Option A: Leave the options of the methods apart from the attributes

Rejected. A caller has to translate each part, and the translation is the table of two sets of names that the names of [ADR 0048](0048-drawingml-value-objects.md) had made one.

### Option B: The methods take the value object itself, and nothing is said about `to_h`

Rejected as the only way. A caller who copies a part mostly changes something of it, such as its place, and gives other keywords next to it. With an object and keywords together, each method needs a rule for which of the two wins. `hyperlink` and `comment` take the object, and raise when a keyword next to it differs from what it holds.

### Option C: A method that copies a part to another sheet

Rejected. It is a second way to make each part, and it cannot be combined with the options of the first one.

### Option D: The method that makes a part takes its `to_h` as keywords (Chosen)

`s.shape(**shape.to_h)` makes the shape again, and `s.shape(**shape.to_h, from_row: 10)` makes it in another place. Ruby gives the later of two equal keywords, so no rule of its own is needed.

## Principles and Rules

1. An attribute with named parts is a value object:
   Its class is in `Xlsxrb::Elements` and behaves as every element does: frozen, equal by value, with `with`, `to_h`, pattern matching, and a reader for each part.
2. A `Hash` is an attribute only where its keys identify the entries and are not one of their parts:
   Custom properties by name, filter columns by column index, and the parts of a file that xlsxrb does not model (`unmapped_data`).
3. A collection of value objects is an Array, and each member holds what places it:
   A hyperlink holds the reference of its cell or range (`ref`), as a comment and a data validation do. The hyperlinks of a worksheet are an Array of them.
4. A reader that returns the members of a collection by one of their attributes is named for that attribute:
   `hyperlinks_by_ref` returns a `Hash` from a reference to the hyperlink on it. It is made from the collection and is not a second place to hold the reference. Where two members have the same reference, it has the later one.
5. A constructor takes the value object, a `Hash` of its keywords, or `nil`:
   The `Hash` becomes the value object. A `Hash` with an unknown key and a value of any other kind raise `ArgumentError`. The same holds for a part that a method of `Xlsxrb.build` and `Xlsxrb.write` takes. A value that a file holds and xlsxrb does not know is kept as it was read and does not make reading fail.
6. Built, streamed, and loaded workbooks agree:
   The value object of a built workbook equals the one read back from the file ([ADR 0058](0058-one-dsl-for-built-and-streamed-workbooks.md)), and that of a file that was streamed equals both. The values of cells that a chart holds are the exception: `values_cache` and the other caches of a series of a streamed chart are nil when the file is read.
7. `to_h` gives a nested value object as a `Hash`:
   The `Hash` has the form that the constructor of the holder takes, so an element made from the `to_h` of another is equal to it.
8. The method of a sheet that makes a part from keywords takes the `to_h` of the value object that a workbook holds for it:
   The part it makes is equal to the one the Hash came from, in `Xlsxrb.build` and in a stream, whether that one was built or read from a file.
   What the method takes by position is given by position, also when the Hash has it: the data of an image is.
9. The rules are applied to one group of attributes at a time:
   An attribute that still returns a `Hash`, or a collection that is still a `Hash`, lags behind these rules and is not an exception to them. A reader named by rule 4 is added before the collection changes, so that a caller can move to it first.

## What Rule 8 Does Not Cover

* What the workbook holds beside the part. The index of a format, such as `differential_format_id`, belongs to the styles of the workbook that was read, and another workbook does not have that format.
* A number that another part has. The `id` of a table is its own in the workbook, and that of a drawing in the sheet. The part gets another one when the number is taken.
* The name of the file of an image. The workbook that is written counts its images; the extension is that of the format.
* The place of a part whose method takes it by position. `hyperlink`, `comment`, and `threaded_comment` take the cell first, and `protected_range` and `ignored_error` take the range. `hyperlink` and `comment` take the value object after the cell.
* A value that xlsxrb does not write or that Excel does not open. It was kept when the file was read, and the method raises for it as for any other call ([ADR 0051](0051-input-excel-cannot-open-is-rejected-where-it-is-given.md), [ADR 0053](0053-a-value-that-is-given-is-written-or-rejected.md)).
* What a file holds of a drawing, a chart, or a pivot table and the element does not. It is written with the element that was read as long as that one is not changed ([ADR 0056](0056-unchanged-drawings-charts-and-pivot-tables-are-written-as-read.md)), and is not in its `to_h`.

## Consequences

* `worksheet.hyperlinks["A1"]` becomes `worksheet.hyperlinks_by_ref["A1"]`, or `worksheet.hyperlink("A1")`. Iterating the hyperlinks gives each hyperlink, and its reference is read from it.
* The sheet that is being built or streamed, the built worksheet, and the worksheet read from a file all have the reader by reference, so that a caller reads them the same way ([ADR 0058](0058-one-dsl-for-built-and-streamed-workbooks.md)).
* A hyperlink that a worksheet holds knows its reference. A worksheet gives the reference to a hyperlink that is handed to it without one.
* Two hyperlinks with the same target on different cells are not equal, and `to_h` of a hyperlink has the reference.
* An attribute that is added to an element is added to its method in the same change, and a test that goes through the members of the element finds one that was forgotten.
* The consequences of ADR 0037 for the sides of a border and the groups that followed them are unchanged.
