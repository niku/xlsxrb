# ADR 0044: Structured Attributes Are Value Objects, and Their Collections Are Arrays

* Status: Superseded by [ADR 0057](0057-to-h-of-a-value-object-is-taken-by-the-method-that-makes-it.md)
* Date: 2026-12-27
* Deciders: xlsxrb maintainers
* Supersedes: [ADR 0037](0037-structured-attributes-of-elements-are-value-objects.md)
* Relevant Components: [`Xlsxrb::Elements::Hyperlink`](../../lib/xlsxrb/elements/types.rb), [`Xlsxrb::Elements::Worksheet`](../../lib/xlsxrb/elements/worksheet.rb), [`Xlsxrb::StreamSheet`](../../lib/xlsxrb/stream_sheet.rb), [`Xlsxrb::WorksheetBuilder`](../../lib/xlsxrb/worksheet_builder.rb), [`Xlsxrb::StreamWriter`](../../lib/xlsxrb/stream_writer.rb)

---

## Context

[ADR 0037](0037-structured-attributes-of-elements-are-value-objects.md) made each attribute that has named parts a value object, and left a `Hash` as an attribute only "where its keys are data". Its rule 2 named four such attributes: hyperlinks by cell reference, custom properties by name, filter columns by column index, and the parts of a file that xlsxrb does not model.

The hyperlinks of a worksheet did not fit that rule as the other three do:

* A worksheet holds its comments, threaded comments, data validations, conditional formats, and tables as Arrays of value objects, and each of them holds the cell or range it is on (`ref` or `sqref`). The hyperlinks alone were a `Hash` from a reference to an `Elements::Hyperlink` that did not know its reference. A caller that iterated got pairs, and a hyperlink that was passed on had lost its place.
* The key is not always a cell. A hyperlink can be on a range such as `B1:C1`, so `hyperlinks["B1"]` does not find the hyperlink that covers `B1`. The `Hash` suggests a lookup by cell that it does not do.
* In the file the reference is an attribute of `<hyperlink>`, as it is of `<comment>` and `<dataValidation>`. Two `<hyperlink>` elements can have the same reference, and a `Hash` keeps one of them.

The other three attributes are different. The name of a custom property and the column index of a filter column identify the entry and are unique in the file, and the unmodeled parts are kept under the names xlsxrb found them by.

This ADR changes rule 2 for hyperlinks and restates the other rules of ADR 0037, which stay in force.

## Options Considered

### Option A: Keep the Hash and add the reference to each hyperlink

Rejected. The reference would be in two places, the key and the hyperlink, and a caller could make them disagree. Iterating would still give pairs, and `hyperlinks` would still be the one collection of a worksheet that is not an Array.

### Option B: An Array of hyperlinks, without a Hash

Rejected. Reading the hyperlink of a given reference is a common use of the collection, and every caller that has the `Hash` would build it again from the Array.

### Option C: Hashes for the other collections too

Rejected. Comments, data validations, and conditional formats do not have one key: a range, a list of ranges in one `sqref`, and several threaded comments on one cell are all in use.

### Option D: An Array of hyperlinks that hold their reference, and a reader that gives them by reference (Chosen)

The hyperlinks are an Array, as the other collections are, and each hyperlink holds its reference. A second reader returns the same hyperlinks as a `Hash` by reference, and its name says what the key is.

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
   The `Hash` becomes the value object. A `Hash` with an unknown key and a value of any other kind raise `ArgumentError`. The methods of `Xlsxrb.build` and `Xlsxrb.write` keep their own options and produce the same value objects.
6. Built and loaded workbooks agree:
   The value object of a built workbook equals the one read back from the file ([ADR 0010](0010-one-dsl-for-built-and-streamed-workbooks.md)).
7. `to_h` gives a nested value object as a `Hash`:
   The `Hash` has the form that the constructor of the holder takes, so an element made from the `to_h` of another is equal to it.
8. The rules are applied to one group of attributes at a time:
   An attribute that still returns a `Hash`, or a collection that is still a `Hash`, lags behind these rules and is not an exception to them. A reader named by rule 4 is added before the collection changes, so that a caller can move to it first.

## Consequences

* `worksheet.hyperlinks["A1"]` becomes `worksheet.hyperlinks_by_ref["A1"]`, or `worksheet.hyperlink("A1")`. Iterating the hyperlinks gives each hyperlink, and its reference is read from it.
* The sheet that is being built or streamed, the built worksheet, and the worksheet read from a file all have the reader by reference, so that a caller reads them the same way ([ADR 0010](0010-one-dsl-for-built-and-streamed-workbooks.md)).
* A hyperlink that a worksheet holds knows its reference. A worksheet gives the reference to a hyperlink that is handed to it without one.
* Once the reference is one of the attributes of a hyperlink, two hyperlinks with the same target on different cells are no longer equal, and `to_h` of a hyperlink has the reference.
* The consequences of ADR 0037 for the sides of a border and the groups that followed them are unchanged.
