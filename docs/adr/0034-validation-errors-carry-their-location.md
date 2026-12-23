# ADR 0034: Validation Errors Are Value Objects That Carry Their Location

* Status: Accepted
* Date: 2026-12-23
* Deciders: xlsxrb maintainers

---

## Context

`errors` on `Elements::Workbook`, `Elements::Worksheet`, `Elements::Row`, `Elements::Column`, and `Elements::Cell` returned an `Array` of `String`. `Elements::Workbook#errors` walks the whole workbook ([ADR 0023](0023-workbook-write-serialization-and-on-demand-validation.md)) and wrote where each error was found into the text:

```
Sheet "Data" (index 0): row 4, column 2: unsupported value type: Symbol (:a) — supported types: ...
```

Text is enough to print. It is not enough for a caller that acts on an error: one that marks the cell in its own interface, groups the errors by sheet, tells the person who uploaded a file which cell to correct, or ignores the errors of a row it is about to drop. Such a caller had to parse the text, and the text cannot be parsed reliably. The sheet name is written with `String#inspect`, a sheet name may itself contain `"` or `): `, and the same words (`row`, `column`) appear in messages. The format of the prefix was not documented, so code that parsed it depended on wording that any release could change.

The location is known when the error is found. It was converted to text and the structure was discarded.

Libraries that validate a model after it is built return objects rather than text:

| Library | What validation returns | What an entry carries |
| :--- | :--- | :--- |
| Open XML SDK (`OpenXmlValidator`) | A sequence of `ValidationErrorInfo` | `Description`, `Path`, `Part`, `Node`, `ErrorType`, `Id` |
| Active Model (`ActiveModel::Errors`) | A collection of `ActiveModel::Error` | `attribute`, `type`, `message`, `full_message` |
| dry-validation | A message set | `path`, `text` |

## Options Considered

### Option A: Keep an `Array` of `String`

Rejected. Callers that need the location keep parsing text that was never specified.

### Option B: Keep `errors` as strings and add a second reader that returns objects

Rejected. Seven classes answer `errors` (the five element classes, `StreamSheet`, and `StreamRow`), so each would need a second reader for the same fact, against the single canonical API of [ADR 0027](0027-single-canonical-api-and-facade-only-value-object-constructors.md). The strings can be derived from the objects (`errors.map(&:to_s)`); the objects cannot be derived from the strings.

### Option C: Strings that also carry the location

A subclass of `String` with extra readers, or an object that defines `to_str`. Existing code would keep working.

Rejected. A `String` subclass loses its location in every `String` method that returns a new string, and compares equal to a plain `String` that has no location. An object with `to_str` is accepted wherever a `String` is expected, which is a wider claim than "can be printed". Both keep the parsing problem available as the path of least resistance.

### Option D: A value object with the message and the location (Chosen)

`errors` returns an `Array` of `Elements::ValidationError`. Each has the message without its location, the location as attributes, and `to_s` for the text that `errors` returned before.

### Option E: A collection object with its own query methods

An `Errors` class with methods such as `for_sheet(index)` and `full_messages`, as in Active Model.

Rejected. An `Array` of value objects already filters with `select`, `group_by`, and pattern matching. A collection class is a further public class whose methods would have to be kept in step with `Enumerable`.

### Option F: Also give every rule a machine-readable code

Not chosen now. The messages are produced by the same checks that make the builders raise `ArgumentError`, several dozen of them, and none has an identifier. A code for each would be a second public vocabulary to name, document, and keep stable. What callers could not get was the location. A code can be added later as a further attribute without changing the ones decided here.

## Principles and Rules

1. One shape for every `errors`:
   `errors` on `Elements::Workbook`, `Elements::Worksheet`, `Elements::Row`, `Elements::Column`, `Elements::Cell`, `StreamSheet`, and `StreamRow` returns a frozen `Array` of `Elements::ValidationError`. `valid?` is `errors.empty?`, as before.
2. Message and location are separate:
   An error has `message`, the rule that is broken, without a location. It has `sheet_index`, `sheet_name`, `row_index`, and `column_index` for where it was found. Indices are 0-based and are the indices of the sheet, row, column, or cell concerned ([ADR 0026](0026-indexing-conventions-and-sheet-reference-naming.md)). An attribute that does not apply is `nil`: an error about a column has no `row_index`, and an error about the workbook as a whole has none of the four.
3. The location is relative to the object that was asked:
   `Elements::Workbook#errors` gives the sheet of every error inside a sheet, and the row and column of every error inside a row, column, or cell. An element asked directly does not locate itself: `cell.errors` has no `row_index`, because the cell is the place.
4. `to_s` is the text for people:
   `to_s` returns the message preceded by its location, in the wording `errors` used before (`Sheet "Data" (index 0): row 4, column 2: ...`). `puts`, string interpolation, and `Array#join` therefore print what they printed before. Code that needs the place reads the attributes.
5. An error is a value object and is not a `String`:
   It is frozen, compares by its attributes, and supports keyword pattern matching and `with`, like the other `Elements` value objects ([ADR 0019](0019-immutable-frozen-classes-for-elements.md)). It does not define `to_str` and is not equal to a `String`.
6. Constructors accept either form:
   The `errors:` keyword of the element constructors takes `Elements::ValidationError` instances or `String`s. A `String` becomes an error with that message and no location.

## Consequences

* A caller can group, filter, and locate errors without parsing: `workbook.errors.group_by(&:sheet_index)`, or `in { row_index: Integer => row, column_index: Integer => column }`.
* Code that treated an element of `errors` as a `String` (`include?`, `start_with?`, `==` with a `String`, `=~`, `Array#grep` with a `Regexp`) has to call `to_s` or `message` first. `errors.map(&:to_s)` is the `Array` that `errors` returned before, with one difference: an index that is `nil` is left out of the text, where it was printed as an empty place (`row : ...`).
* Two errors with the same message in different places are different objects and are not equal.
* Rules still have no identifier. Telling one rule from another means reading `message`, whose wording is written for people.
* `Xlsxrb::ValidationError`, an exception class that the library never raised, is deprecated and removed in 0.3.0. It is unrelated to `Elements::ValidationError`, which is not an exception.
