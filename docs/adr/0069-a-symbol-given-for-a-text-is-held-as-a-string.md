# ADR 0069: A Symbol Given for a Text Is Held as a String

* Status: Accepted
* Date: 2027-01-01
* Deciders: xlsxrb maintainers
* Relevant Components: [`Xlsxrb::Elements`](../../lib/xlsxrb/elements.rb), [`Xlsxrb::DslHelpers`](../../lib/xlsxrb/dsl_helpers.rb), [`Xlsxrb::WorksheetBuilder`](../../lib/xlsxrb/worksheet_builder.rb), [`Xlsxrb::StreamWriter`](../../lib/xlsxrb/stream_writer.rb)

---

## Context

A Symbol stands for a value of a closed set in this library ([ADR 0040](0040-enumeration-values-spell-out-the-words-that-ooxml-shortens.md)). Callers also have Symbols where a text is taken: the names of the columns of a database, or the keys of a Hash. In 0.5.0 a Symbol given for a text had one of three results, and nothing told a caller which one:

| Result | Example |
|---|---|
| A String is held | `comment("A1", "text", author: :me)` |
| The Symbol is held | `table("A1:B3", columns: %w[a b], comment: :note)` |
| `ArgumentError` | `row([:total])`, `header_footer(odd_header: :title)` |

A held Symbol is written as its text and read as a String, so the workbook is not equal to itself after it was written and loaded. A rule is needed before 1.0, because each of the three can only be replaced with a break for some callers.

Some texts are not in the caller's words. `"SHA-512"`, `"en-US"`, and `"0.00"` are fixed by Excel or by the specification. A Symbol for one of these looks like a value of an enumeration of the library, and `:sha_512` or `:en_us` is what a caller would expect of it.

## Options Considered

### Option A: Reject a Symbol wherever a text is taken

Rejected. The names of sheets, styles, and columns, the references of cells, and the texts of comments take one, and code that passes them would stop for no gain: the text that is meant is not in doubt.

### Option B: Hold the Symbol

Rejected. A reader would return either a String or a Symbol for one attribute, depending on whether the workbook was built or loaded, and the two would not be equal.

### Option C: Hold a String in all places

Rejected for the words that Excel or the specification fixes. `:"0.00"` would be taken and `:percent` would become the format `"percent"`, which Excel does not open. Symbols with a meaning of their own could not be added there later without changing what a call means.

### Option D: Hold a String where the words are the caller's, and keep the fixed words apart (Selected)

What is rejected can be taken later without breaking a caller. What is taken cannot be rejected later without one.

## Principles and Rules

1. A Symbol given where a text in the caller's words is taken is held as the String of the same letters. This holds for the methods of the builders and for `new` and `with` of the value objects, for the value of a cell, and for a formula.
2. A reader returns a String for such a text, whatever it was given as.
3. Where Excel or the specification fixes the words, a Symbol is not turned into the String of the same letters. These are:
   * number formats
   * colors, which take the names of colors as Symbols, such as `:red`
   * the code of an error value
   * the names of hash algorithms, and the character set of a password
   * languages
   * the names of table styles and of pivot table styles, also of a style that the caller made
   * the scope of a defined name, where `:workbook` and `:sheet` have a meaning
   * the content type of an image, the provider of the author of a threaded comment, and the names of the adjust values of a shape
4. The extension of an image takes a Symbol or a String of its closed set.
5. Where both kinds of words are found, the names are the caller's: the names of cell styles, of defined names, and of fonts.
6. Bytes, passwords, and a String that a file has in the place of a number are no texts, and a Symbol is rejected for them.

## Consequences

* `row([:total])` writes a text, as `row(["total"])` does.
* A workbook that is built with Symbols is equal to itself after it was written and loaded.
* Places that held a Symbol before, and places of rule 3 that took one, change with a minor release, after a warning.
