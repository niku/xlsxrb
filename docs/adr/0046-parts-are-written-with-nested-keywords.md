# ADR 0046: Parts Are Written With Nested Keywords

* Status: Superseded by [ADR 0068](0068-a-line-that-is-switched-off-keeps-its-other-settings.md)
* Date: 2026-12-27
* Deciders: xlsxrb maintainers
* Relevant Components: [`Xlsxrb::DslHelpers`](../../lib/xlsxrb/dsl_helpers.rb), [`Xlsxrb::WorksheetBuilder`](../../lib/xlsxrb/worksheet_builder.rb), [`Xlsxrb::StreamWriter`](../../lib/xlsxrb/stream_writer.rb), [`Xlsxrb::ChartBuilder`](../../lib/xlsxrb/chart_builder.rb)

---

## Context

A drawing and a chart are made of parts. A shape has a line, a fill, a text body, paragraphs, and fonts; an image has a line; a chart has a plot area, axes, a legend, series, and markers, and most of these have a line and a fill of their own. In the file each part is one element (`a:ln`, the choice of fill elements, `a:bodyPr`, `c:marker`), and the same element appears under every holder that has the part.

The keywords gave a part as a row of flat keywords with a prefix: `line_color`, `line_width`, `line_dash`, `no_line`, `fill_color`, `fill_alpha`, `no_fill`, `gradient_fill`, `pattern_fill`, `marker_fill`, `marker_line_color`, `plot_area_fill_color`, `text_font`, `text_insets`. A survey of these keywords found that:

* The same part had different keywords under different holders. A shape took fourteen keywords for its line, an image two, a chart series five, and a legend three, with nothing to say which were missing by design and which by omission.
* A part of a part doubled the prefix (`marker_line_color`, `plot_area_line_width`), and the fill of an axis was `fill` where every other part said `fill_color`.
* A fill is one of four kinds in the file, and the flat keywords could give several at once. `no_fill: true` with `fill_color:` wrote no fill and `fill_color:` with `gradient_fill:` wrote the color, without an error.
* The opacity of a color was a neighboring keyword on a shape (`fill_alpha`) and a transform inside the color on a chart.
* A chart part ignored a keyword it did not know, so `title: { no_line: true }` wrote a line.

[ADR 0037](0037-structured-attributes-of-elements-are-value-objects.md) reads a structured attribute as one value object. The keywords that write it were still spread over the holder.

## Options Considered

### Option A: Keep the flat keywords and complete them

Each holder could be given every prefixed keyword of each of its parts.

Rejected. A shape alone would have more than a hundred keywords, the prefixes of nested parts would grow (`marker_line_custom_dash`), and the keywords of a holder would still not show which of them belong together. The rule that a fill has one kind could only be stated as a list of pairs that conflict.

### Option B: Keep the flat keywords for the common cases and add nested keywords for the rest

`line_color:` and `fill_color:` are what most calls use. They could stay next to `line: {}` and `fill: {}`.

Rejected. Every part would have two spellings for its most used settings, each call would have to be checked for both, and a reader of the workbook would need two readers for the same value. [ADR 0039](0039-names-spell-out-the-words-that-ooxml-shortens.md) keeps one name for one thing.

### Option C: A builder object with methods for each part

A block could configure a part: `shape { |sh| sh.line.width = 1.5 }`.

Rejected as the only form. A workbook is also described by data that a program assembles, and a Hash can be built, merged, and passed on where a block cannot. The builders that exist (`ChartBuilder`, `StyleBuilder`) take the same nested Hashes.

### Option D: One nested keyword for each part (Selected)

A part is given as one keyword named after the part, whose value is a Hash of the settings of that part. The Hash of a part is the same under every holder.

## Principles and Rules

1. A part is one nested keyword named after the part:
   The line of a holder is `line: {}` and its fill is `fill: {}`. The same holds for the other parts of a drawing or a chart: a marker, an axis, a plot area, and the text body, the paragraph, and the font of a shape. A setting of a part is a key of its Hash, without the name of the part as a prefix: `line: { color:, width:, dash: }`, not `line_color:`, `line_width:`, `line_dash:`.
2. The Hash of a part is the same wherever the part appears:
   `line:` of an image, of a shape, and of a chart series take the same keys with the same meaning, and a part inside a part nests in the same way (`marker: { line: { color: } }`).
3. A part that is switched off is `none: true`:
   `line: { none: true }` and `fill: { none: true }` write that the holder has no line or no fill. `none: true` is not given together with another key of the part.
4. A fill has exactly one kind:
   `fill:` takes one of `color:`, `none:`, `gradient:`, and `pattern:`. More than one raises `ArgumentError`.
5. What belongs to a color is inside the color:
   A color is a String or a Hash, and its opacity and its transforms are keys of that Hash (`color: { rgb: "FF0000", alpha: 50 }`).
6. A holder takes every key of a part it has, and rejects a part it does not have:
   A holder with a line takes all the keys of `line:`, and a holder with a fill all four kinds. A holder without a fill, such as an image or a gridline, raises `ArgumentError` for `fill:`.
7. A key is checked where it is given:
   An unknown key, a value of the wrong kind, and a number outside its range raise `ArgumentError`, and the message names the key by its path, as in `line: { width: }`. Numbers are in the units of [ADR 0047](0047-units-of-drawing-and-chart-numbers.md) and enumerated values are canonical Symbols ([ADR 0040](0040-enumeration-values-spell-out-the-words-that-ooxml-shortens.md)).
8. The value object of a part is what its keyword takes:
   A holder returns a part as the value object of [ADR 0048](0048-drawingml-value-objects.md), and the keyword takes that object in place of the Hash.
9. A flat keyword and the nested keyword that replaces it are not given together:
   Giving both raises `ArgumentError`. A flat keyword warns for one minor series before it is rejected.
10. A holder that does not follow these rules yet is behind, not exempt:
    Where a holder cannot write a key of a part yet, it raises `ArgumentError` that says so; it does not take the key and drop it.

## Consequences

* A call names a part once: `shape(preset: :rect, line: { color: "FF0000", width: 1.5 }, fill: { none: true })`.
* A line or a fill written for one holder can be given to another, and the documentation of a part is written once.
* Two kinds of fill, and `none: true` with another setting, are errors where they were resolved without notice.
* The flat keywords warn and then leave, so every call that gives a line or a fill to a shape, an image, or a chart changes its spelling once.
* A call is longer for a single setting: `line: { color: "FF0000" }` where it was `line_color: "FF0000"`.
* Until every holder follows, a key of a part can be valid for one holder and rejected as not available for another.
