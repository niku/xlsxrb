# ADR 0068: A Line That Is Switched Off Keeps Its Other Settings

* Status: Accepted
* Date: 2027-01-01
* Deciders: xlsxrb maintainers
* Supersedes: [ADR 0046](0046-parts-are-written-with-nested-keywords.md)
* Relevant Components: [`Xlsxrb::DslHelpers`](../../lib/xlsxrb/dsl_helpers.rb), [`Xlsxrb::WorksheetBuilder`](../../lib/xlsxrb/worksheet_builder.rb), [`Xlsxrb::StreamWriter`](../../lib/xlsxrb/stream_writer.rb), [`Xlsxrb::ChartBuilder`](../../lib/xlsxrb/chart_builder.rb)

---

## Context

[ADR 0046](0046-parts-are-written-with-nested-keywords.md) gave each part of a drawing and of a chart one nested keyword. Its rule 3 said that `none: true`, which switches a part off, is not given together with another key of the part.

A file says more about such a line. Excel saves a scatter chart without lines as `<a:ln w="28575" cap="rnd"><a:noFill/><a:round/></a:ln>`: the line has no paint, and it has a width, a cap, and a join, which it shows again when it gets a color. Of the settings of `a:ln`, only the paint is a choice of which one is given. A reader of such a chart returns `line` with `none: true` and the width, as ADR 0048 asks, and `chart(**chart.to_h)` raised for it, against rule 8 of [ADR 0061](0061-to-h-of-a-value-object-is-taken-by-the-method-that-makes-it.md).

This ADR restates the rules of ADR 0046 and changes rule 3.

## Options Considered

### Option A: Leave the other settings out when a line with `none: true` is read

Rejected. The value object would not say what the file has ([ADR 0048](0048-drawingml-value-objects.md)), and the line would be written without its width.

### Option B: Take the other settings and leave them out without a word

Rejected. A value that is given is written or rejected ([ADR 0053](0053-a-value-that-is-given-is-written-or-rejected.md)).

### Option C: Take every setting of a line but its color next to `none: true`, and write them (Selected)

The color and `none: true` are two answers to one question, as two kinds of a fill are, and are still rejected together.

The options that ADR 0046 weighed for the form of the keywords themselves are in that ADR: flat keywords with a prefix, flat keywords for the common cases next to nested ones, and a builder object for each part. They lost for the reasons given there, which still hold.

## Principles and Rules

1. A part is one nested keyword named after the part:
   The line of a holder is `line: {}` and its fill is `fill: {}`. The same holds for the other parts of a drawing or a chart: a marker, an axis, a plot area, and the text body, the paragraph, and the font of a shape. A setting of a part is a key of its Hash, without the name of the part as a prefix: `line: { color:, width:, dash: }`, not `line_color:`, `line_width:`, `line_dash:`.
2. The Hash of a part is the same wherever the part appears:
   `line:` of an image, of a shape, and of a chart series take the same keys with the same meaning, and a part inside a part nests in the same way (`marker: { line: { color: } }`).
3. A part that is switched off is `none: true`:
   `line: { none: true }` and `fill: { none: true }` write that the holder has no line or no fill. `none: true` of a line is not given together with `color:`. The other settings of the line are taken with it, and are written and read.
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
* Two kinds of fill, and `none: true` with a color, are errors.
* A line of a shape without paint is read with its width, its dash, and its other settings. They were left out.
* A call is longer for a single setting: `line: { color: "FF0000" }` where it was `line_color: "FF0000"`.
* Until every holder follows, a key of a part can be valid for one holder and rejected as not available for another.
