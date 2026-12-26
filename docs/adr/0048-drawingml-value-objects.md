# ADR 0048: DrawingML Value Objects

* Status: Accepted
* Date: 2026-12-27
* Deciders: xlsxrb maintainers
* Relevant Components: [`Xlsxrb::Elements`](../../lib/xlsxrb/elements/drawing.rb), [`Xlsxrb::DslHelpers`](../../lib/xlsxrb/dsl_helpers.rb)

---

## Context

An image, a shape, and every part of a chart that is drawn (a series, a marker, a legend, a plot area, an axis) can have a line and, apart from an image, a fill. A fill is a color, a gradient, or a pattern, and a color can carry an opacity and transforms. DrawingML describes these with the same types wherever they appear: the shape properties of a chart part and of a shape are one type, and so are their line, their fill, and their color.

xlsxrb read them back in the form the keywords had: prefixed attributes on the holder (`Image#line_color`, `Image#line_width`, `ChartLegend#fill_color`, `ChartLegend#no_fill`), and for a shape, keys of an options `Hash`. A color was a `String` for an RGB value and a `Hash` for a color of the theme, with its opacity in a neighboring attribute on a shape and inside its transforms on a chart. A caller who read a line had to know which holder it came from.

[ADR 0037](0037-structured-attributes-of-elements-are-value-objects.md) decided that an attribute with named parts is a value object. This ADR decides which value objects describe a line, a fill, a color, and a font of DrawingML.

## Options Considered

### Option A: Return the nested keyword as a Hash

A holder could return `{ color: "FF0000", width: 1.5 }`, the form its keyword takes.

Rejected for the reasons of ADR 0037: a `Hash` takes any key, reads a misspelled key as `nil`, has no predicates and no `with`, and its type says nothing about its keys.

### Option B: A class for each holder

An image could return an `ImageLine`, a shape a `ShapeLine`, a series a `ChartSeriesLine`.

Rejected. The classes would have the same members, because the file has one type for all of them. Each new part of a chart would add classes, a line read from a shape could not be given to a series, and a method that formats or compares a line would have to accept every one of them.

### Option C: Reuse the classes of cell styles

`Elements::Color`, `Elements::Fill`, and `Elements::GradientFill` describe the color and the fill of a cell.

Rejected. The two models differ. A cell color is an ARGB value, a theme index with a tint, or an indexed color; a DrawingML color is an RGB value or a named color of the theme with an opacity and a list of transforms. A cell gradient has a degree and bounds from 0 to 1; a DrawingML gradient has an angle or a path, a tile rectangle, and positions in percent. A cell pattern and a DrawingML pattern preset are different enumerations. One class for both would have members that apply to one side only.

### Option D: One set of value objects for DrawingML, shared by every holder (Selected)

A color, a line, a fill, a gradient, a pattern, and a font of DrawingML each have one class in `Xlsxrb::Elements`, named with the prefix `Drawing`. An image, a shape, and a part of a chart return the same classes.

## Principles and Rules

1. One class for each DrawingML part, whatever holds it:
   The line of an image, of a shape, and of a chart series are all an `Elements::DrawingLine`. The same holds for a fill, a color, a gradient, a pattern, and a font.
2. The classes follow the conventions of every element:
   They are frozen and shareable between Ractors, equal by value, and have `with`, `to_h`, pattern matching, and a reader for each member ([ADR 0019](0019-immutable-frozen-classes-for-elements.md), ADR 0037).
3. A member has the name of the key that writes it:
   The members of a value object are the keys of the nested keyword of its part, so `line.width` reads what `line: { width: }` wrote.
4. A member has the unit and the Symbol the keyword takes:
   A number is in points, percent, or degrees ([ADR 0047](0047-units-of-drawing-and-chart-numbers.md)) and is a Float. An enumerated value is its canonical Symbol ([ADR 0040](0040-enumeration-values-spell-out-the-words-that-ooxml-shortens.md)); a value a file gives that is not in the schema is kept as a `String`.
5. A color carries its opacity and its transforms:
   `DrawingColor#alpha` and `DrawingColor#transforms` belong to the color, because DrawingML puts them inside the color element and the same color appears in a line, a fill, a gradient stop, and a pattern.
6. The keyword takes the value object:
   `to_h` of a value object has the form of its nested keyword, and the keyword takes the value object itself, so a line read from one part can be given to another.
7. A holder without the part returns `nil`:
   A flag that the part is absent on purpose is the member `none` (`line.none?`), which is different from a holder that says nothing about its line.
8. A value object shows what is written:
   Where a holder has settings that cannot be written together, such as two kinds of fill, the value object has the one that reaches the file.
9. Built and loaded workbooks agree:
   The value object of a built workbook equals the one read back from the file ([ADR 0010](0010-one-dsl-for-built-and-streamed-workbooks.md)).
10. A constructor does not check ranges:
    A value object holds what a file gave, including a number the keywords would reject. The keywords check a value where it is given.
11. A part inside these that is still a `Hash` is behind, not exempt:
    A gradient stop, the end of a line, a stop of a custom dash, a color transform, and a tile rectangle are frozen Hashes with the keys of the nested keyword. A holder that still returns prefixed attributes is behind in the same way (rule 6 of ADR 0037).

## Consequences

* `image.line.color.rgb`, `shape.fill.gradient.angle`, and `series.line.width` read the same classes, and code that handles a line does not ask where it came from.
* A line or a fill can be copied between an image, a shape, and a chart part with `with` and without converting units.
* There are two families of color and fill classes: `Elements::Color` and `Elements::Fill` for cells, and the `Drawing` classes for drawings and charts. A caller who has a cell color cannot give it where a transparency is needed without naming its RGB value.
* A number read from a file is a Float, so `1` written as a width is read as `1.0`.
* The parts of rule 11 are read with `[]` until they have classes of their own.
