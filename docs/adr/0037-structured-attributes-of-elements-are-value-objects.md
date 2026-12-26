# ADR 0037: Structured Attributes of Elements Are Value Objects

* Status: Superseded by [ADR 0044](0044-structured-attributes-are-value-objects-and-their-collections-are-arrays.md)
* Date: 2026-12-23
* Deciders: xlsxrb maintainers

---

## Context

The classes in `Xlsxrb::Elements` are frozen value objects ([ADR 0019](0019-immutable-frozen-classes-for-elements.md)): they compare by value, list their attributes, and reject a keyword they do not have. Some of their attributes have parts of their own and were plain `Hash`es: each side of a border (a line style and a color), the font of a rich text run, a gradient fill, the number format of a differential format, the rule of a conditional format, the parts of a filter column, the conditions of a sort state, the series, axes, and legend of a chart, the cache of a pivot table, and the `options` of several classes.

A `Hash` attribute did not behave like the element that held it:

* It took any key and any value. `Elements::Border.new(left: { style: :thin, bogus: 1 })` kept `bogus`, and `Elements::Border.new(top: "raw")` kept the `String`.
* Reading a key that is not there returned `nil`, so a misspelled key and an absent value looked the same.
* Its type was `Hash[Symbol, untyped]`. The keys were known only from the reader and writer code, not from the signature, the documentation of a class, or editor completion.
* `to_h` of the holder stopped at it: a color inside a border side stayed an `Elements::Color`, where a color directly on a font became a `Hash`.

[ADR 0032](0032-unified-color-representation.md) replaced the `Hash` and `String` forms of a color with `Elements::Color` for the same reasons. This ADR states the rule for the other attributes that have parts.

## Options Considered

### Option A: Keep the Hashes and document their keys

Rejected. Documentation does not check a key. Unknown keys and values of the wrong kind still pass, and the type stays `Hash[Symbol, untyped]`.

### Option B: Keep the Hashes and check their keys when an element is made

Rejected. An unknown key would raise, and reading would stay as it was: `side[:colour]` returns `nil`, a part has no predicates or `with`, and its type is still a `Hash`. An element would also hold two kinds of nested part, value objects such as `Elements::Color` and checked Hashes, with different ways to read, copy, and compare them.

### Option C: `Data` or `Struct` for the parts

Rejected. ADR 0019 moved the elements away from `Data` because of its positional constructors and array deconstruction and because of the signatures generated for it. The same holds for a part of an element, and a `Struct` is mutable in addition.

### Option D: A value object for each structured attribute (Chosen)

Each attribute that has named parts is an element class of its own, with the conventions of ADR 0019. A constructor still accepts a `Hash` of that class's keywords, so that the code that reads a file and a caller who writes the parts inline do not have to name the class.

## Principles and Rules

1. An attribute with named parts is a value object:
   Its class is in `Xlsxrb::Elements` and behaves as every element does: frozen, equal by value, with `with`, `to_h`, pattern matching, and a reader for each part.
2. A `Hash` is an attribute only where its keys are data:
   Hyperlinks by cell reference, custom properties by name, filter columns by column index, and the parts of a file that xlsxrb does not model (`unmapped_data`).
3. A constructor takes the value object, a `Hash` of its keywords, or `nil`:
   The `Hash` becomes the value object. A `Hash` with an unknown key and a value of any other kind raise `ArgumentError`. The methods of `Xlsxrb.build` and `Xlsxrb.write` keep their own options and produce the same value objects.
4. Built and loaded workbooks agree:
   The value object of a built workbook equals the one read back from the file ([ADR 0010](0010-one-dsl-for-built-and-streamed-workbooks.md)).
5. `to_h` gives a nested value object as a `Hash`:
   The `Hash` has the form that the constructor of the holder takes, so an element made from the `to_h` of another is equal to it.
6. The rule is applied to one group of attributes at a time:
   The sides of a border are the first group. An attribute that still returns a `Hash` lags behind this rule and is not an exception to it.

## Consequences

* `border.left[:style]` becomes `border.left.style`, and `border.left[:color]` becomes `border.left.color`. A comparison with a `Hash` becomes a comparison with an `Elements::BorderSide` or with `to_h`.
* `Elements::Border#to_h` gives the color of a side as a `Hash`, as `Elements::Font#to_h` gives the color of a font.
* A side that is neither an `Elements::BorderSide`, a `Hash`, nor `nil`, and a side with an unknown key, raise `ArgumentError` where they were kept.
* A line style that is not one of the names in the schema is still kept as a `String`, so that a file that has one loads.
* Each further group is a change of the type that an attribute returns, listed in the upgrade guide when it is made.
