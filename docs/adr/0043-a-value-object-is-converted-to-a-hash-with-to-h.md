# ADR 0043: A Value Object Is Converted to a Hash With `to_h`

- Status: Accepted
- Date: 2026-12-27
- Supersedes: [ADR 0019](0019-immutable-frozen-classes-for-elements.md)

## Context

[ADR 0019](0019-immutable-frozen-classes-for-elements.md) made every element in `Xlsxrb::Elements` a plain frozen class with the semantics of a value object. It removed the methods that made an element look like a Hash (`[]`, `key?`, `dig`, `fetch`, `merge`, and equality with a Hash), and kept two conversions: `to_h`, and `to_hash` as an alias of it on most classes.

The two are not the same kind of method in Ruby. `to_h` is called by the code that wants a Hash. `to_hash` is the implicit conversion: an object that has it is taken for a Hash by Ruby itself, in `**object`, `Hash#merge(object)`, `Hash(object)`, and by any library that asks `respond_to?(:to_hash)` to decide whether an argument is a Hash of options. Keeping it had three costs:

* It states what ADR 0019 denied. An element is not a Hash and does not answer to the methods of one, and yet Ruby treats it as one wherever a Hash is expected.
* A mistake passes without an error. An element given where keywords are spread, or merged into a Hash of options, becomes its attributes, and the call goes on with keys the caller did not write.
* It is not uniform. Eleven classes, among them `Workbook`, `Worksheet`, `Row`, `Cell`, and `Column`, have `to_h` and no `to_hash`, so whether `**element` works depends on the class.

This ADR changes rule 5 of ADR 0019 and restates the other rules, which stay in force. Rule 3 is restated as [ADR 0044](0044-structured-attributes-are-value-objects-and-their-collections-are-arrays.md) left it.

## Options Considered

### Option A: Keep `to_hash` as an alias of `to_h`

Rejected for the three costs above.

### Option B: Give `to_hash` to the classes that lack it

Rejected. It makes the conversion uniform by making every element pass for a Hash, a workbook and a worksheet included, which is the opposite of what ADR 0019 decided for `[]` and `fetch`.

### Option C: Keep `to_hash` where an element is commonly spread into its own constructor

Rejected. `Elements::Font.new(**font)` reads well, but the rule a caller would have to remember is a list of classes. `Elements::Font.new(**font.to_h)` and `font.with(...)` say the same and work for every class.

### Option D: `to_h` is the one conversion (Chosen)

An element is converted to a Hash where the code asks for it. Ruby does not convert one for itself.

## Principles and Rules

This ADR supersedes [ADR 0019](0019-immutable-frozen-classes-for-elements.md) and restates all rules that remain in force:

1. Immutable frozen domain objects: every domain element and metadata object in `Xlsxrb::Elements` is a plain Ruby class (not a subclass of `Data`) whose instances are frozen upon initialization and safe to share across Ractors when containing shareable values.
2. Uniform value-object semantics: domain value objects provide structural value equality (`==`), strict equality and hashing (`eql?`, `hash`) by class and attribute values, keyword pattern matching (`deconstruct_keys`), readable inspection output (`inspect`), and non-destructive copying with keyword overrides (`with`), omitting positional construction, positional deconstruction on metadata records, and member-list reflection.
3. Symmetrical typed representation: 1-to-1 metadata properties return typed element instances, collections whose keys identify their entries (such as filter columns keyed by column index, custom properties keyed by name, and number formats keyed by ID) return frozen hashes, and indexed collections return frozen arrays of matching element instances; single-item and collection lookups return the same element types. Which collections are arrays is decided by [ADR 0044](0044-structured-attributes-are-value-objects-and-their-collections-are-arrays.md).
4. Boolean predicate clarity: boolean flags exposed via `?` predicate methods do not expose duplicate bare flag readers on instances, while remaining accepted by keyword constructors and serialized cleanly to dictionaries.
5. One explicit conversion to a Hash: `to_h` returns the attributes of an element as a frozen Hash, and an element has no `to_hash`. Ruby does not convert an element where a Hash is expected: `**element`, `Hash#merge(element)`, and `Hash(element)` are written with `element.to_h`. Extensible elements that capture open-ended formatting attributes in a catch-all `options` hash give declared attributes precedence over keys in `options`, and `to_h` unrolls `options` into the top-level dictionary alongside `empty?`. Legacy hash-like indexing methods (`[]`, `key?`, `dig`, `fetch`, `merge`) and hash equality remain removed.
6. Workbook metadata promotion and `Symbol` sheet lookup: workbook-level metadata properties (`workbook_properties`, `core_properties`, `app_properties`, `workbook_protection`, `custom_properties`) are direct workbook members, `styles` normalizes to `Elements::Styles`, and sheet and defined-name lookups accept `Symbol` sheet names.
7. Explicit `Elements::Cell` constructor normalization: passing `String` or `Hash` inputs explicitly to the `formula:` or `comment:` keywords of `Elements::Cell.new` normalizes them to `Elements::Formula` and `Elements::Comment` value objects. (Implicit `Hash` or `Array` coercion when passed as a cell `value:` or row entry is governed separately by [ADR 0020](0020-explicit-cell-value-types-for-formulas-and-rich-text.md).)
8. Strict keyword construction and writer acceptance symmetry: element constructors accept keyword arguments matching canonical attribute names (rejecting unknown or obsolete alias keys with diagnostic messages) while writers accept element instances, keyword hashes, or block DSL options interchangeably.
9. The library follows rule 5 in its own code: it reads an element as a Hash through `to_h`, so that building, writing, and loading a workbook never depend on the implicit conversion.

## Consequences

* `element.to_hash` becomes `element.to_h`, and `**element` becomes `**element.to_h`. The two return the same Hash on every class that had both.
* An element given by mistake where a Hash of keywords is expected raises `TypeError` or `ArgumentError` at the call, where it was silently spread before.
* A copy with changes is `element.with(...)`, which needs no conversion.
* A library that tells a Hash from another object with `respond_to?(:to_hash)` sees an element as an object.
* The conversion warns for one minor series before it is removed, also where Ruby calls it, so a caller finds each implicit use at its line.
