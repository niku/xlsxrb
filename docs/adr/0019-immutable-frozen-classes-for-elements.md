# ADR 0019: Immutable Frozen Classes for Domain Elements

- Status: Superseded by [ADR 0043](0043-a-value-object-is-converted-to-a-hash-with-to-h.md)
- Date: 2026-12-14
- Supersedes: [ADR 0006](0006-immutable-data-value-objects-for-reader-metadata.md)

## Context

[ADR 0006](0006-immutable-data-value-objects-for-reader-metadata.md) replaced raw parser hashes with typed, immutable value objects implemented via Ruby `Data.define`. While typed immutable records solved untyped hash access and Ractor sharing, inheriting from `Data` introduced unwanted coupling across the domain model layer:

1. Implicit `Data` surface area: `Data.define` exposes member enumeration, positional constructors, and positional array deconstruction in the exact internal field order, making internal layout changes harder to treat as non-breaking.
2. Friction with predicate naming: boolean flags represented with Ruby `?` predicates required hiding generated non-`?` reader methods (`private` or `undef_method`) after the fact.
3. Static signature mismatches: generated `Data` signatures expose all fields as untyped positional/required parameters rather than respecting custom keyword defaults and exact attribute types.

For callers, the required contract is immutable, frozen value objects with structural equality, hashing, keyword pattern matching, functional copy updates, dictionary conversion for serialization, and safe Ractor sharing—not inheritance from `::Data`.

## Options Considered

### Option A: Retain `Data.define` across value objects

Keep `Data.define` for domain elements and metadata records while working around generated readers and static signatures.

Rejected because:
- Positional constructors, positional array deconstruction, and member-list reflection remain part of the public `Data` interface.
- Predicate methods continue to collide with auto-generated bare attribute readers.
- Static type signatures require workarounds instead of reflecting normal class constructors and typed readers.

### Option B: Hybrid split between plain structural classes and `Data.define` metadata records

Use plain Ruby classes only for primary aggregate models (such as workbooks, rows, columns, and images) while keeping smaller metadata records on `Data.define`.

Rejected because:
- Splitting `Xlsxrb::Elements` into two inheritance conventions leaves inconsistent construction rules (keyword-only vs positional) and mixed pattern-matching expectations inside the same namespace.
- Metadata records would retain the `Data.define` predicate-hiding and static signature workarounds.

### Option C: Standardize all `Xlsxrb::Elements` models on plain frozen Ruby classes

Represent every domain element and metadata record in `Xlsxrb::Elements` as a plain Ruby class that freezes instances upon construction and provides value-object semantics explicitly without inheriting from `::Data`.

Selected because it preserves every user-observable immutability and value-object contract from [ADR 0006](0006-immutable-data-value-objects-for-reader-metadata.md) and [ADR 0015](0015-freeze-returned-values.md), eliminates implicit `Data` positional APIs, cleanly supports boolean `?` predicates without exposing bare flag readers, and produces accurate keyword constructors and typed attribute signatures across the entire domain layer.

## Principles and Rules

This ADR supersedes [ADR 0006](0006-immutable-data-value-objects-for-reader-metadata.md) and restates all rules that remain in force:

1. Immutable frozen domain objects: every domain element and metadata object in `Xlsxrb::Elements` is a plain Ruby class (not a subclass of `Data`) whose instances are frozen upon initialization and safe to share across Ractors when containing shareable values.
2. Uniform value-object semantics: domain value objects provide structural value equality (`==`), strict equality and hashing (`eql?`, `hash`) by class and attribute values, keyword pattern matching (`deconstruct_keys`), readable inspection output (`inspect`), and non-destructive copying with keyword overrides (`with`), omitting positional construction, positional deconstruction on metadata records, and member-list reflection.
3. Symmetrical typed representation: 1-to-1 metadata properties return typed element instances, dynamic-keyed collections (such as hyperlinks keyed by cell reference, filter columns keyed by column index, custom properties keyed by name, and number formats keyed by ID) return frozen hashes, and indexed collections return frozen arrays of matching element instances; single-item and collection lookups return the same element types.
4. Boolean predicate clarity: boolean flags exposed via `?` predicate methods do not expose duplicate bare flag readers on instances, while remaining accepted by keyword constructors and serialized cleanly to dictionaries.
5. Extensible `options` precedence and flat dictionary serialization: extensible elements that capture open-ended formatting attributes in a catch-all `options` hash give declared attributes precedence over keys in `options`, and `to_h` (aliased `to_hash`) unrolls `options` into the top-level dictionary alongside `empty?`. Legacy hash-like indexing methods (`[]`, `key?`, `dig`, `fetch`, `merge`) and hash equality remain removed.
6. Workbook metadata promotion and `Symbol` sheet lookup: workbook-level metadata properties (`workbook_properties`, `core_properties`, `app_properties`, `workbook_protection`, `custom_properties`) are direct workbook members, `styles` normalizes to `Elements::Styles`, and sheet and defined-name lookups accept `Symbol` sheet names.
7. Explicit `Elements::Cell` constructor normalization: passing `String` or `Hash` inputs explicitly to the `formula:` or `comment:` keywords of `Elements::Cell.new` normalizes them to `Elements::Formula` and `Elements::Comment` value objects. (Implicit `Hash` or `Array` coercion when passed as a cell `value:` or row entry is governed separately by [ADR 0020](0020-explicit-cell-value-types-for-formulas-and-rich-text.md).)
8. Strict keyword construction and writer acceptance symmetry: element constructors accept keyword arguments matching canonical attribute names (rejecting unknown or obsolete alias keys with diagnostic messages) while writers accept element instances, keyword hashes, or block DSL options interchangeably.
