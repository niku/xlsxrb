# ADR 0032: Unified Color Representation

* Status: Accepted
* Date: 2026-12-20
* Deciders: xlsxrb maintainers

---

## Context

SpreadsheetML `<color>`, `<fgColor>`, `<bgColor>`, `<tabColor>`, and sparkline color elements share one OOXML model (`CT_Color`): a color is defined by an `rgb` ARGB hex string, a `theme` slot index (with optional `tint`), an `indexed` palette entry, or `auto`. Previously, xlsxrb exposed three incompatible representations depending on the path and feature:

* Built style colors were stored as strings (with inconsistent `#` and alpha normalization).
* Loaded style colors were returned as plain hashes (`{ rgb: ... }`, `{ theme: ..., tint: ... }`, `{ indexed: ... }`, `{ auto: true }`).
* Sheet tab colors used symbols on build, flat `tab_color_*` attributes on sheet properties, and strings or hashes on load.

In addition, invalid color inputs were silently dropped or written verbatim. Passing a color-name string (such as `"red"`), a malformed hex string (such as `"GGGGGG"`), a hash (such as `{ theme: 1 }`), or an `Elements::Color` object to style builders produced either no `<color>` element or malformed XML without raising an error, while rich-text runs and conditional formats accepted `{ theme: 1 }`.

This violated [ADR 0010](0010-one-dsl-for-built-and-streamed-workbooks.md) (built and loaded models must agree) and [ADR 0012](0012-argument-determines-meaning-of-a-string.md) (string values must not ambiguously mix color names and hex codes).

## Options Considered

### Option A: String and Hash hybrid

Keep 8-character ARGB `String`s for RGB colors and `Hash`es for theme, indexed, and auto colors.

Rejected because callers still have to branch on `String` vs `Hash` when inspecting any color attribute, and `Elements::Color` remains unused alongside an untyped hash shape.

### Option B: Plain Hash everywhere

Represent every color as `{ rgb: ... }`, `{ theme: ..., tint: ... }`, `{ indexed: ... }`, or `{ auto: true }`.

Rejected because it duplicates `Elements::Color` with an untyped hash, losing keyword validation, structural equality defaults, and typed RBS/Steep signatures.

### Option C: Unified `Elements::Color` value object (Chosen)

Represent every SpreadsheetML color attribute as `Elements::Color?` across built and loaded models, normalize supported builder and constructor inputs into `Elements::Color`, and reject unrecognized inputs with `ArgumentError`.

## Principles and Rules

1. Single SpreadsheetML color representation:
   Every SpreadsheetML color attribute exposed by the element model and builders (fonts, fills, gradient stops, borders, sheet tab colors, sparkline colors, rich-text run fonts, and conditional format colors) is an `Elements::Color` instance or `nil`. `Elements::Color` carries `rgb`, `theme`, `tint`, `indexed`, and `auto` (with `#auto?`).
2. Strict input normalization:
   Builders and element constructors accept:
   * `nil` (no color)
   * an `Elements::Color` instance
   * a hex `String`: `#RGB`, `#RRGGBB`, `#AARRGGBB`, `RRGGBB`, or `AARRGGBB`, normalized to 8-character uppercase `AARRGGBB`
   * a named color `Symbol` from the built-in and CSS color table, resolved to opaque `FFRRGGBB`
   * a non-empty `Hash` using `:rgb`, `:theme`, `:tint`, `:indexed`, or `:auto` (where `:rgb` accepts the hex `String` or named `Symbol` forms above)

   Any other input—including color-name `String`s (such as `"red"`), colon-prefixed strings (such as `":red"`), malformed hex strings (such as `"GGGGGG"`), bare `Integer`s, unknown `Symbol`s, empty hashes, hashes with unknown keys, out-of-range `tint` values outside `-1.0..1.0`, or negative `theme`/`indexed` integers—raises `ArgumentError`.
3. Build and load equivalence:
   A color configured through `Xlsxrb.build` or `Xlsxrb.write` and the color read back via `Xlsxrb.load` are equal `Elements::Color` instances.
4. Scope boundary:
   This decision applies to SpreadsheetML `CT_Color` attributes. DrawingML colors inside charts and shapes (`a:srgbClr`, `a:schemeClr`, and color transforms) follow the DrawingML color model and are outside the scope of this ADR.

## Consequences

* Built and loaded workbooks expose one typed, frozen, Ractor-shareable color object instead of mixing strings, hashes, symbols, and flat attributes.
* Invalid color inputs fail immediately with `ArgumentError` instead of being silently dropped or emitted as invalid XML.
* Callers that previously passed color-name strings (such as `"red"`) or bare integer palette indices to style, tab, sparkline, rich-text, or conditional-format color options must switch to named symbols (`:red`), hex strings (`"FF0000"` / `"#FF0000"`), `{ indexed: n }`, or `Elements::Color`.
* Callers that previously compared color attributes directly against strings or hashes must inspect `Elements::Color` attributes (such as `color.rgb`, `color.theme`, `color.tint`, `color.indexed`, `color.auto?`) or compare against `Elements::Color.new(...)`.
