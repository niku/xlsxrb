# ADR 0024: Canonical Snake-Case Symbols for Closed OOXML Enumerations

- Status: Superseded by [ADR 0040](0040-enumeration-values-spell-out-the-words-that-ooxml-shortens.md)
- Date: 2026-12-15

## Context

In OOXML (ECMA-376 Part 1), enumerated XML attributes (`ST_*` simple types such as horizontal alignment, border style, conditional formatting operator, data validation type, sheet state, pane identifier, chart type, shape preset, and VML header/footer image slot) are defined using lowerCamelCase strings (for example `"centerContinuous"`, `"greaterThanOrEqual"`, `"textLength"`, `"bottomRight"`), abbreviated codes (`"LH"`, `"RFFIRST"`), or digit-prefixed tokens (`"3Arrows"`, `"5Rating"`).

Prior to this decision, `xlsxrb` exposed inconsistent enum representations across its read and write surfaces:
- Read models returned `String` values on some attributes (such as `very_hidden` vs `"veryHidden"` or `"single"`, conditional formatting operators, data validation fields, and table column totals functions) and `Symbol` values on others (such as sheet state, chart types, and filter types).
- Builders accepted a mixture of Ruby `Symbol` values in `snake_case`, camelCase `Symbol` values, raw OOXML `String` values, and ad-hoc shortcut names (`:super`, `:sub`, `:border_thin`, `:countnums`, `:stddev`, `:last_7_days`), causing built and loaded workbooks to expose different Ruby types or require callers to memorize irregular spellings.

The design goal is to balance three constraints:
1. Idiomatic Ruby representation (`Symbol` in `snake_case` matching Ruby naming conventions).
2. Low memorization burden (predictable mechanical conversion from ECMA-376 attribute names, eliminating one-off aliases).
3. Safe round-tripping without interning unbounded user-controlled strings from untrusted XML files into Ruby's global Symbol table.

### How other spreadsheet libraries represent OOXML enumerations

Checked against each project's documentation and package registries on 2026-12-15:

| Library | Version | Enum representation | Naming style |
| :--- | :--- | :--- | :--- |
| DocumentFormat.OpenXml (Open XML SDK) | 3.5.1 (.NET) | `readonly struct` implementing `IEnumValue`; retains unknown raw strings via `IsValid` | PascalCase constants (`DataValidationValues.TextLength`) |
| rust_xlsxwriter | 0.105.0 (Rust) | Native Rust `enum` (write-only) | PascalCase (`ChartType::Column`, `DataValidationType::List`) |
| excelize | 2.10.0 (Go) | Typed constants plus string fields | PascalCase constants (`DataValidationTypeTextLength`) |
| Apache POI | 5.3.x / 5.4.x / 6.0.x (Java) | Java `enum` and constant interfaces | UPPER_SNAKE_CASE (`ValidationType.TEXT_LENGTH`, `ComparisonOperator.NOT_BETWEEN`) |
| caxlsx | 4.5.0 (Ruby) | `Symbol` matching OOXML XML values verbatim (write-only) | camelCase Symbols (`:centerContinuous`, `:cellIs`, `:greaterThan`) |
| rubyXL | 3.4.43 (Ruby) | Raw OOXML `String` (with selected camelCase Symbol helpers) | camelCase Strings (`'mediumDashed'`, `'veryHidden'`) |
| openpyxl | 3.1.5 (Python) | Raw OOXML `String` literals and dedicated classes (`BarChart`) | camelCase Strings (`"textLength"`, `"notBetween"`, `"cellIs"`) |
| ExcelJS | 4.4.0 (JavaScript) | Raw OOXML `String` literals | camelCase Strings (`'centerContinuous'`, `'dashDot'`, `'textLength'`, `'cellIs'`) |

Ruby gems (`caxlsx`, `rubyXL`) reflect the OOXML schema values directly in camelCase, while strongly typed libraries (`DocumentFormat.OpenXml`, `rust_xlsxwriter`, `excelize`, `Apache POI`) translate OOXML tokens into each language's idiomatic identifier convention. Among typed read/write libraries, OpenXML SDK also demonstrates separating known closed tokens from unknown raw strings so third-party files round-trip losslessly.

## Options Considered

### Representation of closed OOXML enumerations

#### Option A: Raw OOXML camelCase `String` everywhere

Represent every OOXML enum attribute as the raw schema `String` (such as `"greaterThanOrEqual"` or `"slantDashDot"`).

Rejected because:
- It clashes with Ruby API conventions, where fixed closed option sets use `Symbol` (`orientation: :landscape`, `state: :hidden`).
- It breaks symmetry with existing Ruby-facing attributes on sheets, charts, filters, and styles that already return and accept `Symbol` values.

#### Option B: OOXML camelCase `Symbol` matching schema tokens verbatim

Use `Symbol` values spelled identically to OOXML XML attributes (`:centerContinuous`, `:greaterThanOrEqual`, `:textLength`).

Rejected because:
- Mixing camelCase Symbols (`:slantDashDot`, `:textLength`) with snake_case keyword arguments (`horizontal_dpi:`, `totals_row_function:`, `ime_mode:`) creates inconsistent Ruby code within the same call.
- It contradicts existing snake_case Symbols already used across sheet states (`:very_hidden`) and filters (`:greater_than_or_equal`).

#### Option C: Canonical `Symbol` in `snake_case` across all closed OOXML `ST_*` enumerations

Normalize every closed OOXML enumeration value to a canonical `Symbol` in `snake_case` via a mechanical camelCase-to-snake_case rule (`"textLength"` -> `:text_length`, `"bar3D"` -> `:bar3d`, `"last7Days"` -> `:last7_days`, `"accentBorderCallout1"` -> `:accent_border_callout1`), with four documented exception groups:
1. Digit-leading icon set names (`ST_IconSetType`), which cannot be written as standard unquoted Ruby symbols starting with digits (`"3Arrows"` -> `:three_arrows`, `"4Rating"` -> `:four_rating`, `"5Quarters"` -> `:five_quarters`).
2. Chart types, which omit the XML `Chart` suffix (`"barChart"` -> `:bar`, `"line3DChart"` -> `:line3d`).
3. VML header/footer image positions, which expand opaque two-letter codes into readable names (`"LH"` -> `:left_header`, `"RFFIRST"` -> `:right_footer_first`).
4. DrawingML chart positional, directional, alignment, and size abbreviations (`ST_LegendPos`, `ST_AxPos`, `ST_BarDir`, `ST_LblAlgn`, `ST_DLblPos`, `ST_SizeRepresents`), which expand opaque 1-3 letter codes into readable names (`"r"` -> `:right`, `"b"` -> `:bottom`, `"t"` -> `:top`, `"l"` -> `:left`, `"tr"` -> `:top_right`, `"col"` -> `:column`, `"ctr"` -> `:center`, `"w"` -> `:width`).

Selected because:
- Callers can derive almost any `Symbol` mechanically from ECMA-376 XML token names without looking up per-category custom abbreviations.
- Read models built in memory and loaded from `.xlsx` files expose identical `Symbol` values across all closed enum fields.
- Removing legacy ad-hoc shortcuts (`:super`, `:sub`, `:border_thin`, `:countnums`, `:stddev`, `:last_7_days`) eliminates multiple names for the same OOXML value.

### Builder input strictness

#### Option 1: Permissive input normalization

Accept raw OOXML `String`, camelCase `Symbol`, and legacy aliases alongside canonical `snake_case` `Symbol` inputs in builders, normalizing them silently.

Rejected because:
- Accepting multiple spellings perpetuates ambiguity between tutorials, tests, and user code, and defers migration away from camelCase XML literals or `String` inputs.
- Returning canonical `Symbol` values from getters while silently rewriting `String` inputs creates asymmetric round-trips (assigning `"landscape"` returns `:landscape`).

#### Option 2: Strict canonical `Symbol` input on high-level builders

High-level builders accept only canonical `snake_case` `Symbol` values (plus `nil`, boolean `true`/`false` on font underline where `true` enables single underline, and legacy integer border index `0..13` on border styles). Passing a `String`, camelCase `Symbol`, or removed legacy shortcut raises `ArgumentError` with a suggestion naming the canonical `Symbol`.

Selected because:
- Builder arguments and read-model values use the exact same spelling (`orientation: :landscape` writes `"landscape"` and reads back as `:landscape`).
- Typos, wrong types (`"landscape"`), and camelCase OOXML literals (`:greaterThan`) fail immediately at the builder boundary with actionable `did you mean :...` diagnostics rather than emitting invalid XML or silently converting types.

### Scope boundaries and unknown XML values

We evaluated whether to keep large closed sets (`187` presets in `ST_ShapeType`), small VML header/footer position codes (`6` values), formula error literals (`CellError#code`), or style names (`"TableStyleMedium2"`, `"Normal"`) as `String` vs `Symbol`:

- Closed OOXML simple types, including all `187` shape presets and `6` header/footer image positions, are finite and specification-defined, so they use canonical `snake_case` `Symbol`s with no ad-hoc size cutoff.
- Formula error codes (`"#DIV/0!"`, `"#N/A"`, `"#VALUE!"`, `"#REF!"`, `"#NAME?"`, `"#NUM!"`, `"#NULL!"`) and open-ended style names (`CellStyle#name`, table style names) remain `String` because error codes are literal Excel display tokens rather than camelCase XML identifiers and workbook/table style names include arbitrary user-defined names.
- Unrecognized XML enum attribute values encountered when loading external spreadsheets are kept as `String` values (never dynamically converted to `Symbol`) and written back unchanged during serialization. This prevents unbounded Ruby Symbol table allocation when parsing untrusted input while preserving lossless round-tripping for newer or extension OOXML attributes.

## Principles and Rules

1. Known values of closed ECMA-376 OOXML enumerations are represented uniformly as canonical `Symbol` values in `snake_case`, derived mechanically from the OOXML token name (preserving trailing digits such as `:bar3d`, `:last7_days`, and `:accent_border_callout1`), subject only to the four documented exception groups (`ST_IconSetType` spelled-out leading numbers, chart types omitting the `Chart` suffix, descriptive header/footer image positions, and expanded DrawingML chart positional/directional/alignment/size codes).
2. Read models produced by building a workbook in memory and loading an `.xlsx` file expose identical canonical `Symbol` values for known closed enums. Unrecognized enum attribute strings loaded from external XML files remain `String` and serialize back verbatim without registering new Ruby `Symbol` objects.
3. High-level workbook, worksheet, stream, style, chart, table, data validation, and conditional formatting builders accept only canonical `snake_case` `Symbol` inputs (besides `nil`, `true`/`false` font underline toggles, and `0..13` integer border indices), rejecting `String`, camelCase `Symbol`, and removed legacy shortcuts with `ArgumentError` and a canonical suggestion when close.
4. Literal Excel error strings and open-ended style names remain `String`.
