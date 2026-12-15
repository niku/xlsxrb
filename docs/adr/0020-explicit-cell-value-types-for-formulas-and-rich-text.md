# ADR 0020: Explicit Cell Value Types for Formulas and Rich Text

- Status: Accepted
- Date: 2026-12-15

## Context

Row authoring APIs previously accepted plain `Hash` and `Array` values as shorthands inside cell lists, inspecting their keys or elements to promote them into formula or rich-text cells:

1. Implicit promotion from generic containers: a `Hash` passed as a cell value could be interpreted as a formula, and an `Array` of hashes could be coerced into rich text, depending on inspection of container contents at runtime.
2. Inconsistent handling across modes: the in-memory worksheet builder converted arbitrary hashes into empty formulas and inspected only the first element of an array, whereas the streaming writer checked specific formula keys and converted other hashes and arrays to strings, and cell validation checked only `:formula` key presence.
3. Tension with explicit argument semantics: [ADR 0012](0012-the-argument-fixes-what-a-string-means.md) established that strings carry one fixed meaning determined by the argument rather than by inspecting their contents (so a string beginning with `=` is always literal text, not a formula). Allowing `Hash` or `Array` containers—such as symbolized JSON payloads or indifferent-access parameter hashes—to become formulas without any formula constructor visible at the call site left an analogous implicit promotion path and hid accidental container values passed to cells instead of catching them with static or runtime type errors.

Explicit constructors for formulas (including standard, shared, and array formulas) and rich text already exist and communicate intent directly at the call site.

### How other libraries represent formula and rich-text cell values

Checked against each project's documentation and package registries on 2026-12-15:

| Library | Version | Formula and rich-text authoring API | Implicit generic container coercion |
| :--- | :--- | :--- | :--- |
| DocumentFormat.OpenXml (Open XML SDK) | 3.5.1 (.NET) | Explicit typed nodes (`CellFormula`, `CellValue`, `InlineString` / `Run`) | None |
| rust_xlsxwriter | 0.105.0 (Rust) | Explicit types (`Formula`) or dedicated methods (`write_formula`, `write_rich_string`) | None |
| excelize | 2.10.0 (Go) | Dedicated methods (`SetCellValue`, `SetCellFormula`, `SetCellRichText`) | None |
| Apache POI | 5.3.x / 5.4.x / 6.0.x (Java) | Dedicated methods and types (`setCellValue(String)`, `setCellFormula`, `RichTextString`) | None |
| rubyXL | 3.4.43 (Ruby) | Dedicated `formula` argument on `add_cell` or explicit `RubyXL::Formula` / `RubyXL::RichText` | None |
| caxlsx | 4.5.0 (Ruby) | Implicit leading `=` string coercion; added `escape_formulas: true` opt-out | String prefix only (later guarded via opt-out) |
| XlsxWriter / openpyxl | Python / 3.1.5 (Python) | Implicit leading `=` string coercion; recommends `strings_to_formulas: False`, `write_string()`, or `data_type = "s"` | String prefix only (later guarded via options) |
| ExcelJS | 4.4.0 (JavaScript) | Plain `{ formula: ... }` and `{ richText: [...] }` objects on `cell.value` | Plain object shorthand |

## Options Considered

### Option A: Retain implicit `Hash` and `Array` coercion and align both modes

Keep accepting `Hash` and `Array` cell values as formulas and rich text, normalizing both writers to check the same keys.

Rejected because:
- Generic containers passed inadvertently (for example, parsed request data or nested arrays) can still become formulas or fail with downstream key-lookup errors rather than failing at the cell boundary.
- Cell value types remain unioned with untyped containers, weakening static type checking and violating the explicit-meaning principle of [ADR 0012](0012-the-argument-fixes-what-a-string-means.md).

### Option B: Restrict implicit coercion to strict key shapes while keeping shorthands

Allow `Hash` or `Array` coercion only when exact canonical keys are present, raising for other container shapes.

Rejected because:
- A payload with matching symbol keys still promotes silently to a formula without an explicit formula call at the call site.
- Supporting two parallel representations for formulas and rich text adds redundant paths alongside the existing explicit constructors.

### Option C: Require explicit value objects for formula and rich-text cell values

Accept only explicit formula and rich-text value objects (alongside scalar values, dates/times, cell errors, and `nil`) as cell values in row APIs, rejecting `Hash` and `Array` cell values with `ArgumentError` messages naming the explicit constructors.

Selected because it removes silent container promotion, makes formula construction auditable at call sites, aligns static types with runtime checks, and unifies validation across in-memory building, streaming writes, and element validation.

## Principles and Rules

1. Cell value type fixes meaning: formulas and rich text are represented exclusively by explicit formula and rich-text value objects in row cell values.
2. Generic containers are rejected as cell values: passing a `Hash` or `Array` as a cell value raises an `ArgumentError` pointing to the explicit formula or rich-text constructors.
3. Column-keyed row hashes remain supported: passing a `Hash` as the row container itself (mapping column letters or indices to cell values) continues to work, with the same explicit cell-value rules applied to each cell value.
4. Uniform behavior across in-memory, streaming, and validation: in-memory builders, streaming writers, and cell validation accept the exact same set of cell value types.
