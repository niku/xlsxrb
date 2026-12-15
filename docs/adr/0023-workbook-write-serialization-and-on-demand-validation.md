# ADR 0023: Pure Serialization on `Xlsxrb.write(workbook)` and On-Demand Workbook Validation

- Status: Accepted
- Date: 2026-12-15

## Context

`Xlsxrb.write` supports both streaming writes (with a block) and in-memory workbook serialization (with an `Elements::Workbook`). Previously, build-only options (`strict_excel_mode:` and `default_font:`) were accepted on `Xlsxrb.write(workbook)` and silently ignored instead of raising an error.

Requiring strict Excel limit validation by default inside `Xlsxrb.write(workbook)` conflicts with lossless round-tripping. Third-party spreadsheets (for example, files whose cell text exceeds 32,767 characters or that have non-standard dimensions) and workbooks intentionally created with `strict_excel_mode: false` must serialize cleanly through `Xlsxrb.write(workbook)` without requiring callers to opt out again or triggering duplicate full-workbook scans. At the same time, callers who construct `Elements::Workbook.new(...)` manually or transform a loaded workbook via `Workbook#with(...)` still need a single way to check Excel specification limits before writing.

Previously, `Elements::Workbook#errors` and `#valid?` were computed eagerly at construction time and checked only a subset of the Excel limits enforced during building, leaving gaps such as case-insensitive duplicate sheet names, visible-sheet requirements, active/first sheet bounds, merge-range syntax, column width and row height bounds, and child cell errors on loaded workbooks.

### How other libraries handle validation at serialization time

Checked against each project's documentation and package registries on 2026-12-15:

| Library | Version | Serialization-time validation | Where limits are enforced |
| :--- | :--- | :--- | :--- |
| DocumentFormat.OpenXml (Open XML SDK) | 3.5.1 (.NET) | None (`SpreadsheetDocument.Save()` writes XML directly) | Separate `OpenXmlValidator.Validate(doc)` pass |
| rust_xlsxwriter | 0.105.0 (Rust) | Write-only builder; no pre-built workbook re-serialization | Enforced on build/write calls (`add_worksheet`, `write_string`) |
| XlsxWriter | 3.2.x (Python) | Write-only builder | Enforced when adding worksheets, names, or cell data |
| excelize | 2.10.0 (Go) | `Save()` / `WriteTo()` serializes without re-validating cells | Enforced on mutation calls (`SetSheetName`, `SetRowHeight`, `SetColWidth`) |
| openpyxl | 3.1.5 (Python) | `Workbook.save()` serializes without scanning cell lengths or row/column bounds | Sheet title length and forbidden characters checked on worksheet assignment |
| Apache POI | 5.3.x / 5.4.x / 6.0.x (Java) | `Workbook.write(OutputStream)` serializes the workbook model as-is | Cell text limit (32,767) and sheet name rules enforced on mutation (`setCellValue`, `createSheet`) |
| rubyXL | 3.4.43 (Ruby) | `Workbook#write` serializes the in-memory DOM without Excel limit checks | Schema-driven object model without a strict-mode export gate |
| caxlsx | 4.5.0 (Ruby) | `Package#serialize` writes XML without a separate strict-mode rescan | Option validation performed on DSL construction |

## Options Considered

### Option A: Support `strict_excel_mode: false` on `Xlsxrb.write(workbook)` as an opt-in keyword

Accept `strict_excel_mode:` on `Elements::Workbook` writes, defaulting to `false`, while still rejecting `default_font:` with `ArgumentError`.

Rejected because:
- The same `Xlsxrb.write` method would have opposite defaults depending on whether a block (`strict_excel_mode: true`) or an `Elements::Workbook` (`strict_excel_mode: false`) is passed.
- Mixing specification validation into serialization duplicates the role of `Elements::Workbook#valid?` / `#errors`.

### Option B: Default `strict_excel_mode: true` on `Xlsxrb.write(workbook)`

Run strict Excel limit validation by default whenever writing an `Elements::Workbook`.

Rejected because:
- Round-tripping third-party non-compliant files would raise errors by default during `Xlsxrb.write(Xlsxrb.load(path))`.
- Callers who opted out during construction with `Xlsxrb.build(strict_excel_mode: false)` would be forced to pass `strict_excel_mode: false` a second time to `Xlsxrb.write`.
- Workbooks already validated during `Xlsxrb.build` would undergo an unnecessary full scan on write.

### Option C: Keep `Xlsxrb.write(workbook)` as a pure serializer and validate the full Excel limit set on demand via `Workbook#errors` / `#valid?`

Reject build-only options (`strict_excel_mode:` and `default_font:`) with `ArgumentError` when writing an `Elements::Workbook`, and unify full Excel specification validation in `Elements::Workbook#errors` and `#valid?` computed on demand.

Selected because:
- Responsibilities stay separated: building (`Xlsxrb.build` / streaming `Xlsxrb.write { ... }`) enforces `strict_excel_mode` during construction, the domain model (`Workbook#valid?` / `#errors`) validates the full Excel limit set on demand, and `Xlsxrb.write(workbook)` performs serialization without silently ignoring options or reversing defaults across overloads.
- Callers assembling `Elements::Workbook.new(...)` directly or editing a loaded workbook via `Workbook#with(...)` have a single, explicit check (`wb.valid?` / `wb.errors`) covering the same Excel limits enforced during building.

### On-demand validation vs eager pre-freeze caching

Computing `Workbook#errors` / `#valid?` on demand was chosen over validating and caching errors before freezing the workbook at construction time:

- Eager pre-freeze validation scans every sheet, row, column, and cell even when callers never inspect `#valid?` or `#errors`, and would repeat on every intermediate instance produced by chained `Workbook#with(...)` calls.
- Because `Elements::Workbook` is deeply frozen and Ractor-shareable ([ADR 0015](0015-freeze-returned-values.md), [ADR 0019](0019-immutable-frozen-classes-for-elements.md)), on-demand validation results cannot be lazily memoized on the frozen instance. Calling `#valid?` and `#errors` separately traverses the workbook twice, but the in-memory cost is modest (multi-million-row workbooks use streaming `Xlsxrb.write { ... }`), and callers validating large workbooks can inspect `errs = workbook.errors` in a single pass.
- Computing validation on demand unless an explicit `errors:` list was provided at construction also ensures `Workbook#with(...)` re-evaluates validation against updated sheets or properties instead of carrying over a stale cached array.

## Principles and Rules

1. `Xlsxrb.write` with an `Elements::Workbook` is a pure serializer: it writes the workbook as provided without rejecting Excel specification limit violations, and raises `ArgumentError` if build-only options (`strict_excel_mode:` or `default_font:`) are passed.
2. `strict_excel_mode:` and `default_font:` apply only to builder entry points (`Xlsxrb.build` and block-form `Xlsxrb.write` streaming).
3. `Elements::Workbook#errors` and `Elements::Workbook#valid?` validate on demand across the same Excel specification limits enforced by builder `strict_excel_mode` (covering workbook structure, sheet rules, references, dimensions, and child cell constraints), unless an explicit `errors:` list was provided at construction.
4. Callers who assemble or transform an in-memory workbook and want strict limit enforcement before serialization inspect `workbook.valid?` or `workbook.errors` prior to calling `Xlsxrb.write`.
