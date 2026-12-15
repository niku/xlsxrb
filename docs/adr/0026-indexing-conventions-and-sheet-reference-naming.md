# ADR 0026: Indexing Conventions, Builder/Reader Symmetry, and Sheet-Reference Naming

- Status: Accepted
- Date: 2026-12-15
- Supersedes: [ADR 0004](0004-zero-based-indexing-and-builder-reader-symmetry.md)

## Context

[ADR 0004](0004-zero-based-indexing-and-builder-reader-symmetry.md) standardized 0-based numeric indexing, singular-builder/plural-reader symmetry, full `column` spelling, structured chart axes, and canonical worksheet property names. Its Section 6 renamed `:active_tab` to `:active_sheet` on `Elements::WorkbookProperties` and exposed `#active_sheet_index` and `#active_sheet` on `Elements::Workbook`.

Separating `<workbookView>` out of `WorkbookProperties` ([ADR 0025](0025-workbook-properties-view-and-calc-separation.md)) highlighted two remaining sheet-reference inconsistencies:

1. Type asymmetry on `Workbook`: `active_sheet` returned an `Elements::Worksheet` (falling back to the first sheet when unset) alongside `active_sheet_index` (`Integer` or `nil`), whereas `first_sheet` returned an `Integer` index with no `first_sheet_index` counterpart.
2. Same-name type collision across layers: `active_sheet` meant `Elements::Worksheet` on `Workbook`, while `active_sheet` meant `Integer` on property/view metadata.

This ADR supersedes [ADR 0004](0004-zero-based-indexing-and-builder-reader-symmetry.md), restating every rule that remains in force while replacing Section 6 with uniform `*_sheet` vs `*_sheet_index` naming and matching unset fallback behavior.

### How other spreadsheet libraries name active-sheet and first-visible-tab references

Checked against each project's documentation and package releases on 2026-12-15:

| Library | Version | Active sheet / first visible tab API |
| :--- | :--- | :--- |
| DocumentFormat.OpenXml | 3.5.1 (.NET) | `WorkbookView.ActiveTab`, `WorkbookView.FirstSheet` (`UInt32Value`, 0-based) |
| openpyxl | 3.1.5 (Python) | `wb.active` (`Worksheet` object) vs `BookView.activeTab`/`firstSheet` (0-based integer) |
| ExcelJS | 4.4.0 (JS/TS) | `views[0].activeTab`, `views[0].firstSheet` (0-based integer) |
| excelize | 2.10.0 (Go) | `SetActiveSheet(index int)` / `GetActiveSheetIndex() int` (0-based integer) |
| Apache POI | 5.3.x / 5.4.x / 6.0.x (Java) | `getActiveSheetIndex()` / `getFirstVisibleTab()` (0-based integer) |
| caxlsx | 4.5.0 (Ruby) | `WorkbookView#active_tab` (0-based integer) |
| rust_xlsxwriter | 0.105.0 (Rust) | Sheet-scoped booleans (`set_active`, `set_first_tab`) |

Read/write libraries distinguish APIs returning worksheet objects from APIs returning 0-based integer indices.

## Options Considered

### Sheet-reference naming and types

#### Option A: Uniform `*_sheet` (Worksheet) vs `*_sheet_index` (0-based Integer) across `Workbook` and view metadata

Standardize `active_sheet` and `first_sheet` on `Workbook` to return `Elements::Worksheet?`, and `active_sheet_index` and `first_sheet_index` (both on `Workbook` and on view metadata) to hold the 0-based `Integer?` index.

Selected because:
- A single rule applies across every model class: `*_sheet` refers to a worksheet object and `*_sheet_index` refers to a 0-based integer index.
- Same-name type collisions (`Worksheet` vs `Integer`) disappear.
- Explicit numeric member names clarify integer semantics and keep `active_tab` retired.

#### Option B: Keep integer members named `active_sheet` and `first_sheet` on metadata and change only `Workbook`

Change `Workbook#first_sheet` to return `Elements::Worksheet?` and add `Workbook#first_sheet_index`, while keeping `active_sheet` and `first_sheet` as integers on view metadata.

Rejected because:
- The same identifier continues to mean `Worksheet` on a workbook and `Integer` on its view metadata record.

#### Option C: Use XML attribute names `active_tab` / `first_sheet` on view metadata

Name view metadata members `active_tab` and `first_sheet` to mirror OOXML `<workbookView>` attributes verbatim.

Rejected because:
- It reintroduces `active_tab` after ADR 0004 deprecated it in favor of `sheet` terminology, and preserves conflicting return types for `first_sheet`.

### Unset `Workbook#first_sheet` fallback behavior

#### Option I: Return the first sheet when `first_sheet_index` is unset (matching `Workbook#active_sheet`)

Return `nil` from `first_sheet_index` when omitted from XML, and resolve `first_sheet` to `sheets[first_sheet_index]` or `sheets.first` when `first_sheet_index` is `nil`.

Selected because:
- ECMA-376 defines `0` as the default for both `activeTab` and `firstSheet`.
- `active_sheet` and `first_sheet` follow identical contracts: `*_sheet_index` reports the explicitly configured index (`nil` if omitted), and `*_sheet` returns the effective worksheet.

#### Option II: Return `nil` from `Workbook#first_sheet` when unset

Leave `first_sheet` as `nil` when `first_sheet_index` is `nil`.

Rejected because:
- It creates behavioral asymmetry between `active_sheet` (returns the first sheet when unset) and `first_sheet`. Callers needing to check whether `firstSheet` was explicitly set can check `first_sheet_index.nil?`.

## Principles and Rules

This ADR supersedes [ADR 0004](0004-zero-based-indexing-and-builder-reader-symmetry.md) and restates all rules that remain in force alongside the updated sheet-reference contract:

1. Uniform 0-based numeric indexing: all numeric row and column parameters and bounds in Ruby methods are strictly 0-based (row 0 is Excel row 1, column 0 is Excel column A). String A1 references (`"A1:C10"`, `"1:2"`, `"A:B"`) represent standard spreadsheet notation and remain 1-based.
2. Singular builder / plural reader symmetry: DSL methods that construct a single item use the singular noun, while reader methods querying collections use the plural noun (replacing verb-style and XML-literal builder names).
3. Full `column` English spelling: public methods, keywords, and element attributes spell out `column` / `columns` rather than `col` / `cols`.
4. Structured chart axes and canonical worksheet property names: chart axes expose structured category and value axis hashes rather than bare title readers, and worksheet constructors and readers use full canonical property names (`sheet_calc_properties`, `phonetic_properties`, `background_image`).
5. Sheet-reference naming rule (replaces ADR 0004 Section 6): across workbook models and view metadata, `active_sheet` and `first_sheet` always refer to `Elements::Worksheet?` objects (or sheet name/index inputs on high-level builders), and `active_sheet_index` and `first_sheet_index` always refer to 0-based `Integer?` indices.
6. Unset sheet-reference fallback rule: `active_sheet_index` and `first_sheet_index` return `nil` when not explicitly set; `active_sheet` and `first_sheet` resolve to `sheets[index]` when indexed or fall back to the first sheet otherwise.
