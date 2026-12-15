# ADR 0027: Single Canonical API Principle and Facade-Only Value-Object Constructors

- Status: Accepted
- Date: 2026-12-15
- Supersedes: [ADR 0002](0002-single-canonical-api-and-facade-consolidation.md)

## Context

Under [ADR 0002](0002-single-canonical-api-and-facade-consolidation.md) Section 6, `formula`, `array_formula`, `shared_formula`, `rich_text`, and `cell_error` delegators were added onto both workbook and worksheet builders (in both buffered and streaming modes) alongside the top-level `Xlsxrb` module constructors.

Those builder delegators carried no receiver state and added no worksheet or workbook context, yet duplicated five value-object constructors across four builder surfaces (20 redundant methods). Because the delegator signatures were maintained separately from `Xlsxrb.*`, parameter and type-signature drift appeared between the top-level constructors and builder wrappers (for example, `cached_value:` parameter typing in buffered vs. streaming builders). Continuing to expose identical stateless factories on every builder conflicted with the Single Canonical API Principle established in the rest of ADR 0002.

Cross-library comparison for value-object construction (checked 2026-12-15):

| Library | Stateless Value-Object Constructors |
| --- | --- |
| openpyxl (Python) | `ArrayFormula` / `CellRichText` classes (plain strings for standard formulas); no builder delegators |
| rust_xlsxwriter (Rust) | Standalone `Formula::new(...)` struct (`Worksheet::write_rich_string` accepts `(&Format, &str)` slices) |
| ExcelJS (JavaScript) | Plain cell value objects (`{ formula:, result: }`, `{ richText: [...] }`) assigned to `cell.value` |
| ClosedXML (.NET) | Direct cell properties and methods (`cell.FormulaA1`, `cell.GetRichText().AddText(...)`) |
| Apache POI (Java) | `CreationHelper#createRichTextString(...)` / standalone `XSSFRichTextString`; `cell.setCellFormula(...)` |
| excelize (Go) | `File#SetCellFormula` / `File#SetCellRichText` accepting `[]RichTextRun` structs |
| caxlsx (Ruby) | Standalone `Axlsx::RichText.new` (plain strings for formulas); no worksheet/workbook delegators |
| Open XML SDK (.NET) | Standalone OOXML element classes (`new CellFormula(...)`, `new InlineString(...)`) |

None of these libraries duplicate standalone stateless value constructors onto both workbook and worksheet builders.

## Options Considered

- Option A: Keep builder delegators on all builders (or on worksheet builders only).
  Rejected because the delegators depend on no builder state, duplicate `Xlsxrb.*`, expand code-completion noise across four DSL receivers, violate the Single Canonical API Principle, and invite cross-class signature drift.
- Option B (selected): Remove stateless value-object delegators from all builders and construct value objects exclusively through the top-level `Xlsxrb` facade (or direct `Elements::*` constructors).

## Principles and Rules

This ADR supersedes [ADR 0002](0002-single-canonical-api-and-facade-consolidation.md) and restates all rules that remain in force:

1. Single Canonical API Principle: every public capability in `xlsxrb` has one canonical entry point; compatibility aliases mirroring other gems belong in external adapters, not in the core gem.
2. Explicit and conflict-free top-level facade: public coordinate conversion, Excel date/time serial conversion, number/date formatting (`Xlsxrb.format_value`, avoiding `Kernel#format` shadowing), and sheet-name sanitization reside canonically on the top-level `Xlsxrb` module.
3. Domain separation for cell errors: Excel cell error values represent domain data rather than Ruby exceptions and are exposed as frozen domain value objects rather than subclasses of `StandardError`.
4. Facade-only value-object constructors (replaces ADR 0002 Section 6): stateless cell value objects (`formula`, `array_formula`, `shared_formula`, `rich_text`, `cell_error`, `hyperlink`, `comment`) are constructed solely via the top-level `Xlsxrb` facade (or `Elements::*`), never duplicated as delegators on workbook or worksheet builders.

## Consequences

- Calling `formula`, `array_formula`, `shared_formula`, `rich_text`, or `cell_error` on a workbook or worksheet builder raises `NoMethodError`.
- Call sites inside worksheet blocks use `Xlsxrb.formula(...)`, `Xlsxrb.rich_text(...)`, etc., which is slightly longer than `s.formula(...)` in exchange for a single canonical constructor surface, cleaner completion menus, and zero cross-builder signature drift.
