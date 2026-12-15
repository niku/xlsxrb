# ADR 0028: Domain Ownership Governs API Layer Placement

- Status: Accepted
- Date: 2026-12-15

## Context

In ECMA-376 OOXML, the physical XML container where a setting is serialized does not always match the conceptual object that owns it. For example:
- Print area (`_xlnm.Print_Area`) and repeating print titles (`_xlnm.Print_Titles`) are stored inside workbook-level `<definedNames>` elements scoped via `localSheetId`, even though both settings control how a single worksheet is paginated and printed.
- Sheet visibility (`state`) is stored on `<sheet>` inside `workbook.xml` rather than inside `<sheetPr>` in the worksheet part, even though callers think of visibility as a property of the worksheet itself.

Previously, `xlsxrb` exposed worksheet-scoped print settings on both workbook builders (taking a `sheet:` argument) and worksheet builders, duplicating worksheet configuration across two layers with inverted receiver/argument order and blurring the boundary between workbook and worksheet APIs.

Cross-library comparison for worksheet-scoped print settings (checked 2026-12-15):

| Library | Print Area / Print Titles Placement |
| --- | --- |
| openpyxl (Python) | Worksheet (`ws.print_area`, `ws.print_title_rows`, `ws.print_title_cols`) |
| rust_xlsxwriter (Rust) | Worksheet (`Worksheet::set_print_area`, `set_repeat_rows`, `set_repeat_columns`) |
| ExcelJS (JavaScript) | Worksheet (`ws.pageSetup.printArea`, `printTitlesRow`, `printTitlesColumn`) |
| ClosedXML (.NET) | Worksheet (`ws.PageSetup.PrintAreas`, `SetRowsToRepeatAtTop`, `SetColumnsToRepeatAtLeft`) |
| Apache POI (Java) | Repeating rows/columns migrated to `Sheet` (`setRepeatingRows` / `setRepeatingColumns`; deprecated on `Workbook`), while `Workbook#setPrintArea(sheetIndex, ...)` remains on `Workbook` in a single place |
| excelize (Go) | Raw workbook defined-name API (`SetDefinedName` with `_xlnm.Print_Area` / `_xlnm.Print_Titles`) |
| caxlsx (Ruby) | Raw workbook defined-name API (`wb.add_defined_name` with `_xlnm.Print_Area` / `_xlnm.Print_Titles`) |
| Open XML SDK (.NET) | Raw workbook `<definedNames>` DOM (`DefinedName` appended to `Workbook.DefinedNames`) |

High-level libraries place worksheet-owned concepts on the worksheet layer rather than mirroring XML storage placement or duplicating entry points across layers.

## Options Considered

- Option A: Mirror physical XML storage placement across the public API (for example, placing print settings only on workbook builders because they serialize inside `<definedNames>`).
  Rejected because callers reason about spreadsheet concepts rather than OOXML part layout, and XML-driven placement breaks symmetry with worksheet models and streaming readers.
- Option B: Expose settings on both the conceptual owner layer and the XML storage layer.
  Rejected because duplicating the same setting across two layers introduces conflicting argument conventions and violates the Single Canonical API Principle ([ADR 0027](0027-single-canonical-api-and-facade-only-value-object-constructors.md)).
- Option C (selected): Place each API on the layer that conceptually owns the feature, independent of where ECMA-376 serializes it.

## Principles and Rules

1. Domain ownership governs API placement over physical XML storage: features belonging to a single worksheet live exclusively on the worksheet layer across builders, in-memory models, and streaming readers, even when ECMA-376 serializes them inside workbook-level XML elements such as `<definedNames>` or `<sheet>`.
2. Likewise, properties scoped to a distinct OOXML container (such as worksheet visibility vs `<sheetPr>`) are exposed through their owning concept rather than bundled into unrelated property containers.
3. General user-defined names that are not built-in per-sheet settings remain on the workbook layer and may carry an optional sheet scope.

## Consequences

- Calling worksheet-scoped print settings (`print_area`, `print_area=`, `print_titles`, `print_titles=`) on a workbook builder raises `NoMethodError`; callers configure them inside the worksheet block.
- Future API decisions evaluate conceptual ownership rather than raw XML part layout when assigning methods to workbook, worksheet, or cell layers.
