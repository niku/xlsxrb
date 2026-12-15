# ADR 0025: Separate Workbook Properties, View, and Calculation Metadata

- Status: Accepted
- Date: 2026-12-15

## Context

In ECMA-376 Part 1 (`xl/workbook.xml`), workbook-level settings live across three distinct XML elements:
1. `<workbookPr>` (`CT_WorkbookPr`): workbook behavior properties such as the date system, VBA code name, filter privacy, default theme version, refresh-all-connections flag, and external link update policy.
2. `<bookViews><workbookView>` (`CT_BookView`): window and tab display settings such as the active tab, first visible tab, tab visibility, and tab-to-scrollbar ratio.
3. `<calcPr>` (`CT_CalcPr`): calculation configuration such as recalculation on load.

Previously, `xlsxrb` grouped all three categories into `Elements::WorkbookProperties` while already separating the worksheet counterparts (`sheet_properties`, `sheet_view`, `sheet_calc_properties`) and low-level OOXML structures. That grouping mixed distinct ECMA-376 elements inside a single value object and forced future `<workbookView>` or `<calcPr>` additions to land in the wrong container.

Sheet-reference naming and unset fallback behavior across workbook models and view metadata are specified separately in [ADR 0026](0026-indexing-conventions-and-sheet-reference-naming.md).

### How other spreadsheet libraries structure workbook properties, views, and calculation settings

Checked against each project's documentation and package releases on 2026-12-15:

| Library | Version | Separation of `<workbookPr>` / `<workbookView>` / `<calcPr>` |
| :--- | :--- | :--- |
| DocumentFormat.OpenXml | 3.5.1 (.NET) | Three separate elements: `WorkbookProperties`, `BookViews` (`WorkbookView`), `CalculationProperties` |
| openpyxl | 3.1.5 (Python) | Three separate surfaces: workbook properties (`epoch`/`code_name`), `wb.views` (`BookView`), `wb.calculation` (`CalcProperties`) |
| ExcelJS | 4.4.0 (JS/TS) | Three separate surfaces: `wb.properties`, `wb.views`, `wb.calcProperties` |
| excelize | 2.10.0 (Go) | `WorkbookProps` and `CalcProps` separated; `BookViews` stored separately |
| Apache POI | 5.3.x / 5.4.x / 6.0.x (Java) | Separate XML beans under `CTWorkbook` (`workbookPr`, `bookViews`, `calcPr`) |
| caxlsx | 4.5.0 (Ruby) | `Workbook#date1904` separated from `WorkbookView` (`wb.add_view`) |
| rust_xlsxwriter | 0.105.0 (Rust) | View state exposed separately via sheet-level builder methods |

Across schema-aligned read/write libraries, `<workbookPr>`, `<bookViews><workbookView>`, and `<calcPr>` are kept distinct.

## Options Considered

### Option A: Keep all settings on `WorkbookProperties`

Leave view settings and calculation settings on `WorkbookProperties`.

Rejected because:
- It leaves `Workbook` inconsistent with `Worksheet`, low-level OOXML accessors, ECMA-376 structure, and other OOXML libraries.
- Exposing additional `<workbookView>` or `<calcPr>` attributes in future releases would require relocating attributes later in another breaking change.

### Option B: Extract `WorkbookView` only and keep calculation settings on `WorkbookProperties`

Separate `<workbookView>` attributes into `Elements::WorkbookView` while leaving `<calcPr>` settings on `WorkbookProperties`.

Rejected because:
- `<calcPr>` belongs to a distinct OOXML element (`CT_CalcPr`), just as `Elements::SheetCalcProperties` isolates `<sheetCalcPr>` on worksheets.
- Separating `<calcPr>` only partially would postpone a second breaking relocation when calculation settings expand.

### Option C: Split into `WorkbookProperties` (`<workbookPr>`), `WorkbookView` (`<workbookView>`), and `CalcProperties` (`<calcPr>`)

Restrict `Elements::WorkbookProperties` to `<workbookPr>` attributes, introduce `Elements::WorkbookView` for `<workbookView>` attributes, and introduce `Elements::CalcProperties` for `<calcPr>` attributes. Expose corresponding `workbook_view` and `calc_properties` accessors on workbooks and builders, while retaining top-level convenience view delegates synchronized with `workbook_view`.

Selected because:
- Workbook models match ECMA-376 structure, worksheet models, low-level OOXML readers, and cross-ecosystem conventions in a single change.
- Convenience delegates keep common builder workflows concise while preserving strict separation in metadata value objects.

## Principles and Rules

1. Three-part workbook metadata model:
   - `Elements::WorkbookProperties` (`workbook_properties`) contains only `<workbookPr>` attributes.
   - `Elements::WorkbookView` (`workbook_view`) contains only `<workbookView>` attributes.
   - `Elements::CalcProperties` (`calc_properties`) contains only `<calcPr>` attributes.
2. Passing `<workbookView>` or `<calcPr>` keywords to `WorkbookProperties` or `workbook_properties` is rejected with `ArgumentError`.
3. Both in-memory and streaming workbook builders expose `workbook_view` / `workbook_view=` and `calc_properties` / `calc_properties=` alongside synchronized top-level convenience view accessors, validating strict metadata keywords before mutating state.
