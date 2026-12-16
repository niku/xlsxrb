# ADR 0029: Positive-Intent Naming for Inverted OOXML Flags

- Status: Accepted
- Date: 2026-12-16

## Context

ECMA-376 OOXML defines boolean attributes whose XML truth value is inverted relative to everyday intent: `1` (`true`) means prohibited or suppressed, while `0` (`false`) means allowed or shown. For example:
- On `<sheetProtection>` (`CT_SheetProtection`), action flags use bare nouns where `1` means the action is prohibited (`sort="1"` blocks sorting; `selectLockedCells="1"` blocks selecting locked cells). In the Excel UI, those same options are presented positively under "Allow all users of this worksheet to".
- Earlier, the inverted `showDropDown` attribute on data validation (where `1` suppresses the dropdown arrow) was replaced by `hide_drop_down` to eliminate the same polarity trap.

Exposing bare OOXML names with inverted XML semantics forces callers to write counter-intuitive values (`sort: false` to allow sorting) and hides intent behind schema trivia. Default values returned by boolean predicates for omitted XML attributes are governed separately by [ADR 0030](0030-ecma376-default-values-for-boolean-predicates.md).

Cross-library comparison for sheet protection flags (checked 2026-12-15):

| Library | Action Flag Naming and Polarity |
| --- | --- |
| openpyxl (Python) | Raw OOXML names (`formatCells = False` allows, `selectLockedCells = True` blocks); XSD defaults |
| rust_xlsxwriter (Rust) | `ProtectionOptions` (`format_cells: true`, `edit_objects: true`, `select_locked_cells: true` all mean allowed) |
| ExcelJS (JavaScript) | `worksheet.protect(pw, { formatCells: true, sort: true })` (`true` means allowed; Excel UI defaults) |
| ClosedXML (.NET) | Fluent `AllowElement(XLSheetProtectionElements.Sort)` (`Allow*` makes permission explicit) |
| Apache POI (Java) | Prefix `lockFormatCells(true)`, `lockSort(true)` (`lock*` makes prohibition explicit) |
| excelize (Go) | `SheetProtectionOptions` (`FormatCells: true`, `Sort: true`, `EditObjects: true` all mean allowed) |
| caxlsx (Ruby) | Raw OOXML names (`format_cells = false` blocks/allows inconsistently with Excel UI) |
| Open XML SDK (.NET) | Direct 1:1 OOXML DOM wrapper (`true` means prohibited) |

High-level libraries either name polarity explicitly (`Allow*` / `lock*`) or flip flags so `true` matches user intent.

## Options Considered

Three perspectives compete here: raw OOXML XML fidelity (inverted `1` = prohibited), the Excel UI permission model (positive allow-list), and Ruby self-describing predicates with fail-fast migration.

- Option A (OOXML-first): Keep raw OOXML attribute names with inverted XML polarity (`sort: false` to allow sorting).
  Rejected because callers must negate intent on common operations, preserving the polarity trap already removed from data validation.
- Option B (invert polarity on existing bare names): Keep the same attribute names while flipping `true` to mean allowed.
  Rejected because existing callers passing `sort: false` would not fail at call sites and would silently invert permissions from allowed to prohibited. Bare nouns such as `objects` and `scenarios` also fail to state whether `true` protects or permits them.
- Option C-1 (selected — explicit positive-intent prefix with mechanical derivation): Rename inverted OOXML flags with an explicit intent prefix (`allow_` + `snake_case` ECMA-376 attribute name for sheet protection actions, matching the `hide_drop_down` precedent for data validation) so `true` directly matches what the name states, and reject legacy unprefixed names with `ArgumentError`.
  Unlike workbook protection (`lock_*`), which opts in to locking from an unlocked default, worksheet protection opts in to allowing actions from a locked default, so each protection API pairs positive `true` flags with the options callers change most often. A variant renaming two attributes (`allow_edit_objects`, `allow_edit_scenarios`) was rejected in favor of strict mechanical derivation from ECMA-376 attribute names with no exceptions.
- Option C-2 (explicit `lock_*` prefix with XML polarity): Prefix sheet protection actions with `lock_` where `true` means prohibited.
  Rejected because common worksheet protection configurations specify what remains permitted (`allow_sort: true`), whereas `lock_` forces double negatives (`lock_sort: false`) opposite to spreadsheet protection dialogs.

## Principles and Rules

1. Positive-intent naming for inverted OOXML flags: when an ECMA-376 boolean attribute encodes prohibition or suppression as `1`/`true`, the public API names it explicitly after the positive or observable intent (for example `allow_*` for sheet protection actions and `hide_drop_down` for data-validation arrow suppression) so `true` never contradicts the name.
2. Uniform mechanical derivation: sheet protection action attributes derive mechanically as `allow_` plus the `snake_case` ECMA-376 `CT_SheetProtection` attribute name without ad-hoc exceptions, while `sheet` controls whether protection itself is active. (Omitted-attribute default values on boolean predicates follow [ADR 0030](0030-ecma376-default-values-for-boolean-predicates.md).)
3. Fail-fast migration: removed unprefixed legacy action keywords are rejected with `ArgumentError` rather than accepted alongside `allow_*`.

## Consequences

- Callers configuring or reading inverted flags observe unambiguous polarity (`allow_sort: true`, `allow_select_locked_cells: false`, `hide_drop_down: true`).
- Passing legacy unprefixed sheet protection action keywords raises `ArgumentError`, preventing silent meaning inversion during upgrades.
