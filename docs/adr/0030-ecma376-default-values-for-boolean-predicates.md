# ADR 0030: ECMA-376 Default Values for Boolean Predicates

- Status: Accepted
- Date: 2026-12-16

## Context

In ECMA-376 Part 1 SpreadsheetML (`sml.xsd`), many optional boolean attributes default to `true` when omitted from XML, and `CT_CellProtection/@locked` defaults to `true` per ECMA-376 Part 1 §18.8.33 and Excel behavior even though the XSD attribute omits a `default` facet. Because SpreadsheetML serializers routinely omit attributes matching the specification default, real-world workbooks omit attributes such as `showGridLines`, `rowGrandTotals`, `aboveAverage`, and `locked`.

Previously, `xlsxrb` handled omitted (`nil`) attributes inconsistently across boolean predicates (`foo?`):
- Some predicates already returned the ECMA-376 default `true` when `nil` (for example `show_sheet_tabs?`, `show_button?`, `outline?`, and the four default-allowed sheet protection flags such as `allow_objects?`).
- Others returned `false` when `nil` despite an ECMA-376 default of `true` (for example `show_grid_lines?`, `row_grand_totals?`, `locked?`, and `above_average?`).

This inconsistency caused round-trip and inspection defects: writing an explicit default (`true`, omitted in XML) or loading an ordinary Excel worksheet caused predicates to report `false`.

Cross-library comparison for default-`true` SpreadsheetML booleans (checked 2026-12-16):

| Library | Omitted Default-`true` Booleans Behavior |
| --- | --- |
| Apache POI (Java) | Predicate/getter methods return specification defaults (`isDisplayGridlines() == true`, `isDisplayZeros() == true`, `getLocked() == true`) |
| ClosedXML (.NET) | Properties return specification defaults (`ShowGridLines == true`, `ShowZeros == true`, `Protection.Locked == true`) |
| ExcelJS (JavaScript) | `cell.protection.locked` defaults to `true`; `views[].showGridLines` defaults to `true` |
| openpyxl (Python) | Mixed: `Protection.locked` defaults to `True`, while `SheetView.showGridLines` exposes `None` |
| Open XML SDK (.NET) | Low-level XML DOM exposes `null` for omitted attributes |

High-level spreadsheet models consistently return the effective ECMA-376 default (`true`) when inspecting properties whose omitted XML value means `true`.

## Options Considered

Three criteria compete here: effective specification fidelity on read/round-trip, Ruby non-nil `Boolean` (`bool`) predicate semantics, and preserving minimal XML serialization (`nil` meaning omitted).

- Option A (selected): Keep internal attributes (`@attr`) and `to_h` representation as `nil` when omitted, while boolean predicate methods (`foo?`) return the effective ECMA-376 default (`!= false` for attributes whose specification default is `true`, and `false` for attributes whose specification default is `false`).
  For conditional attributes whose ECMA-376 element spans multiple rule kinds or states:
  - Sub-option 1 (selected): Apply default `true` only within the governing context (for example `above_average?` defaults to `true` only when `type == :above_average`, matching `totals_row_shown?` defaulting to `true` only when `totals_row_count > 0`).
  - Sub-option 2 (rejected): Return `@above_average != false` unconditionally regardless of `type`. Rejected because `above_average?` would evaluate to `true` on rule types where `above_average` does not apply.
- Option B: Return `@attr ? true : false` (`false` when `nil`) uniformly across all classes.
  Rejected because reading a standard workbook or round-tripping explicit defaults reports `false`, contradicting actual spreadsheet behavior.
- Option C: Return three-state values (`true` / `false` / `nil`) from predicates.
  Rejected because Ruby predicate methods (`foo?`) in `xlsxrb` return `bool`, `nil` forces every caller to re-encode ECMA-376 defaults (`!= false`), and `to_h.key?(:attr)` already distinguishes explicit values from XML omission.

## Principles and Rules

1. Effective specification defaults on predicates: Every boolean predicate (`foo?`) on value objects reports the effective ECMA-376 default when the attribute is unspecified (`nil`) rather than returning `false` uniformly. Attributes whose specification default is `true` (including `Protection#locked?` per ECMA-376 Part 1 §18.8.33) return `true` unless explicitly `false`.
2. Context-scoped defaults: Where an XSD attribute with `default="true"` is meaningful only for a particular variant or state (such as `aboveAverage` on `:above_average` conditional format rules or `totalsRowShown` on tables with a totals row), the predicate returns `true` by default only in that active context and `false` otherwise when unspecified.
3. Minimal serialization preserved: Internal attributes and `to_h` retain `nil` (omitted from `to_h`) when not explicitly specified, so minimal XML output and `to_h.key?` distinction between explicit and omitted attributes remain unchanged.

## Consequences

- Reading ordinary Excel files or inspecting empty value objects yields effective specification defaults (for example `show_grid_lines?`, `row_grand_totals?`, `locked?`, and `allow_objects?` return `true` when omitted).
- Round-tripping default-`true` settings preserves predicate truth values even though XML writers omit default attributes.
- Callers that instantiated empty value objects and previously expected `false` from default-`true` predicates now observe `true`, matching pre-existing default-`true` predicates such as `show_sheet_tabs?`, `show_button?`, and `outline?`.
