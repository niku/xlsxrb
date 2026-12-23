# ADR 0017: Raw Serial Cell Values with Explicit Temporal Typing

- Status: Superseded by [ADR 0036](0036-date-and-time-conversion-is-chosen-where-a-value-is-read.md)
- Date: 2026-12-13

## Context

In ECMA-376 SpreadsheetML, dates, datetimes, and times are stored as numeric serial numbers whose temporal meaning is conveyed only through cell number formats (such as `yyyy-mm-dd` or built-in date format IDs) alongside the workbook date system (`date1900` vs `date1904`). When exposing parsed or built cells in Ruby, readers and builders must choose whether cell values remain raw numeric serials or are converted into `Date` and `Time` objects by default, and whether built workbooks expose the same cell representation as loaded workbooks.

## Options Considered

### Option A: Automatically coerce formatted date and time serials into Ruby `Date` and `Time` by default

Inspect each cell's number format on every read and return `Date` or `Time` automatically whenever a numeric cell carries a date or time format.

Rejected because:
- Custom, ambiguous, or misapplied number formats on numeric spreadsheets can silently change numeric values into temporal objects.
- Coercing by default makes lossless inspection of the underlying serial number indirect and adds format-classification work to every numeric cell in streaming hot paths.

### Option B: Expose raw numeric serials only and leave conversion to standalone utility calls

Keep raw numeric values on every cell and require callers that need Ruby temporal objects to pass numbers and workbook flags to standalone conversion helpers manually.

Rejected because:
- Callers must manually resolve cell styles, extract number format strings, classify date versus datetime versus time-only formats, and pass the workbook's `date1904` epoch flag for every cell.

### Option C: Keep raw numeric serials by default and offer explicit per-cell and reader-level temporal typing

Expose raw numeric serials as the default cell value across both loaded and built workbooks, while providing both an explicit per-cell typed accessor and an opt-in reader mode that yields `Date` and `Time` values directly.

Selected because it keeps uncast reads fast and unambiguous, preserves parity between built and read-back cells under [ADR 0010](0010-one-dsl-for-built-and-streamed-workbooks.md), and gives callers two ergonomic paths to Ruby temporal objects without guessing number formats silently.

## Principles and Rules

Users of `xlsxrb` rely on the following observable rules:

1. Raw numeric serials by default: numeric cells formatted as dates or times expose their numeric Excel serial as their default cell value in both loaded and built workbooks, ensuring built workbooks match what is read back ([ADR 0010](0010-one-dsl-for-built-and-streamed-workbooks.md)).
2. Explicit per-cell temporal conversion: callers can request the format-interpreted Ruby `Date` or `Time` value of any cell on demand without enabling workbook-wide conversion or manually resolving styles and epoch flags.
3. Opt-in reader type casting: callers that want Ruby temporal objects directly in parsed cells and extracted row values can enable type casting at the reader entry point, applied consistently across streaming rows, row value arrays, and materialized worksheets.
4. Date boundary semantics: epoch selection (`date1900` vs `date1904`), serial 60 handling, and Day 0 time-only fractions follow [ADR 0001](0001-excel-date-system-boundary-handling.md).
5. Compatibility transition: aligning builder return values with read-back serials follows the deprecation policy in [docs/ARCHITECTURE.md](../ARCHITECTURE.md).

## Consequences

- Default reads return numeric serials deterministically and avoid format-inspection overhead on hot streaming paths unless type casting is requested.
- Loaded and built cells present a consistent value model.
- Callers that expect `Date` or `Time` instances directly from default cell values must either opt into reader type casting or query the explicit typed-value accessor, and note any builder alignment described in [docs/ARCHITECTURE.md](../ARCHITECTURE.md) and upgrade notes.
