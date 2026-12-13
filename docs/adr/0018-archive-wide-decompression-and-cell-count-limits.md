# ADR 0018: Archive-Wide Decompression and Cell-Count Resource Limits

- Status: Accepted
- Date: 2026-12-13

## Context

Per-entry uncompressed byte limits protect readers against a single ZIP entry inflating without bound, but leave two amplification vectors open when opening untrusted workbooks:

1. Multi-entry cumulative archive inflation: an archive containing many moderate entries—each individually below the per-entry cap—can still expand to many gigabytes in aggregate during sequential part reads or archive-wide scans.
2. Small-XML cell multiplication: highly repetitive XML cell markup with tiny repeated values compresses well inside a valid per-entry size bound yet expands into tens of millions of parsed row and cell allocations when loaded into memory.

At the same time, legitimate analytics and reporting pipelines may process multi-gigabyte streaming workbooks or unusually large spreadsheets, so default bounds cannot permanently block trusted workloads.

## Options Considered

### Option A: Rely solely on per-entry uncompressed size limits or per-read-call byte caps

Keep only the existing single-entry uncompressed byte limit, or count inflated bytes only within each individual read call, leaving aggregate archive size and total parsed cell count unbounded.

Rejected because:
- Split payloads across dozens or hundreds of entries bypass per-entry and per-read-call bounds cleanly as long as no single part read exceeds the cap.
- External wrappers only see parsed rows after full-sheet XML or shared-string structures have already been allocated in memory.

### Option B: Impose fixed, non-overridable global byte and cell limits unconditionally

Hardcode mandatory cumulative byte and total cell ceilings across both streaming and in-memory readers without caller configuration.

Rejected because:
- Streaming iteration handles unbounded row counts in constant memory, so applying a fixed cell cap indiscriminately to unconfigured streaming reads unnecessarily rejects legitimate sequential pipelines.
- Trusted offline pipelines processing verified oversized workbooks need an explicit way to raise or disable defaults.

### Option C: Track cumulative archive bytes and parsed cells per workbook handle with overridable defaults

Track decompressed bytes cumulatively per open archive reader handle and apply a finite positive default archive byte cap across workbook and archive readers, plus a finite positive default cell-count cap during in-memory workbook loading (concrete default values are documented in public constants and YARD reference), while keeping both limits explicitly configurable (including raising or disabling them per read call) and leaving unconfigured streaming iteration bounded in byte size without an artificial default cell ceiling.

Selected because cumulative per-handle tracking closes multi-entry amplification before unbounded allocations occur, per-workbook cell counting stops DOM explosion before full retention, streaming preserves $O(1)$ memory for arbitrarily long valid workbooks, and trusted callers retain explicit overrides.

## Principles and Rules

Users of `xlsxrb` rely on the following observable rules:

1. Cumulative archive decompression is bounded per handle: reading or scanning entries tracks total decompressed bytes cumulatively across all entries accessed on a workbook or archive handle and fails fast with a ZIP-bomb error once the aggregate limit is exceeded.
2. In-memory workbook loading bounds parsed cell counts: loading a workbook into memory rejects inputs whose cumulative cell count across worksheets exceeds the configured ceiling before retaining further rows.
3. Streaming readers keep byte safety without default row truncation: streaming reads apply archive-wide byte caps while leaving cell-count caps unset unless a caller explicitly requests a workbook cell cap.
4. Callers can override or disable resource limits explicitly: valid positive integer limits restrict usage for untrusted inputs, `nil` disables an optional limit when explicitly requested, and non-positive or non-integer limits fail immediately with `ArgumentError`.
5. No silent truncation: exceeding an archive byte cap or cell cap raises an explicit error rather than truncating sheets or rows silently.
6. Compatibility transition: introducing opt-in limits and activating default caps follow the deprecation and minor-release compatibility policy in [docs/ARCHITECTURE.md](../ARCHITECTURE.md).

## Consequences

- Workbook and archive readers gain defense-in-depth against multi-part ZIP bombs and small-payload cell explosions without sacrificing streaming throughput when optional cell counting is disabled.
- Callers reading trusted archives whose cumulative size or cell count exceeds the documented defaults must pass an explicit higher limit, pass `nil` to disable the limit, or iterate lazily via streaming reads.
- Concrete numeric defaults remain configurable in one documented place (public constants and YARD documentation) rather than frozen into architectural history.
