# ADR 0022: No Dedicated Shared-Strings Entry Count Limit

- Status: Accepted
- Date: 2026-12-15

## Context

[ADR 0018](0018-archive-wide-decompression-and-cell-count-limits.md) established archive-wide cumulative decompression bounds and an in-memory total cell count limit alongside the per-entry uncompressed size limit. During workbook reading (including streaming reads), the OOXML shared string table (`xl/sharedStrings.xml`) is parsed into an in-memory lookup table before worksheet rows are iterated so cell string indices can be resolved.

Because minimal shared-string elements (`<si/>` at 5 bytes or `<si><t>a</t></si>` at 17 bytes) can pack tens of millions of entries within a 500 MB per-entry decompression limit, adding a fourth limit parameter (`max_shared_strings`) to reader entry points was evaluated.

However, adding a dedicated shared-strings count parameter introduces usability and design drawbacks:

1. Exposing an OOXML storage detail on top-level reader APIs: callers understand file byte sizes and spreadsheet cell counts directly, whereas the shared string table is an internal OOXML optimization mechanism whose count differs unpredictably depending on whether a writer deduplicates strings or emits inline strings.
2. Parameter proliferation and misconfiguration risk: reader entry points already expose three resource-limit controls (per-entry bytes, archive-wide cumulative bytes, and workbook cell count). Adding a fourth similar cap blurs the distinction among limits and encourages callers who hit an unexpected error to disable all bounds (`nil`) at once.
3. Linear memory proportionality with uncompressed bytes: shared-string heap usage scales linearly (roughly 2x to 4x) with the uncompressed XML byte size of the shared-strings part, unlike worksheet XML where repeated cells multiply into rich domain objects across full in-memory sheets. Callers reading untrusted files in memory-constrained environments can already bound shared-string memory directly by tightening the per-entry or cumulative uncompressed byte limits.

### How other libraries handle shared-string resource bounds

Checked against each project's documentation and package registries on 2026-12-15:

| Library | Version | Shared-strings count limit | Primary resource bound |
| :--- | :--- | :--- | :--- |
| Roo | 4.0.0 (Ruby) | None | Underlying file/ZIP parsing |
| rubyXL | 3.4.43 (Ruby) | None | Full in-memory workbook parsing; memory scales with XML size |
| openpyxl | 3.1.5 (Python) | None (`load_workbook(filename, read_only, keep_vba, data_only, keep_links, rich_text)`) | `read_only=True` streaming and underlying XML parser |
| excelize | 2.10.0 (Go) | None | Byte caps (`UnzipSizeLimit`, default 16 GB; `UnzipXMLSizeLimit`, default 16 MB temp-file spillover for worksheets and shared strings) |
| Apache POI | 5.3.x / 5.4.x / 6.0.x (Java) | None by default | `ZipSecureFile` (`MinInflateRatio`, `MaxEntrySize`, `MaxTextSize`) alongside `ReadOnlySharedStringsTable` |
| calamine | 0.40.0 (Rust) | None | Internal structural parser guards and streaming XML tokenizer |
| DocumentFormat.OpenXml (Open XML SDK) | 3.5.1 (.NET) | None | Per-part size cap via `OpenSettings.MaxCharactersInPart` (`0` = unlimited) applied uniformly to any XML part rather than a shared-strings entry count |

## Options Considered

### Option A: Retain existing byte and cell-count limits without adding a shared-strings count limit

Keep the three existing resource-limit controls defined under [ADR 0018](0018-archive-wide-decompression-and-cell-count-limits.md) and omit a dedicated shared-strings entry count parameter.

Selected because:
- It keeps reader resource controls minimal and aligned with user-visible concepts (bytes and cells) rather than OOXML internal table structures.
- Tightening per-entry or cumulative archive byte bounds already limits shared-string memory linearly.
- It matches mainstream spreadsheet libraries and leaves room for internal memory reductions (such as disk-backed spillover for oversized shared string tables) without adding error-threshold knobs to public APIs.

### Option B: Add an opt-in shared-strings count limit defaulting to unlimited

Add a fourth reader keyword option (`max_shared_strings`, defaulting to `nil`) so callers can reject workbooks whose shared string table exceeds a given entry count.

Rejected because:
- Callers needing tighter memory bounds for untrusted inputs can already configure smaller per-entry or archive-wide byte caps, making a separate OOXML entry-count knob redundant while increasing API surface area.
- An opt-in threshold set to unlimited by default provides no protection unless callers learn and specify it.

### Option C: Enforce a default shared-strings count limit across in-memory and streaming reads

Add a shared-strings count parameter and enable a default ceiling on both in-memory loading and streaming iteration.

Rejected because:
- Imposing an element-count ceiling on streaming reads conflicts with the principle in [ADR 0018](0018-archive-wide-decompression-and-cell-count-limits.md) that streaming iteration bounds decompressed byte size without imposing an artificial default row or element ceiling.
- Legitimate large workbooks with millions of distinct shared strings would fail during streaming reads even when memory and byte limits permit processing.

## Principles and Rules

1. Minimal, user-meaningful resource limit surface: reader resource bounds remain expressed in terms users understand—uncompressed byte sizes (per entry and archive-wide) and total parsed cell counts—as established by [ADR 0018](0018-archive-wide-decompression-and-cell-count-limits.md), without adding an OOXML shared-strings entry count parameter.
2. Shared-string memory is bounded via byte limits: callers processing untrusted archives in memory-constrained environments control shared-string memory footprint by tightening the per-entry or archive-wide uncompressed byte limits.
