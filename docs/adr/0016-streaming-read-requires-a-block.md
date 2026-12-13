# ADR 0016: Streaming Read Requires a Block

- Status: Accepted
- Date: 2026-12-13
- Supersedes: [ADR 0007](0007-four-pillar-io-architecture-and-modify-deprecation.md)

## Context

`xlsxrb` separates workbook I/O into four canonical entry points across two axes—streaming (`read` and `write` with a block) and in-memory random access (`load` and `build`)—and forbids in-place modification of worksheet XML inside an archive. Under [ADR 0007](0007-four-pillar-io-architecture-and-modify-deprecation.md), calling streaming `read` without a block returned an `Enumerator` yielding streaming sheet objects rather than an unclosed workbook handle.

Re-examining that design revealed four structural defects that do not affect line-oriented iterators such as `File.foreach`:

1. Lazy handle rather than a self-contained value: `File.foreach` yields self-contained `String` lines that remain valid after the underlying file closes. By contrast, streaming workbook `read` yields lazy sheet handles backed by an open ZIP archive reader without having parsed the rows yet. Standard `Enumerator` operations (`first`, `find`, `to_a`) return those sheet handles immediately after `read`'s `ensure` clause closes the archive reader.
2. Usability and source-type divergence: when the source is a chunk enumerable (`Enumerable` of strings), closing the archive reader closes and unlinks its backing temporary file, so iterating rows or materializing a sheet obtained via `.first` or `.to_a` fails with `IOError: closed stream`. When the source is a file path, on-demand reopening by filename hides the lifecycle bug in local tests until the caller passes a chunk stream or an unlinked temporary file (`Errno::ENOENT`). Furthermore, callers who mistakenly invoke `read(path)` in place of `load(path)` receive an `Enumerator` instead of failing fast, deferring failure to an unrelated downstream `NoMethodError`.
3. Resource management: advancing a returned `Enumerator` externally via `Enumerator#next` suspends execution before the `ensure` block runs, keeping file descriptors—and, for chunk streams, full-archive temporary files on disk—open until exhaustion or garbage collection, while `Enumerator` provides no explicit `close` method. Collecting sheets with `.to_a` and reading rows afterward repeatedly reopens path-backed archives. For encrypted workbooks, source preparation decrypts into memory eagerly when `read` is called even if the returned `Enumerator` is never iterated.
4. Security (TOCTOU): reopening a closed path-backed archive by filename and seeking to Central Directory offsets cached during initial sheet enumeration introduces a time-of-check-to-time-of-use hazard if the file at that path changes between enumeration and row iteration.

## Options Considered

### Option A: Keep returning an `Enumerator` when streaming `read` is called without a block

Preserve the blockless `Enumerator` behavior established in ADR 0007 so idioms such as `read(path).map(&:name)` work without a block.

Rejected because:
- It produces silent divergence between file paths and chunk or unlinked sources (`IOError` / `Errno::ENOENT` after `.first` or `.to_a`).
- External iteration suspends before `ensure`, leaking file descriptors and temporary files with no explicit `close`.
- Reopening path sources by filename against cached offsets creates a TOCTOU window, and encrypted sources decrypt eagerly without iteration.
- Confusing `read` with `load` fails with downstream method errors rather than failing fast at the call site.

### Option B: Return a lazy workbook handle with an explicit `close` method

Return an unmanaged streaming workbook object from blockless `read` and require callers to call `close` after finishing row iteration.

Rejected because:
- Callers routinely omit `close` on error paths or in long-running server and worker processes, leaking file descriptors and temporary files.
- Re-introducing a closed-state workbook blurs the boundary between streaming iteration and in-memory random-access workbooks.

### Option C: Materialize all sheets into memory when `read` is called without a block

Eagerly parse and load the workbook when no block is supplied to `read`, returning an in-memory workbook or sheet list.

Rejected because:
- Callers invoking `read` specifically expect $O(1)$ streaming memory rather than full DOM allocation.
- Returning a materialized workbook duplicates the dedicated in-memory `load` entry point and re-introduces conditional behavior on a single entry point.

### Option D: Require a block on streaming `read` and keep row-level `Enumerator` returns inside the block

Make a block mandatory when calling streaming `read` (raising `ArgumentError` when omitted), while retaining `load` as the blockless entry point for full in-memory access and keeping row-level `Enumerator` returns on streaming sheets inside the `read` block.

Selected because it ties the lifetime of archive readers, file descriptors, and temporary files deterministically to the block scope across every input kind, prevents deferred `IOError` and TOCTOU reopening bugs, eliminates ambiguity between `read` and `load` at call time, and still permits Ruby `Enumerable` composition on rows while the archive remains open inside the block.

## Principles and Rules

This ADR restates all architectural rules from [ADR 0007](0007-four-pillar-io-architecture-and-modify-deprecation.md) that remain in force alongside the block requirement on streaming `read`:

1. Four-pillar I/O separation: input separates block-scoped $O(1)$ streaming (`read`) from blockless full-workbook in-memory loading (`load`, which closes archive resources before returning); output separates block-scoped streaming (`write`) from in-memory construction (`build`).
2. Streaming read requires a block: calling streaming `read` without a block raises `ArgumentError`. The archive reader and any backing temporary files remain open only for the duration of the block and are closed deterministically when the block exits. Row-level iteration called inside the block may return an `Enumerator` because its execution remains bounded by the open archive scope.
3. Selective sheet materialization during streaming: callers streaming a workbook inside a `read` block may explicitly materialize individual worksheets into in-memory random-access sheets while continuing to stream the remaining sheets.
4. No in-place XML modification: callers transform workbooks by streaming from reader to writer or by loading into memory and writing a new workbook rather than mutating worksheet XML in place.
5. Private OOXML internals: low-level ZIP containers, XML parsers, and serialization writers remain private implementation details behind the four public entry points.
6. Compatibility transition: introducing warnings and enforcing `ArgumentError` for blockless streaming calls follow the deprecation policy in [docs/ARCHITECTURE.md](../ARCHITECTURE.md).

## Consequences

- Archive readers, file descriptors, and backing temporary files share one deterministic block-scoped lifetime across file paths, IO streams, encrypted inputs, and chunk enumerables.
- Returning lazy sheet handles past archive closure via `read(source).first` or `read(source).to_a` is prevented at compile/call boundaries, eliminating chunk-stream `IOError` failures, dangling external-iterator temporary files, and filename reopening TOCTOU windows.
- Callers who mistake streaming `read` for in-memory `load` fail immediately at the call site with `ArgumentError` rather than downstream on the returned `Enumerator`.
- Callers that previously used blockless idioms (such as `read(path).map(&:name)`) must pass a block to streaming `read` or use in-memory `load`.
