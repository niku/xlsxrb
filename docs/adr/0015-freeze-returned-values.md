# ADR 0015: Freeze Returned Values

- Status: Accepted
- Date: 2026-12-05

## Context

`xlsxrb` builds on immutable value objects introduced for reader metadata and collections in [ADR 0006](0006-immutable-data-value-objects-for-reader-metadata.md), but immutability across public return values remains partial and inconsistent. While some domain models and value objects are frozen, other domain objects, nested strings, unmapped metadata hashes, derived collections, streaming metadata collections, and builder getters remain mutable.

This partial freezing causes three observable problems for callers:

1. Silent bugs when mutating loaded data: callers that modify an unfrozen worksheet object, metadata hash, or nested collection see no effect when inspecting sibling references or serializing the workbook, or observe inconsistent `FrozenError` failures depending on which attribute they accessed.
2. State corruption through builder getters: builders that return direct references to internal mutable arrays or hashes allow callers to mutate builder state outside validation paths, breaking consistency between built and streamed workbooks.
3. Unpredictable Ractor shareability: loaded workbooks and derived value collections cannot be shared directly across Ruby 4.0+ Ractors without copying because unfrozen objects, strings, and nested containers inside an otherwise frozen root prevent `Ractor.shareable?` from holding.

## Options Considered

### Option A: Keep the current partial freezing

Leave immutability limited to existing `Data` value objects and already-frozen arrays without extending freezing to remaining domain objects, nested strings, derived arrays, or builder getters.

Rejected because:
- Callers have no single rule for predicting which returned values are immutable or Ractor-shareable.
- Mutable references returned by builder getters allow callers to corrupt internal builder state without triggering validation errors.
- Silent mutations on unfrozen loaded structures hide caller mistakes instead of failing fast.

### Option B: Freeze retained domain state only; leave newly constructed collections mutable

Freeze all stored domain objects, metadata structures, and builder getter snapshots, while keeping newly allocated derived collections (such as extracted row values, sheet name lists, and flattened cell lists) mutable to match conventions like `Hash#values`, `CSV::Row#fields`, and `Data#deconstruct`.

Rejected because:
- Callers still have to remember which collection-returning methods return frozen arrays and which return mutable ones.
- Derived collections cannot be shared directly with Ractors without explicit wrapping.
- Memoizing a derived collection internally in a future release would silently change mutability and become a breaking change.

### Option C: Freeze every returned value, including the binary output of `Xlsxrb.write`

Deeply freeze all returned data, including the serialized `.xlsx` binary `String` returned when calling `Xlsxrb.write` without a destination path or IO.

Rejected because:
- Serialized binary output strings hold no shared library state that freezing needs to protect.
- Downstream callers commonly pass serialized binary buffers to APIs or helpers that adjust encoding or manipulate buffers in place, where a frozen output string causes avoidable friction.

### Option D: Deeply freeze all returned data values, keeping only stateful handles and `Xlsxrb.write` binary output mutable

Deeply freeze all domain objects, metadata records, collections, strings, and values returned to callers—whether retained by a domain model, derived on demand, streamed, or read back from a builder—while leaving stateful builder/streaming iterator handles mutable so they can operate, and returning the serialized binary `String` from `Xlsxrb.write` unfrozen.

Selected because it provides one predictable rule across the entire public API, makes loaded domain data and extracted values fail fast on unintended mutation, protects builder invariants, enables zero-copy Ractor sharing for domain models and extracted values, allows future memoization of derived collections without breaking callers, and avoids friction when callers handle serialized binary output buffers.

## Principles and Rules

This ADR complements [ADR 0006](0006-immutable-data-value-objects-for-reader-metadata.md) without superseding it, and establishes the following rules observable by users:

1. Returned data values are deeply frozen: every domain object, metadata record, collection (retained or derived), string, and value returned from loading, reading, or inspecting builders is frozen recursively so neither the container nor any nested `xlsxrb`-created string or collection can be mutated in place.
2. Stateful handles remain mutable objects: builders and streaming sheet or row iterators maintain internal progress and accept commands or iteration steps, so those handle instances themselves are not frozen, while all data values and collections they return to callers follow Rule 1.
3. Serialized binary output is the sole data exception: when `Xlsxrb.write` returns serialized `.xlsx` bytes in memory rather than writing to a file or IO stream, that returned binary `String` is unfrozen so callers own the output buffer exclusively.
4. Callers duplicate explicitly when mutating in place: programs that wish to mutate a returned array, hash, or string in place must copy it explicitly (for example with `.dup`) or construct a new value non-destructively.
5. Ractor shareability: deeply frozen domain models and returned collections are Ractor-shareable whenever any caller-supplied cell values inside them are shareable Ruby types.
6. Compatibility transition: tightening previously mutable return values follows the deprecation and minor-release compatibility policy in [docs/ARCHITECTURE.md](../ARCHITECTURE.md).

## Consequences

- Callers rely on a single rule: everything returned as data is immutable except the binary output buffer of `Xlsxrb.write`.
- Accidental mutations on loaded workbooks, metadata, or builder-returned snapshots fail immediately with `FrozenError`, and builder internals cannot be bypassed through getters.
- Loaded and built domain models, as well as extracted row/sheet collections of shareable values, become directly usable across Ruby 4.0+ Ractors without defensive copying.
- Internally caching derived collections later remains a backwards-compatible optimization.
- Callers that currently mutate returned arrays in place (such as sorting returned sheet names or appending values directly to an extracted row array) will raise `FrozenError` once enforced and must switch to `.dup` or non-destructive operations.
- Enforcing deep freezing in parsing and streaming paths must be structured at value construction boundaries so row-rate allocation and throughput budgets are preserved.
