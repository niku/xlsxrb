# ADR 0031: Plain-Text Protection Passwords and Legacy Hash Separation

- Status: Accepted
- Date: 2026-12-20

## Context

Spreadsheet protection elements in ECMA-376 (`<sheetProtection>`, `<protectedRange>`, and `<workbookProtection>`) carry two distinct password representations:
- Modern salted SHA-512 hash attributes (`algorithmName`, `hashValue`, `saltValue`, `spinCount`), introduced for Office 2013+.
- Legacy 16-bit XOR hash attributes (`password`, `workbookPassword`, `revisionsPassword`), formatted as four hexadecimal digits (`ST_UnsignedShortHex`).

Previously, `xlsxrb` reused the single name `password` across both builders and read models:
- Builders accepted a plain-text password under `password:` and hashed it with SHA-512, except when the value matched `/\A[0-9A-Fa-f]{4}\z/`, in which case the string was stored verbatim as a legacy 16-bit XOR hash.
- Read models exposed the legacy 16-bit XOR hash under `password` (or `workbook_password` / `revisions_password`).

This created two defects:
1. Valid four-character hexadecimal plain-text passwords such as `"1234"` or `"cafe"` were silently stored as raw legacy hashes instead of being hashed, so Excel rejected those plain-text passwords when unlocking the sheet or workbook.
2. String content determined the meaning of an argument, conflicting with [ADR 0012](0012-the-argument-fixes-what-a-string-means.md).

## Options Considered

### Option A: Keep the 4-hex heuristic on `password:`

Continue treating strings matching `/\A[0-9A-Fa-f]{4}\z/` as pre-hashed legacy values and everything else as plain text.

Rejected because:
- Common plain-text passwords (for example `"1234"`, `"0000"`, `"cafe"`) silently produce broken protection that cannot be unlocked with the supplied password.
- Callers reading `password` from a model cannot tell whether it holds plain text or a hash.

### Option B: Always hash builder `password:`, keep model attribute named `password`

Hash every string passed to builder `password:` as plain text, while leaving the read-model attribute named `password` holding the legacy 16-bit XOR hash.

Rejected because:
- Round-tripping a loaded protection object back into a builder (for example via `**loaded.to_h`) would silently re-hash a legacy hash as if it were plain text.
- The same keyword name would still carry opposite meanings on write and read surfaces.

### Option C: Always hash builder `password:` as plain text and separate legacy hashes into `legacy_password_hash` / `legacy_revisions_password_hash`

Treat `password:` on protection builders exclusively as a plain-text password to be hashed with SHA-512, and represent legacy 16-bit XOR hashes on both models and builders exclusively under `legacy_password_hash` (and `legacy_revisions_password_hash` for workbook revision protection).

Selected because:
- Every valid plain-text password, including four-digit hexadecimal strings, is hashed consistently.
- Read-model hashes can be passed back into builders (via object assignment or `**model.to_h`) without ambiguity or accidental re-hashing.
- Combining `password:` with `legacy_password_hash:` or modern SHA-512 hash attributes fails immediately with `ArgumentError`.

## Principles and Rules

1. The `password:` option on protection builders always denotes a non-empty plain-text `String` and is unconditionally hashed into modern SHA-512 attributes; no string-format heuristic is used to guess whether a value is already hashed.
2. Legacy 16-bit XOR password hashes (`ST_UnsignedShortHex`) are exposed and accepted strictly under dedicated `legacy_password_hash` and `legacy_revisions_password_hash` names, separate from `password:`.
3. Passing an empty `String` or non-`String` value to `password:`, `legacy_password_hash:`, or `legacy_revisions_password_hash:` raises `ArgumentError`. Combining `password:` with `legacy_password_hash:` or modern SHA-512 hash fields (`algorithm_name`, `hash_value`, `salt_value`, `spin_count`) also raises `ArgumentError`.
4. When loading external `.xlsx` files, empty legacy password XML attributes (`""`) are ignored so malformed third-party files remain readable.
