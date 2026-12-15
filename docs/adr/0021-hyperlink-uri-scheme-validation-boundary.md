# ADR 0021: Hyperlink URI Scheme Validation Boundary

- Status: Accepted
- Date: 2026-12-15

## Context

Hyperlink APIs accept an external target URI string (and optional display label and tooltip) separately from an internal workbook location reference. External hyperlink targets are written into OOXML external relationship entries (`TargetMode="External"`) with XML attribute escaping applied during serialization.

When an application embeds user-supplied input directly as a hyperlink URL, untrusted schemes—such as `javascript:`, `vbscript:`, `data:`, `file://`, Windows UNC shares, or OS protocol handlers—present phishing or local protocol invocation risks when the resulting workbook is opened in spreadsheet software. This raises the question of whether `xlsxrb` should enforce a default URI scheme allowlist or blocklist on hyperlink targets.

This boundary parallels [ADR 0012](0012-the-argument-fixes-what-a-string-means.md) and [ADR 0020](0020-explicit-cell-value-types-for-formulas-and-rich-text.md). Those decisions prevent silent meaning changes where calling code shows no intent to open a file or build a formula, while explicitly leaving trust validation of intended file paths and intended formulas to the caller. Creating an external hyperlink states that external target intent directly at the call site, and `xlsxrb` cannot distinguish an intended corporate `file://`, UNC share, relative workbook path, or custom URI scheme from an untrusted user string.

### How other libraries handle hyperlink URI schemes

Checked against each project's documentation and package registries on 2026-12-15:

| Library | Version | Default hyperlink URI scheme policy | Notes |
| :--- | :--- | :--- | :--- |
| caxlsx | 4.5.0 (Ruby) | No default scheme allowlist | Writes external hyperlink targets as given |
| openpyxl | 3.1.5 (Python) | No default scheme allowlist | Writes hyperlink target strings as given |
| excelize | 2.10.0 (Go) | No default scheme allowlist | Writes external hyperlink targets as given |
| Apache POI | 5.3.x / 5.4.x / 6.0.x (Java) | No default scheme allowlist | Writes hyperlink target strings without web-only allowlist |
| rust_xlsxwriter / XlsxWriter | 0.105.0 (Rust) / Python | Excel format compatibility checks (`http://`, `https://`, `ftp://`, `ftps://`, `mailto:`, `file://`, `internal:`, `external:`, 2,080 chars) | Retains `file://`, relative paths, and UNC shares; no web-only security allowlist |
| DocumentFormat.OpenXml (Open XML SDK) | 3.5.1 (.NET) | No default scheme allowlist | Accepts any valid `System.Uri` (including `file://`, UNC, relative, and custom schemes); provides `OpenSettings.RelationshipErrorHandlerFactory` because strict URI syntax checks broke loading real-world Office files |

## Options Considered

### Option A: Preserve URI pass-through with XML escaping and leave scheme policy to callers

Accept external hyperlink URI strings without scheme filtering, apply XML escaping on serialization, and document that applications accepting untrusted URLs must enforce their own scheme allowlist before calling hyperlink APIs.

Selected because:
- Legitimate business Excel targets—including `file://`, UNC network paths (`\\server\share`), relative file paths, `tel:`, and enterprise protocol schemes—continue to work out of the box and round-trip without alteration.
- It avoids fragile heuristic URI parsing edge cases across Windows drive letters, UNC paths, relative references, and non-ASCII URLs.
- It matches mainstream spreadsheet libraries (`openpyxl`, `caxlsx`, `excelize`, Apache POI) and keeps security responsibility boundaries consistent with [ADR 0012](0012-the-argument-fixes-what-a-string-means.md) and [ADR 0020](0020-explicit-cell-value-types-for-formulas-and-rich-text.md).

### Option B: Default pass-through with an opt-in scheme allowlist option

Keep default pass-through behavior while adding an optional allowlist parameter on hyperlink helpers and constructors.

Rejected because:
- Expanding the hyperlink API surface with a validation option does not protect callers who omit the option.
- Applications exposed to untrusted URLs already require scheme and host validation aligned with their own security policy prior to spreadsheet generation.

### Option C: Default minimal blocklist for script schemes

Reject a short list of script-execution schemes (such as `javascript:`, `vbscript:`, and `data:`) by default while permitting all other schemes and relative paths.

Rejected because:
- A blocklist leaves `file://`, UNC shares, and OS protocol handlers (such as `ms-msdt:` or `search-ms:`) unblocked, creating a false impression that user-controlled URLs are safe without application-level validation.
- Blocklist normalization introduces bypass and maintenance edge cases without establishing a defensible security boundary.

### Option D: Default scheme allowlist (`http`, `https`, `mailto`) with explicit opt-out

Reject any hyperlink target outside a small web/mail allowlist by default unless the caller supplies an explicit opt-out.

Rejected because:
- Valid corporate links (`file://`, UNC paths, relative file links, custom schemes) would fail by default and require opt-outs throughout workbook generation and read-modify-write workflows.
- Rejecting valid OOXML targets at element construction or write time conflicts with lossless round-tripping of existing workbooks.

## Principles and Rules

1. XML markup safety is enforced by `xlsxrb`: external hyperlink targets are always XML-escaped on serialization so target strings cannot break XML structure or inject attributes.
2. URI scheme policy belongs to the caller: `xlsxrb` does not restrict external hyperlink URI schemes by default, preserving web URLs, `mailto:`, `file://`, UNC paths, relative references, and custom schemes across creation and round-trips.
3. Internal and external targets remain separate: internal worksheet references use the dedicated location field rather than pseudo-URI prefixes, keeping external relationship targets explicit.
4. Untrusted hyperlink validation is an application responsibility: applications passing user-controlled URLs into hyperlink APIs must validate schemes against their own allowlist before passing them to `xlsxrb`.
