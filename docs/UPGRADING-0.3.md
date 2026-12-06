# Preparing for 0.3.0 (0.2.x Deprecations)

This guide lists every deprecation warning currently emitted in the 0.2.x series and every behavior change scheduled for 0.3.0. In 0.2.x, deprecated calls emit a `[Xlsxrb DEPRECATION]` message via `Kernel.warn` (from `Xlsxrb::Deprecation.warn`). Resolving all `[Xlsxrb DEPRECATION]` warnings in 0.2.x and reviewing the silent behavior changes below prepares code for 0.3.0.

## Reading

| Deprecated in 0.2.x | Replacement | In 0.3.0 | Reference |
| :--- | :--- | :--- | :--- |
| Passing xlsx data as a `String` to `Xlsxrb.load(data)` or `Xlsxrb.read(data)` | Pass an IO stream, such as `Xlsxrb.load(StringIO.new(data))` | A `String` source is always treated as a file path | [ADR 0012](adr/0012-the-argument-fixes-what-a-string-means.md) |

## Writing and Encryption

| Deprecated in 0.2.x | Replacement | In 0.3.0 | Reference |
| :--- | :--- | :--- | :--- |
| `Xlsxrb.write(path, password: "...", encryption_mode: :standard)` | Pass `encryption_mode: :agile`, or omit `encryption_mode:` once upgraded to 0.3.0 | `:standard` raises `ArgumentError`; password-protected writes always use Agile encryption (Excel 2010+). Files encrypted with Standard encryption remain readable | [ADR 0013](adr/0013-write-agile-encryption-read-both.md) |

## Building and Streaming Workbooks

| Deprecated in 0.2.x | Replacement | In 0.3.0 | Reference |
| :--- | :--- | :--- | :--- |
| Creating a sheet via `WorkbookBuilder#[name_or_index]` | Create sheets with `WorkbookBuilder#sheet` | `#[]` returns the `WorksheetBuilder` of an existing sheet and raises for a sheet that does not exist | [ADR 0010](adr/0010-one-dsl-for-built-and-streamed-workbooks.md) |
| Calling `WorkbookBuilder#[]` without an argument after a sheet exists to add another sheet | Add new sheets with `WorkbookBuilder#sheet` | `#[]` without an argument returns the current sheet instead of adding one | [ADR 0010](adr/0010-one-dsl-for-built-and-streamed-workbooks.md) |
| Using the `DeferredWorksheet` returned by `WorkbookBuilder#sheet` or `WorkbookBuilder#[]` | Read the built worksheet from the `Elements::Workbook` returned by `Xlsxrb.build` | `WorkbookBuilder#sheet` returns the sheet's `WorksheetBuilder`, and `#[]` returns the `WorksheetBuilder` of an existing sheet | [ADR 0010](adr/0010-one-dsl-for-built-and-streamed-workbooks.md) |
| Calling `WorksheetBuilder#build` directly | Read the sheet from the `Elements::Workbook` returned by `Xlsxrb.build` | `WorksheetBuilder#build` becomes private | — |
| Mutating or reading the `ReturnedStyleBuilder` returned by `style(...)` on builders, sheets, or stream writers | Configure styles via keyword options or in the block passed to `style(...)` | `style(...)` returns `nil` | [ADR 0010](adr/0010-one-dsl-for-built-and-streamed-workbooks.md) |
| Looking up a non-existent sheet via `StreamWriter#[]` | Create the sheet first with `StreamWriter#sheet` | Raises `ArgumentError` | [ADR 0010](adr/0010-one-dsl-for-built-and-streamed-workbooks.md) |
| Calling pre-row `StreamWriter` sheet settings after rows have been written (`column`, `freeze_pane`, `split_pane`, `selection`, `sheet_view`, `sheet_format`, `sheet_properties`, `outline_properties`, `tab_color=`, `code_name=`, `fit_to_page=`, and `page_setup` with `fit_to_width` or `fit_to_height`) | Configure these settings before writing the first row | Raises `Xlsxrb::Error` (previously ignored silently once about 64 KB of rows flushed the sheet header) | [ADR 0010](adr/0010-one-dsl-for-built-and-streamed-workbooks.md) |
| Calling `StyleBuilder#apply_options!` | Pass options directly to `style(name, **opts)` or configure inside the `style` block | Removed | — |
| Calling `StyleBuilder#vert_align` or `StyleBuilder#vert_align=` | Use `StyleBuilder#vertical_align` or `StyleBuilder#vertical_align=` | Removed | — |
| Calling `StyleBuilder#border_outline(value)` | Use `StyleBuilder#border_outline=` (and `StyleBuilder#border_outline?` to query) | Removed | — |
| Calling `ChartBuilder#first_slice_ang` or `ChartBuilder#first_slice_ang=` | Use `ChartBuilder#first_slice_angle` or `ChartBuilder#first_slice_angle=` | Removed | — |
| Calling sheet-level methods directly on `StreamWriter` (`row`, `<<`, `skip_rows`, `group_rows`, `column`, `columns`, `group_columns`, `merge`, `hyperlink`, `comment`, `threaded_comment`, `chart`, `image`, `shape`, `table`, `pivot_table`, `sparkline_group`, `data_validation`, `conditional_format`, `header_footer_image`, `auto_filter`, `auto_filter=`, `filter_column`, `sort_state`, `sort_state=`, `freeze_pane`, `freeze_pane=`, `split_pane`, `split_pane=`, `selection`, `selection=`, `page_margins`, `page_margins=`, `page_setup`, `page_setup=`, `header_footer`, `header_footer=`, `print_options`, `print_options=`, `fit_to_page?`, `fit_to_page=`, `row_break`, `column_break`, `state`, `state=`, `tab_color`, `tab_color=`, `sheet_properties`, `sheet_properties=`, `sheet_view`, `sheet_view=`, `sheet_format`, `sheet_format=`, `outline_properties`, `outline_properties=`, `sheet_protection`, `sheet_protection=`, `protected_range`, `cell_watch`, `ignored_error`, `ignored_errors`, `phonetic_properties`, `phonetic_properties=`, `sheet_calc_properties`, `sheet_calc_properties=`, `background_image`, `background_image=`) | Call the method on the `WorksheetProxy` yielded by `StreamWriter#sheet` (e.g. `w.sheet("S") { |s| s.row(...) }`) or returned by `StreamWriter#sheet` | Removed from `StreamWriter`; use `WorksheetProxy` | [ADR 0010](adr/0010-one-dsl-for-built-and-streamed-workbooks.md) |

## Workbooks, Cells, and Colors

| Deprecated in 0.2.x | Replacement | In 0.3.0 | Reference |
| :--- | :--- | :--- | :--- |
| `Elements::Workbook#save` | `Xlsxrb.write(filepath, workbook, ...)` | Removed | — |
| `Elements::Workbook#to_data` | `Xlsxrb.write(workbook, ...)` | Removed | — |
| `Elements::Cell#format_code` | `Elements::Cell#number_format` | Removed | — |
| `Xlsxrb.palette_color` | `Xlsxrb::Colors.palette_color` | Removed | — |
| `Xlsxrb.to_hex_color` | `Xlsxrb::Colors.to_hex` | Removed | — |

## Behavior changes without warnings

These changes cannot be detected reliably at call time in 0.2.x and therefore do not emit runtime warnings (they are recorded in [CHANGELOG.md](../CHANGELOG.md)):

- Default encryption scheme with `password:` ([ADR 0013](adr/0013-write-agile-encryption-read-both.md)): `Xlsxrb.write(path, password: "...")` without `encryption_mode:` switches from Standard encryption (AES-128 ECB) to Agile encryption (AES-256 CBC with SHA-512 and HMAC). Files written with Standard encryption remain readable in `Xlsxrb.read` and `Xlsxrb.load`.
- `StreamWriter#sheet` return value ([ADR 0010](adr/0010-one-dsl-for-built-and-streamed-workbooks.md)): returns the sheet's `WorksheetProxy` writer instead of the sheet name `String`, matching `WorkbookBuilder#sheet` returning `WorksheetBuilder`. Code that looks up the sheet by the returned name (such as `writer[writer.sheet("Data")]`) should use the returned writer directly.
- Built cell style metadata ([ADR 0010](adr/0010-one-dsl-for-built-and-streamed-workbooks.md)): on cells produced by `Xlsxrb.build`, `Cell#number_format` reports the number format of the cell's resolved style (matching `Xlsxrb.load`), `:default` and `:none` styles resolve to style index `0` without retaining the symbol/name in `Cell#style`, and numeric style references given in `cell_styles` are recorded only in `Cell#style_index`.
- Frozen returned values ([ADR 0015](adr/0015-freeze-returned-values.md)): all data values, domain models (including `Elements::Worksheet` and `Elements::Styles`), metadata records, retained and derived collections (such as `Row#values`, `StreamRow#values`, `Workbook#sheet_names`, and `Worksheet#cells`), nested strings, and values read back from builders or streaming readers will be deeply frozen (raising `FrozenError` on in-place mutation) and Ractor-shareable when their cell values are shareable. Stateful builder and streaming iterator handles themselves remain mutable, and the serialized binary `String` returned by `Xlsxrb.write` in memory remains unfrozen. Callers that mutate returned collections or strings in place should copy them with `.dup` or use non-mutating operations.
- Builder return-type alignments: `StyleBuilder` section getters (`font`, `fill`, `fill_gradient`, `border`, `alignment`, `protection`), `WorksheetBuilder#outline_properties` / `StreamWriter::WorksheetProxy#outline_properties`, and `WorksheetBuilder#tab_color` / `StreamWriter::WorksheetProxy#tab_color` return raw `Hash` or `String` values in `0.2.x` and are scheduled in `0.3.0` to return typed `Elements::*` value objects (`Elements::Font`, `Elements::Fill`, `Elements::Border`, `Elements::Alignment`, `Elements::Protection`, `Elements::OutlineProperties`, and `Elements::Color?`).
