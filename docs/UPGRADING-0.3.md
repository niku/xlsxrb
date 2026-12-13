# Preparing for 0.3.0 (0.2.x Deprecations)

This guide lists every deprecation warning currently emitted in the 0.2.x series and every behavior change scheduled for 0.3.0. In 0.2.x, deprecated calls emit a `[Xlsxrb DEPRECATION]` message via `Kernel.warn` (from `Xlsxrb::Deprecation.warn`). Resolving all `[Xlsxrb DEPRECATION]` warnings in 0.2.x and reviewing the silent behavior changes below prepares code for 0.3.0.

## Reading

| Deprecated in 0.2.x | Replacement | In 0.3.0 | Reference |
| :--- | :--- | :--- | :--- |
| Passing xlsx data as a `String` to `Xlsxrb.load(data)` or `Xlsxrb.read(data)` | Pass an IO stream, such as `Xlsxrb.load(StringIO.new(data))` | A `String` source is always treated as a file path | [ADR 0012](adr/0012-the-argument-fixes-what-a-string-means.md) |
| Calling `Xlsxrb.read` without a block | Pass a block to `Xlsxrb.read(source) { |sheet| ... }`, or use `Xlsxrb.load(source)` | Raises `ArgumentError` | [ADR 0016](adr/0016-streaming-read-requires-a-block.md) |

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
| Calling `WorkbookBuilder#build` directly | Use the `Elements::Workbook` returned by `Xlsxrb.build { |wb| ... }` | `WorkbookBuilder#build` becomes private | — |
| Calling `WorksheetBuilder#build` directly | Read the sheet from the `Elements::Workbook` returned by `Xlsxrb.build` | `WorksheetBuilder#build` becomes private | — |
| Mutating or reading the `ReturnedStyleBuilder` returned by `style(...)` on builders, sheets, or stream writers | Configure styles via keyword options or in the block passed to `style(...)` | `style(...)` returns `nil` | [ADR 0010](adr/0010-one-dsl-for-built-and-streamed-workbooks.md) |
| Looking up a non-existent sheet via `StreamWriter#[]` | Create the sheet first with `StreamWriter#sheet` | Raises `ArgumentError` | [ADR 0010](adr/0010-one-dsl-for-built-and-streamed-workbooks.md) |
| Calling pre-row `StreamWriter` sheet settings after rows have been written (`column`, `freeze_pane`, `split_pane`, `selection`, `sheet_view`, `sheet_format`, `sheet_properties`, `outline_properties`, `tab_color=`, `code_name=`, `fit_to_page=`, and `page_setup` with `fit_to_width` or `fit_to_height`) | Configure these settings before writing the first row | Raises `Xlsxrb::Error` (previously ignored silently once about 64 KB of rows flushed the sheet header) | [ADR 0010](adr/0010-one-dsl-for-built-and-streamed-workbooks.md) |
| Calling `StyleBuilder#apply_options!` | Pass options directly to `style(name, **opts)` or configure inside the `style` block | Removed | — |
| Calling `StyleBuilder#vert_align` or `StyleBuilder#vert_align=` | Use `StyleBuilder#vertical_align` or `StyleBuilder#vertical_align=` | Removed | — |
| Calling `StyleBuilder#border_outline(value)` | Use `StyleBuilder#border_outline=` (and `StyleBuilder#border_outline?` to query) | Removed | — |
| Calling `ChartBuilder#first_slice_ang` or `ChartBuilder#first_slice_ang=` | Use `ChartBuilder#first_slice_angle` or `ChartBuilder#first_slice_angle=` | Removed | — |
| `Elements::DataValidation#show_drop_down?`, `:show_drop_down` on `DataValidation` / `data_validation`, and `DataValidationBuilder#show_drop_down?` / `#show_drop_down=` | Use `hide_drop_down` (`Elements::DataValidation#hide_drop_down?`, `hide_drop_down:`, `DataValidationBuilder#hide_drop_down?` / `#hide_drop_down=`) | Removed | — |
| `DataValidationBuilder#error_message` / `#error_message=` and `#prompt_message` / `#prompt_message=` | Use `DataValidationBuilder#error` / `#error=` and `#prompt` / `#prompt=` | Removed | [ADR 0002](adr/0002-single-canonical-api-and-facade-consolidation.md) |
| `TableBuilder#totals_row?`, `TableBuilder#totals_row=`, and the `totals_row:` option on `table(...)` | Use `totals_row_count` / `totals_row_shown?` / `totals_row_shown=` | Removed | [ADR 0002](adr/0002-single-canonical-api-and-facade-consolidation.md) |
| Command-style `StyleBuilder#border_all` and `#border_left`, `#border_right`, `#border_top`, `#border_bottom`, `#border_diagonal`, `#border_start`, `#border_end`, `#border_vertical`, `#border_horizontal` with arguments | Use setter forms (`border_all=`, `border_left=`, ...) or `border(...)` | `border_all` is removed; side methods become 0-argument getters | [ADR 0010](adr/0010-one-dsl-for-built-and-streamed-workbooks.md) |
| Calling `StreamWriter#group_rows` (`WorksheetProxy#group_rows`) without a block | Pass a block to `group_rows` when streaming rows | Raises `ArgumentError` | [ADR 0010](adr/0010-one-dsl-for-built-and-streamed-workbooks.md) |
| Changing `StreamWriter#workbook_properties(date1904:)` or `#workbook_properties=` after starting a sheet | Configure `date1904` before calling `StreamWriter#sheet` | Raises `Xlsxrb::Error` | [ADR 0010](adr/0010-one-dsl-for-built-and-streamed-workbooks.md) |
| Calling sheet-level methods directly on `StreamWriter` (`row`, `<<`, `skip_rows`, `group_rows`, `column`, `columns`, `group_columns`, `merge`, `hyperlink`, `comment`, `threaded_comment`, `chart`, `image`, `shape`, `table`, `pivot_table`, `sparkline_group`, `data_validation`, `conditional_format`, `header_footer_image`, `auto_filter`, `auto_filter=`, `filter_column`, `sort_state`, `sort_state=`, `freeze_pane`, `freeze_pane=`, `split_pane`, `split_pane=`, `selection`, `selection=`, `page_margins`, `page_margins=`, `page_setup`, `page_setup=`, `header_footer`, `header_footer=`, `print_options`, `print_options=`, `fit_to_page?`, `fit_to_page=`, `row_break`, `column_break`, `state`, `state=`, `tab_color`, `tab_color=`, `sheet_properties`, `sheet_properties=`, `sheet_view`, `sheet_view=`, `sheet_format`, `sheet_format=`, `outline_properties`, `outline_properties=`, `sheet_protection`, `sheet_protection=`, `protected_range`, `cell_watch`, `ignored_error`, `ignored_errors`, `phonetic_properties`, `phonetic_properties=`, `sheet_calc_properties`, `sheet_calc_properties=`, `background_image`, `background_image=`) | Call the method on the `WorksheetProxy` yielded by `StreamWriter#sheet` (e.g. `w.sheet("S") { |s| s.row(...) }`) or returned by `StreamWriter#sheet` | Removed from `StreamWriter`; use `WorksheetProxy` | [ADR 0010](adr/0010-one-dsl-for-built-and-streamed-workbooks.md) |

## Workbooks, Cells, and Colors

| Deprecated in 0.2.x | Replacement | In 0.3.0 | Reference |
| :--- | :--- | :--- | :--- |
| `Elements::Workbook#save` | `Xlsxrb.write(filepath, workbook, ...)` | Removed | — |
| `Elements::Workbook#to_data` | `Xlsxrb.write(workbook, ...)` | Removed | — |
| `Elements::Cell#format_code` | `Elements::Cell#number_format` | Removed | — |
| `Xlsxrb.palette_color` | `Xlsxrb::Colors.palette_color` | Removed | — |
| `Xlsxrb.to_hex_color` | `Xlsxrb::Colors.to_hex` | Removed | — |
| `Elements::Colors` | `Elements::ColorPalette` | Removed | [ADR 0002](adr/0002-single-canonical-api-and-facade-consolidation.md) |
| `Xlsxrb.split_coordinate` | Use `Xlsxrb.parse_ref` and `Xlsxrb.column_letter` | Removed | [ADR 0002](adr/0002-single-canonical-api-and-facade-consolidation.md) |
| Passing numeric strings (e.g., `"0"`) or indices `>= 16384` to `Xlsxrb.column_index` | Pass an `Integer` in `0..16383` or column letters `"A".."XFD"` | Raises `ArgumentError` | — |
| Passing malformed cell references to `Xlsxrb.parse_ref` | Validate references before calling or rescue `ArgumentError` | Raises `ArgumentError` | — |
| Single-Integer, negative, or invalid coordinate arguments on `Worksheet#[]` (`CoordinateAccess#[]`) | Use `Worksheet#row_at` for row lookup, and pass valid non-negative coordinates or `"A1"` references | Raises `ArgumentError` | — |
| Negative column indices on `Row#[]` or `StreamRow#[]` | Pass non-negative column indices or column letters | Raises `ArgumentError` | — |
| Slicing a sparse row with `Row#[Range]` or `StreamRow#[Range]` | Use `nil` gap handling or inspect `Cell#col` | Returns a position-preserving `Array` padded with `nil` for empty columns | — |
| `Xlsxrb::ValidationError` | Check `Workbook#valid?` / `Workbook#errors` or rescue `ArgumentError` | Removed | — |
| `Elements::Styles` mutator methods (`add_font`, `add_fill`, `add_border`, `add_number_format`, `add_cell_xf`, `add_dxf`, `add_cell_style_xf`, `add_cell_style`, `add_style`) | Define styles via `WorkbookBuilder#style` or `StreamWriter#style` | Removed from public API / internal only | [ADR 0015](adr/0015-freeze-returned-values.md) |
| `NumberFormatter` style-index helpers (`format_code_for`, `format_type_for`, `date_format_for?`, `datetime_format_for?`, `time_format_for?`, `date_only_format_for?`) | Query `Elements::Styles` directly | Removed | — |
| Unsupported `cached_value:` types on `Elements::Formula` (values other than `nil`, `String`, `Numeric`, `Boolean`, `Date`, `Time`, `TimeLike`, or `Elements::CellError`) | Pass a supported scalar, temporal object, `CellError`, or `nil` | Raises `ArgumentError` | — |
| Passing an invalid `replace_char` (forbidden characters, `'`, whitespace, or UTF-16 length > 1) to `Xlsxrb.sanitize_sheet_name` | Pass a single valid character or `""` | Raises `ArgumentError` | — |

## Behavior changes without warnings

These changes cannot be detected reliably at call time in 0.2.x and therefore do not emit runtime warnings (they are recorded in [CHANGELOG.md](../CHANGELOG.md)):

- Default encryption scheme with `password:` ([ADR 0013](adr/0013-write-agile-encryption-read-both.md)): `Xlsxrb.write(path, password: "...")` without `encryption_mode:` switches from Standard encryption (AES-128 ECB) to Agile encryption (AES-256 CBC with SHA-512 and HMAC). Files written with Standard encryption remain readable in `Xlsxrb.read` and `Xlsxrb.load`.
- `StreamWriter#sheet` return value ([ADR 0010](adr/0010-one-dsl-for-built-and-streamed-workbooks.md)): returns the sheet's `WorksheetProxy` writer instead of the sheet name `String`, matching `WorkbookBuilder#sheet` returning `WorksheetBuilder`. Code that looks up the sheet by the returned name (such as `writer[writer.sheet("Data")]`) should use the returned writer directly.
- Built cell style metadata ([ADR 0010](adr/0010-one-dsl-for-built-and-streamed-workbooks.md)): on cells produced by `Xlsxrb.build`, `Cell#number_format` reports the number format of the cell's resolved style (matching `Xlsxrb.load`), `:default` and `:none` styles resolve to style index `0` without retaining the symbol/name in `Cell#style`, and numeric style references given in `cell_styles` are recorded only in `Cell#style_index`.
- Frozen returned values ([ADR 0015](adr/0015-freeze-returned-values.md)): all data values, domain models (including `Elements::Worksheet` and `Elements::Styles`), metadata records, retained and derived collections (such as `Row#values`, `StreamRow#values`, `Workbook#sheet_names`, and `Worksheet#cells`), nested strings, and values read back from builders or streaming readers will be deeply frozen (raising `FrozenError` on in-place mutation) and Ractor-shareable when their cell values are shareable. Stateful builder and streaming iterator handles themselves remain mutable, and the serialized binary `String` returned by `Xlsxrb.write` in memory remains unfrozen. Callers that mutate returned collections or strings in place should copy them with `.dup` or use non-mutating operations.
- Builder return-type alignments: `StyleBuilder` section getters (`font`, `fill`, `fill_gradient`, `border`, `alignment`, `protection`), `WorksheetBuilder#outline_properties` / `StreamWriter::WorksheetProxy#outline_properties`, and `WorksheetBuilder#tab_color` / `StreamWriter::WorksheetProxy#tab_color` return raw `Hash` or `String` values in `0.2.x` and are scheduled in `0.3.0` to return typed `Elements::*` value objects (`Elements::Font`, `Elements::Fill`, `Elements::Border`, `Elements::Alignment`, `Elements::Protection`, `Elements::OutlineProperties`, and `Elements::Color?`).
- Dense `Row#[Range]` and `StreamRow#[Range]` slicing: in `0.3.0`, slicing any `Range` (including open-ended ranges such as `"B"..` or `1..`) returns a position-preserving `Array` with `nil` entries for unpopulated columns instead of compacting sparse rows. (In `0.2.x`, sparse-row slices emit a deprecation warning while preserving the existing return shape.)
- Date and time normalization in `Xlsxrb.build` ([ADR 0017](adr/0017-raw-serial-cell-values-with-explicit-temporal-typing.md)): `Date`, `Time`, and `DateTime` values written through `Xlsxrb.build` will normalize to Excel numeric serials on `Elements::Cell#value`, matching `Xlsxrb.load`; callers wanting Ruby temporal values can use `Cell#typed_value` or pass `type_cast: true` when reading.
- `Xlsxrb.write` argument validation error class: passing invalid argument combinations to `Xlsxrb.write` (such as both a workbook and a block) will raise `ArgumentError` instead of `Xlsxrb::Error`.
- Typed dimension bounds ([ADR 0006](adr/0006-immutable-data-value-objects-for-reader-metadata.md)): `Elements::Worksheet#dimension_bounds` and `StreamSheet#dimension_bounds` will return a typed `Elements::DimensionBounds` value object instead of a raw `Hash`.
- Default archive-wide decompression and cell-count limits ([ADR 0018](adr/0018-archive-wide-decompression-and-cell-count-limits.md)): reading archives enables a default cumulative decompression cap of 1 GiB across entries (`max_total_uncompressed_size:`), and `Xlsxrb.load` enables a default cell-count cap of 10,000,000 cells (`max_cells:`). Callers reading trusted oversized archives can pass larger bounds, pass `nil` to disable them, or iterate with `Xlsxrb.read` (whose `max_cells:` remains `nil` by default).
- Six-digit hex `tab_color` normalization: six-character RGB hex values passed to `tab_color` (such as `"FF0000"`) will normalize to eight-character `AARRGGBB` (`"FFFF0000"`) conforming to ECMA-376 `ST_UnsignedIntHex`.
- Separation of internal `:facade` metadata from `unmapped_data`: the internal `:facade` build state currently stored inside `Elements::Workbook#unmapped_data` and `Elements::Worksheet#unmapped_data` will be removed from those public hashes so `unmapped_data` is reserved for unknown XML preservation ([docs/ARCHITECTURE.md](ARCHITECTURE.md)).
