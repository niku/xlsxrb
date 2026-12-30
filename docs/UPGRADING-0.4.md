# Upgrading from 0.3.x to 0.4.0

This guide lists the breaking changes in 0.4.0. The tables up to "Enumeration values" list the names and values that 0.4.0 removes or changes, with what takes their place. "Value objects in place of Hashes" lists the attributes that return an object, "Changed behavior" the calls that stay and do something else, "Changed units" the numbers that have another unit, and "Calls that raise" the calls that 0.3.x carried out.

To upgrade:

1. Move to 0.3.8 and resolve every `[Xlsxrb DEPRECATION]` warning the test suite prints (written with `Kernel.warn` by `Xlsxrb::Deprecation.warn`). 0.3.8 warns for the removed methods and for the removed keywords and values that are given to a method of a workbook, a sheet, or a builder.
2. Search the program for what 0.3.8 does not warn about: the old names given to `new` and `with` of most classes in `Xlsxrb::Elements`, as in `Elements::Chart.new(bar_dir: :col)`, the old keys read from `to_h` or matched by a pattern, the attributes in "Value objects in place of Hashes", the calls in "Changed behavior" that are not marked "warned", and the numbers in "Changed units".
3. Move to 0.4.0, and change the numbers in "Changed units" in the same step: 0.3.8 takes the old units only.

"Raises" in the last column means `ArgumentError`. "Removed" means that the method no longer exists, so a call raises `NoMethodError`.

## Reading

| 0.3.x | 0.4.0 | What happens to the old name |
| :--- | :--- | :--- |
| `trim_empty_rows:`, `pad_empty_rows:`, `pad_empty_cells:` of `Xlsxrb.load`, `Xlsxrb.read`, `Elements::Worksheet.new`, and `Elements::Worksheet#with` | The same options of `each`, `each_row`, `each_cell`, and `each_row_values` ([ADR 0035](adr/0035-row-iteration-options-belong-to-the-iteration.md)) | Raises |
| `#trim_empty_rows?`, `#pad_empty_rows?`, `#pad_empty_cells?` of `Elements::Worksheet` and `StreamSheet`; `StreamRow#pad_empty_cells?` | Nothing; an iteration gets its options in the call | Removed; `Elements::Worksheet#to_h` has no such keys |
| `type_cast:` of `Xlsxrb.load` and `Xlsxrb.read` | `Elements::Cell#typed_value`, or `type_cast: true` for `values` of a row and `each_row_values` ([ADR 0036](adr/0036-date-and-time-conversion-is-chosen-where-a-value-is-read.md)) | Raises |
| `StreamSheet#type_cast?` | Nothing; the caller that reads a value chooses | Removed |
| `Xlsxrb.valid_excel_date?(serial)` | `Xlsxrb.valid_serial?(serial)` | Removed |
| `sheet:` of `Elements::Workbook#defined_name` | `scope:` | Raises |

## Sheets

| 0.3.x | 0.4.0 | What happens to the old name |
| :--- | :--- | :--- |
| `page_setup_properties: { fit_to_page:, auto_page_breaks: }` of `sheet_properties` and `Elements::SheetProperties` | `fit_to_page:` and `auto_page_breaks:` | Raises |
| `outline_properties: { apply_styles:, summary_below:, summary_right:, show_outline_symbols: }` of `sheet_properties` and `Elements::SheetProperties` | The same options without the Hash, or `outline_properties` of a sheet | Raises |
| `Elements::SheetProperties#page_setup_properties`, `#outline_properties` | `#fit_to_page?`, `#auto_page_breaks?`, `#apply_styles?`, `#summary_below?`, `#summary_right?`, `#show_outline_symbols?` | Removed; `to_h` has no such keys |
| `Elements::Worksheet#selection`, `StreamSheet#selection` | `#selections`, an Array | Removed; `to_h` of a worksheet has the key `:selections` |
| `selection` without an argument in a sheet block | `selections` | Raises `ArgumentError` |

## Value objects

| 0.3.x | 0.4.0 | What happens to the old name |
| :--- | :--- | :--- |
| `to_hash` of a value object, `**object`, `Hash#merge(object)` | `to_h`, `**object.to_h`, `Hash#merge(object.to_h)` ([ADR 0043](adr/0043-a-value-object-is-converted-to-a-hash-with-to-h.md)) | Removed; the implicit forms raise `TypeError` |
| `Elements::CellXf` | `Elements::CellFormat` ([ADR 0039](adr/0039-names-spell-out-the-words-that-ooxml-shortens.md)) | Raises `NameError` |
| `Elements::Dxf` | `Elements::DifferentialFormat` | Raises `NameError` |
| `Elements::CalcProperties` | `Elements::CalculationProperties` | Raises `NameError` |
| `Elements::SheetCalcProperties` | `Elements::SheetCalculationProperties` | Raises `NameError` |
| A flag of `Elements::DrawingFont`, `DrawingLine`, `DrawingFill`, `DrawingGradient`, `DrawingOuterShadow`, `DrawingReflection`, `DrawingBlur`, `DrawingTextBody`, or `DrawingParagraph` read without `?`, as `font.bold` | The reader with `?`, as `font.bold?` | Removed |
| `Elements::Shape#locks_text`, `#no_group`, `#no_rotation` | `#locks_text?`, `#no_group?`, `#no_rotation?` | Removed |
| `Elements::FilterColumn#blank`, `#custom_filters_and` | `#blank?`, `#custom_filters_and?` | Removed |
| `#options` of `Elements::Chart`, `Shape`, `PivotTable`, and `ConditionalFormat` | `#to_h`, which has each option under its own key | Removed, also from a pattern (`in { options: }`) |
| `options:` of `new` and `with` of the four classes | The keys of the Hash as keywords | Raises `ArgumentError` |

## Cells, rows, and columns

| 0.3.x | 0.4.0 | What happens to the old name |
| :--- | :--- | :--- |
| `Elements::Cell#style`, and `style:` of `Elements::Cell.new` and `#with` | `style_index`, the index of a cell format in `workbook.styles` | Removed; the keyword raises `ArgumentError` |
| `style_index: "title"` (a name or a Hash) of `Elements::Cell`, `Row`, and `Column` | The Integer index, or nil | Raises `ArgumentError` |
| `columns` of a sheet block, with the name or the Hash given as a style in `style_index` | The `style_index` of the built workbook | nil for a name or a Hash until the workbook is built |
| `style:` of `column` and `group_columns` | `column_style:` ([ADR 0042](adr/0042-a-style-keyword-names-what-it-styles.md)) | Raises `ArgumentError` |
| `Elements::Column#style` | `#style_index` | Removed |
| `level:` of `group_rows` and `group_columns` | `outline_level:` | Raises `ArgumentError` |

## Styles

| 0.3.x | 0.4.0 | What happens to the old name |
| :--- | :--- | :--- |
| `Elements::Styles#cell_xfs`, `#cell_xf(index)` | `#cell_formats`, `#cell_format(index)` ([ADR 0039](adr/0039-names-spell-out-the-words-that-ooxml-shortens.md)) | Removed |
| `Elements::Styles#cell_style_xfs`, `#cell_style_xf(index)` | `#cell_style_formats`, `#cell_style_format(index)` | Removed |
| `Elements::Styles#dxfs`, `#dxf(index)` | `#differential_formats`, `#differential_format(index)` | Removed |
| `Elements::Styles#mru_colors`, `Elements::ColorPalette#mru` | `#recent_colors`, `#recent` | Removed |
| The keys `num_fmts`, `cell_xfs`, `cell_style_xfs`, `dxfs`, and `mru_colors` of `Elements::Styles#to_h` and `.new`, and `mru` of `Elements::ColorPalette` | `number_formats`, `cell_formats`, `cell_style_formats`, `differential_formats`, `recent_colors`, and `recent` | `to_h` has the new keys; `new` and `with` raise |
| The keys `sz`, `vert_align`, `pattern`, `fg_color`, `bg_color`, `num_fmt`, and `num_fmt_id` inside the entries of `Elements::Styles#to_h` | `size`, `vertical_align`, `pattern_type`, `foreground_color`, `background_color`, `number_format`, and `number_format_id` | `to_h` has the new keys; `new` raises, without a warning in 0.3.x |
| The enumeration values inside the entries of `Elements::Styles#to_h` and of a pattern as Strings of the file, such as `"double"`, `"darkGrid"`, `"mediumDashed"`, and `"centerContinuous"` | The Symbols that the readers return: `:double`, `:dark_grid`, `:medium_dashed`, and `:center_continuous` ([ADR 0024](adr/0024-canonical-snake-case-symbols-for-ooxml-enums.md)) | `to_h` has the Symbols, without a warning in 0.3.x; `new` and `with` take both |
| `num_fmt_id` of `Elements::CellFormat`, `NumberFormat`, and `PivotDataField` | `number_format_id` ([ADR 0041](adr/0041-names-spell-out-the-words-that-ooxml-shortens-before-id-too.md)) | The reader is removed; the keyword raises |
| `xf_id` of `Elements::CellFormat` and `CellStyle` | `cell_style_format_id` | The reader is removed; the keyword raises |
| `i_level` of `Elements::CellStyle` and `cell_style` | `outline_level` | The reader is removed; the keyword raises |
| `fg_color` and `bg_color` of `Elements::Fill`, `StyleBuilder`, and the `fill:` of `style`, `cell_style`, and `conditional_format` | `foreground_color` and `background_color` | The readers are removed; the keywords raise |
| `sz:` of `default_font` | `size:` | Raises |
| `num_fmt_id:` of a data field of `pivot_table` | `number_format_id:` | Raises |
| `sz:` and `vert_align:` in `font:` of `conditional_format` | `size:` and `vertical_align:` | Raises |
| `pattern:`, `color:`, and `fill_color:` in `fill:` of `conditional_format` | `pattern_type:` and `foreground_color:` | Raises |
| `num_fmt:` in `dxf:` of `conditional_format` | `number_format:` | Raises |
| `dxf_id` of `Elements::ConditionalFormat`, `Elements::SortCondition`, `ConditionalFormatBuilder`, `conditional_format`, and the conditions of `sort_state` | `differential_format_id` | The readers are removed; the keywords raise |
| `format_id:` of `conditional_format` | `differential_format_id:` | Raises |
| `data_dxf_id`, `header_row_dxf_id`, and `totals_row_dxf_id` of `Elements::TableColumn` and a column of `table`; these and the `*_border_dxf_id:` of the whole table | `data_differential_format_id`, `header_row_differential_format_id`, and so on | The readers are removed; the keywords raise |

## Workbook properties

| 0.3.x | 0.4.0 | What happens to the old name |
| :--- | :--- | :--- |
| `calc_properties`, `calc_properties=`, and `calc_properties:` of a workbook | `calculation_properties` ([ADR 0039](adr/0039-names-spell-out-the-words-that-ooxml-shortens.md)) | Removed; the keyword raises |
| `sheet_calc_properties`, `sheet_calc_properties=`, and `sheet_calc_properties:` of a sheet | `sheet_calculation_properties` | Removed; the keyword raises |
| `#full_calc_on_load?`, `full_calc_on_load:` | `#full_calculation_on_load?`, `full_calculation_on_load:` | Removed; the keyword raises |
| `doc_security` and `shared_doc` of `app_properties` and `Elements::AppProperties` | `document_security` and `shared_document` ([ADR 0054](adr/0054-names-spell-out-shortened-words-and-say-what-a-part-holds.md)) | The readers are removed; the keywords raise |
| `scale_with_doc` of `header_footer` and `Elements::HeaderFooter` | `scale_with_document` | The reader is removed; the keyword raises |
| `eval_error` of `ignored_error` and `Elements::IgnoredError` | `evaluation_error` | The reader is removed; the keyword raises |
| The keys of these names in `to_h` | The new names | `to_h` has the new keys |

## Conditional formats

| 0.3.x | 0.4.0 | What happens to the old name |
| :--- | :--- | :--- |
| `formula` of `conditional_format` and its block | `formulas` | The keyword raises; the methods are removed |
| `std_dev` of `conditional_format`, its block, and `Elements::ConditionalFormat` | `standard_deviation` | The keyword raises; the methods are removed |
| `colors`, `color`, and `icon_style` beside the type | `color_scale: { colors: }`, `data_bar: { color: }`, `icon_set: { icon_style: }` | The keywords raise; the methods of the block are removed |
| `icon_set: { icon_set: }` | `icon_set: { icon_style: }` | Raises; the icon set that a rule holds has the new name |
| `cfvo:`, `val:`, and `gte:` in `color_scale:`, `data_bar:`, and `icon_set:` | `thresholds:`, `value:`, and `greater_than_or_equal:` | Raises; the parts that a rule holds have the new names |
| `dxf:` with only a font, a fill, or both | `font:` and `fill:` | Raises; `differential_format:`, whose name was `dxf:` until 0.4.0, stays for a border, a number format, an alignment, or a protection. `dxf:` warns from 0.4.1 on |

## Filters and sorting

| 0.3.x | 0.4.0 | What happens to the old name |
| :--- | :--- | :--- |
| `val`, `val_iso`, `max_val`, `max_val_iso`, `filter_val`, and `dxf_id` in the criteria of `filter_column` and in the Hashes of `Elements::FilterColumn` | `value`, `value_iso`, `max_value`, `max_value_iso`, `filter_value`, and `differential_format_id` | Raises; the value objects that a filter column holds have the new names |
| `sort_conditions:` of `sort_state` and `Elements::SortState` | `conditions:` | Raises |
| `Elements::SortCondition#sort_by` and the `sort_by` in its `to_h` as the String of the file: `"value"`, `"cellColor"`, `"fontColor"`, or `"icon"` | The Symbol: `:value`, `:cell_color`, `:font_color`, or `:icon` ([ADR 0024](adr/0024-canonical-snake-case-symbols-for-ooxml-enums.md)) | Changed, without a warning in 0.3.x: `condition.sort_by == "cellColor"` is false. `sort_by: "cellColor"` is taken, and warns from 0.4.1 on |
| An unknown keyword of `Elements::SortState.new` or `with` | | Raises |

## Sparklines

| 0.3.x | 0.4.0 | What happens to the old name |
| :--- | :--- | :--- |
| `max:`, `min:`, and `display_empty:` of `sparkline_group` and `Elements::SparklineGroup` | `manual_max:`, `manual_min:`, and `display_empty_cells_as:` | Raises |
| `data_ref:`, `f:`, and `data:` of a sparkline | `formula:` | Raises |
| `location_ref:` and `location:` of a sparkline | `sqref:` | Raises |
| An unknown keyword of `Elements::SparklineGroup.new` or `with` | | Raises |

## Tables

| 0.3.x | 0.4.0 | What happens to the old name |
| :--- | :--- | :--- |
| `style:` of `table` and `Elements::Table`; `TableBuilder#style=` | `style_info:`; `style_info=` | Raises; the methods are removed |
| `show_first_column:`, `show_last_column:`, `show_row_stripes:`, and `show_column_stripes:` next to the style, and the writers of `TableBuilder` | `style_info: { name: "TableStyleMedium2", show_row_stripes: false }` | Raises; the methods are removed |
| `Elements::Table#style_name`, `#show_first_column?`, `#show_last_column?`, `#show_row_stripes?`, `#show_column_stripes?` | `style_info&.name`, `style_info&.show_first_column?`, and so on | Removed |
| `TableBuilder#style` and the readers of the flags | `TableBuilder#style_info` | Removed |
| `data_formula:` of a table column | `calculated_column_formula:` or `formula:` | Raises |
| An unknown keyword of `Elements::Table.new` or `with` | | Raises |

## Pivot tables

| 0.3.x | 0.4.0 | What happens to the old name |
| :--- | :--- | :--- |
| `ref:` and `dest_ref:` of `pivot_table`; `Elements::PivotTable#ref` | `destination:`; `destination` | Raises; the method is removed |
| `col_fields:`, `col_grand_totals:`, `first_data_col:`, `col_page_count:` | `column_fields:`, `column_grand_totals:`, `first_data_column:`, `column_page_count:` | Raises |
| `pivot_table_style:`, with `show_col_headers:` and `show_col_stripes:` | `style_info:`, with `show_column_headers:` and `show_column_stripes:` | Raises |
| `Elements::PivotTable#show_row_headers?`, `#show_column_headers?`, `#show_row_stripes?`, `#show_column_stripes?` | `style_info&.show_row_headers?`, and so on | Removed |
| `Elements::PivotTable#with(show_row_stripes: true)` and the other three flags | `with(style_info: pivot.style_info.with(show_row_stripes: true))` | Raises |
| `cache_save_data:` and the other keywords that start with `cache_` | `cache: { save_data: false }` | Raises |
| `x:` and `t:` of an item in `fields:` | `index:` and `type:` | Raises |
| `show_data_as: "percentOfTotal"` of a data field | `show_data_as: :percent_of_total` | Raises |
| `Elements::PivotDataField#show_data_as` as the String of the file | The Symbol | Changed |
| `pivot.cache[:source_sheet]`, `pivot.cache[:fields][0][:name]` | `pivot.cache.source_sheet`, `pivot.cache.fields[0].name`; `pivot.field_names` for all names | Raises `NoMethodError` |
| `pivot.to_h[:fields][0][:axis] == "axisRow"`, and `"ascending"` as `sort_type` | `pivot.fields[0].axis == :row`, `:ascending` | Changed |
| `pivot.cache[:records]`, with `{ x: 0 }` for a shared value, a Float for each number, and a String for a date | `pivot.cache.records`, with the value itself, an Integer for a number without a fraction, and a `Date` or a `Time` | Changed |
| `pivot.row_fields.nil?`, and the same of `column_fields`, `page_fields`, and `data_fields` | `pivot.row_fields.empty?` | Changed |
| `source_ref` of a loaded pivot table, which was `nil`, and `cache[:source_ref]` | `source_ref` returns `"Data!A1:D7"`; `cache.source_ref` is the range alone | Changed |
| `source_ref`, `source_name`, `field_names`, and `items` in `Elements::PivotTable#to_h` | `source_ref` and `field_names` as methods; `to_h` has all four in `cache` | Changed |
| `cache_id` in `Elements::PivotTable#to_h` and `new` | None; a file numbers its caches | Raises |

## Comments and images

| 0.3.x | 0.4.0 | What happens to the old name |
| :--- | :--- | :--- |
| `created_at:` of `threaded_comment` and `Elements::ThreadedComment`; `Elements::ThreadedComment#created_at` | `created:`; `created`, which is a `Time` | Raises; the method is removed |
| `path:` and `#path` of `Elements::BackgroundImage` and `Elements::HeaderFooterImage` | `filename:`; `filename`, the name without the directory | Raises; the method is removed |
| `background_image = { file_data: bytes }` | `background_image = { data: bytes }` | Raises |
| `line_color:` and `line_width:` of `image` and of `Elements::Image` | `line: { color:, width: }`, the width in points (English Metric Units / 12,700) | Raises |
| `src_rect:` of `image` and of `Elements::Image` | `source_rect:`, the sides in percent (thousandths of a percent / 1,000) | Raises |
| `alpha_mod_fix:` of `image` and of `Elements::Image` | `alpha_modulation:` in percent | Raises |
| `Elements::Image#line_color`, `#line_width` | `line.color`, `line.width` | `NoMethodError` |
| `Elements::Image#src_rect`, `#alpha_mod_fix` | `source_rect`, `alpha_modulation` | `NoMethodError` |
| `line_color`, `line_width`, `src_rect`, and `alpha_mod_fix` in `Elements::Image#to_h` and in patterns | `line`, `source_rect`, `alpha_modulation` | The keys are absent |

## Shapes

The old keywords took English Metric Units, thousandths of a percent, 60,000ths of a degree, and hundredths of a point. The new ones take points, percent, and degrees: divide a length by 12,700, a percentage by 1,000, an angle by 60,000, and a size or a spacing of text by 100. A choice is a Symbol, not the token of OOXML. All of the old keywords raise `ArgumentError`.

| 0.3.x | 0.4.0 | What happens to the old name |
| :--- | :--- | :--- |
| `fill_color:` of `shape` | `fill: { color: }` | Raises |
| `fill_alpha:` of `shape` | `fill: { color: { alpha: } }` in percent | Raises |
| `fill_color_transforms:` of `shape` | `fill: { color: { transforms: } }` | Raises |
| `no_fill:` of `shape` | `fill: { none: true }` | Raises |
| `gradient_fill:` of `shape` | `fill: { gradient: }` | Raises |
| `pattern_fill:` of `shape` | `fill: { pattern: }` | Raises |
| `line_color:` of `shape` | `line: { color: }` | Raises |
| `line_alpha:` of `shape` | `line: { color: { alpha: } }` in percent | Raises |
| `line_color_transforms:` of `shape` | `line: { color: { transforms: } }` | Raises |
| `line_width:` of `shape` | `line: { width: }` in points | Raises |
| `no_line:` of `shape` | `line: { none: true }` | Raises |
| `line_dash:` of `shape` | `line: { dash: }` | Raises |
| `line_custom_dash:` of `shape` | `line: { custom_dash: }` | Raises |
| `line_cap:` of `shape` | `line: { cap: }` | Raises |
| `line_align:` of `shape` | `line: { alignment: }` | Raises |
| `line_compound:` of `shape` | `line: { compound: }` | Raises |
| `line_join:` of `shape` | `line: { join: }` | Raises |
| `line_miter_limit:` of `shape` | `line: { miter_limit: }` in percent | Raises |
| `head_end:` of `shape` | `line: { head_end: }` | Raises |
| `tail_end:` of `shape` | `line: { tail_end: }` | Raises |
| `outer_shadow:` of `shape` | `effects: { outer_shadow: }` | Raises |
| `inner_shadow:` of `shape` | `effects: { inner_shadow: }` | Raises |
| `glow:` of `shape` | `effects: { glow: }` | Raises |
| `soft_edge:` of `shape` | `effects: { soft_edge: }` | Raises |
| `reflection:` of `shape` | `effects: { reflection: }` | Raises |
| `blur:` of `shape` | `effects: { blur: }` | Raises |
| `text_font:` of `shape` | `font:` | Raises |
| `text_end_para_rpr:` of `shape` | `end_paragraph_font:` | Raises |
| `text_align:` of `shape` | `paragraph: { alignment: }` | Raises |
| `text_font_align:` of `shape` | `paragraph: { font_alignment: }` | Raises |
| `text_def_tab_sz:` of `shape` | `paragraph: { default_tab_size: }` in points | Raises |
| `text_indent:` of `shape` | `paragraph: { margin_left:, margin_right:, indent: }` in points | Raises |
| `text_spacing:` of `shape` | `paragraph: { spacing: }` | Raises |
| `text_rtl:` of `shape` | `paragraph: { rtl: }` | Raises |
| `text_ea_ln_brk:` of `shape` | `paragraph: { east_asian_line_break: }` | Raises |
| `text_latin_ln_brk:` of `shape` | `paragraph: { latin_line_break: }` | Raises |
| `text_hanging_punct:` of `shape` | `paragraph: { hanging_punctuation: }` | Raises |
| `text_tab_stops:` of `shape` | `paragraph: { tab_stops: }` | Raises |
| `text_bullet:` of `shape` | `paragraph: { bullet: }` | Raises |
| `text_level:` of `shape` | `paragraph: { level: }` | Raises |
| `text_def_rpr:` of `shape` | `paragraph: { default_font: }` | Raises |
| `text_rot:` of `shape` | `text_body: { rotation: }` in degrees | Raises |
| `text_wrap:` of `shape` | `text_body: { wrap: }` | Raises |
| `text_anchor:` of `shape` | `text_body: { anchor: }` | Raises |
| `text_anchor_ctr:` of `shape` | `text_body: { anchor_center: }` | Raises |
| `text_vert_overflow:` of `shape` | `text_body: { vertical_overflow: }` | Raises |
| `text_horz_overflow:` of `shape` | `text_body: { horizontal_overflow: }` | Raises |
| `text_spc_first_last_para:` of `shape` | `text_body: { spacing_first_last_paragraph: }` | Raises |
| `text_num_col:` of `shape` | `text_body: { column_count: }` | Raises |
| `text_spc_col:` of `shape` | `text_body: { column_spacing: }` in points | Raises |
| `text_rtl_col:` of `shape` | `text_body: { rtl_columns: }` | Raises |
| `text_from_word_art:` of `shape` | `text_body: { from_word_art: }` | Raises |
| `text_upright:` of `shape` | `text_body: { upright: }` | Raises |
| `text_compat_ln_spc:` of `shape` | `text_body: { compatible_line_spacing: }` | Raises |
| `text_force_aa:` of `shape` | `text_body: { force_anti_alias: }` | Raises |
| `text_vertical:` of `shape` | `text_body: { vertical: }` | Raises |
| `text_insets:` of `shape` | `text_body: { insets: }` in points | Raises |
| `text_warp:` of `shape` | `text_body: { warp: }` | Raises |
| `autofit:` of `shape` | `text_body: { autofit: }` | Raises |
| `text_paragraphs:` of `shape` | `paragraphs:` | Raises |
| `align`, `font_align`, `indent`, `spacing`, `level`, `bullet`, and the other options of the paragraph in an entry of `text_paragraphs:` | `paragraph: { alignment:, font_alignment:, margin_left:, spacing:, level:, bullet: }` in the entry, with the names that the `text_` keywords have above | Raises |
| `end_para_rpr` in an entry of `text_paragraphs:` | `end_paragraph_font` | Raises |
| `textlink:` of `shape` | `text_link:` | Raises |
| `f_locks_text:` of `shape` | `locks_text:` | Raises |
| `no_grp:` of `shape` | `no_group:` | Raises |
| `no_rot:` of `shape` | `no_rotation:` | Raises |
| `fmla:` in `adjust_values:` of `shape` | `formula:` | Raises |
| `blur_rad`, `dist`, `dir`, `algn`, `rot_with_shape`, `rad` in the effects of `shape` | `blur_radius`, `distance`, `direction`, `alignment`, `rotate_with_shape`, `radius` | Raises |
| `st_a`, `end_a`, `fade_dir`, `sx`, `sy`, `kx`, `ky` in `reflection:` of `shape` | `start_alpha`, `end_alpha`, `fade_direction`, `scale_x`, `scale_y`, `skew_x`, `skew_y` | Raises |
| `w`, `len` in `head_end:` and `tail_end:` | `width`, `length` | Raises |
| `d`, `sp` in `line_custom_dash:` | `dash`, `space` in percent | Raises |
| `pos` of a stop, `rot_with_shape`, and `l`, `t`, `r`, `b` of `tile_rect` in `gradient_fill:` | `position` in percent, `rotate_with_shape`, and `left`, `top`, `right`, `bottom` in percent | Raises |
| `fg_color`, `bg_color` in `pattern_fill:` | `foreground_color`, `background_color` | Raises |
| `{ type: "lumMod", val: 60_000 }` in the transforms of a color | `{ type: :luminance_modulation, value: 60 }` | Raises |
| `alpha` beside the color of a shadow or a glow of `shape` | `color: { alpha: }` in percent | Raises |
| `kern`, `cap`, `lang`, `alt_lang`, `err`, `bmk` in `text_font:` and the other fonts of `shape` | `kerning`, `capitals`, `language`, `alternative_language`, `error`, `bookmark` | Raises |
| `normalize_h`, `smt_clean`, `ea_font`, `cs_font`, `sym_font` in the fonts of `shape` | `normalize_height`, `smart_tag_clean`, `east_asian_font`, `complex_script_font`, `symbol_font` | Raises |
| `u_ln_tx`, `u_fill_tx` in the fonts of `shape` | `underline_line_follows_text`, `underline_fill_follows_text` | Raises |
| `line_color`, `line_width`, `line_dash`, `line_cap`, `line_join`, `line_miter_limit`, and the effects in the fonts of `shape` | `line: { color:, width:, dash:, cap:, join:, miter_limit: }` and `effects:` of the font | Raises |
| `left`, `right` of `text_indent:` | `margin_left`, `margin_right` of `paragraph:` | Raises |
| `line_pct`, `before_pct`, `after_pct` of `text_spacing:` | `line_percent`, `before_percent`, `after_percent` | Raises |
| `pos`, `align` of `text_tab_stops:` | `position`, `alignment` | Raises |
| `char`, `size_pts`, `size_pct`, `font` of `text_bullet:` | `character`, `size`, `size_percent`, `font_name` | Raises |
| `ln_spc_reduction` of `autofit:` | `line_spacing_reduction` | Raises |
| `width:`, `height:`, `left:`, `top:` of `Elements::Shape.new` | `width_emu:`, `height_emu:`, `from_column:`, `from_row:` | Raises |
| `type:` of `Elements::Shape.new` | None; no file has it | Raises |
| `Elements::Shape#width`, `#height`, `#left`, `#top`, `#type` | `width_emu`, `height_emu`, `from_column`, `from_row`; `type` has none | They returned `nil` for every shape, without a notice in 0.3.x; removed in 0.4.0 |

## Charts

The options of the title, of an axis, of the plot area, and of the chart space are given in the Hash of that part, and the line, the fill, and the marker of a part as `line:`, `fill:`, and `marker:`. The widths of `line:` are in points: divide an old width of an axis, the plot area, a wall, or the floor by 12,700. The size of the font of a title is in points and a rotation is in degrees: divide an old size by 100 and an old rotation by 60,000. 0.3.8 takes these two in the old units in the nested keywords too, so change them with the move to 0.4.0. The parts of a chart that was read have these names too, see "Value objects in place of Hashes".

| 0.3.x | 0.4.0 | What happens to the old name |
| :--- | :--- | :--- |
| `bar_dir:` of `chart` | `bar_direction:` | Raises |
| `show_neg_bubbles:` of `chart` | `show_negative_bubbles:` | Raises |
| `ser_lines:` of `chart` | `series_lines:` | Raises |
| `band_fmts:` of `chart` | `band_formats:` | Raises |
| `pivot_fmts:` of `chart` | `pivot_formats:` | Raises |
| `split_pos:` of `chart` | `split_position:` | Raises |
| `cust_split:` of `chart` | `custom_split:` | Raises |
| `hi_low_lines:` of `chart` | `high_low_lines:` | Raises |
| `show_d_lbls_over_max:` of `chart` | `show_data_labels_over_max:` | Raises |
| `frame_no_grp:` of `chart` | `frame_no_group:` | Raises |
| `first_slice_ang:` of `chart` | `first_slice_angle:` | Raises |
| `disp_blanks_as:` of `chart` | `display_blanks_as:` | Raises |
| `plot_vis_only:` of `chart` | `plot_visible_only:` | Raises |
| `view3d:` of `chart` | `view_3d:` | Raises |
| `secondary_axis:` of `chart` | `secondary_value_axis:` | Raises |
| `show_legend_key:` of `chart` | `data_labels: { show_legend_key: }` | Raises |
| `cat_ref:` of `chart` | `series: [{ categories: }]` | Raises |
| `val_ref:` of `chart` | `series: [{ values: }]` | Raises |
| `cat_ref_type:` of a chart series | `category_ref_type:` | Raises |
| `:num` as `category_ref_type:` of a chart series, and as what `Elements::ChartSeries#category_ref_type` returns | `:number` | `:num` is taken, and warns from 0.4.1 on; the reader returns `:number`, without a notice in 0.3.x |
| `bubble_size_ref:` of a chart series | `bubble_sizes:` | Raises |
| `cat_cache:` of a chart series | `categories_cache:` | Raises |
| `val_cache:` of a chart series | `values_cache:` | Raises |
| `bubble_size_cache:` of a chart series | `bubble_sizes_cache:` | Raises |
| `trendline:` of a chart series | `trendlines:` | Raises |
| `error_bars_list:` of a chart series | `error_bars:` | Raises |
| `chart_type:` of a chart series, which 0.3.x did not write | `type:`, which makes a combination chart, or none | Raises |
| `axis: :secondary` of a chart series | `secondary_axis: true` | Raises |
| `num_fmt:` of a chart axis | `number_format:` | Raises |
| `tick_lbl_pos:` of a chart axis | `tick_label_position:` | Raises |
| `tick_lbl_skip:` of a chart axis | `tick_label_skip:` | Raises |
| `lbl_algn:` of a chart axis | `label_alignment:` | Raises |
| `lbl_offset:` of a chart axis | `label_offset:` | Raises |
| `no_multi_lvl_lbl:` of a chart axis | `no_multi_level_labels:` | Raises |
| `disp_units:` of a chart axis | `display_units:` | Raises |
| `rotation:` of a chart axis | `label_rotation:` in degrees | Raises |
| `cust_unit:` of `display_units:` of a chart axis | `custom_unit:` | Raises |
| `num_fmt:` of `data_labels:` | `number_format:` | Raises |
| `show_val:` of `data_labels:` | `show_value:` | Raises |
| `show_cat_name:` of `data_labels:` | `show_category_name:` | Raises |
| `show_ser_name:` of `data_labels:` | `show_series_name:` | Raises |
| `idx:` of `labels:`, `data_points:`, `entries:`, `pivot_formats:`, `band_formats:` | `index:` | Raises |
| `disp_r_sqr:` of `trendlines:` | `display_r_squared:` | Raises |
| `disp_eq:` of `trendlines:` | `display_equation:` | Raises |
| `num_fmt:` of `label:` of `trendlines:` | `number_format:` | Raises |
| `val:` of `error_bars:` | `value:` | Raises |
| `val_type:` of `error_bars:` | `value_type:` | Raises |
| `w:` of `layout:` | `width:` | Raises |
| `h:` of `layout:` | `height:` | Raises |
| `w_mode:` of `layout:` | `width_mode:` | Raises |
| `h_mode:` of `layout:` | `height_mode:` | Raises |
| `rot_x:` of `view_3d:` | `rotation_x:` | Raises |
| `rot_y:` of `view_3d:` | `rotation_y:` | Raises |
| `h_percent:` of `view_3d:` | `height_percent:` | Raises |
| `r_ang_ax:` of `view_3d:` | `right_angle_axes:` | Raises |
| `show_horz_border:` of `data_table:` | `show_horizontal_border:` | Raises |
| `show_vert_border:` of `data_table:` | `show_vertical_border:` | Raises |
| `l:` of `page_margins:` | `left:` | Raises |
| `r:` of `page_margins:` | `right:` | Raises |
| `t:` of `page_margins:` | `top:` | Raises |
| `b:` of `page_margins:` | `bottom:` | Raises |
| `style:` of `chart_space:` | `style:` of `chart` | Raises |
| `rounded_corners:` of `chart_space:` | `rounded_corners:` of `chart` | Raises |
| `protection:` of `chart_space:` | `protection:` of `chart` | Raises |
| `print_settings:` of `chart_space:` | `print_settings:` of `chart` | Raises |
| `ChartBuilder#view3d`, `#view3d=` | `#view_3d`, `#view_3d=` | `NoMethodError` |
| `ChartBuilder#show_legend_key?`, `#show_legend_key=` | `#data_labels` | `NoMethodError` |
| `SeriesBuilder#trendline`, `#bubble_size_ref`, `#axis`, and their setters of the block of a chart | `#trendlines`, `#bubble_sizes`, `#secondary_axis?`, and their setters | `NoMethodError` |
| `Elements::ChartLayout#w`, `#h`, `#w_mode`, `#h_mode` | `#width`, `#height`, `#width_mode`, `#height_mode` | `NoMethodError` |
| `Elements::ChartLegendEntry#idx` | `#index` | `NoMethodError` |
| `title_overlay:` of `chart` | `title: { overlay: }` | Raises |
| `title_font:` of `chart` | `title: { font: }`, the size in points | Raises |
| `title_fill_color:` of `chart` | `title: { fill: { color: } }` | Raises |
| `title_no_fill:` of `chart` | `title: { fill: { none: true } }` | Raises |
| `title_line_color:` of `chart` | `title: { line: { color: } }` | Raises |
| `title_line_width:` of `chart` | `title: { line: { width: } }` | Raises |
| `title_line_dash:` of `chart` | `title: { line: { dash: } }` | Raises |
| `title_rotation:` of `chart` | `title: { rotation: }` in degrees | Raises |
| `cat_axis_title:`, `val_axis_title:`, `sec_val_axis_title:` of `chart` | `title:` of the Hash of the axis | Raises |
| `cat_axis_title_font:`, `val_axis_title_font:`, `sec_val_axis_title_font:` of `chart` | `title: { font: }` of the Hash of the axis, the size in points | Raises |
| `cat_axis_title_fill:`, `val_axis_title_fill:`, `sec_val_axis_title_fill:` of `chart` | `title: { fill: { color: } }` of the Hash of the axis | Raises |
| `cat_axis_title_no_fill:`, `val_axis_title_no_fill:`, `sec_val_axis_title_no_fill:` of `chart` | `title: { fill: { none: true } }` of the Hash of the axis | Raises |
| `cat_axis_title_line_color:`, `val_axis_title_line_color:`, `sec_val_axis_title_line_color:` of `chart` | `title: { line: { color: } }` of the Hash of the axis | Raises |
| `cat_axis_title_line_width:`, `val_axis_title_line_width:`, `sec_val_axis_title_line_width:` of `chart` | `title: { line: { width: } }` of the Hash of the axis | Raises |
| `cat_axis_title_line_dash:`, `val_axis_title_line_dash:`, `sec_val_axis_title_line_dash:` of `chart` | `title: { line: { dash: } }` of the Hash of the axis | Raises |
| `cat_axis_title_rotation:`, `val_axis_title_rotation:`, `sec_val_axis_title_rotation:` of `chart` | `title: { rotation: }` of the Hash of the axis, in degrees | Raises |
| `cat_axis_tick_lbl_pos:`, `val_axis_tick_lbl_pos:`, `sec_val_axis_tick_lbl_pos:`, `ser_axis_tick_lbl_pos:` of `chart` | `tick_label_position:` of the Hash of the axis | Raises |
| `cat_axis_major_gridlines:`, `val_axis_major_gridlines:`, `sec_val_axis_major_gridlines:` of `chart` | `major_gridlines:` of the Hash of the axis | Raises |
| `cat_axis_minor_gridlines:`, `val_axis_minor_gridlines:`, `sec_val_axis_minor_gridlines:` of `chart` | `minor_gridlines:` of the Hash of the axis | Raises |
| `cat_axis_delete:`, `val_axis_delete:`, `sec_val_axis_delete:`, `ser_axis_delete:` of `chart` | `delete:` of the Hash of the axis | Raises |
| `cat_axis_orientation:`, `val_axis_orientation:`, `sec_val_axis_orientation:`, `ser_axis_orientation:` of `chart` | `orientation:` of the Hash of the axis | Raises |
| `cat_axis_num_fmt:`, `val_axis_num_fmt:`, `sec_val_axis_num_fmt:` of `chart` | `number_format:` of the Hash of the axis | Raises |
| `cat_axis_major_tick_mark:`, `val_axis_major_tick_mark:`, `sec_val_axis_major_tick_mark:`, `ser_axis_major_tick_mark:` of `chart` | `major_tick_mark:` of the Hash of the axis | Raises |
| `cat_axis_minor_tick_mark:`, `val_axis_minor_tick_mark:`, `sec_val_axis_minor_tick_mark:`, `ser_axis_minor_tick_mark:` of `chart` | `minor_tick_mark:` of the Hash of the axis | Raises |
| `cat_axis_crosses:`, `val_axis_crosses:`, `sec_val_axis_crosses:` of `chart` | `crosses:` of the Hash of the axis | Raises |
| `cat_axis_crosses_at:`, `val_axis_crosses_at:`, `sec_val_axis_crosses_at:` of `chart` | `crosses_at:` of the Hash of the axis | Raises |
| `cat_axis_tick_lbl_skip:`, `ser_axis_tick_lbl_skip:` of `chart` | `tick_label_skip:` of the Hash of the axis | Raises |
| `cat_axis_tick_mark_skip:`, `ser_axis_tick_mark_skip:` of `chart` | `tick_mark_skip:` of the Hash of the axis | Raises |
| `cat_axis_lbl_offset:` of `chart` | `label_offset:` of the Hash of the axis | Raises |
| `cat_axis_auto:` of `chart` | `auto:` of the Hash of the axis | Raises |
| `cat_axis_lbl_algn:` of `chart` | `label_alignment:` of the Hash of the axis | Raises |
| `cat_axis_no_multi_lvl_lbl:` of `chart` | `no_multi_level_labels:` of the Hash of the axis | Raises |
| `val_axis_cross_between:`, `sec_val_axis_cross_between:` of `chart` | `cross_between:` of the Hash of the axis | Raises |
| `val_axis_major_unit:`, `cat_axis_major_unit:`, `sec_val_axis_major_unit:` of `chart` | `major_unit:` of the Hash of the axis | Raises |
| `val_axis_minor_unit:`, `cat_axis_minor_unit:`, `sec_val_axis_minor_unit:` of `chart` | `minor_unit:` of the Hash of the axis | Raises |
| `cat_axis_scaling_max:`, `val_axis_scaling_max:`, `sec_val_axis_scaling_max:` of `chart` | `max:` of the Hash of the axis | Raises |
| `cat_axis_scaling_min:`, `val_axis_scaling_min:`, `sec_val_axis_scaling_min:` of `chart` | `min:` of the Hash of the axis | Raises |
| `cat_axis_log_base:`, `val_axis_log_base:`, `sec_val_axis_log_base:` of `chart` | `log_base:` of the Hash of the axis | Raises |
| `val_axis_disp_units:`, `sec_val_axis_disp_units:` of `chart` | `display_units:` of the Hash of the axis | Raises |
| `cat_axis_pos:`, `val_axis_pos:`, `sec_val_axis_pos:`, `ser_axis_pos:` of `chart` | `position:` of the Hash of the axis | Raises |
| `plot_area_fill:` of `chart` | `plot_area: { fill: { color: } }` | Raises |
| `plot_area_no_fill:` of `chart` | `plot_area: { fill: { none: true } }` | Raises |
| `plot_area_line_color:` of `chart` | `plot_area: { line: { color: } }` | Raises |
| `plot_area_line_width:` of `chart` | `plot_area: { line: { width: } }` in points | Raises |
| `plot_area_line_dash:` of `chart` | `plot_area: { line: { dash: } }` | Raises |
| `plot_area_layout:` of `chart` | `plot_area: { layout: }` | Raises |
| `cat_axis_label_rotation:`, `val_axis_label_rotation:`, `sec_val_axis_label_rotation:` of `chart` | `label_rotation:` of the Hash of the axis, in degrees | Raises |
| `cat_axis_font:`, `val_axis_font:`, `sec_val_axis_font:` of `chart` | `font:` of the Hash of the axis | Raises |
| `cat_axis_line_color:`, `val_axis_line_color:`, `sec_val_axis_line_color:` of `chart` | `line: { color: }` of the Hash of the axis | Raises |
| `cat_axis_line_width:`, `val_axis_line_width:`, `sec_val_axis_line_width:` of `chart` | `line: { width: }` in points of the Hash of the axis | Raises |
| `cat_axis_line_dash:`, `val_axis_line_dash:`, `sec_val_axis_line_dash:` of `chart` | `line: { dash: }` of the Hash of the axis | Raises |
| `cat_axis_fill:`, `val_axis_fill:`, `sec_val_axis_fill:` of `chart` | `fill: { color: }` of the Hash of the axis | Raises |
| `cat_axis_no_fill:`, `val_axis_no_fill:`, `sec_val_axis_no_fill:` of `chart` | `fill: { none: true }` of the Hash of the axis | Raises |
| `cat_axis_type:` of `chart` | `type:` of the Hash of the axis | Raises |
| `cat_axis_base_time_unit:` of `chart` | `base_time_unit:` of the Hash of the axis | Raises |
| `cat_axis_major_time_unit:` of `chart` | `major_time_unit:` of the Hash of the axis | Raises |
| `cat_axis_minor_time_unit:` of `chart` | `minor_time_unit:` of the Hash of the axis | Raises |
| `chart_fill:` of `chart` | `chart_space: { fill: { color: } }` | Raises |
| `chart_no_fill:` of `chart` | `chart_space: { fill: { none: true } }` | Raises |
| `chart_line_color:` of `chart` | `chart_space: { line: { color: } }` | Raises |
| `chart_line_width:` of `chart` | `chart_space: { line: { width: } }` | Raises |
| `chart_line_dash:` of `chart` | `chart_space: { line: { dash: } }` | Raises |
| `chart_font:` of `chart` | `chart_space: { font: }` | Raises |
| `line_color:`, `line_width:`, `line_dash:`, `no_line:` of a chart part, a series, or a data point | `line: { color: }`, `line: { width: }`, `line: { dash: }`, `line: { none: true }` | Raises |
| `line_cap:`, `line_join:`, `line_miter_limit:` of a chart series | `line: { cap: }`, `line: { join: }`, `line: { miter_limit: }` in percent | Raises |
| `fill_color:`, `no_fill:` of a chart part, a series, or a data point | `fill: { color: }`, `fill: { none: true }` | Raises |
| `fill: "FF0000"` of `plot_area:`, `chart_space:`, an axis, or a marker | `fill: { color: "FF0000" }` | Raises |
| `marker_symbol:`, `marker_size:` of a chart series or a data point | `marker: { symbol: }`, `marker: { size: }` | Raises |
| `marker_fill:`, `marker_no_fill:` of a chart series or a data point | `marker: { fill: { color: } }`, `marker: { fill: { none: true } }` | Raises |
| `marker_line_color:`, `marker_line_width:`, `marker_line_dash:`, `marker_no_line:` of a chart series or a data point | `marker: { line: { color: } }`, `marker: { line: { width: } }`, `marker: { line: { dash: } }`, `marker: { line: { none: true } }` | Raises |
| `line_color:` and the other flat names in `line:`, `fill:`, and `marker:` of the block of a chart series | `color:` and the others without `line_`, `fill_`, or `no_` (`none: true`) | Raises |
| `line_dash: "sysDash"`, `line_cap: "rnd"`, and the other tokens of OOXML in the flat keywords of a line, and in the `line:` of a part given to `Elements::Chart.new` | `line: { dash: :system_dash }`, `line: { cap: :round }`, and the other Symbols | Raises |
| `Elements::ChartLegend#line_color`, `#line_width`, `#line_dash` | `#line`, with its `color`, `width`, and `dash` | `NoMethodError` |
| `Elements::ChartLegend#fill_color`, `#no_fill?` | `#fill`, with its `color` and `none?` | `NoMethodError` |

## Enumeration values

These Symbols were given to `conditional_format`, `table`, `pivot_table`, and `chart`, and returned by the readers of what a workbook holds. The readers return the new Symbols without a warning in 0.3.x, so check the code that compares what they return.

| 0.3.x | 0.4.0 | What happens to the old name |
| :--- | :--- | :--- |
| `:num` as the `type:` of a threshold | `:number` | Raises |
| `:count_nums`, `:std_dev`, `:var` as `totals_row_function:` | `:count_numbers`, `:standard_deviation`, `:variance` | Raises |
| `:count_nums`, `:std_dev`, `:std_devp`, `:var`, `:varp` as `subtotal:` | `:count_numbers`, `:standard_deviation`, `:standard_deviation_p`, `:variance`, `:variance_p` | Raises |
| `:mid_cat` as `cross_between:` | `:mid_category` | Raises |
| `:cust`, `:pos`, `:val` as `split_type:` | `:custom`, `:position`, `:value` | Raises |
| `:exp`, `:log`, `:moving_avg`, `:poly` as the `type:` of a trendline | `:exponential`, `:logarithmic`, `:moving_average`, `:polynomial` | Raises |
| `:cust`, `:fixed_val`, `:std_dev`, `:std_err` as the `value_type:` of error bars | `:custom`, `:fixed_value`, `:standard_deviation`, `:standard_error` | Raises |

## Value objects in place of Hashes

These attributes return value objects, or an Array of them, where 0.3.x returned a Hash or a String. No warning can show them. The changelog of 0.3.x announced them, except the ones of `Elements::DrawingLine`, `Elements::DrawingGradient`, `adjust_values`, the number format of a part of a chart, `styles.table_styles`, and `styles.colors`. The Hash is still taken where the part is given ([ADR 0057](adr/0057-to-h-of-a-value-object-is-taken-by-the-method-that-makes-it.md)).

| 0.3.x | 0.4.0 |
| :--- | :--- |
| `sheet.hyperlinks["A1"]`, `sheet.hyperlinks.each { \|ref, link\| ... }` | `sheet.hyperlink("A1")` or `sheet.hyperlinks_by_ref["A1"]`, `sheet.hyperlinks.each { \|link\| link.ref ... }` |
| `link.to_h` without the reference, and `link == other` for the same target on different cells | `link.to_h.except(:ref)`, `link.with(ref: nil) == other.with(ref: nil)` |
| `rule.color_scale[:colors]`, `rule.data_bar[:color]`, `rule.icon_set[:reverse]` | `rule.color_scale.colors`, `rule.data_bar.color`, `rule.icon_set.reverse?` |
| `rule.color_scale[:cfvo].map { \|cfvo\| cfvo[:val] }` | `rule.color_scale.thresholds.map(&:value)` |
| `rule.with(icon_set: rule.icon_set.merge(reverse: true))` | `rule.with(icon_set: rule.icon_set.with(reverse: true))` |
| `sheet.auto_filter == "A1:C9"`, `table.auto_filter[:ref]`, `s.auto_filter` in a block | `sheet.auto_filter&.ref == "A1:C9"`, `table.auto_filter&.ref`, `s.auto_filter&.ref` |
| `table.auto_filter == false`, `table.style_info == false` of an `Elements::Table` made with `false` | `table.auto_filter.nil?`, `table.style_info.nil?` |
| `column.top10[:val]`, `column.dynamic_filter[:dynamic_type]`, `column.icon_filter[:icon_set] == "3Arrows"` | `column.top10.value`, `column.dynamic_filter.type`, `column.icon_filter.icon_set == :three_arrows` |
| `column.custom_filters.map { \|filter\| filter[:val] }`, `column.date_group_items.first[:year]` | `column.custom_filters.map(&:value)`, `column.date_group_items.first.year` |
| `column.custom_filters.first[:operator] == "greaterThan"`, `column.calendar_type == "gregorian"` | `column.custom_filters.first.operator == :greater_than`, `column.calendar_type == :gregorian` |
| `shape.to_h[:line_width]`, `shape.to_h[:fill_color]`, `shape.to_h[:text_font]`, `shape in { line_dash: "dash" }` | `shape.line&.width` in points, `shape.fill&.color`, `shape.font`, `shape in { line: { dash: :dash } }` |
| `shape.to_h[:text_paragraphs]`, and `shape.text.nil?` for a shape made with `paragraphs:` | `shape.paragraphs`, and `shape.paragraphs.size > 1` |
| `line.head_end[:type]`, `line.custom_dash.first[:dash]` of an `Elements::DrawingLine` | `line.head_end&.type`, `line.custom_dash&.first&.dash` |
| `gradient.stops.first[:position]`, `gradient.stops.first[:color]`, `gradient.tile_rect[:left]` of an `Elements::DrawingGradient` | `gradient.stops.first.position`, `gradient.stops.first.color`, `gradient.tile_rect&.left` |
| `styles.table_styles.styles.first[:name]`, `[:elements].first[:type] == "headerRow"`, `[:elements].first[:dxf_id]` | `styles.table_styles.styles&.first&.name`, `.elements&.first&.type == :header_row`, `.elements&.first&.differential_format_id` |
| `styles.colors.recent.first[:rgb]` | `styles.colors.recent&.first&.rgb` |
| `shape.to_h[:adjust_values].first[:fmla]` | `shape.adjust_values&.first&.formula` |
| `Elements::Shape.new(line_width: 19_050)`, `shape.with(text_wrap: "none")` | `Elements::Shape.new(line: { width: 1.5 })`, `shape.with(text_body: { wrap: :none })` |
| `chart.title == "Sales"`, `chart.to_h[:title_font]`, `chart.to_h[:title_overlay]` | `chart.title&.text == "Sales"`, `chart.title&.font`, `chart.title&.overlay?` |
| `chart.title` of a chart whose title Excel makes, which was nil | An `Elements::ChartTitle` whose `text` is nil |
| `chart.series.first[:values]`, `chart.series.first[:val_cache]` | `chart.series.first.values`, `chart.series.first.values_cache` |
| `chart.series.first[:marker_symbol]`, `[:fill_color]`, `[:line_width]` | `chart.series.first.marker&.symbol`, `.fill&.color`, `.line&.width` |
| `chart.series.map { \|series\| series.merge(smooth: true) }` | `chart.series.map { \|series\| series.with(smooth: true) }` |
| `chart.category_axis[:num_fmt]`, `chart.to_h[:cat_axis_num_fmt]`, `chart.to_h[:cat_axis_title]` | `chart.category_axis&.number_format`, `chart.category_axis&.title&.text` |
| `chart.to_h[:val_axis_scaling_min]`, `chart.to_h[:val_axis_line_width]` in English Metric Units | `chart.value_axis&.min`, `chart.value_axis&.line&.width` in points |
| `chart.value_axis[:major_gridlines] == true` | `chart.value_axis&.major_gridlines`, an `Elements::ChartLines` or nil |
| `chart.value_axis[:num_fmt][:format_code]` | `chart.value_axis&.number_format&.format_code`, `chart.value_axis&.number_format&.source_linked?` |
| `chart.data_labels[:show_val]` | `chart.data_labels&.show_value?` |
| `chart.legend.font[:bold]` | `chart.legend.font&.bold?` |
| `chart.to_h[:plot_area_fill]`, `chart.to_h[:chart_line_color]` | `chart.plot_area&.fill&.color`, `chart.chart_space&.line&.color` |
| `chart.type == :column` of a chart made by `Xlsxrb.build` | `chart.type == :bar && chart.bar_direction == :column`, as after `Xlsxrb.load` |
| `chart in { series: [{ values: String }] }` | The same; a pattern gets the value objects, which match by their attributes |

## Changed behavior

These calls exist in both versions and give another result in 0.4.0. 0.3.8 warns for the ones marked "warned"; the others were announced in the changelog of 0.3.x, and no warning can show them. The third column has the call that gives the result of 0.3.x in 0.4.0.

| The call | 0.3.x and 0.4.0 | To keep the result of 0.3.x |
| :--- | :--- | :--- |
| `:green` as a color (warned) | `00FF00`; `008000` in 0.4.0, as in CSS | `:lime` |
| `collapsed: true` of `group_rows` and `group_columns` without `hidden: true` (warned) | The group is marked and visible; it is hidden in 0.4.0 | Leave out `collapsed:`. To mark a collapsed group, give `collapsed: true` to the `row` or the `column` that stands for a collapsed group |
| `print_titles = { rows: }` and `outline_properties = { summary_below: }` after another option was given (warned) | The other option is kept; the assignment replaces the whole setting in 0.4.0 | Give every option in the assignment |
| `rows: 1..3` without `columns:` in `conditional_format`, `data_validation`, and `defined_name` (warned) | The cells of column A, `A2:A4`; the whole rows, `A2:XFD4`, in 0.4.0 | `rows: 1..3, columns: 0` |
| `filter_column("B", ...)` with an `auto_filter` that does not start in column A (warned) | The letter is counted from the first column of the range; it is the column of the sheet in 0.4.0 | The index of the column in the range, `filter_column(1, ...)` |
| `table.auto_filter = nil`, `table.header_row_shown = nil`, `rule.bold = nil`, `rule.italic = nil`, `rule.above_average = nil` in a block (warned) | `nil` is taken for `false`; it gives no value in 0.4.0, so the default holds | `false` |
| `chart(:line, title: "A") { \|c\| c.title = "B" }`, an option given as a keyword and in the block (warned) | The keyword is written; the block changes it in 0.4.0 | Give the option in one of them |
| `chart(:bar)` and `chart(:bar3d)` without `bar_direction:` (warned) | Vertical bars; horizontal bars in 0.4.0 | `chart(:column)` and `chart(:column3d)` |
| `cell.to_date` and `cell.to_time` for text without a year, a month, and a day, and `cell.to_time` for a day that does not exist, as `"2026-02-30"` (warned) | What the text leaves out is that of today, and the day is one of the next month; `nil` in 0.4.0 | `Date.parse(cell.to_s)`, `Time.parse(cell.to_s)` |
| `cell.to_time` for text without a time zone (warned) | The local time zone; UTC in 0.4.0 | `Time.parse(cell.to_s)` |
| `workbook["sales"]`, `workbook.sheet("sales")` of a workbook with a sheet `Sales` (warned) | `nil`; the sheet in 0.4.0 | `workbook.sheets.find { \|sheet\| sheet.name == "sales" }` |
| `w["Missing"]` in `Xlsxrb.build` and in a stream, without a block | `ArgumentError`; `nil` in 0.4.0 | `w["Missing"] \|\| raise(ArgumentError, "no sheet")` |
| Reading a formula with a newer function: `cell.formula.expression`, `defined_name.value`, `rule.formulas`, `validation.formula1`, `column.calculated_column_formula` | `_xlfn.XLOOKUP(1,A:A,B:B)`; `XLOOKUP(1,A:A,B:B)` in 0.4.0 | Compare with the name that Excel shows. A formula that is given with its prefixes is written as before |
| Reading `alignment.text_rotation`, `text_rotation` in the entries of `Elements::Styles#to_h`, and `text_rotation` in the block of `style`, for text that is turned down | 91 to 180, as in the file; -1 to -90 in 0.4.0 | `degrees.negative? ? 90 - degrees : degrees` |
| A `Time` or `DateTime` with a fraction of a second in a cell, and `Xlsxrb.time_to_serial` | The fraction is left out; kept to the millisecond in 0.4.0 | `time.floor` |
| `cell.to_time`, `cell.typed_value`, and `Xlsxrb.serial_to_time` for a number with a fraction of a second | Rounded to the second; to the millisecond in 0.4.0 | `cell.to_time.round` |
| `workbook.sheet(0).tables[0].columns[0].id` of a workbook made by `Xlsxrb.build`, for a column given as a Hash or in the block | `nil`; the number of the column in 0.4.0, as after `Xlsxrb.load` | Compare the columns by `name` |

## Changed units

These keywords and readers keep their names and take and return another unit in 0.4.0. No warning can show them, because the old and the new value are both numbers. A number outside the range raises `ArgumentError`, which catches most of the old values, but not a small one, and not those of `split_pane`: `rotation: 0` means the same in both versions, and `rotation: 300`, no visible turn in 0.3.x, is a turn of 300 degrees in 0.4.0.

| 0.3.x | 0.4.0 | Unit and range in 0.4.0 |
| :--- | :--- | :--- |
| `image(png, rotation: 2_700_000)`, `shape(rotation: 2_700_000)` | `image(png, rotation: 45)`, `shape(rotation: 45)` | Degrees, -360 to 360; divide by 60,000 |
| `from_column_offset: 127_000`, `to_column_offset: 127_000` of `image`, `shape`, and `chart` | `from_column_offset: 10`, `to_column_offset: 10` | Points, 0 to 1584; divide by 12,700 |
| `from_row_offset: 127_000`, `to_row_offset: 127_000` of `image`, `shape`, and `chart` | `from_row_offset: 10`, `to_row_offset: 10` | Points, 0 to 409.5; divide by 12,700 |
| `Elements::Image#rotation`, `rotation` in `Elements::Shape#to_h`, and `rotation:` of `new` and `with` of both | The same names | Degrees, as a Float |
| `#from_column_offset`, `#from_row_offset`, `#to_column_offset`, and `#to_row_offset` of `Elements::Image`, `Elements::Shape`, and `Elements::Chart`, and the same keywords of `new` and `with` | The same names | Points, as a Float |
| `from_column_offset: 16` of `comment` and of `Elements::Comment`, and the other three offsets, without a notice in 0.3.x | `from_column_offset: 12` | Points, 0 to 1584 across and 0 to 409.5 down, as a Float; multiply by 0.75. A file has whole pixels, so 10 points are held as 9.75 |
| `title: { text: "T", rotation: -5_400_000 }` of `chart`, and in `category_axis:`, `value_axis:`, and `secondary_value_axis:` | `title: { text: "T", rotation: -90 }` | Degrees, -360 to 360; divide by 60,000 |
| `category_axis: { label_rotation: -2_700_000 }` of `chart`, and in the other axes | `category_axis: { label_rotation: -45 }` | Degrees, -360 to 360; divide by 60,000 |
| `title: { text: "T", font: { size: 1400 } }` of `chart`, and in the axes | `title: { text: "T", font: { size: 14 } }` | Points, 1 to 409; divide by 100. The `font:` of the legend, of an axis, and of the data labels was in points before |
| `title_rotation`, `cat_axis_label_rotation`, `title_font[:size]`, and the same options of the other axes in `Elements::Chart#to_h` of a workbook that was read | `chart.title.rotation`, `chart.category_axis.label_rotation`, `chart.title.font.size` | Degrees and points, as Floats |
| `split_pane(x_split: 2000, y_split: 1000)`, `split_pane = { x_split: 2000 }` | `split_pane(x_split: 100, y_split: 50)`, `split_pane = { x_split: 100 }` | Points, 0 or more; divide by 20. No old value is rejected: `x_split: 2000` splits at 2000 points |
| `Elements::SplitPane#x_split`, `#y_split`, and the same keywords of `new` and `with` | The same names | Points, as a Float |

## Calls that raise

0.3.x warned about these calls, except where the table says otherwise, and went on, in many cases without what was given or with something else in its place. 0.4.0 raises `ArgumentError`, in `Xlsxrb.build` and in a stream, and the sheet or the workbook stays as it was before the call.

| Call in 0.3.x | In 0.4.0 |
| :--- | :--- |
| A second call of the method of a setting, as `s.page_setup(orientation: :landscape)` and then `s.page_setup(scale: 50)` ([ADR 0050](adr/0050-a-setting-is-given-once-and-an-assignment-replaces-it.md)) | Give every option in one call, or replace the setting with `s.page_setup = { ... }` |
| A second `selection` for the same pane | Give the cell and the range in one call, or replace the selections with `s.selection = { ... }` |
| `Xlsxrb.parse_ref`, `parse_range`, `cell_to_ref`, `range_to_ref`, or `column_letter` with coordinates outside a worksheet | Check first that a row index is less than `Xlsxrb::MAX_ROW` (1,048,576) and a column index less than `Xlsxrb::MAX_COLUMN` (16,384) |
| `sheet["1", "A"]`, a row that is not an Integer beside a column, on `Elements::Worksheet` | `sheet[0, "A"]` or `sheet["A1"]` |
| `hyperlink("S!A1")`, `comment(-1, 0)`, and the same given to `threaded_comments_at` and `images_at` of a sheet that was read | The reference of a cell without a sheet, or the index of a row from 0 with a column |
| `row("text")` and `row(:text)` in a stream | `row(["text"])` |
| Two keys for one column in a Hash given to `row` or `cell_styles:`, as `{ "A" => 1, 0 => 2 }` | One key for each column |
| A column given as digits in a text, as `row({ "1" => 5 })` or `column("1", width: 5)` | The letters (`"B"`) or the Integer index (`1`) |
| `reading_order:` over 2, or `justify_last_line: "yes"`, in the alignment of a style | 0, 1, or 2, and `true` or `false` |
| `s.header_footer(first_header: "a")`, a text of the first page or of even pages without the flag that shows it | `s.header_footer(first_header: "a", different_first: true)`, or `different_odd_even: true` for even pages |
| `Elements::ChartLegend.new(overlay: 1)`, or a value of another type given to `new` or `with` of a chart or one of its parts, without a warning in 0.3.x | A value of the type that the message names |
| `chart.with(type: :bar)` of a chart whose series have markers, without a warning in 0.3.x | The series without them: `chart.with(type: :bar, series: chart.series.map { \|series\| series.with(marker: nil) })` |
| `Elements::Image.new(filename: :logo)`, a name that is not a String, without a warning in 0.3.x | A String, as `"logo.png"` |
| `sheet_properties(code_name:)` and `workbook_properties(code_name:)` with more than 31 characters, without a warning in 0.3.x | A shorter name |
| A block given to `Xlsxrb.load` or `Elements::Workbook#sheet` | `Xlsxrb.read(source) { \|sheet\| ... }`, or the call without the block |
| A keyword that is not written, as `table("A1:B9", connection_id: 3)`, `chart(:column, hole_size: 40)`, or `Elements::Chart.new(titel: "x")` ([ADR 0053](adr/0053-a-value-that-is-given-is-written-or-rejected.md)) | Leave it out, or use the one that the message names |
| An option with a value of another type, as `conditional_format(..., bold: 1)` or `comment("A1", ["text"])` | A value of the type that the message names |
| Two options that give the same thing, as `data_validation("A1", list: %w[a b], formula1: "S!$A$1:$A$9")` or `conditional_format("A1", rows: 1..2, ...)` | One of them |
| `sort_state("A2:D9", [...], conditions: [...])`, without a warning in 0.3.x | The conditions once |
| `shape(adjust_values: {})`, without a warning in 0.3.x | An Array of `{ name:, formula: }`, or no `adjust_values:` |
| `list: ["Tokyo, Japan", "Paris"]`, an item with a comma | The items in cells, and `type: :list, formula1: "S!$A$1:$A$9"` |
| `comment("A1", nil)`, `ignored_error("A1")`, `row_break(-1)`, `group_rows` without rows, or a sparkline without data | No call, or one with what is missing; an empty text is `""` |
| A second `hyperlink` on a cell, a second `custom_property` of a name, or a second `style` of a name with another format | One link for each cell, and a name of its own for each style and property |
| A `filter_column` on a sheet without an `auto_filter`, or for a column beside its range | `s.auto_filter = "A1:C9"`, and a column of it, by its letter or counted from 0 |
| A rule without what its type needs, as `conditional_format("A2", type: :top10)` without `rank:`, `type: :expression` without `formulas:`, or `operator: :between` with one formula | The option that the message names |
| A date or a time as text in a rule, as `formula1: "2026-01-01"` | A `Date` or a `Time` |
| `values: "My Sheet!A1:A3"` of a chart series, or another text that names no cells | `values: "'My Sheet'!A1:A3"` |
| A chart with an option that nothing in it uses, as `secondary_value_axis:` without a series that has `secondary_axis: true`, `grouping: :clustered` of a line chart, or custom error bars without amounts | No such option, or what it needs |
| A pivot table in a stream without `field_names:` whose header comes after the first 16 rows of the sheet and before the call | `field_names:` with the names of the header |
| A thread on a cell that has a comment or another thread | A thread on a cell of its own, or an answer with `parent_id:` |
| A text outside cells with a control character, as a title from a terminal | The text without it, as `text.delete("\u0000-\u0008\u000B\u000C\u000E-\u001F")` |
| `fill: { background_color: "FF0000" }` of a cell | `fill_color: "FF0000"` |
| `number_format: 200`, the number of no built-in format | The code of the format, as `"0.000"` |
| `workbook.with(sheets: [other.sheet(0)])` with styles or dates of another workbook | Build the sheet from the values of its rows |
| `cell.with(hyperlink: ...)`, `cell.with(comment: ...)`, `cell.with(number_format: ...)`; `image.with(content_type: ...)` | `sheet.with(hyperlinks: ...)`, `sheet.with(comments: ...)`, and `style_index:`; the extension of `filename:` |
| A table whose header cells do not hold the names of its `columns:` ([ADR 0051](adr/0051-input-excel-cannot-open-is-rejected-where-it-is-given.md)) | Write the header row with the names, or `header_row_count: 0` for a table without one |
| A table with `totals_row_count: 1` whose last row holds data, or without what the columns give for it | A row for the totals: the text of `totals_row_label:`, a number or `SUBTOTAL` formula for `totals_row_function:`, and an empty cell for a column without either |
| A table without a row for data, as `table("A1:C1", ...)` | A range with one row of data at least |
| `auto_filter =` with a range on a table | Leave it out: a table has its own filter, and `filter_columns:` of `table` gives its criteria |
| A formula that Excel does not read, as `formula("SUM(1;2)")` or `formula1: "A1:A3,C1"` | The formula in the form of a file, with commas between its arguments |
| An index of a style or a format that the workbook does not have, as `cell_styles: [5]` | The name of a style, or its options |
| Input with which Excel does not open a file, for a program that does | `strict_excel_mode: false` in `Xlsxrb.build` or `Xlsxrb.write` |

`Xlsxrb.write(workbook)` does not raise for input that Excel does not open a file with, and neither does `Xlsxrb.load`. `workbook.errors` reports all of it, in 0.4.0 also that of charts, pivot tables, and the properties of a workbook, so that `workbook.valid?` can be false where it was true.
