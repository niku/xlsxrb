# Upgrading from 0.4.x to 0.5.0

This guide lists the breaking changes in 0.5.0. "Calls that raise" and "Removed names" list what 0.4.x warns about. "Changed results" lists what stays and returns or takes something else.

To upgrade:

1. Move to the last 0.4.x and resolve every `[Xlsxrb DEPRECATION]` warning the test suite prints (written with `Kernel.warn` by `Xlsxrb::Deprecation.warn`). The third column says since which version a call warns.
2. Search the program for what is in "Changed results". No call warns about a row that is marked "no warning".
3. Move to 0.5.0, and change what is in "Changed results" in the same step.

"Raises" means `ArgumentError`, unless another class is named.

## Calls that raise

A value that would not be written, or would do nothing, is rejected ([ADR 0053](adr/0053-a-value-that-is-given-is-written-or-rejected.md)).

| 0.4.x | 0.5.0 | Warns since |
| :--- | :--- | :--- |
| `filter_column` with criteria of two kinds, such as `filters:` and `custom_filters:` | One kind for a column. 0.4.x writes the first and leaves out the other | 0.4.1 |
| `Elements::FilterColumn.new` and its `with`, and a Hash in `filter_columns:`, with criteria of two kinds | One kind for a column. To change the kind: `column.with(filters: nil, custom_filters: [...])` | 0.4.6 |
| `chart(:pie, type: :line)`, with two types that differ | One type. 0.4.x uses the first | 0.4.1 |
| `formula:` and `calculated_column_formula:` of one column of `table`, when they differ | One of them. 0.4.x uses `calculated_column_formula:` | 0.4.1 |
| `items:` and `field_attrs:` of `pivot_table` and `Elements::PivotTable` for something that is not the index of a field, such as its name | The index of the field, or `fields:`. 0.4.x writes nothing for it | 0.4.1 |
| `field_attrs:` of `pivot_table` with a value that `fields:` does not take, such as `sort_type: :asc` | The value that `fields:` takes, such as `sort_type: :ascending` | 0.4.1 |
| `Elements::Styles.new` with a list of `number_formats` that has an entry without `number_format_id` or `format_code` | `number_formats: { 164 => "0.000" }`. 0.4.x does not write the entry | 0.4.1 |
| `merge("A1")` and `merge("A1:A1")` | No call: a cell is merged with others | 0.4.1 |
| `freeze_pane(row: 0)`, `freeze_pane(column: 0)`, and `freeze_pane` without both | No call, or a row or a column above 0 | 0.4.1 |
| `merged_cells: ["A1"]` and `freeze_pane: { row: 0 }` of `Elements::Worksheet.new` and `with` | Leave them out. A worksheet that a file gives keeps what it has | 0.4.6 |
| `new` and `with` of the value objects `Elements::*` with a value of another type, or with a Symbol that is no value of the enumeration, such as `Elements::Shape.new(rotation: "45")` and `Elements::DrawingLine.new(dash: :zigzag)` | The type that the attribute has. 0.4.x holds the value, and the file is written with it. A number outside its range makes an object, which `errors` names | 0.4.8 |
| `sparkline_group`, `formula`, `shared_formula`, `array_formula`, and `phonetic_properties=` with a value of another type for a number or a flag, such as `line_weight: "1"` | The number, or true or false | 0.4.8 |
| `Elements::ThreadedComment.new(created: "soon")`, a time that is none | A Time, a Date, or a String in ISO 8601. 0.4.x holds nil | 0.4.8 |
| An unknown keyword with the value nil in `sheet_protection`, in `filter_column` with `type:`, and in `Elements::ConditionalFormat`, and any in a Hash of `conditional_formats:` or `print_titles:` of `Elements::Worksheet` | Leave it out. `cols:` of `print_titles:` is `columns:` | 0.4.8 |
| `with` of a loaded `Elements::Image`, `Elements::Shape`, `Elements::Chart`, or `Elements::PivotTable` that loses a format of the file, such as the theme style of a shape that Excel drew | `shape.with(rotation: 45, discard_unsupported: true)` if the format may be lost. A change of the place or the size alone loses nothing ([ADR 0065](adr/0065-with-that-loses-a-format-of-the-file-says-so.md)) | 0.4.4 |
| A formula with which Excel does not open the file, such as `)SUM(`, `1 2`, `1..2`, `A1,,B1`, `@@`, and `{A1}` ([ADR 0051](adr/0051-input-excel-cannot-open-is-rejected-where-it-is-given.md)) | A formula that Excel takes: with an operator between two values, with brackets in order, and with constants only in an array. `strict_excel_mode: false` writes it as before | 0.4.10 |

## Names that raise or are removed

| 0.4.x | 0.5.0 | Warns since |
| :--- | :--- | :--- |
| `category_ref_type:` of a chart series as `:num`, `:str`, or false | `:number`, or nil for texts ([ADR 0024](adr/0024-canonical-snake-case-symbols-for-ooxml-enums.md)) | 0.4.1 |
| The words of the file in `filter_column`, `sort_state`, and the objects that a filter or a conditional format holds, such as `Elements::CustomFilter`, `Elements::IconSet`, and `Elements::ConditionalFormatThreshold`, as in `operator: "greaterThan"`, `icon_set: "3Arrows"`, and `sort_by: "cellColor"` | The Symbols that the readers return: `:greater_than`, `:three_arrows`, and `:cell_color` ([ADR 0024](adr/0024-canonical-snake-case-symbols-for-ooxml-enums.md)) | 0.4.1 |
| The words of the file in `new` and `with` of the other value objects, as a String or a Symbol, such as `Elements::PageSetup.new(orientation: "landscape")` and `Elements::SortCondition.new(sort_by: :cellColor)` | The Symbol: `orientation: :landscape`, `sort_by: :cell_color`. The message names it. What a file gives is a Symbol already | 0.4.8 |
| `filter_column(0, type: :filters, values: ["East"])` | `filter_column(0, filters: ["East"])`, or `filter_column(0, ["East"])` | 0.4.1 |
| `filter_column(0, type: :custom, filters: [...], and: true)` | `filter_column(0, custom_filters: [...], custom_filters_and: true)`. `type: :custom, operator:, value:` for one condition stays | 0.4.1 |
| `filter_column(0, type: :dynamic, dynamic_type: :today)` | `filter_column(0, dynamic_filter: { type: :today })` | 0.4.1 |
| `dxf:` of `conditional_format`, and `dxf` and `dxf=` in its block | `differential_format` ([ADR 0060](adr/0060-names-spell-out-shortened-words-and-say-what-a-part-holds.md)). The keyword raises, and the methods are removed | 0.4.1 |
| `Elements::FilterColumn#blank?` | `#blanks?`. Removed, as Active Support gives each object a `blank?` with another meaning | 0.4.1 |
| `Elements::Cell#deconstruct`, as in `cell => [row, column, value, *]` | `cell => { row_index:, column_index:, value: }`. Removed | 0.4.1 |

These methods are not public:

| 0.4.x | 0.5.0 | Warns since |
| :--- | :--- | :--- |
| `NumberFormatter.format` | `Xlsxrb.format_value`, which takes the same. Raises `NoMethodError` | 0.4.1 |
| `StreamWriter#close` | Nothing: `Xlsxrb.write` closes the workbook at the end of its block | 0.4.1 |
| `new` of `TableBuilder`, `DataValidationBuilder`, and `ConditionalFormatBuilder` | The object that the block of `table`, `data_validation`, or `conditional_format` is given | 0.4.1 |
| `ATTRIBUTE_TYPES`, `KEY_ALIASES`, and `REMOVED_KEYWORDS` of the classes in `Elements` and of `StyleBuilder`; `Elements::CustomProperty::TYPES`; `OPTION_KEYS`, `NESTED_OPTION_KEYS`, and `FLAT_KEYS_BY_GROUP` of `StyleBuilder`; `DATE_PATTERNS` and `MAX_FORMAT_CODE_LENGTH` of `NumberFormatter` | Nothing: only the library used them. `Elements::VALID_ERROR_CODES`, `Elements::Image::MIME_TYPES`, `Colors::INDEXED_COLORS`, and the limits, such as `MAX_ROW`, stay. Raises `NameError` | No warning, announced in 0.4.8 |

## Changed results

| 0.4.x | 0.5.0 | Notice |
| :--- | :--- | :--- |
| `perspective:` in `view_3d:` of `chart`, and `Elements::ChartView3D#perspective`, in half degrees, as in the file | In degrees, as Excel shows them: divide a number that is given by 2, and leave out a division of one that is read. `perspective` returns a Float | Giving it warns since 0.4.1. No warning for reading it |
| A sheet of `Xlsxrb.read` that is used after the block, as in `Xlsxrb.read(path) { \|sheet\| @sheet = sheet }` | Raises `Xlsxrb::Error` when it would read from the file. Use it in the block, or load the workbook with `Xlsxrb.load`. What was read in the block stays | Warns since 0.4.1, for a path since 0.4.5 |
| `max_uncompressed_size: nil` of `Xlsxrb.read` and `Xlsxrb.load`, for the default of 500 MiB | No limit. Leave the option out for the default | Warns since 0.4.1 |
| `Elements::Table.new(id: 1, ...)` without `style_info:` or `auto_filter:`, `with(style_info: nil)` and `with(auto_filter: nil)` of a table with an id, and `with(id: 1)` of one without: the table has no style or no filter | It has the default style and a filter on its range ([ADR 0067](adr/0067-a-table-and-a-chart-have-the-look-they-are-written-with.md)). Give `false` for a table without them | Warns since 0.4.8 |
| `style_info` and `auto_filter` of a table from `Elements::Table.new`, and `legend` of a chart from `Elements::Chart.new`, are nil when they are not given | They are what is written: the default style, a filter on the range, and a legend at the right. nil means that there is none. `to_h` and `==` see them too. The file is the same | No warning |
| `each`, `each_row`, `each_row_values`, and `each_cell` with a block return an Array in a loaded workbook and nil in `Xlsxrb.read` | They return their receiver. Use `rows`, `cells`, or `sheets` for the Array | No warning |
| `Elements::Hyperlink#to_s` is nil for a link without a target | `""` | No warning |
| `local_sheet_name` of a defined name of a workbook is nil, and `to_h` has no `:local_sheet_name` | The name of the sheet at `local_sheet_id`. `with(local_sheet_id: nil)` and `with(local_sheet_name: nil)` remove both | No warning |
| `values_cache` and `bubble_sizes_cache` of a chart series hold texts, such as `["100", "2.5"]` | They hold numbers, `[100, 2.5]`. An error of a cell stays a text, such as `"#N/A"`. `categories_cache` and `name_cache` still hold texts | No warning |
| `Elements::Image#to_h` has a key for each attribute, also for one that is nil | No key for an attribute that is nil: use `to_h[:line]` in place of `to_h.fetch(:line)`, or `deconstruct_keys(nil)` for all of them | No warning |
| `value` of an `Elements::Cell` made with a Date or a Time, as in `cell.with(value: Date.new(2026, 1, 2))`, is that object | Its serial number, `46024`, as in a loaded or built workbook. `typed_value`, `to_date`, and `to_time` return the Date or the Time, the time in UTC with the same hour | No warning |
| A list of an element with nothing in it is nil in some classes: `conditions` of `SortState`; `filters`, `custom_filters`, and `date_group_items` of `FilterColumn`; `formulas` of `ConditionalFormat`, and `thresholds` and `colors` of its scale, bar, and icons; `series`, `pivot_formats`, `band_formats`, and `custom_split` of `Chart`; `data_points`, `trendlines`, and `error_bars` of `ChartSeries`; `entries` of `ChartLegend`; `labels` of `ChartDataLabels`; `paragraphs` and `adjust_values` of `Shape`, and `runs` of a paragraph; `items` of `PivotField`; `shared_items` of `PivotCacheField`; `styles` of `TableStyles`; `elements` of `TableStyle`; `indexed` and `recent` of `ColorPalette`; `heading_pairs` and `titles_of_parts` of `AppProperties` | `[]` ([ADR 0062](adr/0062-a-list-with-nothing-in-it-is-an-empty-array.md)). Ask `series.trendlines.any?` in place of `if series.trendlines`. `to_h` leaves such a list out, also one that was given as `[]` | No warning |
