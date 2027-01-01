# frozen_string_literal: true

require "test_helper"
require "json"

# What a minor release removed after the one before warned about it: a keyword raises ArgumentError with the name to
# use, a value raises ArgumentError, and a method or a constant does not exist. docs/UPGRADING-0.4.md and
# docs/UPGRADING-0.5.md list them.
class RemovedNamesTest < Test::Unit::TestCase
  E = Xlsxrb::Elements

  # The class, the keywords for an object of it, and what the message says about each removed keyword.
  PNG = "\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x02\x00\x00\x00\x90wS\xde".b.freeze

  CLASS_KEYWORDS = [
    [E::SheetProperties, {}, {
      page_setup_properties: "use :fit_to_page and :auto_page_breaks",
      outline_properties: "use :apply_styles, :summary_below, :summary_right, and :show_outline_symbols"
    }],
    [E::Cell, { row_index: 0, column_index: 0 }, { style: "give the Integer index of a style in the styles of the workbook as :style_index" }],
    [E::ChartLegend, {}, {
      fill_color: "use fill: { color: }", no_fill: "use fill: { none: true }", line_color: "use line: { color: }",
      line_width: "use line: { width: }", line_dash: "use line: { dash: }", no_line: "use line: { none: true }"
    }],
    [E::Chart, {}, { options: "pass its keys as keywords" }],
    [E::Shape, {}, { options: "pass its keys as keywords" }],
    [E::PivotTable, {}, { options: "pass its keys as keywords" }],
    [E::PivotTable, {}, {
      ref: "use :destination", dest_ref: "use :destination", col_fields: "use :column_fields", col_grand_totals: "use :column_grand_totals", first_data_col: "use :first_data_column",
      col_page_count: "use :column_page_count", pivot_table_style: "use :style_info", cache_save_data: "use cache: { save_data: }", cache_record_count: "use cache: { record_count: }",
      show_row_headers: "use style_info: { show_row_headers: }", show_column_headers: "use style_info: { show_column_headers: }",
      show_row_stripes: "use style_info: { show_row_stripes: }", show_column_stripes: "use style_info: { show_column_stripes: }"
    }],
    [E::ConditionalFormat, {}, { options: "pass its keys as keywords" }],
    [E::ConditionalFormat, {}, {
      dxf_id: "use :differential_format_id", format_id: "use :differential_format_id", std_dev: "use :standard_deviation", formula: "use :formulas",
      colors: "use color_scale: { colors: }", color: "use data_bar: { color: }", icon_style: "use icon_set: { icon_style: }"
    }],
    [E::Table, { ref: "A1:B2" }, {
      style: "use :style_info", show_first_column: "use style_info: { show_first_column: }", show_last_column: "use style_info: { show_last_column: }",
      show_row_stripes: "use style_info: { show_row_stripes: }", show_column_stripes: "use style_info: { show_column_stripes: }"
    }],
    [E::TableColumn, {}, { data_formula: "use :calculated_column_formula" }],
    [E::SparklineGroup, {}, { display_empty: "use :display_empty_cells_as", max: "use :manual_max", min: "use :manual_min" }],
    [E::Sparkline, {}, { data_ref: "use :formula", f: "use :formula", data: "use :formula", location_ref: "use :sqref", location: "use :sqref" }],
    [E::SortState, {}, { sort_conditions: "use :conditions" }],
    [E::SortCondition, {}, { dxf_id: "use :differential_format_id" }],
    [E::TableColumn, {}, {
      data_dxf_id: "use :data_differential_format_id", header_row_dxf_id: "use :header_row_differential_format_id", totals_row_dxf_id: "use :totals_row_differential_format_id"
    }],
    [E::CellFormat, {}, { num_fmt_id: "use :number_format_id", xf_id: "use :cell_style_format_id" }],
    [E::NumberFormat, {}, { num_fmt_id: "use :number_format_id" }],
    [E::CellStyle, {}, { i_level: "use :outline_level", xf_id: "use :cell_style_format_id" }],
    [E::Fill, {}, { fg_color: "use :foreground_color", bg_color: "use :background_color" }],
    [E::ThreadedComment, {}, { created_at: "use :created" }],
    [E::BackgroundImage, {}, { path: "use :filename" }],
    [E::HeaderFooterImage, {}, { path: "use :filename" }],
    [E::Image, { filename: "a.png" }, {
      line_color: "use line: { color: }", line_width: "use line: { width: } in points",
      src_rect: "use source_rect: in percent", alpha_mod_fix: "use alpha_modulation: in percent"
    }],
    [E::ChartLayout, {}, { w: "use :width", h: "use :height", w_mode: "use :width_mode", h_mode: "use :height_mode" }],
    [E::ChartLegendEntry, {}, { idx: "use :index" }],
    [E::ColorPalette, {}, { mru: "use :recent" }],
    [E::PivotDataField, {}, { num_fmt_id: "use :number_format_id" }],
    [E::AppProperties, {}, { doc_security: "use :document_security", shared_doc: "use :shared_document" }],
    [E::HeaderFooter, {}, { scale_with_doc: "use :scale_with_document" }],
    [E::IgnoredError, {}, { eval_error: "use :evaluation_error" }],
    [E::CalculationProperties, {}, { full_calc_on_load: "use :full_calculation_on_load" }],
    [E::SheetCalculationProperties, {}, { full_calc_on_load: "use :full_calculation_on_load" }]
  ].freeze

  # The entries of the styles, which are given as a Hash, with the names they had.
  STYLES_ENTRIES = {
    num_fmts: :number_formats, cell_xfs: :cell_formats, cell_style_xfs: :cell_style_formats, dxfs: :differential_formats, mru_colors: :recent_colors
  }.freeze

  # The class and the public methods that it no longer has.
  METHODS = {
    Xlsxrb::ChartBuilder => %i[view3d view3d= show_legend_key? show_legend_key=],
    Xlsxrb::ChartBuilder::SeriesBuilder => %i[trendline trendline= bubble_size_ref bubble_size_ref= axis axis=],
    E::ChartLayout => %i[w h w_mode h_mode], E::ChartLegendEntry => %i[idx], E::ChartLegend => %i[fill_color no_fill? line_color line_width line_dash],
    Xlsxrb.singleton_class => %i[valid_excel_date?],
    Xlsxrb::StreamSheet => %i[trim_empty_rows? pad_empty_rows? pad_empty_cells? type_cast? selection sheet_calc_properties full_calc_on_load?],
    Xlsxrb::StreamRow => %i[pad_empty_cells?],
    E::Worksheet => %i[trim_empty_rows? pad_empty_rows? pad_empty_cells? selection sheet_calc_properties full_calc_on_load?],
    E::MetadataRecord => %i[to_hash],
    E::Hyperlink => %i[to_hash],
    E::Cell => %i[style deconstruct],
    E::FilterColumn => %i[blank?],
    Xlsxrb::NumberFormatter.singleton_class => %i[format],
    E::Column => %i[style],
    E::Chart => %i[options],
    E::Shape => %i[options],
    E::PivotTable => %i[options ref show_row_headers? show_column_headers? show_row_stripes? show_column_stripes?],
    E::ConditionalFormat => %i[options dxf_id std_dev],
    E::SortCondition => %i[dxf_id],
    E::TableColumn => %i[data_dxf_id header_row_dxf_id totals_row_dxf_id],
    Xlsxrb::ConditionalFormatBuilder => %i[dxf dxf= dxf_id dxf_id= formula formula= std_dev std_dev= colors colors= color color= icon_style icon_style=],
    E::Table => %i[style_name show_first_column? show_last_column? show_row_stripes? show_column_stripes?],
    Xlsxrb::TableBuilder => %i[
      style style= show_first_column? show_first_column= show_last_column? show_last_column=
      show_row_stripes? show_row_stripes= show_column_stripes? show_column_stripes=
    ],
    E::Styles => %i[to_hash cell_xfs cell_xf cell_style_xfs cell_style_xf dxfs dxf mru_colors],
    E::CellFormat => %i[num_fmt_id xf_id],
    E::NumberFormat => %i[num_fmt_id],
    E::CellStyle => %i[i_level xf_id],
    E::Fill => %i[fg_color bg_color],
    E::ThreadedComment => %i[created_at],
    E::BackgroundImage => %i[path],
    E::HeaderFooterImage => %i[path],
    E::Image => %i[line_color line_width src_rect alpha_mod_fix],
    E::ColorPalette => %i[mru],
    E::PivotDataField => %i[num_fmt_id],
    E::AppProperties => %i[doc_security shared_doc?],
    E::HeaderFooter => %i[scale_with_doc?],
    E::IgnoredError => %i[eval_error?],
    E::CalculationProperties => %i[full_calc_on_load?],
    E::SheetCalculationProperties => %i[full_calc_on_load?],
    E::Workbook => %i[calc_properties full_calc_on_load?],
    Xlsxrb::WorkbookBuilder => %i[calc_properties calc_properties=],
    Xlsxrb::StreamWriter => %i[calc_properties calc_properties=],
    Xlsxrb::WorksheetBuilder => %i[sheet_calc_properties sheet_calc_properties=],
    Xlsxrb::StreamWriter::WorksheetProxy => %i[sheet_calc_properties sheet_calc_properties=],
    E::SheetProperties => %i[page_setup_properties outline_properties]
  }.freeze

  # The constants that Elements no longer has.
  CONSTANTS = %i[CellXf Dxf CalcProperties SheetCalcProperties].freeze

  # What a workbook is given, and the message.
  WORKBOOK_CALLS = [
    [->(w) { w.cell_style("H", i_level: 1) }, "unknown keyword: :i_level for cell_style; use :outline_level"],
    [->(w) { w.default_font(sz: 9) }, "unknown keyword: :sz for default_font; use :size"],
    [->(w) { w.style(:a) { |style| style.fill = { fg_color: :red } } }, "unknown keyword: :fg_color for StyleBuilder#fill=; use :foreground_color"]
  ].freeze

  # What a sheet is given, and the message.
  SHEET_CALLS = [
    [->(s) { s.sheet_properties(page_setup_properties: { fit_to_page: true }) },
     "unknown keyword: :page_setup_properties for Xlsxrb::Elements::SheetProperties; use :fit_to_page and :auto_page_breaks"],
    [->(s) { s.sheet_properties = { outline_properties: { summary_below: false } } },
     "unknown keyword: :outline_properties for Xlsxrb::Elements::SheetProperties; use :apply_styles, :summary_below, :summary_right, and :show_outline_symbols"],
    [->(s) { s.column(0, style: 1) }, "unknown keyword: :style"],
    [->(s) { s.group_columns(0, style: 1) }, "unknown keyword: :style"],
    [->(s) { s.group_columns(0, level: 1) }, "unknown keyword: :level"],
    [->(s) { s.group_rows(level: 1) { s.row([1]) } }, "unknown keyword: :level"],
    [->(s) { s.conditional_format("A1", type: :expression, formulas: "A1", font: { sz: 9 }) }, "unknown keyword: :sz for conditional_format font; use :size"],
    [->(s) { s.conditional_format("A1", type: :expression, formulas: "A1", differential_format: { fill: { color: :red } }) },
     "unknown keyword: :color for conditional_format differential_format fill; use :foreground_color"],
    [->(s) { s.conditional_format("A1", type: :expression, formulas: "A1", dxf_id: 0) }, "unknown keyword: :dxf_id for conditional_format; use :differential_format_id"],
    [->(s) { s.conditional_format("A1", type: :expression, formulas: "A1", format_id: 0) }, "unknown keyword: :format_id for conditional_format; use :differential_format_id"],
    [->(s) { s.conditional_format("A1", format_id: 0, &:rank) }, "unknown keyword: :format_id for ConditionalFormatBuilder; use :differential_format_id"],
    [->(s) { s.conditional_format("A1", type: :expression, formulas: "A1", dxf: { border: { top: { style: :thin } } }) }, "unknown keyword: :dxf for conditional_format; use :differential_format"],
    [->(s) { s.conditional_format("A1", dxf: nil, &:rank) }, "unknown keyword: :dxf for ConditionalFormatBuilder; use :differential_format"],
    [->(s) { s.conditional_format("A1", type: :expression, formula: "A1") }, "unknown keyword: :formula for conditional_format; use :formulas"],
    [->(s) { s.conditional_format("A1", formula: "A1", &:rank) }, "unknown keyword: :formula for ConditionalFormatBuilder; use :formulas"],
    [->(s) { s.conditional_format("A1", std_dev: 1) }, "unknown keyword: :std_dev for conditional_format; use :standard_deviation"],
    [->(s) { s.conditional_format("A1", type: :color_scale, colors: %i[red blue]) }, "unknown keyword: :colors for conditional_format; use color_scale: { colors: }"],
    [->(s) { s.conditional_format("A1", type: :data_bar, color: :red) }, "unknown keyword: :color for conditional_format; use data_bar: { color: }"],
    [->(s) { s.conditional_format("A1", type: :icon_set, icon_style: :three_flags) }, "unknown keyword: :icon_style for conditional_format; use icon_set: { icon_style: }"],
    [->(s) { s.conditional_format("A1", icon_set: { icon_set: :three_flags }) }, "unknown keyword: :icon_set for icon_set; use :icon_style"],
    [->(s) { s.conditional_format("A1", color_scale: { cfvo: [] }) }, "unknown keyword: :cfvo for color_scale; use :thresholds"],
    [->(s) { s.conditional_format("A1", data_bar: { thresholds: [{ type: :number, val: 1 }] }) }, "unknown keyword: :val for data_bar thresholds; use :value"],
    [->(s) { s.conditional_format("A1", icon_set: { thresholds: [{ type: :number, value: 1, gte: false }] }) },
     "unknown keyword: :gte for icon_set thresholds; use :greater_than_or_equal"],
    [->(s) { s.conditional_format("A1", type: :expression, formulas: "A1", differential_format: { font: { bold: true } }) },
     "differential_format: of conditional_format takes a format with a border:, a number_format:, an alignment:, or a protection:; for a font and a fill alone, use font: and fill:"],
    [->(s) { s.table("A1:B2", columns: %w[a b], style: "TableStyleLight1") }, "unknown keyword: :style for table; use :style_info"],
    [->(s) { s.table("A1:B2", columns: %w[a b], show_row_stripes: false) }, "unknown keyword: :show_row_stripes for table; use style_info: { show_row_stripes: }"],
    [->(s) { s.table("A1:B2", columns: %w[a b], style: "TableStyleLight1") { |t| t.name = "T" } }, "unknown keyword: :style for TableBuilder; use :style_info"],
    [->(s) { s.table("A1:A2", columns: [{ name: "a", data_formula: "1" }]) }, "unknown keyword: :data_formula for table column; use :calculated_column_formula"],
    [->(s) { s.table("A1:A2") { |t| t.column("a", data_formula: "1") } }, "unknown keyword: :data_formula for TableBuilder#column; use :calculated_column_formula"],
    [->(s) { s.sparkline_group(sparklines: [{ sqref: "B1", formula: "S!A1:A2" }], max: 1) }, "unknown keyword: :max for sparkline_group; use :manual_max"],
    [->(s) { s.sparkline_group(sparklines: [{ location: "B1", formula: "S!A1:A2" }]) }, "unknown keyword: :location for a sparkline; use :sqref"],
    [->(s) { s.sort_state("A1:A2", nil, sort_conditions: [{ ref: "A1:A2" }]) }, "unknown keyword: :sort_conditions for sort_state; use :conditions"],
    [->(s) { s.filter_column(0, { type: :top10, val: 1 }) }, "unknown keyword: :val for filter_column type: :top10; use :value"],
    [->(s) { s.table("A1:A2", columns: %w[a], header_row_dxf_id: 0) }, "unknown keyword: :header_row_dxf_id for table; use :header_row_differential_format_id"],
    [->(s) { s.table("A1:A2", table_border_dxf_id: 0, &:name) }, "unknown keyword: :table_border_dxf_id for TableBuilder; use :table_border_differential_format_id"],
    [->(s) { s.pivot_table("S!A1:B2", row_fields: [0], data_fields: [{ field: 1, num_fmt_id: 2 }]) }, "unknown keyword: :num_fmt_id for pivot_table data_fields; use :number_format_id"],
    [->(s) { s.pivot_table("S!A1:B2", row_fields: [0], data_fields: [1], ref: "E1") }, "unknown keyword: :ref for pivot_table; use :destination"],
    [->(s) { s.pivot_table("S!A1:B2", row_fields: [0], data_fields: [1], cache_save_data: false) }, "unknown keyword: :cache_save_data for pivot_table; use cache: { save_data: }"],
    [->(s) { s.pivot_table("S!A1:B2", row_fields: [0], data_fields: [1], style_info: { show_col_stripes: true }) }, "unknown keyword: :show_col_stripes for pivot_table style_info; use :show_column_stripes"],
    [->(s) { s.pivot_table("S!A1:B2", row_fields: [0], data_fields: [1], fields: [{ items: [{ x: 0 }] }, {}]) }, "unknown keyword: :x for pivot_table fields items; use :index"],
    [->(s) { s.threaded_comment("A1", "t", created_at: Time.now) }, "unknown keyword: :created_at"],
    [->(s) { s.image(PNG, line_color: "FF0000") }, "unknown keyword: :line_color for image; use line: { color: }"],
    [->(s) { s.image(PNG, src_rect: { top: 10_000 }) }, "unknown keyword: :src_rect for image; use source_rect: in percent"],
    [->(s) { s.shape(fill_color: "FF0000") }, "unknown keyword: :fill_color for shape; use fill: { color: }"],
    [->(s) { s.shape(fill: { color: "FF0000" }, no_fill: true) }, "unknown keyword: :no_fill for shape; use fill: { none: true }"],
    [->(s) { s.shape(text_paragraphs: [{ text: "x" }]) }, "unknown keyword: :text_paragraphs for shape; use paragraphs:"],
    [->(s) { s.shape(adjust_values: [{ name: "adj", fmla: "val 1" }]) }, "unknown keyword: :fmla for shape adjust_values:; use :formula"]
  ].freeze

  CHART_LABELS = { num_fmt: ":number_format", show_val: ":show_value", show_cat_name: ":show_category_name", show_ser_name: ":show_series_name" }.freeze
  CHART_AXIS = {
    num_fmt: ":number_format", tick_lbl_pos: ":tick_label_position", tick_lbl_skip: ":tick_label_skip", lbl_algn: ":label_alignment", lbl_offset: ":label_offset",
    no_multi_lvl_lbl: ":no_multi_level_labels", disp_units: ":display_units", rotation: ":label_rotation", pos: ":position"
  }.freeze
  CHART_LAYOUT = { w: ":width", h: ":height", w_mode: ":width_mode", h_mode: ":height_mode" }.freeze

  # The removed keywords of +chart+, by the keywords that lead to the Hash they were given in.
  CHART_KEYWORDS = {
    [] => {
      bar_dir: ":bar_direction", show_neg_bubbles: ":show_negative_bubbles", ser_lines: ":series_lines", band_fmts: ":band_formats", pivot_fmts: ":pivot_formats",
      split_pos: ":split_position", cust_split: ":custom_split", hi_low_lines: ":high_low_lines", show_d_lbls_over_max: ":show_data_labels_over_max",
      frame_no_grp: ":frame_no_group", first_slice_ang: ":first_slice_angle", disp_blanks_as: ":display_blanks_as", plot_vis_only: ":plot_visible_only",
      view3d: ":view_3d", secondary_axis: ":secondary_value_axis", cat_ref: "series: [{ categories: }]", val_ref: "series: [{ values: }]",
      show_legend_key: "data_labels: { show_legend_key: }"
    },
    %i[series] => {
      cat_ref: ":categories", val_ref: ":values", cat_ref_type: ":category_ref_type", bubble_size_ref: ":bubble_sizes", cat_cache: ":categories_cache",
      val_cache: ":values_cache", bubble_size_cache: ":bubble_sizes_cache", trendline: ":trendlines", error_bars_list: ":error_bars",
      axis: "secondary_axis: true", chart_type: ":type"
    },
    %i[data_labels] => CHART_LABELS, %i[data_labels labels] => { idx: ":index", **CHART_LABELS }, %i[series data_labels] => CHART_LABELS,
    %i[series data_points] => { idx: ":index" }, %i[series error_bars] => { val: ":value", val_type: ":value_type" },
    %i[series trendlines] => { disp_r_sqr: ":display_r_squared", disp_eq: ":display_equation" }, %i[series trendlines label] => { num_fmt: ":number_format" },
    %i[category_axis] => CHART_AXIS, %i[value_axis] => CHART_AXIS, %i[secondary_value_axis] => CHART_AXIS, %i[series_axis] => CHART_AXIS,
    %i[value_axis display_units] => { cust_unit: ":custom_unit" }, %i[title layout] => CHART_LAYOUT, %i[plot_area layout] => CHART_LAYOUT, %i[legend layout] => CHART_LAYOUT,
    %i[category_axis title layout] => CHART_LAYOUT, %i[legend entries] => { idx: ":index" }, %i[pivot_formats] => { idx: ":index" }, %i[band_formats] => { idx: ":index" },
    %i[view_3d] => { rot_x: ":rotation_x", rot_y: ":rotation_y", h_percent: ":height_percent", r_ang_ax: ":right_angle_axes" },
    %i[data_table] => { show_horz_border: ":show_horizontal_border", show_vert_border: ":show_vertical_border" },
    %i[print_settings page_margins] => { l: ":left", r: ":right", t: ":top", b: ":bottom" },
    %i[chart_space] => %i[style rounded_corners protection print_settings].to_h { |key| [key, "#{key}: as a keyword of chart"] }
  }.freeze
  CHART_LISTS = %i[series labels data_points trendlines error_bars entries pivot_formats band_formats].freeze

  setup { omit "Passes names the signatures do not have, which RBS runtime checks reject first" if defined?(RBS::Test) }

  # Yields a sheet of a built workbook and one of a stream.
  def each_mode(&)
    Xlsxrb.build { |workbook| workbook.sheet("Data", &) }
    Xlsxrb.write(StringIO.new) { |workbook| workbook.sheet("Data", &) }
  end

  # Returns the workbook with one sheet that a file gives.
  def loaded(&)
    Xlsxrb.load(StringIO.new(Xlsxrb.write(Xlsxrb.build { |workbook| workbook.sheet("Data", &) })))
  end

  def assert_argument_error(message, &)
    assert_raise(ArgumentError.new(message), &)
  end

  def assert_quiet(&)
    assert_equal("", capture_warnings(&))
  end

  test "a value object rejects a removed keyword in new and in with, and names the one to use" do
    CLASS_KEYWORDS.each do |klass, given, removed|
      object = klass.new(**given)
      removed.each do |name, advice|
        [-> { klass.new(**given, name => 1) }, -> { object.with(name => 1) }].each do |call|
          error = assert_raise(ArgumentError, "#{klass} #{name}", &call)
          assert_equal("unknown keyword: #{name.inspect} for #{klass}; #{advice}", error.message)
        end
        assert_not_include(object.to_h, name)
      end
    end
  end

  test "a removed method does not exist" do
    METHODS.each { |klass, names| assert_equal([], names.select { |name| klass.method_defined?(name) }, klass.inspect) }
  end

  test "a removed constant does not exist" do
    CONSTANTS.each { |name| assert_raise(NameError, name.inspect) { E.const_get(name) } }
  end

  test "a constant that only the library uses is private" do
    [E::PageSetup, E::Column, E::ValueObject, Xlsxrb::StyleBuilder].each { |owner| assert_raise(NameError, owner.name) { owner::ATTRIBUTE_TYPES } }
    [E::Cell, E::Font, E::ValueObject].each { |owner| assert_raise(NameError, owner.name) { owner::KEY_ALIASES } }
    [E::Cell, E::Shape, E::ValueObject].each { |owner| assert_raise(NameError, owner.name) { owner::REMOVED_KEYWORDS } }
    assert_raise(NameError) { E::CustomProperty::TYPES }
    assert_raise(NameError) { Xlsxrb::StyleBuilder::OPTION_KEYS }
    assert_raise(NameError) { Xlsxrb::StyleBuilder::NESTED_OPTION_KEYS }
    assert_raise(NameError) { Xlsxrb::StyleBuilder::FLAT_KEYS_BY_GROUP }
    assert_raise(NameError) { Xlsxrb::NumberFormatter::MAX_FORMAT_CODE_LENGTH }
    assert_false(Xlsxrb::NumberFormatter.const_defined?(:DATE_PATTERNS))
  end

  test "the styles reject an entry under the name it had" do
    styles = E::Styles.new
    STYLES_ENTRIES.each do |old, new|
      error = ArgumentError.new("unknown keyword: #{old.inspect} for Xlsxrb::Elements::Styles; use #{new.inspect}")
      [-> { E::Styles.new({ old => [] }) }, -> { styles.with(old => []) }].each { |call| assert_raise(error, &call) }
    end
  end

  test "a workbook rejects a removed keyword in a build and in a stream, and names the one to use" do
    WORKBOOK_CALLS.each do |call, message|
      errors = %i[build write].map { |way| assert_raise(ArgumentError, message) { Xlsxrb.public_send(way) { |w| call.call(w) || w.sheet("S") } }.message }
      assert_equal([message, message], errors)
    end
  end

  test "a sheet rejects a removed keyword in a build and in a stream, and names the one to use" do
    SHEET_CALLS.each do |call, message|
      errors = %i[build write].map { |way| assert_raise(ArgumentError, message) { Xlsxrb.public_send(way) { |w| w.sheet("S") { |s| call.call(s) } } }.message }
      assert_equal([message, message], errors)
    end
  end

  test "a chart rejects a removed keyword as a keyword, in its block, and in a value object, and names the one to use" do
    CHART_KEYWORDS.each do |path, removed|
      removed.each do |name, advice|
        inner = path.reverse.reduce({ name => 1 }) { |value, key| { key => CHART_LISTS.include?(key) ? [value] : value } }
        rest = "unknown keyword: #{name.inspect} for %s; use #{advice}"
        calls = { "chart" => ->(s) { s.chart(:line, **inner) }, "Elements::Chart" => ->(_) { E::Chart.new(type: :line, **inner) } }
        setter = "#{path.first}="
        calls["ChartBuilder##{setter}"] = ->(s) { s.chart(:line) { |chart| chart.public_send(setter, inner.fetch(path.first)) } } if Xlsxrb::ChartBuilder.method_defined?(setter)
        calls.each do |context, call|
          errors = %i[build write].map { |way| assert_raise(ArgumentError, "#{context} #{path} #{name}") { Xlsxrb.public_send(way) { |w| w.sheet("S") { |s| call.call(s) } } }.message }
          # A part that is inside another one is named by its keywords, whatever takes them.
          named = if path.empty? then context == "chart" ? context : E::Chart.name
                  elsif context.include?("#") && path.one? then context
                  else ["chart", *path].join(" ")
                  end
          assert_equal([format(rest, named)] * 2, errors)
        end
      end
    end
  end

  test "criteria of a second kind for one column of a filter" do
    message = "filter_column has filters: and custom_filters:, and a column has criteria of one kind"
    both = { filters: ["a"], custom_filters: [{ operator: :equal, value: "b" }] }
    each_mode do |sheet|
      sheet.auto_filter = "A1:C3"
      assert_argument_error(message) { sheet.filter_column(0, both) }
      assert_quiet do
        sheet.filter_column(2, { filters: ["a"], blank: true, custom_filters: [], top10: nil })
        sheet.filter_column(2, { type: :custom, operator: :equal, value: "b" })
      end
    end
  end

  test "criteria of a second kind in a value object" do
    message = "Elements::FilterColumn has filters: and custom_filters:, and a column has criteria of one kind"
    conditions = [{ operator: :equal, value: "b" }]
    both = { filters: ["a"], custom_filters: conditions }
    book = loaded { |sheet| (sheet.auto_filter = "A1:C3") && sheet.filter_column(0, ["a"]) }
    sheet = book.sheets.first
    column = sheet.filter_columns.fetch(0)
    assert_argument_error(message) { E::FilterColumn.new(column_id: 1, **both) }
    assert_argument_error(message) { column.with(custom_filters: conditions) }
    assert_argument_error(message) { sheet.with(filter_columns: { 0 => both }) }
    assert_argument_error(message) { sheet.with(auto_filter: { ref: "A1:C3", filter_columns: { 0 => both } }) }
    assert_argument_error(message) { E::AutoFilter.new(ref: "A1:C3", filter_columns: { 0 => both }) }
    assert_argument_error(message) { E::Table.new(name: "T", ref: "A1:C3", filter_columns: { 0 => both }) }
    assert_quiet do
      E::FilterColumn.new(filters: ["a"], blank: true, calendar_type: :gregorian, custom_filters: [])
      changed = column.with(filters: nil, custom_filters: conditions)
      column.with(blank: true)
      changed.with(hidden_button: true)
      sheet.with(filter_columns: { 1 => changed })
      sheet.with(name: "Other")
      Xlsxrb.load(StringIO.new(Xlsxrb.write(book)))
    end
  end

  test "a type of a chart besides another one" do
    each_mode do |sheet|
      assert_argument_error("chart is given the type :pie and type: :line") { sheet.chart(:pie, type: :line) }
      column = Xlsxrb.build { |workbook| workbook.sheet("S") { |other| other.chart(:column, series: [{ values: "A1:A2" }]) } }[0].charts.first
      assert_quiet do
        sheet.chart(:pie, type: "pie")
        sheet.chart(:column, **column.to_h)
        sheet.chart(nil, type: :line)
      end
    end
  end

  test "a formula of a table column under two keys" do
    each_mode do |sheet|
      column = { name: "A", calculated_column_formula: "1+1" }
      message = "a table column is given calculated_column_formula: \"1+1\" and formula: \"2+2\", which name the same"
      assert_argument_error(message) { sheet.table("A1:A3", columns: [{ **column, formula: "2+2" }], header_row_count: 0) }
      assert_quiet { sheet.table("C1:C3", columns: [{ **column, formula: "1+1" }], header_row_count: 0) }
    end
  end

  test "a merge of one cell" do
    each_mode do |sheet|
      assert_argument_error("merge(\"A1\") merges a cell with no other") { sheet.merge("A1") }
      assert_argument_error("merge(\"$B$2:B2\") merges a cell with no other") { sheet.merge("$B$2:B2") }
      assert_quiet { ["A3:B3", "A4:A5"].each { |range| sheet.merge(range) } }
    end
  end

  test "a merge of one cell and a pane that freezes nothing in a value object" do
    merge = "Elements::Worksheet merged_cells: %s merges a cell with no other"
    pane = "Elements::Worksheet freeze_pane: without a row: or a column: above 0 freezes nothing"
    sheet = loaded { |s| s.merge("C1:D1") }.sheets.first
    assert_argument_error(format(merge, '"A1"')) { sheet.with(merged_cells: ["C1:D1", "A1"]) }
    assert_argument_error(format(merge, '"B2:B2"')) { E::Worksheet.new(name: "S", merged_cells: ["B2:B2", "A1:B1"]) }
    [{}, { row: 0 }, { column: "a" }].each { |given| assert_argument_error(pane) { sheet.with(freeze_pane: E::FreezePane.new(**given)) } }
    assert_argument_error(pane) { sheet.with(freeze_pane: { row: 0, column: 0 }) }
    assert_argument_error(pane) { E::Worksheet.new(name: "S", freeze_pane: { column: 0 }) }
    # What a file has is held as it is, and is not what the caller gives.
    entries = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(Xlsxrb.write(Xlsxrb.build { |w| w.sheet("S") { |s| s.merge("A1:B1") } }))).read_all
    file = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(file) { |zip| entries.each { |name, data| zip.add_binary_entry(name, data.sub('ref="A1:B1"', 'ref="A1"')) } }
    held = Xlsxrb.load(file.tap(&:rewind)).sheets.first
    assert_equal(["A1"], held.merged_cells)
    assert_quiet do
      assert_equal(%w[A1 E1:F1], held.with(merged_cells: ["A1", "E1:F1"]).merged_cells)
      held.with(name: "Other", freeze_pane: { row: 1 })
      held.with(merged_cells: nil, freeze_pane: nil)
      [{ row: 1 }, { column: 1 }, { row: 0, column: "B" }, { row: 2, column: 0 }].each { |given| sheet.with(freeze_pane: given) }
    end
  end

  test "a frozen pane that freezes nothing" do
    message = "freeze_pane without a row: or a column: above 0 freezes nothing"
    each_mode do |sheet|
      assert_argument_error(message) { sheet.freeze_pane(row: 0) }
      assert_argument_error(message) { sheet.freeze_pane = { row: 0, column: 0 } }
      assert_quiet { [{ row: 1 }, { column: 1 }, { row: 2, column: "B" }, nil].each { |pane| sheet.freeze_pane = pane } }
    end
  end

  test "number formats of the styles in a form that is not read" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    message = "Elements::Styles number_formats: takes a Hash of format codes by their id, such as { 164 => \"0.000\" }, got %s"
    assert_argument_error(format(message, { id: 164, code: "0.0" }.inspect)) { E::Styles.new({ number_formats: [{ id: 164, code: "0.0" }] }) }
    assert_argument_error(format(message, '"0.0"')) { E::Styles.new({ number_formats: ["0.0"] }) }
    assert_argument_error(format(message, "nil")) { E::Styles.new({ number_formats: [nil] }) }
    assert_quiet do
      E::Styles.new({ number_formats: [{ number_format_id: 164, format_code: "0.0" }, { "number_format_id" => 165, "format_code" => "0" }] })
      E::Styles.new({ number_formats: { 164 => "0.0" } })
    end
  end

  test "attributes and items of a pivot table for a field that it does not have" do
    given = { row_fields: [0], data_fields: [1] }
    each_mode do |sheet|
      sheet.row(%w[Region Amount])
      sheet.row(["North", 1])
      attributes = "pivot_table field_attrs: takes the index of a field, from 0 to 1, got %s"
      assert_argument_error(format(attributes, '"Region", :Amount, 2')) { sheet.pivot_table("Data!A1:B2", **given, destination: "D1", field_attrs: { 0 => {}, "Region" => {}, Amount: {}, 2 => {} }) }
      assert_argument_error(format(attributes, "2")) { sheet.pivot_table("Data!A1:B2", **given, destination: "D11", field_attrs: [nil, {}, {}]) }
      items = "pivot_table items: takes the index of a field, from 0 to 1, got 9"
      assert_argument_error(items) { sheet.pivot_table("Data!A1:B2", **given, destination: "D21", items: { 0 => ["North"], 9 => ["x"] }) }
      assert_quiet { sheet.pivot_table("Data!A1:B2", **given, destination: "D31", items: { 0 => ["North"], **(defined?(RBS::Test) ? {} : { 9 => nil }) }, field_attrs: { 0 => { sort_type: :ascending } }) }
      assert_argument_error(items) { E::PivotTable.new(source_ref: "Data!A1:B2", **given, items: { 9 => ["x"] }) }
      assert_argument_error(items) { E::PivotTable.new(source_ref: "Data!A1:B2", **given).with(items: { 9 => ["x"] }) }
    end
  end

  test "a value of field_attrs that fields does not take" do
    given = { row_fields: [0], data_fields: [1] }
    each_mode do |sheet|
      sheet.row(%w[Region Amount])
      sheet.row(["North", 1])
      assert_raise_message(/sort_type.*:asc/) { sheet.pivot_table("Data!A1:B2", **given, destination: "D1", field_attrs: { 0 => { sort_type: :asc } }) }
      assert_quiet { sheet.pivot_table("Data!A1:B2", **given, destination: "D9", field_attrs: { 0 => { sort_type: :descending, cache_caption: "C", default_subtotal: false } }) }
    end
  end

  test "a kind of the categories of a chart that is not :number" do
    [:num, :str, *(false unless defined?(RBS::Test))].each do |type|
      message = "chart series category_ref_type: takes :number, or nil for texts, got #{type.inspect}"
      series = { values: "A1:A2", categories: "B1:B2" }
      each_mode do |sheet|
        assert_argument_error(message) { sheet.chart(:line, series: [{ **series, category_ref_type: type }]) }
        assert_quiet { [:number, nil].each { |known| sheet.chart(:line, series: [{ **series, category_ref_type: known }]) } }
      end
      assert_argument_error(message) { E::ChartSeries.new(**series, category_ref_type: type) }
    end
  end

  test "a word of a file as a value of a filter or of a sort condition" do
    each_mode do |sheet|
      sheet.auto_filter = "A1:D3"
      {
        { type: :custom, operator: "lessThan", value: 1 } => 'filter_column type: :custom operator: takes :less_than, got "lessThan"',
        { custom_filters: [{ operator: :lessThan, value: 1 }] } => "filter_column custom_filters operator: takes :less_than, got :lessThan",
        { dynamic_filter: { type: "aboveAverage" } } => 'filter_column dynamic_filter type: takes :above_average, got "aboveAverage"',
        { type: :icon_filter, icon_set: "3Arrows", icon_id: 0 } => 'filter_column type: :icon_filter icon_set: takes :three_arrows, got "3Arrows"',
        { icon_filter: { icon_set: "3Arrows", icon_id: 0 } } => 'filter_column icon_filter icon_set: takes :three_arrows, got "3Arrows"',
        { filters: [], date_group_items: [{ date_time_grouping: "year", year: 2026 }] } => 'filter_column date_group_items date_time_grouping: takes :year, got "year"'
      }.each { |filter, message| assert_argument_error(message) { sheet.filter_column(0, filter) } }
      sort = 'sort_state conditions sort_by: takes :cell_color, got "cellColor"'
      assert_argument_error(sort) { sheet.sort_state("A2:D3", conditions: [{ ref: "A2:A3", sort_by: "cellColor" }]) }
      assert_quiet do
        sheet.filter_column(1, { type: "custom", operator: :less_than, value: 1 })
        sheet.filter_column(2, { icon_filter: { icon_set: :three_arrows, icon_id: 0 } })
        sheet.filter_column(3, E::FilterColumn.new(column_id: 3, custom_filters: [{ operator: :less_than, value: 1 }]))
      end
    end
  end

  test "the keys of a filter with a type that no attribute has" do
    each_mode do |sheet|
      sheet.auto_filter = "A1:D3"
      {
        { type: :filters, values: ["a"] } => ["filters is given values:", "filters:"],
        { type: :custom, filters: [{ operator: :equal, value: 1 }], and: false } => ["custom is given filters: and and:", "custom_filters:, custom_filters_and:"],
        { type: :dynamic, dynamic_type: :today } => ["dynamic is given dynamic_type:", "dynamic_filter: { type: }"]
      }.each do |filter, (given, names)|
        message = "filter_column type: :#{given}; leave out type: and use the names of Elements::FilterColumn: #{names}"
        assert_argument_error(message) { sheet.filter_column(0, filter) }
      end
      assert_quiet do
        sheet.filter_column(0, { filters: ["a"] })
        sheet.filter_column(1, { custom_filters: [{ operator: :equal, value: 1 }], custom_filters_and: true })
        sheet.filter_column(2, { dynamic_filter: { type: :today } })
        sheet.filter_column(3, { type: :top10, value: 3 })
      end
    end
  end

  test "an unknown keyword with the value nil" do
    message = ->(context) { "unknown keyword: :zzz for #{context}" }
    each_mode do |sheet|
      sheet.auto_filter = "A1:C3"
      assert_argument_error(message["Xlsxrb::Elements::SheetProtection"]) { sheet.sheet_protection(allow_sort: true, zzz: nil) }
      assert_argument_error(message["filter_column type: :top10"]) { sheet.filter_column(0, { type: :top10, value: 5, zzz: nil }) }
      assert_quiet do
        sheet.sheet_protection = { allow_sort: nil, password: nil }
        sheet.filter_column(0, { type: :top10, value: 5, filter_value: nil, operator: nil, dynamic_type: nil, values: nil, show_button: nil })
      end
    end
    format = E::ConditionalFormat.new(sqref: "A1", type: :unique_values)
    assert_argument_error(message["Xlsxrb::Elements::ConditionalFormat"]) { E::ConditionalFormat.new(sqref: "A1", type: :unique_values, zzz: nil) }
    assert_argument_error(message["Xlsxrb::Elements::ConditionalFormat"]) { format.with(priority: 2, zzz: nil) }
    assert_quiet { format.with(priority: 2, stop_if_true: nil) }
    assert_quiet { assert_raise(ArgumentError) { E::Shape.new(zzz: nil) } }
  end

  test "an unknown keyword in a Hash that is given to a worksheet" do
    message = ->(name) { "unknown keyword: :zzz for Xlsxrb::Elements::#{name}" }
    sheet = loaded { |data| data.conditional_format("A1:A3", type: :top10, rank: 1, fill_color: "FF0000") }.sheets.first
    [nil, 1].each do |value|
      assert_argument_error(message["ConditionalFormat"]) { sheet.with(conditional_formats: [{ sqref: "A1", type: :unique_values, zzz: value }]) }
      assert_argument_error(message["PrintTitles"]) { sheet.with(print_titles: { rows: 0..0, zzz: value }) }
    end
    assert_argument_error("unknown keyword: :cols for Xlsxrb::Elements::PrintTitles") { sheet.with(print_titles: { cols: 0..1 }) }
    assert_quiet do
      sheet.with(conditional_formats: [{ sqref: "A1", type: :unique_values, fill_color: "FF0000", font: { bold: true } }, *sheet.conditional_formats.map(&:to_h)])
      sheet.with(print_titles: { rows: 0..0, columns: nil })
    end
  end

  # What the value objects reject: the class, what it is given, and the message.
  GIVEN_VALUES = {
    "a drawing" => [
      [:DrawingLine, { dash: :zigzag }, "dash: takes one of :solid, :dot, :dash, :large_dash, :dash_dot, :large_dash_dot, :large_dash_dot_dot, :system_dash, :system_dot, :system_dash_dot, :system_dash_dot_dot, got :zigzag"],
      [:DrawingLine, { dash: "sysDash" }, 'dash: takes :system_dash, got "sysDash"'],
      [:DrawingLine, { width: "wide" }, 'width: takes a finite number, got "wide"'],
      [:DrawingFont, { bold: 1 }, "bold: takes true or false, got 1"],
      [:DrawingFont, { name: 5 }, "name: takes a String or a Symbol, got 5"],
      [:DrawingColor, { scheme: "accent1" }, 'scheme: takes :accent1, got "accent1"'],
      [:Shape, { preset: "rect" }, 'preset: takes :rect, got "rect"'],
      [:Shape, { from_column: 1.5 }, "from_column: takes an Integer, got 1.5"],
      [:Image, { edit_as: :twoCell }, "edit_as: takes :two_cell, got :twoCell"]
    ],
    "a chart" => [
      [:Chart, { type: "barChart" }, 'type: takes :bar, got "barChart"'],
      [:Chart, { from_row: "5" }, 'from_row: takes an Integer, got "5"'],
      [:ChartLegend, { position: :middle }, "position: takes one of :bottom, :top_right, :left, :right, :top, got :middle"],
      [:ChartNumberFormat, { source_linked: 1 }, "source_linked: takes true or false, got 1"]
    ],
    "a table and a filter" => [
      [:Table, { id: "1" }, 'id: takes an Integer, got "1"'],
      [:TableColumn, { totals_row_function: "countNums" }, 'totals_row_function: takes :count_numbers, got "countNums"'],
      [:TableStyleInfo, { show_row_stripes: 1 }, "show_row_stripes: takes true or false, got 1"],
      [:SortState, { case_sensitive: 1 }, "case_sensitive: takes true or false, got 1"],
      [:SortCondition, { sort_by: "cellColor" }, 'sort_by: takes :cell_color, got "cellColor"'],
      [:AutoFilter, { ref: 5 }, "ref: takes a String or a Symbol, got 5"],
      [:FilterColumn, { column_id: "0" }, 'column_id: takes an Integer, got "0"']
    ],
    "a pivot table" => [
      [:PivotTable, { first_data_row: "1" }, 'first_data_row: takes an Integer, got "1"'],
      [:PivotField, { axis: :side }, "axis: takes one of :row, :column, :page, :values, got :side"],
      [:PivotDataField, { subtotal: "countNums" }, 'subtotal: takes :count_numbers, got "countNums"']
    ],
    "a sheet and a style" => [
      [:PageSetup, { orientation: "landscape" }, 'orientation: takes :landscape, got "landscape"'],
      [:Column, { width: "9" }, 'width: takes a finite number, got "9"'],
      [:Alignment, { indent: 1.5 }, "indent: takes an Integer, got 1.5"],
      [:Font, { underline: 5 }, "underline: takes one of :single, :double, :single_accounting, :double_accounting, :none or true or false, got 5"],
      [:Hyperlink, { url: 5 }, "url: takes a String or a Symbol, got 5"]
    ]
  }.freeze
  # What these classes cannot be made without.
  GIVEN_LEAST = {
    Cell: { row_index: 0, column_index: 0 }, CellError: { code: "#N/A" }, Column: { index: 0 }, DimensionBounds: { min_row: 0, max_row: 0, min_column: 0, max_column: 0 },
    Formula: { expression: "A1" }, Image: { filename: "a.png" }, RichText: { runs: [] }, Row: { index: 0 }, ValidationError: { message: "m" }, Worksheet: { name: "Data" }
  }.freeze

  GIVEN_VALUES.each do |family, entries|
    test "a value of another type, an unknown Symbol, and a word of a file in #{family}" do
      entries.each do |name, given, message|
        least = GIVEN_LEAST.fetch(name, {})
        record = E.const_get(name).new(**least)
        assert_argument_error("Elements::#{name} #{message}") { record.class.new(**least, **given) }
        assert_argument_error("Elements::#{name} #{message}") { record.with(**given) }
      end
    end
  end

  test "a value of another kind in place of a list, a Hash, or a part raises ArgumentError" do
    lists = {
      AutoFilter: [:filter_columns], Column: [:errors], Row: [:errors], SparklineGroup: [:sparklines], Cell: %i[errors threaded_comments],
      PivotTable: %i[column_fields row_fields field_attrs field_names items], Table: %i[columns filter_columns],
      Workbook: %i[defined_names errors unmapped_data], Worksheet: %i[errors filter_columns row_breaks rows unmapped_data]
    }
    parts = {
      BackgroundImage: [:filename], HeaderFooterImage: [:filename],
      Workbook: %i[app_properties calculation_properties core_properties workbook_properties workbook_protection workbook_view],
      Worksheet: %i[freeze_pane print_titles sheet_properties split_pane]
    }
    refused = [
      *lists.flat_map { |name, attributes| attributes.product([5, :zzz, "a", true]).map { |attribute, value| [name, attribute, value] } },
      *parts.flat_map { |name, attributes| attributes.product([5, true, [5]]).map { |attribute, value| [name, attribute, value] } },
      [:AutoFilter, :filter_columns, { zzz: 1 }], [:Table, :filter_columns, { zzz: 1 }], [:Worksheet, :filter_columns, { zzz: 1 }],
      [:Cell, :threaded_comments, [5]], [:SparklineGroup, :sparklines, [5]], [:Table, :columns, [5]], [:Workbook, :defined_names, [5]],
      [:Workbook, :custom_properties, [5]], [:Worksheet, :row_breaks, [:zzz]], [:Table, :header_row_count, [5]],
      [:PivotTable, :field_attrs, [5]], [:PivotTable, :items, [5]], [:PivotTable, :items, []]
    ]
    refused.each do |name, attribute, value|
      klass = E.const_get(name)
      least = GIVEN_LEAST.fetch(name, {})
      assert_raise_with_message(ArgumentError, /#{attribute}|#{attribute.to_s.split("_").map(&:capitalize).join}/, "#{name}.new #{value.inspect}") { klass.new(**least, attribute => value) }
      assert_raise_with_message(ArgumentError, /#{attribute}|#{attribute.to_s.split("_").map(&:capitalize).join}/, "#{name}#with #{value.inspect}") { klass.new(**least).with(attribute => value) }
    end
    {
      [:SparklineGroup, { sparklines: 5 }] => "Elements::SparklineGroup sparklines: takes an Array of Elements::Sparkline or Hash, got 5",
      [:SparklineGroup, { sparklines: [5] }] => "Elements::SparklineGroup sparklines: takes an Array of Elements::Sparkline or Hash, got 5 in it",
      [:Workbook, { workbook_view: 5 }] => "Elements::Workbook workbook_view: takes an Elements::WorkbookView or a Hash, got 5",
      [:Table, { filter_columns: 5 }] => "Elements::Table filter_columns: takes a Hash, got 5",
      [:PivotTable, { items: [] }] => "Elements::PivotTable items: takes a Hash of Array, got []",
      [:BackgroundImage, { filename: 5 }] => "Elements::BackgroundImage filename: takes a String, got 5"
    }.each { |(name, given), message| assert_argument_error(message) { E.const_get(name).new(**given) } }
    assert_equal({}, E::Workbook.new(unmapped_data: nil).unmapped_data)
  end

  test "a value in a Hash that a value object is given" do
    accent = 'Elements::DrawingColor scheme: takes :accent1, got "accent1"'
    operator = 'Elements::CustomFilter operator: takes :greater_than, got "greaterThan"'
    average = 'Elements::DynamicFilter type: takes :above_average, got "aboveAverage"'
    color = 'Elements::SortCondition sort_by: takes :cell_color, got "cellColor"'
    columns = { 0 => { custom_filters: [{ operator: "greaterThan", value: 1 }] } }
    [
      [E::DrawingLine, { color: { scheme: "accent1" } }, accent],
      [E::DrawingFill, { gradient: { stops: [{ position: 0, color: "FF0000" }, { position: "100", color: "00FF00" }] } }, 'Elements::DrawingGradientStop position: takes a finite number, got "100"'],
      [E::DrawingTextParagraph, { runs: [{ text: "a" }, { text: "b", font: { size: "9" } }] }, 'Elements::DrawingFont size: takes a finite number, got "9"'],
      [E::DrawingColor, { rgb: "FF0000", transforms: [{ type: "lumMod", value: 50 }] }, 'Elements::DrawingColor transforms type: takes :luminance_modulation, got "lumMod"'],
      [E::FilterColumn, { dynamic_filter: { type: "aboveAverage" } }, average],
      [E::FilterColumn, columns[0], operator],
      [E::AutoFilter, { ref: "A1:B3", filter_columns: columns }, operator],
      [E::AutoFilter, { ref: "A1:B3", filter_columns: { 1 => { type: :dynamic, dynamic_type: "aboveAverage" } } }, average],
      [E::Table, { filter_columns: columns }, operator],
      [E::SortState, { conditions: [{ ref: "A2:A3" }, { sort_by: "cellColor" }] }, color],
      [E::Table, { columns: ["a", { name: "b", totals_row_function: "sum" }] }, 'Elements::TableColumn totals_row_function: takes :sum, got "sum"'],
      [E::PivotTable, { data_fields: [{ field: 1, subtotal: "average" }] }, 'Elements::PivotDataField subtotal: takes :average, got "average"'],
      [E::Chart, { legend: { position: "r" } }, 'Elements::ChartLegend position: takes :right, got "r"'],
      [E::RichText, { runs: [{ text: "a", font: { vertical_align: "superscript" } }] }, 'Elements::Font vertical_align: takes :superscript, got "superscript"'],
      [E::Border, { left: { style: "thin" } }, 'Elements::BorderSide style: takes :thin, got "thin"'],
      [E::Worksheet, { selection: { pane: "topLeft" } }, 'Elements::Selection pane: takes :top_left, got "topLeft"'],
      [E::Worksheet, { hyperlinks: { "A1" => { url: 5 } } }, "Elements::Hyperlink url: takes a String or a Symbol, got 5"],
      [E::Worksheet, { page_setup: { copies: "x" } }, 'Elements::PageSetup copies: takes an Integer, got "x"'],
      [E::Workbook, { custom_properties: { "a" => { "value" => 1, "link_target" => 5 } } }, "Elements::CustomProperty link_target: takes a String, got 5"],
      [E::Workbook, { workbook_properties: { update_links: :now } }, "Elements::WorkbookProperties update_links: takes one of :user_set, :never, :always, got :now"]
    ].each do |klass, given, message|
      least = GIVEN_LEAST.fetch(klass.name.split("::").last.to_sym, {})
      assert_argument_error(message) { klass.new(**least, **given) }
      assert_argument_error(message) { klass.new(**least).with(**given) }
    end
  end

  test "the values that a value object takes are taken" do
    book = loaded do |sheet|
      sheet.row(["a", 1])
      sheet.shape(preset: :rect, line: { color: { scheme: :accent1 }, dash: :system_dash }, text: "a")
      sheet.chart(type: :bar, series: [{ values: "B1:B2" }], legend: { position: :right })
    end
    assert_quiet do
      # A String that names no known value is one that a file can have, and nil gives nothing.
      E::Shape.new(preset: "rectangle", edit_as: nil, line: { dash: :dot }, rotation: 5, from_column: 1)
      E::DrawingLine.new(dash: "newDash")
      # A number outside its range is reported by errors.
      E::PageSetup.new(scale: 1000)
      E::Alignment.new(indent: -1, horizontal: :left)
      E::BorderSide.new(style: 1)
      E::PivotDataField.new(field: "Sales", subtotal: :sum)
      E::FreezePane.new(row: 1, column: "B")
      sheet = book.sheets.first
      [book, sheet, *sheet.shapes, *sheet.charts].each { |record| assert_equal(record, record.with(**record.to_h)) }
      sheet.shapes.each { |shape| shape.class.new(**shape.to_h) }
    end
  end

  test "the values that a builder takes beside those of the signatures are taken" do
    assert_quiet do
      E::DrawingFont.new(name: "Arial", size: 10)
      E::Font.new(size: "11", underline: true)
      E::TableColumn.new(name: 2026, totals_row_label: "Total")
      E::Comment.new(ref: "A1", text: Xlsxrb.rich_text("a"), author: "b")
      E::Hyperlink.new(url: "https://example.com", display: 5)
      E::DefinedName.new(name: "Rate", value: 5)
      E::DrawingLine.new(width: 3r / 2, custom_dash: [{ dash: 1, space: 2 }])
    end
  end

  test "a value of another type for a sparkline group, phonetic properties, and a formula" do
    group = { sparklines: [{ sqref: "D1", formula: "Data!A1:C1" }] }
    each_mode do |sheet|
      assert_argument_error("sparkline_group line_weight: takes a finite number, got \"abc\"") { sheet.sparkline_group(**group, line_weight: "abc") }
      assert_argument_error("sparkline_group manual_max: takes a finite number, got \"9\"") { sheet.sparkline_group(**group, manual_max: "9") }
      assert_argument_error("sparkline_group markers: takes true or false, got 1") { sheet.sparkline_group(**group, markers: 1) }
      assert_argument_error("phonetic_properties= font_id: takes an Integer, got \"x\"") { sheet.phonetic_properties = { font_id: "x" } }
      assert_quiet do
        sheet.sparkline_group(**group, line_weight: 1.5, manual_max: 9, manual_min: 0, color_axis: "FF0000", markers: true, high: false)
        [1, { "fontId" => 1 }, { type: :hiragana }].each { |given| sheet.phonetic_properties = given }
      end
    end
    assert_argument_error("formula ref: takes a String or a Symbol, got 5") { Xlsxrb.formula("A1", ref: 5) }
    assert_argument_error("formula shared_index: takes an Integer, got \"0\"") { Xlsxrb.formula("A1", shared_index: "0") }
    assert_argument_error("formula dynamic: takes true or false, got 1") { Xlsxrb.formula("A1", dynamic: 1) }
    assert_argument_error("shared_formula shared_index: takes an Integer, got 0.5") { Xlsxrb.shared_formula(shared_index: 0.5) }
    assert_argument_error("array_formula dynamic: takes true or false, got \"yes\"") { Xlsxrb.array_formula("A1", dynamic: "yes") }
    assert_quiet do
      Xlsxrb.formula("A1", ref: :A1, shared_index: 0)
      Xlsxrb.formula("A1", dynamic: false)
      Xlsxrb.array_formula("A1", ref: "A1:B1", dynamic: true)
    end
  end

  test "a place, a name, and a time that a value object holds as it is given or not at all" do
    assert_argument_error("Elements::Worksheet name: takes a String or a Symbol, got 5") { E::Worksheet.new(name: 5) }
    assert_argument_error("Elements::Worksheet print_area: takes a String or a Symbol, got [\"A1\"]") { E::Worksheet.new(name: "S").with(print_area: ["A1"]) }
    assert_argument_error("Elements::PivotTable destination: takes a String or a Symbol, got 5") { E::PivotTable.new(source_ref: "S!A1:B2", destination: 5) }
    ["soon", 5].each do |time|
      assert_argument_error("Elements::ThreadedComment created: takes a Time, a Date, or a String in ISO 8601, got #{time.inspect}") { E::ThreadedComment.new(ref: "A1", created: time) }
    end
    assert_quiet { [Time.now, Date.new(2026, 1, 2), "2026-01-02T03:04:05"].each { |time| E::ThreadedComment.new(ref: "A1", created: time) } }
  end

  # What takes a value that the guard below gives, with the reason.
  GIVEN_EXCEPTIONS = {
    # A Cell and a Row are made at the rate of the rows and are not checked. errors reports their values.
    Cell: %i[column_index row_index date1904], Row: %i[index height outline_level collapsed custom_height hidden],
    # The column of a pane is no enumeration: it is an index or the letters of a column.
    FreezePane: %i[column],
    # An index, or the letters of a column.
    Column: %i[index],
    # An edge can be a percentage in the other form of a file, "50%".
    DrawingTileRect: %i[left top right bottom],
    # A size that is no number is held as the text of the file.
    Font: %i[size], WorkbookProperties: %i[default_theme_version],
    # An index, or the name of the field or of the sheet.
    PivotDataField: %i[field base_field], PivotPageField: %i[field], WorkbookView: %i[active_sheet_index first_sheet_index],
    # What errors returns. A caller does not make one.
    ValidationError: %i[column_index row_index sheet_index]
  }.freeze

  test "each attribute of a value object rejects a value that it does not take" do
    snapshot = JSON.parse(File.read(File.expand_path("../fixtures/public_api_snapshot.json", __dir__)))
    words = E::Enums.send(:const_get, :TO_XML).values.flat_map(&:values).uniq
    checked = Hash.new(0)
    taken = Hash.new { |found, name| found[name] = [] }
    snapshot.fetch("constructors").each do |class_name, keywords|
      next unless class_name.start_with?("Xlsxrb::Elements::")

      name = class_name.split("::").last.to_sym
      least = GIVEN_LEAST.fetch(name, {})
      keywords.keys.map(&:to_sym).each do |keyword|
        kind, values = given_probes(snapshot.fetch("members"), "#{class_name}##{keyword}", words)
        next unless kind

        checked[kind] += 1
        record = E.const_get(name).new(**least)
        made = ->(value) { record.class.new(**least, keyword => value) }
        rejected, kept = values.partition { |value| given_rejected? { made.call(value) } }
        # A word that the attribute holds as it is given is not one that a file has for it.
        kept.reject! { |value| words.include?(value) && made.call(value).public_send(keyword).equal?(value) }
        symbols = rejected.grep(String).map(&:to_sym) if kind == :enumeration
        kept += symbols.reject { |value| given_rejected? { made.call(value) } || made.call(value).public_send(keyword).equal?(value) } if symbols
        kept += rejected.reject { |value| given_rejected? { record.with(keyword => value) } }
        taken[name] |= [keyword] if kept.any?
      end
    end
    assert_equal(GIVEN_EXCEPTIONS.transform_values(&:sort), taken.transform_values(&:sort))
    # The signatures of the snapshot are read as expected.
    assert_true(checked.fetch(:enumeration) > 100 && checked.fetch(:number) > 250 && checked.fetch(:boolean) > 250, checked.to_s)
  end

  # Returns the kind of an attribute by its signature, and what it does not take.
  def given_probes(members, attribute, words)
    type = members.dig(attribute, "signatures").to_a.join(" ")
    case type
    when "" then members.key?("#{attribute}?") ? [:boolean, ["yes"]] : nil
    when /Array|Hash|untyped|Elements/ then nil
    when /Symbol/ then [:enumeration, [:no_such_value, *words]]
    when /Integer|Float|Numeric/ then [:number, ["12"]]
    end
  end

  def given_rejected?
    yield
    false
  rescue ArgumentError
    true
  end
end
