# frozen_string_literal: true

require "test_helper"

# The names that 0.3.x deprecated and 0.4.0 removes: a keyword raises ArgumentError with the name to
# use, and a method or a constant does not exist. docs/UPGRADING-0.4.md lists them.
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
    E::Cell => %i[style],
    E::Column => %i[style],
    E::Chart => %i[options],
    E::Shape => %i[options],
    E::PivotTable => %i[options ref show_row_headers? show_column_headers? show_row_stripes? show_column_stripes?],
    E::ConditionalFormat => %i[options dxf_id std_dev],
    E::SortCondition => %i[dxf_id],
    E::TableColumn => %i[data_dxf_id header_row_dxf_id totals_row_dxf_id],
    Xlsxrb::ConditionalFormatBuilder => %i[dxf_id dxf_id= formula formula= std_dev std_dev= colors colors= color color= icon_style icon_style=],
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
end
