# frozen_string_literal: true

require "test_helper"
require "json"
require "rbs"
require "stringio"
require_relative "../support/kitchen_sink_workbook"

class AdrInvariantsTest < Test::Unit::TestCase
  SIG_DIR = File.expand_path("../../sig/generated", __dir__)
  ADR_DIR = File.expand_path("../../docs/adr", __dir__)

  STRUCTURAL_ELEMENTS = %i[Cell Styles Worksheet].freeze
  CORE_VALUE_ELEMENTS = %i[CellError Column Formula Hyperlink Image RichText RichTextRun Row ValidationError Workbook].freeze
  REMOVED_HASH_COMPAT_METHODS = %i[[] key? dig fetch merge].freeze

  def test_adr_0019_elements_are_frozen_non_data_classes
    element_classes = Xlsxrb::Elements.constants.each_with_object({}) do |const_name, acc|
      val = Xlsxrb::Elements.const_get(const_name)
      acc[const_name] = val if val.is_a?(Class)
    end

    data_subclasses = element_classes.filter_map { |name, klass| name if klass < Data }
    assert_empty(data_subclasses, "ADR 0019 violation: Elements classes must not inherit from Data: #{data_subclasses.inspect}")

    value_classes = element_classes.except(*STRUCTURAL_ELEMENTS)
    missing_value_object = value_classes.filter_map do |name, klass|
      name unless klass.include?(Xlsxrb::Elements::ValueObject)
    end
    assert_empty(missing_value_object, "ADR 0019 violation: Elements value classes must include ValueObject: #{missing_value_object.inspect}")

    missing_metadata_record = value_classes.filter_map do |name, klass|
      name unless klass.include?(Xlsxrb::Elements::MetadataRecord) || CORE_VALUE_ELEMENTS.include?(name)
    end
    assert_empty(missing_metadata_record, "ADR 0019 violation: Metadata value classes must include MetadataRecord: #{missing_metadata_record.inspect}")

    value_classes.each do |name, klass|
      assert_false(klass.respond_to?(:members), "ADR 0019 violation: #{name} must not expose .members")
      instance_methods = klass.public_instance_methods(true)
      assert_not_include(instance_methods, :members, "ADR 0019 violation: #{name} must not expose #members")
      %i[== eql? hash deconstruct_keys with inspect].each do |meth|
        assert_include(instance_methods, meth, "ADR 0019: #{name} must define ##{meth}")
      end

      next unless klass.include?(Xlsxrb::Elements::MetadataRecord)

      assert_not_include(instance_methods, :deconstruct, "ADR 0019 violation: metadata class #{name} must not expose #deconstruct")
      leaked_hash_methods = REMOVED_HASH_COMPAT_METHODS & instance_methods
      assert_empty(leaked_hash_methods, "ADR 0019 violation: #{name} must not expose removed 0.1.x hash methods: #{leaked_hash_methods.inspect}")
      %i[to_h empty?].each do |meth|
        assert_include(instance_methods, meth, "ADR 0019: #{name} must define ##{meth}")
      end
    end

    elements_files = Dir.glob(File.expand_path("../../lib/xlsxrb/elements/**/*.rb", __dir__))
    elements_files << File.expand_path("../../lib/xlsxrb/elements.rb", __dir__)
    data_define_uses = elements_files.select { |path| File.read(path, encoding: Encoding::UTF_8).include?("Data.define") }
    assert_empty(data_define_uses, "ADR 0019 violation: Data.define must not be used in lib/xlsxrb/elements: #{data_define_uses.inspect}")
  end

  def test_adr_0020_row_rejects_implicit_hash_and_array_cell_values
    assert_false(Xlsxrb::Elements::Cell.valid_value?({ formula: "1+1" }))
    assert_false(Xlsxrb::Elements::Cell.valid_value?({ arbitrary: 1 }))
    assert_false(Xlsxrb::Elements::Cell.valid_value?([{ text: "hi" }]))
    assert_true(Xlsxrb::Elements::Cell.valid_value?(Xlsxrb.formula("1+1")))
    assert_true(Xlsxrb::Elements::Cell.valid_value?(Xlsxrb.rich_text("hi")))

    formula_err = assert_raises(ArgumentError) { Xlsxrb.build { |wb| wb.sheet("S1") { |s| s.row([{ formula: "1+1", value: 2 }]) } } }
    assert_includes(formula_err.message, "Xlsxrb.formula")
    rich_err = assert_raises(ArgumentError) { Xlsxrb.build { |wb| wb.sheet("S1") { |s| s.row([[{ text: "hi", bold: true }]]) } } }
    assert_includes(rich_err.message, "Xlsxrb.rich_text")

    [nil, :styled].each do |cell_style|
      Xlsxrb.write do |wb|
        wb.style(:styled, bold: true) if cell_style
        wb.sheet("S1") do |s|
          assert_raises(ArgumentError) { s.row([{ formula: "1+1", value: 2 }], cell_styles: cell_style) }
          assert_raises(ArgumentError) { s.row([{ random: "x" }], cell_styles: cell_style) }
          assert_raises(ArgumentError) { s.row([[{ text: "hi" }]], cell_styles: cell_style) }
        end
      end
    end

    # Column-keyed row hashes remain supported when cell values themselves are explicit
    built = Xlsxrb.build do |wb|
      wb.sheet("S1") do |s|
        s.row({ "A" => Xlsxrb.formula("1+1", cached_value: 2), "C" => Xlsxrb.rich_text("Hello", { bold: true }, "!") })
      end
    end
    assert_equal("1+1", built["S1"]["A1"].formula&.expression)
    assert_equal("Hello!", built["S1"]["C1"].value.to_s)
  end

  def test_adr_0023_workbook_write_rejects_build_options_and_validates_on_demand
    wb = Xlsxrb.build(strict_excel_mode: false) do |b|
      b.sheet("S1") { |s| s.row(["x" * 32_768]) }
    end

    unless defined?(RBS::Test)
      [
        -> { Xlsxrb.write(wb, strict_excel_mode: true) },
        -> { Xlsxrb.write(wb, strict_excel_mode: false) },
        -> { Xlsxrb.write(StringIO.new, wb, strict_excel_mode: true) },
        -> { Xlsxrb.write(StringIO.new, wb, strict_excel_mode: false) }
      ].each do |call|
        err = assert_raises(ArgumentError, &call)
        assert_includes(err.message, "valid?")
      end

      [
        -> { Xlsxrb.write(wb, default_font: "Arial") },
        -> { Xlsxrb.write(StringIO.new, wb, default_font: nil) }
      ].each do |call|
        err = assert_raises(ArgumentError, &call)
        assert_includes(err.message, "default_font:")
      end
    end

    # Xlsxrb.write(workbook) remains a pure serializer for non-strict / round-tripped workbooks
    bytes = Xlsxrb.write(wb)
    loaded = Xlsxrb.load(StringIO.new(bytes))
    assert_false(loaded.valid?)
    assert_true(loaded.errors.map(&:to_s).any? { |e| e.include?("32,767") })

    # Updating a valid workbook via #with recomputes validation on demand
    valid_wb = Xlsxrb.build { |b| b.sheet("S1") { |s| s.row(["ok"]) } }
    assert_true(valid_wb.valid?)
    invalid_wb = valid_wb.with(sheets: [])
    assert_false(invalid_wb.valid?)
    assert_include(invalid_wb.errors.map(&:to_s), "workbook must have at least one sheet")
  end

  def test_adr_0005_and_0010_dsl_commands_return_nil_in_both_modes
    verify_sheet = lambda do |wb|
      wb.sheet("S1") do |sheet|
        sheet.freeze_pane(row: 1, column: 0).tap { |ret| assert_nil(ret, "#freeze_pane must return nil") }
        sheet.sheet_view(show_grid_lines: true).tap { |ret| assert_nil(ret, "#sheet_view must return nil") }
        sheet.sheet_format(default_row_height: 18).tap { |ret| assert_nil(ret, "#sheet_format must return nil") }
        sheet.sheet_properties(fit_to_page: true).tap { |ret| assert_nil(ret, "#sheet_properties must return nil") }
        sheet.outline_properties(summary_below: true).tap { |ret| assert_nil(ret, "#outline_properties must return nil") }
        sheet.column(0, width: 12).tap { |ret| assert_nil(ret, "#column must return nil") }

        sheet.row([1, 2, 3, 4]).tap { |ret| assert_nil(ret, "#row must return nil") }
        sheet.row([5, 6, 7, 8]).tap { |ret| assert_nil(ret, "#row must return nil") }
        assert_same(sheet, sheet << [9, 10], "#<< must return self")

        sheet.merge("A1:B1").tap { |ret| assert_nil(ret, "#merge must return nil") }
        sheet.hyperlink("A1", "https://example.com").tap { |ret| assert_nil(ret, "#hyperlink must return nil") }
        sheet.comment("A2", "note", author: "QA").tap { |ret| assert_nil(ret, "#comment must return nil") }
        sheet.threaded_comment("B2", "thread", author: "QA").tap { |ret| assert_nil(ret, "#threaded_comment must return nil") }
        sheet.image(KitchenSinkWorkbook::MINIMAL_PNG, extension: "png", from_column: 5, from_row: 0, to_column: 6, to_row: 2).tap { |ret| assert_nil(ret, "#image must return nil") }
        sheet.table("A3:B4", name: "SalesTable", columns: %w[C1 C2], header_row_count: 0).tap { |ret| assert_nil(ret, "#table must return nil") }
        sheet.chart(type: :column, from_column: 5, from_row: 3, to_column: 8, to_row: 10, series: [{ categories: "S1!$A$1:$A$2", values: "S1!$B$1:$B$2" }]).tap { |ret| assert_nil(ret, "#chart must return nil") }
        sheet.shape(preset: :rect, text: "ok", from_column: 5, from_row: 11, to_column: 7, to_row: 12).tap { |ret| assert_nil(ret, "#shape must return nil") }
        sheet.data_validation("C1:C2", list: %w[A B]).tap { |ret| assert_nil(ret, "#data_validation must return nil") }
        sheet.conditional_format("D1:D2", type: :cell_is, operator: :greater_than, formulas: "0", priority: 1, fill_color: "FFDBEAFE").tap { |ret| assert_nil(ret, "#conditional_format must return nil") }
        sheet.row_break(1).tap { |ret| assert_nil(ret, "#row_break must return nil") }
        sheet.column_break(1).tap { |ret| assert_nil(ret, "#column_break must return nil") }
        sheet.page_setup(orientation: :landscape).tap { |ret| assert_nil(ret, "#page_setup must return nil") }
        sheet.page_margins(left: 0.5).tap { |ret| assert_nil(ret, "#page_margins must return nil") }
        sheet.header_footer(odd_header: "H").tap { |ret| assert_nil(ret, "#header_footer must return nil") }
        sheet.print_options(grid_lines: true).tap { |ret| assert_nil(ret, "#print_options must return nil") }
        sheet.sheet_protection(sheet: true).tap { |ret| assert_nil(ret, "#sheet_protection must return nil") }
      end

      wb.sheet("S2") do |sheet|
        sheet.split_pane(x_split: 100, y_split: 100).tap { |ret| assert_nil(ret, "#split_pane must return nil") }
      end
    end

    Xlsxrb.build(&verify_sheet)
    Xlsxrb.write(StringIO.new, &verify_sheet)
  end

  def test_adr_0040_canonical_snake_case_symbol_enums
    png = [
      0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D,
      0x49, 0x48, 0x44, 0x52, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
      0x08, 0x02, 0x00, 0x00, 0x00, 0x90, 0x77, 0x53, 0xDE, 0x00, 0x00, 0x00,
      0x0C, 0x49, 0x44, 0x41, 0x54, 0x08, 0xD7, 0x63, 0xF8, 0xCF, 0xC0, 0x00,
      0x00, 0x00, 0x02, 0x00, 0x01, 0xE2, 0x21, 0xBC, 0x33, 0x00, 0x00, 0x00,
      0x00, 0x49, 0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82
    ].pack("C*").freeze

    wb = Xlsxrb.build do |w|
      w.style(:styled, font: { underline: :double_accounting, vertical_align: :superscript },
                       fill: { pattern_type: :dark_gray, foreground_color: "FFCCCCCC" },
                       border_all: :slant_dash_dot,
                       alignment: { horizontal: :center_continuous })
      w.sheet("Visible") do |s|
        s.page_setup(orientation: :landscape, page_order: :over_then_down)
        s.row(["Value", Xlsxrb::Elements::CellError.new(code: "#REF!")], cell_styles: [:styled])
        s.table("A1:B1", columns: %w[Header Err], header_row_count: 0, style_info: "TableStyleMedium2")
        s.conditional_format("A1:A1", type: :cell_is, operator: :greater_than_or_equal, formulas: "0")
        s.conditional_format("A1:A1", type: :icon_set, icon_set: { icon_style: :three_arrows })
        s.data_validation("A1", type: :text_length, operator: :not_between, formula1: "1", formula2: "5")
        s.shape(preset: :accent_border_callout1, from_column: 0, from_row: 2)
        s.header_footer_image(png, position: :left_header, extension: "png")
      end
      w.sheet("Hidden", state: :very_hidden) { |s| s.row([1]) }
    end

    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(wb)))
    [wb, loaded].each do |book|
      assert_equal(%i[visible very_hidden], book.sheets.map(&:state))
      ws = book.sheet("Visible")
      assert_equal(:landscape, ws.page_setup.orientation)
      assert_equal(:over_then_down, ws.page_setup.page_order)
      assert_equal(:accent_border_callout1, ws.shapes.first.preset)
      assert_equal(:left_header, ws.header_footer_images.first.position)
      assert_equal(:cell_is, ws.conditional_formats[0].type)
      assert_equal(:greater_than_or_equal, ws.conditional_formats[0].operator)
      assert_equal(:three_arrows, ws.conditional_formats[1].icon_set.icon_style)
      assert_equal(:text_length, ws.data_validations.first.type)
      assert_equal(:not_between, ws.data_validations.first.operator)
      assert_equal("TableStyleMedium2", ws.tables.first.style_info.name)
    end
    err_val = wb.sheet("Visible").rows.first.cells[1].value
    assert_instance_of(Xlsxrb::Elements::CellError, err_val)
    assert_instance_of(String, err_val.code)
    assert_equal("#REF!", err_val.code)

    # Unknown external XML enum values remain String without registering dynamic Symbols
    unknown_border = "extBorder_#{Process.pid}_#{object_id}"
    refute_includes(Symbol.all_symbols.map(&:to_s), unknown_border)
    raw = Xlsxrb.write(wb)
    entries = {}
    Xlsxrb::Ooxml::ZipReader.new(StringIO.new(raw)).each_entry { |n, d| entries[n] = d }
    entries["xl/styles.xml"] = entries["xl/styles.xml"].sub('style="slantDashDot"', %(style="#{unknown_border}"))
    patched_io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(patched_io) { |zw| entries.each { |n, d| zw.add_binary_entry(n, d) } }
    reloaded = Xlsxrb.load(StringIO.new(patched_io.string))
    custom_border = reloaded.styles.borders.find { |b| b.left&.style == unknown_border }
    assert_not_nil(custom_border)
    assert_instance_of(String, custom_border.left.style)
    refute_includes(Symbol.all_symbols.map(&:to_s), unknown_border)

    # Strict canonical input on builders
    Xlsxrb.build do |w|
      assert_raises(ArgumentError) { w.sheet("Err", state: :veryHidden) }
      w.sheet("Ok") do |s|
        assert_raises(ArgumentError) { s.conditional_format("A1", type: :cellIs) }
        assert_raises(ArgumentError) { s.conditional_format("A1", type: :time_period, time_period: :last_7_days) }
        assert_raises(ArgumentError) { s.conditional_format("A1", type: :icon_set, icon_set: { icon_style: :threeArrows }) }
        assert_raises(ArgumentError) { s.data_validation("A1", type: :textLength) }
        unless defined?(RBS::Test)
          assert_raises(ArgumentError) { s.page_setup(orientation: "landscape") }
          assert_raises(ArgumentError) { s.shape(preset: "rect") }
          assert_raises(ArgumentError) { s.header_footer_image(png, position: "LH") }
        end
        assert_raises(ArgumentError) { s.chart(:bar, bar_direction: :col) }
        assert_raises(ArgumentError) { s.chart(:bar, legend: { position: :bogus }) }
        assert_raises(ArgumentError) { s.chart(:bar) { |c| c.legend = { position: "r" } } }
        assert_raises(ArgumentError) { s.chart(:bar) { |c| c.display_blanks_as = :bogus } }
      end
    end

    chart_bytes = Xlsxrb.write(Xlsxrb.build do |w|
      w.sheet("C") do |s|
        s.row(%w[Cat Val])
        s.row(["A", 10])
        s.chart(:bar, bar_direction: :column, display_blanks_as: :zero) do |c|
          c.legend = { position: :right }
          c.category_axis = { position: :bottom, orientation: :min_max, tick_label_position: :next_to }
          c.value_axis = { position: :left, cross_between: :mid_category, display_units: :thousands }
          c.series(categories: "C!$A$2:$A$2", values: "C!$B$2:$B$2")
        end
      end
    end)
    chart_xml = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(chart_bytes)).read_entry("xl/charts/chart1.xml")
    assert_includes(chart_xml, '<c:barDir val="col"/>')
    assert_includes(chart_xml, '<c:legendPos val="r"/>')
    assert_includes(chart_xml, '<c:dispBlanksAs val="zero"/>')
    assert_includes(chart_xml, '<c:axPos val="b"/>')
    assert_includes(chart_xml, '<c:crossBetween val="midCat"/>')
    assert_includes(chart_xml, '<c:builtInUnit val="thousands"/>')
    loaded_chart = Xlsxrb.load(StringIO.new(chart_bytes)).sheet("C").charts.first
    assert_equal(:column, loaded_chart.to_h[:bar_direction])
    assert_equal(:right, loaded_chart.legend.position)
    assert_equal(:zero, loaded_chart.to_h[:display_blanks_as])
    assert_equal(:bottom, loaded_chart.category_axis.position)
    assert_equal(:min_max, loaded_chart.category_axis.orientation)
    assert_equal(:next_to, loaded_chart.category_axis.tick_label_position)
    assert_equal(:left, loaded_chart.value_axis.position)
    assert_equal(:mid_category, loaded_chart.value_axis.cross_between)
    assert_equal(:thousands, loaded_chart.value_axis.display_units.built_in_unit)
  end

  def test_adr_0042_a_style_keyword_names_what_it_styles
    # Rule 1: the keywords of a row and of a column name their target.
    # RBS runtime checks wrap each method, and the wrapper has other parameters.
    unless defined?(RBS::Test)
      keywords = ->(name) { Xlsxrb::WorksheetBuilder.instance_method(name).parameters.filter_map { |kind, key| key if kind == :key } }
      style_keywords = %i[cell_styles row_style column_style styles]
      { row: %i[cell_styles row_style], column: %i[column_style], group_columns: %i[column_style] }.each do |name, expected|
        assert_equal(expected, keywords.call(name) & style_keywords, name.to_s)
      end
      assert_not_include(keywords.call(:row), :style)
    end

    # Rules 2 to 5: a declared style becomes the index that the element holds, when a workbook is built and when it is streamed.
    definition = lambda do |w|
      w.style(:money, number_format: "0.00")
      w.sheet("S") do |s|
        s.column(0, column_style: :money)
        s.group_columns(1, column_style: { bold: true })
        s.row([1, 2], row_style: :money, cell_styles: [:money, { bold: true }])
        s.row([3], cell_styles: :money)
      end
    end
    check = lambda do |sheet|
      assert_equal([1, 2], sheet.columns.map(&:style_index))
      assert_equal([1, nil], sheet.rows.map(&:style_index))
      assert_equal([[1, 2], [1]], sheet.rows.map { |row| row.cells.map(&:style_index) })
    end
    built = Xlsxrb.build(&definition)
    check.call(built.sheets[0])
    check.call(Xlsxrb.load(StringIO.new(Xlsxrb.write(built))).sheets[0])
    check.call(Xlsxrb.load(StringIO.new(Xlsxrb.write(&definition))).sheets[0])
  end

  def test_adr_0043_a_value_object_is_converted_to_a_hash_with_to_h
    # Rule 5: to_h is the conversion of every element, and there is no implicit one.
    elements = Xlsxrb::Elements.constants.map { |name| Xlsxrb::Elements.const_get(name) }.grep(Class)
    assert_empty(elements.select { |klass| klass.public_method_defined?(:to_hash) })
    font = Xlsxrb::Elements::Font.new(bold: true)
    assert_equal({ bold: true }, font.to_h)
    [-> { { **font } }, -> { {}.merge(font) }].each { |convert| assert_raise(TypeError, &convert) }
  end

  def test_adr_0057_a_hyperlink_holds_its_reference_and_the_reader_by_reference_is_named_for_its_key
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.row(%w[a b c])
        s.hyperlink("A1", "https://example.com")
        s.hyperlink("B1:C1", location: "S!A1")
        # Rules 3 and 4, for the sheet that is being built or streamed.
        assert_equal(%w[A1 B1:C1], s.hyperlinks_by_ref.keys)
        assert_equal(s.hyperlinks_by_ref.keys, s.hyperlinks_by_ref.values.map(&:ref))
      end
    end
    file = Xlsxrb.write(&definition)
    check = lambda do |sheet|
      by_ref = sheet.hyperlinks_by_ref
      # Rule 3: each hyperlink holds the reference of its cell or range.
      assert_equal([%w[A1 B1:C1], %w[A1 B1:C1]], [by_ref.keys, by_ref.values.map(&:ref)])
      assert_equal(["https://example.com", "S!A1"], by_ref.values.map(&:to_s))
      assert_equal(by_ref.values, sheet.hyperlinks)
    end
    built = Xlsxrb.build(&definition)
    check.call(built.sheets[0])
    check.call(Xlsxrb.load(StringIO.new(file)).sheets[0])
    check.call(Xlsxrb.load(StringIO.new(Xlsxrb.write(built))).sheets[0])
    Xlsxrb.read(StringIO.new(file)) { |streamed| check.call(streamed) }
    # Rule 4: the reader is on a worksheet however it is reached.
    [Xlsxrb::Elements::Worksheet, Xlsxrb::StreamSheet, Xlsxrb::WorksheetBuilder, Xlsxrb::StreamWriter::WorksheetProxy].each do |sheet|
      assert_include(sheet.public_instance_methods(false), :hyperlinks_by_ref)
    end
    # Rule 2: the Hashes whose keys identify their entries stay.
    workbook = Xlsxrb.build do |w|
      w.custom_property("Project", "X")
      w.sheet("S") do |s|
        s.row(%w[a b])
        s.auto_filter = "A1:B1"
        s.filter_column(1, %w[x])
      end
    end
    assert_equal([["Project"], [1]], [workbook.custom_properties.keys, workbook.sheets[0].filter_columns.keys])
  end

  def test_adr_0057_the_parts_of_a_conditional_format_are_value_objects_that_make_the_rule_again
    elements = Xlsxrb::Elements
    thresholds = ->(*values) { values.map { |value| { type: :percent, value: value } } }
    assert_made_again(
      :conditional_format, :conditional_formats,
      { sqref: "A1:A9", color_scale: { colors: [:red, "00FF00"] } },
      { sqref: "A1:A9", color_scale: { thresholds: [{ type: :min }, { type: :formula, value: "$B$1", greater_than_or_equal: false }, { type: :max }], colors: [{ theme: 4, tint: 0.5 }, "FFFFFF", :blue] }, stop_if_true: true },
      { sqref: "B1:B9", type: :data_bar },
      { sqref: "B1:B9", data_bar: { thresholds: [{ type: :number, value: 1.5, greater_than_or_equal: true }, { type: :percentile, value: 90 }], color: "00FF00", min_length: 5, max_length: 80, show_value: false } },
      { sqref: "C1:C9", type: :icon_set, icon_set: { icon_style: :four_arrows } },
      { sqref: "C1:C9", icon_set: { icon_style: :three_flags, thresholds: thresholds.call(0, 40, 80), reverse: true, percent: false, show_value: false } },
      { sqref: "D1:D9", icon_set: elements::IconSet.new(icon_style: :five_arrows, thresholds: thresholds.call(0, 10, 20, 30, 40), reverse: false, percent: true, show_value: true) },
      classes: [elements::ColorScale, elements::DataBar, elements::IconSet, elements::ConditionalFormatThreshold]
    )
  end

  def test_adr_0057_a_filter_is_a_value_object_that_makes_the_filter_again
    elements = Xlsxrb::Elements
    held = elements::AutoFilter.new(ref: "A1:F9", filter_columns: { 1 => elements::FilterColumn.new(custom_filters: [elements::CustomFilter.new(operator: :not_equal, value: 5)]) })
    assert_made_again(
      :auto_filter=, :auto_filter,
      { ref: "A1:F9" },
      { ref: "A1:F9", filter_columns: { 0 => %w[x y], "B" => { type: :filters, blank: true, calendar_type: :japan, date_group_items: [{ date_time_grouping: :second, year: 2026, month: 3, day: 9, hour: 8, minute: 7, second: 6 }] } } },
      { ref: "A1:F9", filter_columns: { 0 => { type: :custom, operator: :greater_than, value: 5 }, 1 => { custom_filters_and: true, custom_filters: [{ operator: :not_equal, value: "a" }, { value: 1.5 }] } } },
      { ref: "A1:F9", filter_columns: { 0 => { custom_filters_and: false, custom_filters: [{ value: true }, { value: "b*" }] }, 1 => { filters: [1], blank: false }, 2 => { hidden_button: true }, 3 => {} } },
      { ref: "A1:F9", filter_columns: { 0 => { dynamic_filter: { type: :this_month, value: 5, max_value: 9.5, value_iso: "2026-01-01T00:00:00", max_value_iso: "2026-02-01T00:00:00" } } } },
      { ref: "A1:F9", filter_columns: { 0 => { type: :top10, value: 5 }, 1 => { type: :top10, top: false, percent: true, value: 12.5, filter_value: 3 }, 2 => { type: :top10, top: true, percent: false, value: 1 } } },
      { ref: "A1:F9", filter_columns: { 0 => { type: :color_filter, cell_color: true }, 1 => { type: :color_filter, cell_color: false }, 2 => { type: :icon_filter, icon_set: :three_arrows, icon_id: 2 } } },
      { ref: "A1:F9", filter_columns: { 0 => ["x"] }, sort_state: { ref: "A2:F9", conditions: [{ ref: "A2:A9", descending: true }] } },
      held.to_h,
      classes: [elements::AutoFilter, elements::Top10Filter, elements::DynamicFilter, elements::ColorFilter, elements::IconFilter, elements::CustomFilter, elements::DateGroupItem, elements::FilterColumn],
      except: { elements::ColorFilter => [:differential_format_id] }
    )
  end

  def test_adr_0057_a_table_that_was_read_makes_the_table_again
    elements = Xlsxrb::Elements
    formats = %i[header_row data totals_row header_row_border table_border totals_row_border].map { |part| :"#{part}_differential_format_id" }
    assert_made_again(
      :table, :tables,
      { ref: "A1:A3", columns: ["a"] },
      { ref: "B1:B4", columns: [{ name: "b", id: 4, calculated_column_formula: "1+1", totals_row_function: :custom, totals_row_formula: "SUM(B2:B3)", unique_name: "u" }], name: "Second", totals_row_count: 1, totals_row_shown: true, style_info: false },
      { ref: "C1:C4", columns: [{ name: "c", totals_row_label: "Total", data_cell_style: "Normal", totals_row_cell_style: "Normal" }], id: 9, auto_filter: false, totals_row_count: 1, comment: "x", header_row_cell_style: "Normal", data_cell_style: "Normal", totals_row_cell_style: "Normal" },
      { ref: "D1:E3", columns: %w[d e], display_name: "Shown", name: "Hidden", filter_columns: { 1 => ["x"] }, sort_state: { ref: "D2:E3", conditions: [{ ref: "D2:D3" }] },
        style_info: { name: "TableStyleLight1", show_first_column: true, show_last_column: false, show_row_stripes: false, show_column_stripes: true } },
      { ref: "F2:F3", columns: ["Column1"], header_row_count: 0, totals_row_shown: false },
      classes: [elements::Table, elements::TableColumn, elements::TableStyleInfo],
      except: { elements::Table => formats, elements::TableColumn => [*formats.first(3), :header_row_cell_style] },
      rows: [%w[a b c d e], [1] * 5, [1] * 5, [nil, Xlsxrb.formula("SUM(B2:B3)"), "Total"]]
    )
  end

  def test_adr_0057_a_shape_that_was_read_makes_the_shape_again
    elements = Xlsxrb::Elements
    scheme = { scheme: :accent1, alpha: 40, transforms: [{ type: :luminance_modulation, value: 75 }, { type: :gray }] }
    effects = {
      outer_shadow: { blur_radius: 4, distance: 3, direction: 45, alignment: :top_left, rotate_with_shape: false, color: { rgb: "000000", alpha: 40 } },
      inner_shadow: { blur_radius: 1, distance: 1, direction: 90, color: scheme }, glow: { radius: 5, color: { scheme: :accent1, transforms: [{ type: :shade, value: 5 }] } },
      soft_edge: { radius: 2.5 }, blur: { radius: 3, grow: false },
      reflection: { blur_radius: 1, start_alpha: 50, end_alpha: 1, distance: 2, direction: 90, fade_direction: 45, scale_x: 100, scale_y: -100, skew_x: 5, skew_y: -5, alignment: :bottom_left, rotate_with_shape: true }
    }
    font = {
      bold: true, italic: false, size: 10.5, underline: :single, strike: :single_strike, baseline: 30, spacing: 1.5, kerning: 12, capitals: :small, language: "en-US",
      alternative_language: "ja-JP", no_proof: true, normalize_height: false, kumimoji: true, dirty: false, smart_tag_clean: true, error: false, bookmark: "b", color: scheme,
      highlight: :yellow, name: "Arial", east_asian_font: "Meiryo", complex_script_font: "Tahoma", symbol_font: "Wingdings", underline_line_follows_text: true,
      underline_fill_follows_text: true, line: { color: :red, width: 1, dash: :dash, cap: :flat, join: :miter, miter_limit: 800 }, effects: effects
    }
    paragraph = {
      alignment: :center, font_alignment: :baseline, default_tab_size: 36, margin_left: 18, margin_right: 9, indent: -18, spacing: { line_percent: 150, before: 6, after: 3 },
      rtl: false, east_asian_line_break: false, latin_line_break: true, hanging_punctuation: true, tab_stops: [{ position: 72, alignment: :right }],
      bullet: { type: :auto_number, auto_type: :arabic_period, start_at: 3, color: scheme, size_percent: 80, font_name: "Arial" }, level: 2, default_font: { size: 8, italic: false }
    }
    body = {
      rotation: 45, wrap: :none, anchor: :center, anchor_center: false, vertical_overflow: :ellipsis, horizontal_overflow: :clip, spacing_first_last_paragraph: true, column_count: 2,
      column_spacing: 3, rtl_columns: true, from_word_art: false, upright: true, compatible_line_spacing: false, force_anti_alias: true, vertical: :vertical270,
      insets: { left: 7.2, top: 1, right: 2, bottom: 0 }, warp: { preset: :text_arch_up }, autofit: { type: :normal, font_scale: 90, line_spacing_reduction: 10 }
    }
    line = {
      color: scheme, width: 1.5, dash: :system_dash, cap: :round, compound: :double, alignment: :inset, join: :miter, miter_limit: 800,
      head_end: { type: :triangle, width: :medium, length: :large }, tail_end: { type: :oval }
    }
    gradient = { stops: [{ position: 0, color: "FF0000" }, { position: 100, color: scheme }], flip: :xy, rotate_with_shape: false, tile_rect: { left: 10, top: 2.5, right: 0, bottom: -5 } }
    assert_made_again(
      :shape, :shapes,
      { text: "x", id: 9, name: "All", preset: :round_rect, description: "d", title: "t", hidden: true, macro: "M", rotation: 30, published: true, edit_as: :one_cell, text_link: "$A$1",
        from_column: 1, from_row: 2, to_column: 5, to_row: 6, from_column_offset: 1.5, from_row_offset: 2, to_column_offset: 3, to_row_offset: 4, locks_with_sheet: false,
        prints_with_sheet: false, locks_text: false, no_group: true, no_rotation: true, adjust_values: [{ name: "adj", formula: "val 25000" }],
        line: line, fill: { color: scheme }, effects: effects, font: font, paragraph_properties: paragraph, end_paragraph_font: { italic: true, color: scheme }, text_body: body },
      { width_emu: 952_500, height_emu: 476_250, id: 9, line: { custom_dash: [{ dash: 300, space: 100 }], color: { rgb: "FF0000", transforms: [{ type: :tint, value: 5 }] } } },
      { paragraphs: [{ text: "a", font: font, paragraph_properties: paragraph }, { runs: [{ text: "b " }, { text: "c", font: { size: 9 } }], end_paragraph_font: { size: 7 } }, {}], text_body: { autofit: :shape } },
      { text: "x", paragraph_properties: { bullet: { type: :character, character: "*", size: 12 }, spacing: { line: 12, before_percent: 50, after_percent: 0 } }, text_body: { autofit: { type: :none } } },
      { font: { bold: true }, line: { none: true }, fill: { none: true } }, { paragraphs: [{ text: "only", paragraph_properties: { bullet: { type: :none } } }], hidden: false, published: false, macro: "", edit_as: nil, from_row_offset: nil, name: nil },
      { fill: { gradient: { **gradient, angle: 90, scaled: true } } }, { fill: { gradient: { **gradient, path: :circle } } },
      { fill: { pattern: { preset: :percent5, foreground_color: scheme, background_color: { scheme: :background1 } } }, line: {}, effects: {}, text: "" },
      classes: [
        elements::Shape, elements::DrawingAdjustValue, elements::DrawingLine, elements::DrawingLineEnd, elements::DrawingDashStop, elements::DrawingFill,
        elements::DrawingGradient, elements::DrawingGradientStop, elements::DrawingTileRect, elements::DrawingPattern, elements::DrawingColor, elements::DrawingEffects,
        elements::DrawingOuterShadow, elements::DrawingInnerShadow, elements::DrawingGlow, elements::DrawingSoftEdge, elements::DrawingReflection, elements::DrawingBlur,
        elements::DrawingFont, elements::DrawingParagraph, elements::DrawingSpacing, elements::DrawingTabStop, elements::DrawingBullet, elements::DrawingTextBody,
        elements::DrawingInsets, elements::DrawingTextWarp, elements::DrawingAutofit, elements::DrawingTextParagraph, elements::DrawingTextRun
      ],
      except: { elements::Shape => %i[custom_geometry] }
    )
  end

  def test_adr_0057_an_image_that_was_read_makes_the_image_again
    elements = Xlsxrb::Elements
    png = KitchenSinkWorkbook::MINIMAL_PNG
    assert_made_again(
      :image, :images,
      { data: png },
      { data: png, name: "All", filename: "logo.png", content_type: "image/png", from_column: 1, from_row: 2, to_column: 5, to_row: 6, from_column_offset: 1.5, from_row_offset: 2,
        to_column_offset: 3, to_row_offset: 4, description: "d", title: "t", hidden: true, macro: "M", no_change_aspect: true, no_crop: true, line: { color: { scheme: :accent1 }, width: 1.5 },
        rotation: 30, source_rect: { left: 1, top: 2.5, right: -3, bottom: 4 }, alpha_modulation: 75, edit_as: :two_cell, locks_with_sheet: false, prints_with_sheet: false, published: true },
      { data: "GIF89a".b, width_emu: 952_500, height_emu: 476_250, source_rect: {}, line: {}, filename: "a.gif" }, { data: png, hidden: false, macro: "", no_crop: false, no_change_aspect: false, published: false, title: "", name: nil, edit_as: nil, from_row_offset: nil },
      { data: "\xFF\xD8\xFF\xE0".b, filename: "photo.JPEG" }, { data: "\xFF\xD8\xFF\xE1".b },
      classes: [elements::Image, elements::SourceRect], positional: [:data], except: { elements::Image => [:unmapped_data] }
    )
  end

  def test_adr_0057_a_stream_gives_the_filter_that_a_loaded_sheet_has
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.auto_filter = Xlsxrb::Elements::AutoFilter.new(ref: "B1:C9", filter_columns: { 1 => ["x"] }, sort_state: { ref: "B2:C9" })
        # A range alone moves the filter and keeps its criteria.
        s.auto_filter = "B1:D9"
        assert_equal(["B1:D9", { 1 => ["x"] }, "B2:C9"], [s.auto_filter.ref, s.auto_filter.filter_columns.transform_values(&:filters), s.auto_filter.sort_state.ref])
        s.row(%w[a b c d])
      end
      w.sheet("T") { |s| s.row(%w[a]) && assert_nil(s.auto_filter) }
    end
    file = Xlsxrb.write(&definition)
    built = Xlsxrb.build(&definition)
    held = built.sheets.map(&:auto_filter)
    assert_equal(["B1:D9", nil], held.map { |filter| filter&.ref })
    assert_equal(held, Xlsxrb.load(StringIO.new(file)).sheets.map(&:auto_filter))
    read = []
    Xlsxrb.read(StringIO.new(file)) { |sheet| read << sheet.auto_filter }
    assert_equal(held, read)
  end

  def test_adr_0045_a_shortcut_reader_on_a_worksheet_has_a_writer_of_the_same_name
    # Rules 2 and 3: the readers that a worksheet shares with its sheet properties are the ones the sheet of the DSL writes under the same
    # name. The outline settings are four values of the sheet properties, which the worksheet gives as one object, as the DSL takes them.
    common = Xlsxrb::Elements::Font.public_instance_methods & Xlsxrb::Elements::Color.public_instance_methods
    shortcuts = ((Xlsxrb::Elements::Worksheet.public_instance_methods(false) & Xlsxrb::Elements::SheetProperties.public_instance_methods(false)) - common) | [:outline_properties]
    writers = { tab_color: :tab_color=, code_name: :code_name=, fit_to_page?: :fit_to_page=, outline_properties: :outline_properties }
    assert_equal(writers.keys.sort, shortcuts.sort)
    [Xlsxrb::WorksheetBuilder, Xlsxrb::StreamWriter::WorksheetProxy].each do |sheet|
      assert_equal(writers.values, writers.values & sheet.public_instance_methods(false))
    end
    # Rule 5: a sheet read from a stream has them too.
    assert_equal(shortcuts.sort, (shortcuts & Xlsxrb::StreamSheet.public_instance_methods(false)).sort)

    # Rule 4: a shortcut reads its value from the part.
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.tab_color = "FF0000"
        s.code_name = "Data"
        s.fit_to_page = true
        s.outline_properties(summary_below: false)
        s.row([1])
      end
    end
    file = Xlsxrb.write(&definition)
    expected = [Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), "Data", true, Xlsxrb::Elements::OutlineProperties.new(summary_below: false)]
    check = lambda do |sheet|
      assert_equal(expected, writers.keys.map { |reader| sheet.public_send(reader) })
      part = sheet.sheet_properties
      outline = Xlsxrb::Elements::OutlineProperties.new(**part.to_h.slice(:apply_styles, :summary_below, :summary_right, :show_outline_symbols))
      assert_equal(expected, [part.tab_color, part.code_name, part.fit_to_page?, outline])
    end
    check.call(Xlsxrb.build(&definition).sheets[0])
    check.call(Xlsxrb.load(StringIO.new(file)).sheets[0])
    Xlsxrb.read(StringIO.new(file)) { |streamed| check.call(streamed) }
  end

  def test_adr_0041_a_name_that_ends_in_id_spells_out_the_words_before_it
    members = JSON.parse(File.read(File.expand_path("../fixtures/public_api_snapshot.json", __dir__)))["members"]
    ids = members.select { |member, _| member.match?(/_id=?\z/) }
    current, behind = ids.partition { |_, entry| !entry["deprecated"] }.map { |list| list.map { |member, _| member[/(\w+)=?\z/, 1] }.uniq.sort }

    # Rule 4: id stays, and no part before it is a word that OOXML shortens.
    assert_equal([], current.select { |name| name.split("_").intersect?(%w[xf dxf num fmt]) })
    %w[font_id fill_id border_id builtin_id icon_id number_format_id cell_style_format_id differential_format_id header_row_differential_format_id].each do |name|
      assert_include(current, name)
    end
    # Rule 8: no name is behind.
    assert_equal([], behind)

    # An index is named after the list it points into, so its reader and the reader that takes it share their words.
    definition = lambda do |w|
      w.cell_style("Total", bold: true)
      w.sheet("S") do |s|
        s.row([1], cell_styles: "Total")
        s.conditional_format("A1:A9", type: :cell_is, operator: :greater_than, formulas: "0", bold: true)
      end
    end
    [Xlsxrb.build(&definition), Xlsxrb.load(StringIO.new(Xlsxrb.write(&definition)))].each do |workbook|
      warnings = capture_warnings do
        styles = workbook.styles
        rule = workbook.sheets[0].conditional_formats[0]
        assert_true(styles.differential_format(rule.differential_format_id).font.bold?)
        format = styles.cell_format(workbook.sheets[0].rows[0].cells[0].style_index)
        named = styles.cell_styles.find { |style| style.name == "Total" }
        assert_equal(named.cell_style_format_id, format.cell_style_format_id)
        assert_true(styles.font(styles.cell_style_format(format.cell_style_format_id).font_id).bold?)
        assert_equal(0, format.number_format_id)
      end
      assert_equal("", warnings)
    end
  end

  def test_adr_0040_enumeration_values_spell_out_the_words_that_ooxml_shortens
    # Rule 1: a word that the token shortens is written in full.
    spelled = {
      line_cap: { "rnd" => :round, "sq" => :square }, line_compound: { "sng" => :single, "dbl" => :double, "thickThin" => :thick_thin, "tri" => :triple },
      line_dash: { "sysDash" => :system_dash, "lgDashDot" => :large_dash_dot, "sysDashDotDot" => :system_dash_dot_dot, "dash" => :dash },
      line_alignment: { "ctr" => :center, "in" => :inset }, line_end_size: { "sm" => :small, "med" => :medium, "lg" => :large }
    }
    spelled.each do |category, values|
      values.each do |token, symbol|
        assert_equal(symbol, Xlsxrb::Elements::Enums.from_xml(category, token))
        assert_equal(token, Xlsxrb::Elements::Enums.to_xml(category, symbol))
      end
    end
    # Rule 4: the preset names of shapes are not spelled out.
    assert_equal(:rt_triangle, Xlsxrb::Elements::Enums.from_xml(:shape_preset, "rtTriangle"))

    definition = lambda do |line|
      lambda do |w|
        w.sheet("S") do |s|
          s.row(["a", 1])
          s.shape(preset: :line, line: { **line.except(:size), head_end: { type: :triangle, width: line[:size] } })
          s.chart(:line, series: [{ categories: "S!$A$1:$A$1", values: "S!$B$1:$B$1", line: { dash: line[:dash] } }])
        end
      end
    end
    canonical = { cap: :round, dash: :system_dash, compound: :double }
    written = lambda do |bytes|
      entries = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(bytes)).read_all
      [entries.fetch("xl/drawings/drawing1.xml")[%r{<a:ln .*?</a:ln>}], entries.fetch("xl/charts/chart1.xml")[%r{<a:ln>.*?</a:ln>}]]
    end
    lines = ['<a:ln cap="rnd" cmpd="dbl"><a:prstDash val="sysDash"/><a:headEnd type="triangle" w="med"/></a:ln>', '<a:ln><a:prstDash val="sysDash"/></a:ln>']
    [->(dsl) { Xlsxrb.write(Xlsxrb.build(&dsl)) }, ->(dsl) { Xlsxrb.write(&dsl) }].each do |write|
      bytes = nil
      assert_equal("", capture_warnings { bytes = write.call(definition.call(canonical.merge(size: :medium))) })
      assert_equal(lines, written.call(bytes))

      # Rule 6: another spelling, the token included, raises where it is given, and the message names the canonical Symbol.
      { { dash: :sys_dash } => ":system_dash", { cap: "round" } => ":round", { compound: :Double } => ":double", { dash: "sysDash" } => nil, { compound: :dbl } => nil }.each do |wrong, suggestion|
        error = assert_raises(ArgumentError) { write.call(definition.call(canonical.merge(size: :medium, **wrong))) }
        assert_match(/\AInvalid shape line: \{ #{wrong.keys.first}: \}: #{Regexp.escape(wrong.values.first.inspect)} .*#{"; did you mean #{suggestion}\\?\\z" if suggestion}/, error.message)
      end
    end

    # Rule 5: a loaded workbook holds the Symbols that were given.
    bytes = Xlsxrb.write(&definition.call(canonical.merge(size: :medium)))
    loaded = Xlsxrb.load(StringIO.new(bytes))
    assert_equal({ cap: :round, dash: :system_dash, compound: :double, head_end: { type: :triangle, width: :medium } }, loaded.sheet("S").shapes.first.line.to_h)
    assert_equal("", capture_warnings { assert_equal(lines, written.call(Xlsxrb.write(loaded))) })
    # A Symbol that is not canonical is not written, whichever way it reaches the writer.
    # A String the library does not know is what a file held, and is written back as it was read.
    workbook_with = lambda do |dash|
      shape = Xlsxrb::Elements::Shape.from_ooxml({ preset: :line, from_column: 0, from_row: 0, to_column: 1, to_row: 1, line_dash: dash })
      Xlsxrb::Elements::Workbook.new(sheets: [Xlsxrb::Elements::Worksheet.new(name: "S", shapes: [shape])])
    end
    assert_raises(ArgumentError) { Xlsxrb.write(workbook_with.call(:sys_dash)) }
    assert_includes(Xlsxrb::Ooxml::ZipReader.new(StringIO.new(Xlsxrb.write(workbook_with.call("futureDash")))).read_entry("xl/drawings/drawing1.xml"),
                    '<a:prstDash val="futureDash"/>')
  end

  # Rule 1: a value spells out the word that OOXML shortens, in what the builders take and in what a workbook holds.
  def test_adr_0040_a_value_spells_out_the_word_that_ooxml_shortens
    given = %i[number count_numbers variance standard_deviation_p variance_p position mid_category polynomial moving_average standard_error fixed_value].to_h { |name| [name, name] }
    definition = lambda do |v|
      lambda do |w|
        w.sheet("S") do |s|
          s.row(%w[Region Qty Price])
          3.times { |i| s.row(["r#{i}", i + 1, i * 2.5]) }
          s.conditional_format("B2:B4", type: :color_scale, color_scale: { colors: %w[FF0000 00FF00 0000FF], thresholds: [{ type: :min }, { type: v[:number], value: 2 }, { type: :max }] })
          s.conditional_format("C2:C4") { |cf| cf.type = :data_bar and cf.data_bar = { thresholds: [{ type: v[:number], value: 0 }, { type: :max }], color: "FF0000" } }
          s.table("A1:C4", name: "Sales", columns: [{ name: "Region" }, { name: "Qty", totals_row_function: v[:count_numbers] }, { name: "Price", totals_row_function: v[:variance] }])
          s.pivot_table("A1:C4", row_fields: [0], destination: "H1", field_names: %w[Region Qty Price],
                                 data_fields: [{ field: 1, subtotal: v[:standard_deviation_p] }, { field: 2, subtotal: v[:variance_p] }, { field: 2, subtotal: v[:count_numbers] }])
          s.chart(:of_pie, split_type: v[:position], series: [{ categories: "S!$A$2:$A$4", values: "S!$B$2:$B$4" }])
          s.chart(:scatter) do |c|
            c.value_axis = { cross_between: v[:mid_category] }
            c.series(categories: "S!$B$2:$B$4", values: "S!$C$2:$C$4", trendlines: [{ type: v[:polynomial], order: 2 }, { type: v[:moving_average], period: 2 }],
                     error_bars: [{ direction: :x, value_type: v[:standard_error] }, { direction: :y, value_type: v[:fixed_value], value: 1 }])
          end
        end
      end
    end
    held = lambda do |workbook|
      sheet = workbook.sheet("S")
      series = sheet.charts.last.series.first
      [sheet.conditional_formats.map { |format| (format.color_scale || format.data_bar).thresholds.map(&:type) },
       sheet.tables.first.columns.map(&:totals_row_function), sheet.pivot_tables.first.data_fields.map(&:subtotal),
       sheet.charts.first.split_type, sheet.charts.last.value_axis.cross_between,
       series.trendlines.map(&:type), series.error_bars.map(&:value_type)]
    end
    values = [[%i[min number max], %i[number max]], [nil, :count_numbers, :variance], %i[standard_deviation_p variance_p count_numbers], :position, :mid_category,
              %i[polynomial moving_average], %i[standard_error fixed_value]]
    writes = [->(dsl) { Xlsxrb.write(Xlsxrb.build(&dsl)) }, ->(dsl) { Xlsxrb.write(&dsl) }]
    warnings = capture_warnings do
      assert_equal(values, held.call(Xlsxrb.build(&definition.call(given))))
      writes.each do |write|
        loaded = Xlsxrb.load(StringIO.new(write.call(definition.call(given))))
        assert_equal(values, held.call(loaded))
        Xlsxrb.write(loaded)
      end
    end
    # Under RBS runtime checks the caller the library asks about is their wrapper, so its own calls warn.
    assert_equal("", warnings) unless defined?(RBS::Test)

    # Rule 6: the message for the Symbol of the 0.3 series, and for the token, names the Symbol to use.
    { number: [:num, "num"], count_numbers: [:count_nums, "countNums"], variance: [:var, "var"], standard_deviation_p: [:std_devp, "stdDevp"], variance_p: [:varp, "varp"],
      position: [:pos, "pos"], mid_category: [:mid_cat, "midCat"], polynomial: [:poly, "poly"], moving_average: [:moving_avg, "movingAvg"],
      standard_error: [:std_err, "stdErr"], fixed_value: [:fixed_val, "fixedVal"] }.each do |name, others|
      others.product(writes).each do |other, write|
        error = assert_raises(ArgumentError, other.inspect) { write.call(definition.call(given.merge(name => other))) }
        assert_match(/\AInvalid .*: #{Regexp.escape(other.inspect)} \(expected a canonical Symbol such as .*\); did you mean #{name.inspect}\?\z/, error.message)
      end
    end
  end

  def test_adr_0025_and_0026_workbook_view_calc_properties_and_sheet_reference_symmetry
    unless defined?(RBS::Test)
      assert_raises(ArgumentError) { Xlsxrb::Elements::WorkbookProperties.new(active_sheet: 0) }
      assert_raises(ArgumentError) { Xlsxrb::Elements::WorkbookProperties.new(first_sheet: 0) }
      assert_raises(ArgumentError) { Xlsxrb::Elements::WorkbookProperties.new(show_sheet_tabs: false) }
      assert_raises(ArgumentError) { Xlsxrb::Elements::WorkbookProperties.new(tab_ratio: 500) }
      assert_raises(ArgumentError) { Xlsxrb::Elements::WorkbookProperties.new(full_calculation_on_load: true) }
    end

    built_default = Xlsxrb.build do |b|
      b.sheet("One") { |s| s.row([1]) }
      b.sheet("Two") { |s| s.row([2]) }
      unless defined?(RBS::Test)
        %i[active_sheet first_sheet show_sheet_tabs tab_ratio full_calculation_on_load].each do |moved_key|
          assert_raises(ArgumentError) { b.workbook_properties(moved_key => 0) }
        end
      end
    end
    assert_nil(built_default.active_sheet_index)
    assert_equal("One", built_default.active_sheet&.name)
    assert_nil(built_default.first_sheet_index)
    assert_equal("One", built_default.first_sheet&.name)

    built_explicit = Xlsxrb.build do |b|
      b.sheet("Alpha") { |s| s.row([1]) }
      b.sheet("Beta") { |s| s.row([2]) }
      b.workbook_view(active_sheet_index: 1, first_sheet_index: 1, show_sheet_tabs: false, tab_ratio: 450)
      b.calculation_properties(full_calculation_on_load: true)
    end
    [built_explicit, Xlsxrb.load(StringIO.new(Xlsxrb.write(built_explicit)))].each do |wb|
      assert_equal(1, wb.active_sheet_index)
      assert_equal("Beta", wb.active_sheet&.name)
      assert_instance_of(Xlsxrb::Elements::Worksheet, wb.active_sheet)
      assert_equal(1, wb.first_sheet_index)
      assert_equal("Beta", wb.first_sheet&.name)
      assert_instance_of(Xlsxrb::Elements::Worksheet, wb.first_sheet)
      assert_false(wb.show_sheet_tabs?)
      assert_equal(450, wb.tab_ratio)
      assert_true(wb.full_calculation_on_load?)
      assert_instance_of(Xlsxrb::Elements::WorkbookView, wb.workbook_view)
      assert_instance_of(Xlsxrb::Elements::CalculationProperties, wb.calculation_properties)
    end
  end

  def test_adr_0027_facade_only_value_object_constructors
    value_object_methods = %i[formula array_formula shared_formula rich_text cell_error]

    [Xlsxrb::WorkbookBuilder, Xlsxrb::StreamWriter, Xlsxrb::WorksheetBuilder, Xlsxrb::StreamWriter::WorksheetProxy].each do |klass|
      assert_empty(value_object_methods & klass.public_instance_methods(false), "#{klass} must not expose stateless value-object delegators")
    end

    value_object_methods.each do |meth|
      assert_respond_to(Xlsxrb, meth)
    end
  end

  def test_adr_0028_domain_ownership_governs_api_layer_placement
    print_methods = %i[print_area print_area= print_titles print_titles=]

    [Xlsxrb::WorkbookBuilder, Xlsxrb::StreamWriter].each do |klass|
      assert_empty(print_methods & klass.public_instance_methods(false), "#{klass} must not expose worksheet-scoped print settings")
    end

    [Xlsxrb::WorksheetBuilder, Xlsxrb::StreamWriter::WorksheetProxy].each do |klass|
      assert_empty(print_methods - klass.public_instance_methods(false), "#{klass} must expose canonical sheet print methods")
    end
  end

  def test_builder_canonical_aliases_removed_and_sheet_calc_properties_aligned
    [Xlsxrb::WorkbookBuilder, Xlsxrb::StreamWriter].each do |klass|
      methods = klass.public_instance_methods(false)
      assert_empty(%i[properties repeat_rows repeat_columns] & methods, "#{klass} must not expose removed duplicate methods")
    end

    [Xlsxrb::WorksheetBuilder, Xlsxrb::StreamWriter::WorksheetProxy].each do |klass|
      methods = klass.public_instance_methods(false)
      assert_empty(%i[repeat_rows repeat_columns] & methods, "#{klass} must not expose removed repeat aliases")
      assert_empty(%i[sheet_calculation_properties sheet_calculation_properties=] - methods, "#{klass} must expose canonical sheet_calculation_properties methods")
    end

    mem_wb = Xlsxrb.build do |b|
      b.sheet("S") do |s|
        s.sheet_calculation_properties(full_calculation_on_load: true)
        assert_true(s.sheet_calculation_properties.full_calculation_on_load?)
        s.sheet_calculation_properties = Xlsxrb::Elements::SheetCalculationProperties.new(full_calculation_on_load: true)
        unless defined?(RBS::Test)
          assert_raises(ArgumentError) { s.sheet_calculation_properties(__unknown__: true) }
          assert_raises(ArgumentError) { s.sheet_calculation_properties = { __unknown__: true } }
        end
        s.row([Xlsxrb.formula("1+1", cached_value: 2)])
      end
    end
    assert_true(mem_wb.sheet(0).full_calculation_on_load?)

    io = StringIO.new
    Xlsxrb.write(io) do |w|
      w.sheet("S") do |s|
        s.sheet_calculation_properties(full_calculation_on_load: true)
        assert_true(s.sheet_calculation_properties.full_calculation_on_load?)
        s.sheet_calculation_properties = Xlsxrb::Elements::SheetCalculationProperties.new(full_calculation_on_load: true)
        unless defined?(RBS::Test)
          assert_raises(ArgumentError) { s.sheet_calculation_properties(__unknown__: true) }
          assert_raises(ArgumentError) { s.sheet_calculation_properties = { __unknown__: true } }
        end
        s.row([Xlsxrb.formula("1+1", cached_value: 2)])
      end
    end
    stream_wb = Xlsxrb.load(StringIO.new(io.string))
    assert_true(stream_wb.sheet(0).full_calculation_on_load?)
  end

  def test_adr_0029_positive_intent_naming_for_inverted_ooxml_flags
    sp_default = Xlsxrb::Elements::SheetProtection.new(sheet: true)
    assert_true(sp_default.sheet?)
    assert_true(sp_default.allow_objects?)
    assert_true(sp_default.allow_scenarios?)
    assert_true(sp_default.allow_select_locked_cells?)
    assert_true(sp_default.allow_select_unlocked_cells?)
    assert_false(sp_default.allow_format_cells?)
    assert_false(sp_default.allow_sort?)
    assert_false(sp_default.allow_auto_filter?)

    unless defined?(RBS::Test)
      %i[sort format_cells objects scenarios select_locked_cells].each do |legacy_key|
        assert_raises(ArgumentError) { Xlsxrb::Elements::SheetProtection.new(legacy_key => true) }
        assert_raises(ArgumentError) do
          Xlsxrb.build { |b| b.sheet("S") { |s| s.sheet_protection(legacy_key => true) } }
        end
        assert_raises(ArgumentError) do
          Xlsxrb.write(StringIO.new) { |w| w.sheet("S") { |s| s.sheet_protection(legacy_key => true) } }
        end
      end
    end

    wb = Xlsxrb.build do |b|
      b.sheet("S") do |s|
        s.sheet_protection(sheet: true, allow_sort: true, allow_select_locked_cells: false)
        s.row([1])
      end
    end
    build_bytes = Xlsxrb.write(wb)
    loaded_build = Xlsxrb.load(StringIO.new(build_bytes)).sheet(0).sheet_protection
    assert_true(loaded_build.allow_sort?)
    assert_false(loaded_build.allow_select_locked_cells?)
    assert_true(loaded_build.allow_objects?)
    assert_false(loaded_build.allow_format_cells?)

    stream_io = StringIO.new
    Xlsxrb.write(stream_io) do |w|
      w.sheet("S") do |s|
        s.sheet_protection(sheet: true, allow_sort: true, allow_select_locked_cells: false)
        s.row([1])
      end
    end
    loaded_stream = Xlsxrb.load(StringIO.new(stream_io.string)).sheet(0).sheet_protection
    assert_true(loaded_stream.allow_sort?)
    assert_false(loaded_stream.allow_select_locked_cells?)
    assert_true(loaded_stream.allow_objects?)
    assert_false(loaded_stream.allow_format_cells?)
  end

  def test_adr_0030_ecma376_default_true_boolean_predicates
    default_true_cases = [
      [Xlsxrb::Elements::SheetView, %i[show_grid_lines? show_row_column_headers? show_zeros? show_ruler? show_outline_symbols? default_grid_color? show_white_space?]],
      [Xlsxrb::Elements::SheetProperties, %i[published? enable_format_conditions_calculation? summary_below? summary_right? show_outline_symbols? auto_page_breaks?]],
      [Xlsxrb::Elements::HeaderFooter, %i[scale_with_document? align_with_margins?]],
      [Xlsxrb::Elements::PrintOptions, %i[grid_lines_set?]],
      [Xlsxrb::Elements::PageSetup, %i[use_printer_defaults?]],
      [Xlsxrb::Elements::PivotTable, %i[row_grand_totals? column_grand_totals?]],
      [Xlsxrb::Elements::CellProtection, %i[locked?]],
      [Xlsxrb::Elements::WorkbookView, %i[show_sheet_tabs?]],
      [Xlsxrb::Elements::Border, %i[outline?]]
    ]

    default_true_cases.each do |klass, predicates|
      empty_inst = klass.new
      empty_hash = empty_inst.to_h
      predicates.each do |pred|
        assert_true(empty_inst.public_send(pred), "#{klass}.new##{pred} must default to true")
        attr = pred.to_s.delete_suffix("?").to_sym
        assert_false(empty_hash.key?(attr), "#{klass}.new#to_h must omit unset :#{attr}")
        explicit_false = klass.new(attr => false)
        assert_false(explicit_false.public_send(pred), "#{klass}.new(#{attr}: false)##{pred} must be false")
      end
    end

    assert_true(Xlsxrb::Elements::FilterColumn.new.show_button?)
    assert_false(Xlsxrb::Elements::FilterColumn.new(show_button: false).show_button?)

    assert_false(Xlsxrb::Elements::ConditionalFormat.new(type: :cell_is).above_average?)
    assert_true(Xlsxrb::Elements::ConditionalFormat.new(type: :above_average).above_average?)
    assert_false(Xlsxrb::Elements::ConditionalFormat.new(type: :above_average, above_average: false).above_average?)

    bytes = Xlsxrb.write(Xlsxrb.build do |b|
      b.sheet("S") do |s|
        s.row([1, 2, 3])
        s.conditional_format("A1:A3", type: :above_average, above_average: true, bold: true)
      end
    end)
    loaded_ws = Xlsxrb.load(StringIO.new(bytes)).sheet(0)
    assert_true(loaded_ws.sheet_view.show_grid_lines?)
    assert_true(loaded_ws.conditional_formats.first.above_average?)
  end

  def test_adr_0032_and_0040_conditional_format_color_and_cfvo_parity
    built = Xlsxrb.build do |b|
      b.sheet("S") do |s|
        s.row([1, 2, 3])
        s.conditional_format("A1:A3", type: :color_scale, color_scale: { thresholds: [{ type: :min }, { type: :max }], colors: %w[FF0000 00FF00] })
        s.conditional_format("B1:B3", type: :data_bar, data_bar: { thresholds: [{ type: :min }, { type: :max }], color: "0000FF" })
        s.conditional_format("C1:C3", type: :icon_set, icon_set: { icon_style: :three_arrows, thresholds: [{ type: :percent, value: 0 }, { type: :percent, value: 33 }, { type: :percent, value: 67 }] })
      end
    end
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(built)))

    built_cfs = built.sheet("S").conditional_formats
    loaded_cfs = loaded.sheet("S").conditional_formats
    assert_equal(built_cfs, loaded_cfs)
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), loaded_cfs[0].color_scale.colors[0])
    assert_equal(:min, loaded_cfs[0].color_scale.thresholds[0].type)
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FF0000FF"), loaded_cfs[1].data_bar.color)
    assert_equal("0", loaded_cfs[2].icon_set.thresholds[0].value)
    assert_raises(ArgumentError) do
      Xlsxrb.build do |b|
        b.sheet("S") { |s| s.conditional_format("A1:A2", type: :color_scale, color_scale: { thresholds: [{ type: "min" }, { type: :max }], colors: %w[FF0000 00FF00] }) }
      end
    end
  end

  def test_adr_0009_and_0011_constants_and_utf16_limits
    assert_equal(1, Xlsxrb::DEFAULT_COMPRESSION_LEVEL, "ADR 0009: DEFAULT_COMPRESSION_LEVEL must be 1 (Zlib::BEST_SPEED)")
    assert_equal(31, Xlsxrb::DslHelpers::MAX_SHEET_NAME_LENGTH, "ADR 0011: MAX_SHEET_NAME_LENGTH must be 31 UTF-16 code units")
    assert_equal(32_767, Xlsxrb::DslHelpers::MAX_CELL_TEXT_LENGTH, "ADR 0011: MAX_CELL_TEXT_LENGTH must be 32,767 UTF-16 code units")

    emoji = "\u{1F600}"
    sanitized = Xlsxrb.sanitize_sheet_name(emoji * 20)
    assert_equal(15, sanitized.length)
    assert_operator(Xlsxrb::Ooxml::Utils.utf16_length(sanitized), :<=, 31)

    truncated = Xlsxrb::DslHelpers.truncate_cell_text(emoji * 20_000)
    assert_operator(Xlsxrb::Ooxml::Utils.utf16_length(truncated), :<=, 32_767)
    assert_true(truncated.valid_encoding?)
  end

  def test_all_api_public_declarations_have_yard_descriptions
    missing = []
    Dir.glob(File.join(SIG_DIR, "**", "*.rbs")).each do |path|
      _, _, decls = RBS::Parser.parse_signature(File.read(path, encoding: Encoding::UTF_8))
      walk_rbs_decls(decls, []) do |label, comment_str|
        next unless comment_str.include?("@api public")

        prose_lines = comment_str.lines.map(&:strip).reject { |line| line.empty? || line.start_with?("@", ":") }
        missing << "#{label} (#{File.basename(path)})" if prose_lines.empty?
      end
    end

    assert_empty(missing, "@api public declarations missing YARD prose description: #{missing.inspect}")
  end

  def test_adr_0035_row_iteration_options_are_arguments_of_the_iteration
    omit "Reads method parameters, which RBS runtime checks wrap" if defined?(RBS::Test)

    options = %i[trim_empty_rows pad_empty_rows pad_empty_cells]
    keywords = ->(klass, name) { klass.instance_method(name).parameters.filter_map { |type, keyword| keyword if type == :key } }
    [Xlsxrb::Elements::Worksheet, Xlsxrb::StreamSheet].each do |klass|
      %i[each each_row each_cell].each { |name| assert_equal(options, keywords.call(klass, name), "#{klass}##{name}") }
      assert_equal([:type_cast, *options], keywords.call(klass, :each_row_values), klass.name)
    end

    bytes = Xlsxrb.write do |w|
      w.sheet("S") do |s|
        s.skip_rows(1)
        s.row([nil, "a"])
        s.row([nil, ""])
      end
    end
    sheet = Xlsxrb.load(StringIO.new(bytes)).sheet(0)
    # Without options a worksheet yields the rows it holds.
    assert_equal([sheet.rows, sheet.rows], [sheet.to_a, sheet.each_row.to_a])
    assert_equal(sheet.rows.flat_map(&:cells), sheet.each_cell.to_a)

    read = ->(target, **given) { target.each_row(**given).map { |row| [row.index, row.cells.map(&:value)] } }
    given = { trim_empty_rows: true, pad_empty_rows: true, pad_empty_cells: true }
    assert_equal([[0, []], [1, [nil, "a"]]], read.call(sheet, **given))
    Xlsxrb.read(StringIO.new(bytes)) { |streamed| assert_equal(read.call(sheet, **given), read.call(streamed, **given)) }

    # The options are accepted only on the iteration methods; entry points, Worksheet, and predicates no longer expose them (ADR 0035).
    options.each do |name|
      unless defined?(RBS::Test)
        assert_raise(ArgumentError, "Xlsxrb.load #{name}") { Xlsxrb.load(StringIO.new(bytes), name => true) }
        assert_raise(ArgumentError, "Xlsxrb.read #{name}") { Xlsxrb.read(StringIO.new(bytes), name => true) { |streamed| streamed } }
        assert_raise(ArgumentError, "Worksheet.new #{name}") { Xlsxrb::Elements::Worksheet.new(name: "S", name => true) }
        assert_raise(ArgumentError, "Worksheet#with #{name}") { sheet.with(name => true) }
      end
      assert_false(sheet.respond_to?(:"#{name}?"), "Worksheet##{name}?")
      Xlsxrb.read(StringIO.new(bytes)) do |streamed|
        assert_false(streamed.respond_to?(:"#{name}?"), "StreamSheet##{name}?")
        assert_false(streamed.each_row.first.respond_to?(:"#{name}?"), "StreamRow##{name}?") if name == :pad_empty_cells
      end
      assert_not_include(sheet.to_h, name)
      assert_not_include(sheet.deconstruct_keys(nil), name)
    end
  end

  def test_adr_0036_date_and_time_conversion_is_chosen_where_a_value_is_read
    dsl = lambda do |w|
      w.style(:date, number_format: "yyyy-mm-dd")
      w.style(:time, number_format: "yyyy-mm-dd hh:mm:ss")
      w.sheet("S") { |s| s.row([Date.new(2026, 4, 1), Time.utc(2026, 4, 1, 12, 0, 0), 1.5, "text"], cell_styles: [:date, :time, nil, nil]) }
    end
    serials = [46_113, 46_113.5, 1.5, "text"]
    typed = [Date.new(2026, 4, 1), Time.utc(2026, 4, 1, 12, 0, 0), 1.5, "text"]
    built = Xlsxrb.build(&dsl).sheet(0)
    bytes = Xlsxrb.write(&dsl)
    loaded = Xlsxrb.load(StringIO.new(bytes)).sheet(0)

    # Each call returns the same from a loaded and a streamed sheet, whichever of them is made first.
    read = lambda do |sheet|
      [sheet.each_row.flat_map { |row| row.cells.map(&:value) }, sheet.each_row.flat_map(&:values), sheet.each_row_values.to_a.flatten,
       sheet.each_row.flat_map { |row| row.cells.map(&:typed_value) }, sheet.each_row.flat_map { |row| row.values(type_cast: true) }, sheet.each_row_values(type_cast: true).to_a.flatten,
       sheet.each_row.flat_map { |row| [row.values(type_cast: true), row.cells.map(&:value), row.values(type_cast: false)] }]
    end
    expected = [serials, serials, serials, typed, typed, typed, [typed, serials, serials]]
    assert_equal(expected, read.call(loaded))
    Xlsxrb.read(StringIO.new(bytes)) { |streamed| assert_equal(expected, read.call(streamed)) }
    assert_equal(loaded, Xlsxrb.load(StringIO.new(bytes)).sheet(0))
    # A built sheet returns what a loaded one does (rule 1).
    assert_equal(expected, read.call(built))

    # type_cast: is no longer accepted on entry points, and StreamSheet no longer exposes type_cast? (ADR 0036).
    unless defined?(RBS::Test)
      [true, false].each do |flag|
        assert_raise(ArgumentError, "Xlsxrb.load type_cast: #{flag}") { Xlsxrb.load(StringIO.new(bytes), type_cast: flag) }
        assert_raise(ArgumentError, "Xlsxrb.read type_cast: #{flag}") { Xlsxrb.read(StringIO.new(bytes), type_cast: flag) { |streamed| streamed } }
      end
    end
    Xlsxrb.read(StringIO.new(bytes)) { |streamed| assert_false(streamed.respond_to?(:type_cast?)) }
  end

  def test_adr_0036_built_cells_hold_the_serial_numbers_of_loaded_cells
    time_like = Class.new do
      def is_a?(klass) = klass == Time || super
      { year: 2026, month: 4, day: 1, hour: 6, min: 0, sec: 0, utc_offset: 0 }.each { |name, value| define_method(name) { value } }
    end.new
    describe = lambda do |workbook|
      workbook.sheet(0).rows.map do |row|
        row.cells.map { |cell| [cell.value, cell.raw_value, cell.typed_value, cell.date1904?, cell.formula&.cached_value] }
      end
    end

    [[false, 46_113], [true, 44_651]].each do |date1904, day|
      rows = lambda do |s|
        s.row([Date.new(2026, 4, 1), Time.utc(2026, 4, 1, 12), DateTime.new(2026, 4, 1, 18), Time.utc(2026, 4, 1), 1.5, "text"])
        s.row([Xlsxrb.formula("TODAY()", cached_value: Date.new(2026, 4, 1)), Xlsxrb.formula("NOW()", cached_value: Time.utc(2026, 4, 1, 12)),
               Xlsxrb.formula("NOW()", cached_value: DateTime.new(2026, 4, 1, 18)), Xlsxrb.formula("NOW()", cached_value: time_like),
               Xlsxrb.formula("1+1"), Xlsxrb.formula("1+2", cached_value: 3), Xlsxrb.formula('"a"', cached_value: "a")])
        # Without a style of the workbook, the cells are made on another path.
        s.row([Date.new(2026, 4, 1), Xlsxrb.formula("1+1")], cell_styles: [0, 0])
      end
      expected = [
        [[day, day.to_s, Date.new(2026, 4, 1), date1904, nil], [day + 0.5, "#{day}.5", Time.utc(2026, 4, 1, 12), date1904, nil],
         [day + 0.75, "#{day}.75", Time.utc(2026, 4, 1, 18), date1904, nil], [day.to_f, "#{day}.0", Time.utc(2026, 4, 1), date1904, nil],
         [1.5, "1.5", 1.5, date1904, nil], ["text", "text", "text", date1904, nil]],
        [[day, day.to_s, Date.new(2026, 4, 1), date1904, day], [day + 0.5, "#{day}.5", Time.utc(2026, 4, 1, 12), date1904, day + 0.5],
         [day + 0.75, "#{day}.75", Time.utc(2026, 4, 1, 18), date1904, day + 0.75], [day + 0.25, "#{day}.25", Time.utc(2026, 4, 1, 6), date1904, day + 0.25], [0, "0", 0, date1904, 0], [3, "3", 3, date1904, 3], ["a", "a", "a", date1904, "a"]],
        [[day, day.to_s, day, date1904, nil], [0, "0", 0, date1904, 0]]
      ]

      # The date system converts the rows whether it is set before or after them.
      before = Xlsxrb.build do |w|
        w.workbook_properties(date1904: date1904)
        w.sheet("S", &rows)
      end
      after = Xlsxrb.build do |w|
        w.sheet("S", &rows)
        w.workbook_properties(date1904: date1904)
      end
      [before, after].each do |built|
        loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(built)))
        assert_equal(expected, describe.call(built), "built, date1904: #{date1904}")
        assert_equal(expected, describe.call(loaded), "loaded, date1904: #{date1904}")
        assert_equal(loaded.sheet(0).rows.map(&:cells), built.sheet(0).rows.map(&:cells))
        # A serial number is a Float where the file holds a fraction, on both sides.
        assert_equal(describe.call(loaded).flatten.map(&:class), describe.call(built).flatten.map(&:class))
      end

      plain = Xlsxrb.build do |w|
        w.workbook_properties(date1904: date1904)
        w.sheet("S") { |s| s.row([Date.new(2026, 4, 1), Xlsxrb.formula("1+1"), Xlsxrb.formula("0/0", cached_value: Float::NAN)], cell_styles: [0, nil, nil]) }
      end
      assert_equal([[day, day.to_s, day, date1904, nil], [0, "0", 0, date1904, 0]], describe.call(plain).first.first(2))
      assert_equal([false, date1904], [plain.sheet(0)[0, 2].valid?, plain.sheet(0)[0, 2].date1904?])
    end

    # A formula keeps its object when the file stores its cached value as it is.
    formula = Xlsxrb.formula("1+2", cached_value: 3)
    assert_same(formula, Xlsxrb.build { |w| w.sheet("S") { |s| s.row([formula]) } }.sheet(0)[0, 0].formula)

    # A date without a serial number in the date system of the workbook stops the build.
    error = assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.row([Date.new(1899, 12, 30)]) } } }
    assert_equal("Date is before the 1900 date system epoch (1899-12-31) (cell A1)", error.message)
  end

  def test_adr_0037_structured_attributes_of_elements_are_value_objects
    sides = %i[left right top bottom diagonal start end vertical horizontal]
    dsl = lambda do |w|
      w.style(:boxed, border: sides.to_h { |side| [side, { style: :medium_dashed, color: "FF0000" }] })
      w.sheet("S") { |s| s.row(["x"], cell_styles: [:boxed]) }
    end
    side = Xlsxrb::Elements::BorderSide.new(style: :medium_dashed, color: Xlsxrb::Elements::Color.new(rgb: "FFFF0000"))
    built = Xlsxrb.build(&dsl).styles.borders.last
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(&dsl))).styles.borders.last
    [built, loaded].each do |border|
      assert_equal([side] * sides.size, sides.map { |name| border.public_send(name) })
      assert_true(border.left.frozen?)
      # A side is given as a Hash by to_h, in the form the constructor takes.
      assert_equal({ style: :medium_dashed, color: { rgb: "FFFF0000" } }, border.to_h.fetch(:left))
      assert_equal(border, Xlsxrb::Elements::Border.new(**border.to_h))
    end
    assert_equal(built, loaded)
    assert_equal(side, side.with(style: :medium_dashed))
    assert_equal({ style: :medium_dashed }, side.deconstruct_keys([:style]))

    assert_raise(ArgumentError) { Xlsxrb::Elements::Border.new(left: { style: :thin, width: 1 }) }
    assert_raise(ArgumentError) { Xlsxrb::Elements::BorderSide.new(width: 1) }
  end

  # Builds and loads the workbook of +dsl+, and checks that +read+ gives +expected+ from both,
  # that to_h of +holder+ gives the part under +key+ as a Hash, and that the holder made from
  # its to_h is equal (rules 1, 4, and 5).
  def assert_adr_0037_part(expected, key, dsl, holder:, read:)
    built, loaded = [Xlsxrb.build(&dsl), Xlsxrb.load(StringIO.new(Xlsxrb.write(&dsl)))].map do |workbook|
      element = holder.call(workbook)
      part = read.call(element)
      assert_equal(expected, part)
      assert_true(part.frozen?)
      as_hash = element.to_h.fetch(key)
      assert_true(as_hash.is_a?(Array) ? as_hash.all?(Hash) : as_hash.is_a?(Hash), "to_h gives #{as_hash.inspect}")
      assert_equal(element, element.class.new(**element.to_h))
      part
    end
    assert_equal(built, loaded)
    assert_true(built.eql?(loaded))
    assert_equal(built.hash, loaded.hash)
  end

  def test_adr_0037_the_conditions_of_a_sort_state_are_value_objects
    dsl = lambda do |w|
      w.sheet("S") do |s|
        s.row(%w[a b c])
        s.row([1, 2, 3])
        s.conditional_format("E1", type: :duplicate_values, bold: true)
        s.sort_state("A1:C3", [{ ref: "A1:C1", descending: true }, { ref: "A2:C2", descending: false, sort_by: :icon, icon_set: :three_arrows, icon_id: 1 },
                               { ref: "A3:C3", sort_by: :cell_color, differential_format_id: 0, custom_list: "x,y" }], column_sort: true, case_sensitive: false)
      end
    end
    condition = Xlsxrb::Elements::SortCondition
    conditions = [condition.new(ref: "A1:C1", descending: true), condition.new(ref: "A2:C2", sort_by: :icon, icon_set: :three_arrows, icon_id: 1),
                  condition.new(ref: "A3:C3", sort_by: :cell_color, differential_format_id: 0, custom_list: "x,y")]
    holder = ->(workbook) { workbook.sheet(0).sort_state }
    assert_adr_0037_part(conditions, :conditions, dsl, holder: holder, read: lambda(&:conditions))
    # Whether the sort orders columns, and what a condition orders by, is kept by a built sheet, a loaded one, and a streamed one.
    states = [Xlsxrb.build(&dsl), Xlsxrb.load(StringIO.new(Xlsxrb.write(&dsl)))].map(&holder)
    Xlsxrb.read(StringIO.new(Xlsxrb.write(&dsl))) { |sheet| states << sheet.sort_state }
    assert_equal([[nil, :icon, :cell_color]] * 3, states.map { |state| state.conditions.map(&:sort_by) })
    assert_equal([[true, false]] * 3, states.map { |state| [state.column_sort?, state.case_sensitive?] })
    assert_equal(1, states.uniq.size)

    # A condition with an unknown key raises where it is given, in both modes.
    [Xlsxrb.method(:build), Xlsxrb.method(:write)].each do |entry|
      assert_raise(ArgumentError) { entry.call { |w| w.sheet("S") { |s| s.sort_state("A1:B2", [{ col_id: 0 }]) } } }
      assert_raise(ArgumentError) { entry.call { |w| w.sheet("S") { |s| s.sort_state = { ref: "A1:B2", conditions: [{ col_id: 0 }] } } } }
    end
  end

  def test_adr_0037_the_gradient_of_a_fill_is_a_value_object
    dsl = lambda do |w|
      w.style(:fade) { |st| st.fill_gradient(type: :linear, degree: 45, stops: [{ position: 0, color: "FFFFFFFF" }, { position: 1, color: { theme: 4, tint: -0.5 } }]) }
      w.style(:plain) { |st| st.fill_gradient(degree: 90, stops: nil) }
      w.sheet("S") { |s| s.row(%w[a b], cell_styles: %i[fade plain]) }
    end
    stop = Xlsxrb::Elements::GradientStop
    fade = Xlsxrb::Elements::GradientFill.new(type: :linear, degree: 45.0, stops: [stop.new(position: 0.0, color: "FFFFFFFF"), stop.new(position: 1.0, color: { theme: 4, tint: -0.5 })])
    plain = Xlsxrb::Elements::GradientFill.new(degree: 90.0)
    [[fade, 0], [plain, 1]].each do |expected, index|
      holder = ->(workbook) { workbook.styles.fills.select(&:gradient).fetch(index) }
      assert_adr_0037_part(expected, :gradient, dsl, holder: holder, read: lambda(&:gradient))
      # The numbers are Floats on a built gradient as on a loaded one, so the two are also eql? and hash alike.
      assert_equal(expected, holder.call(Xlsxrb.load(StringIO.new(Xlsxrb.write(Xlsxrb.build(&dsl))))).gradient)
    end
    assert_equal([Float, Float], [fade.degree.class, fade.stops.first.position.class])
    built = Xlsxrb.build(&dsl).styles.fills.select(&:gradient).first.gradient
    assert_equal([Float, Float], [built.degree.class, built.stops.first.position.class])

    # A stop with an unknown key raises where it is given, in both modes.
    [Xlsxrb.method(:build), Xlsxrb.method(:write)].each do |entry|
      assert_raise(ArgumentError) { entry.call { |w| w.style(:bad) { |st| st.fill_gradient(type: :linear, stops: [{ pos: 0 }]) } } }
    end
  end

  def test_adr_0037_the_data_fields_of_a_pivot_table_are_value_objects
    dsl = lambda do |w|
      w.sheet("S") do |s|
        s.row(%w[Region Year Sales])
        s.row(["N", 2024, 10])
        s.row(["S", 2025, 20])
        s.pivot_table("S!A1:C3", row_fields: ["Region"], column_fields: [1], field_names: %w[Region Year Sales], destination: "F1",
                                 data_fields: [{ field: "Sales", subtotal: :average, number_format_id: 2 }, "Sales",
                                               { field: 2, name: "Share", show_data_as: :percent_of_total, base_field: 0, base_item: 0 }])
      end
    end
    field = Xlsxrb::Elements::PivotDataField
    expected = [field.new(name: "Average of Sales", field: 2, subtotal: :average, number_format_id: 2), field.new(name: "Sum of Sales", field: 2, subtotal: :sum),
                field.new(name: "Share", field: 2, subtotal: :sum, show_data_as: :percent_of_total, base_field: 0, base_item: 0)]
    holder = ->(workbook) { workbook.sheet(0).pivot_tables.first }
    assert_adr_0037_part(expected, :data_fields, dsl, holder: holder, read: lambda(&:data_fields))
    # The fields on the row and column axes are 0-based indexes on a built pivot table as on a loaded one, and -2 is the place of the values.
    tables = [Xlsxrb.build(&dsl), Xlsxrb.load(StringIO.new(Xlsxrb.write(&dsl))), Xlsxrb.load(StringIO.new(Xlsxrb.write(Xlsxrb.build(&dsl))))].map(&holder)
    assert_equal([[[0], [1, -2], expected]] * 3, tables.map { |table| [table.row_fields, table.column_fields, table.data_fields] })

    # A data field with an unknown key raises where it is given, in both modes.
    [Xlsxrb.method(:build), Xlsxrb.method(:write)].each do |entry|
      assert_raise(ArgumentError) { entry.call { |w| w.sheet("S") { |s| s.pivot_table("S!A1:C3", row_fields: [0], data_fields: [{ field: 2, bogus: 1 }]) } } }
    end
  end

  def test_adr_0037_the_legend_of_a_chart_is_a_value_object
    dsl = lambda do |legend|
      lambda do |w|
        w.sheet("S") do |s|
          s.row(%w[a b])
          s.row([1, 2])
          s.chart(:column, series: [{ categories: "S!$A$2:$A$2", values: "S!$B$2:$B$2" }], to_column: 8, to_row: 15, legend: legend)
        end
      end
    end
    given = { position: :top_right, overlay: true, entries: [{ index: 0, delete: true }, { index: 1, font: { bold: true } }],
              layout: { target: :inner, x_mode: :edge, y_mode: :factor, x: 1, y: 0.25, width: 0.5, height: 0.5 },
              line: { color: "0000FF", width: 2, dash: :dash }, fill: { color: "00FF00" }, font: { italic: true } }
    entry = Xlsxrb::Elements::ChartLegendEntry
    expected = Xlsxrb::Elements::ChartLegend.new(
      position: :top_right, overlay: true, entries: [entry.new(index: 0, delete: true), entry.new(index: 1, font: { bold: true })],
      layout: Xlsxrb::Elements::ChartLayout.new(target: :inner, x_mode: :edge, y_mode: :factor, x: 1.0, y: 0.25, width: 0.5, height: 0.5),
      line: Xlsxrb::Elements::DrawingLine.new(color: "0000FF", width: 2.0, dash: :dash), fill: Xlsxrb::Elements::DrawingFill.new(color: "00FF00"), font: { italic: true }
    )
    holder = ->(workbook) { workbook.sheet(0).charts.first }
    assert_adr_0037_part(expected, :legend, dsl.call(given), holder: holder, read: lambda(&:legend))
    assert_adr_0037_part(expected, :legend, dsl.call(expected), holder: holder, read: lambda(&:legend))
    assert_equal(expected, holder.call(Xlsxrb.load(StringIO.new(Xlsxrb.write(Xlsxrb.build(&dsl.call(given)))))).legend)

    # A legend, an entry, or a layout with an unknown key raises where it is given, in both modes.
    [Xlsxrb.method(:build), Xlsxrb.method(:write)].each do |entry_point|
      [{ pos: :top }, { layout: { left: 1 } }, { entries: [{ position: 0 }] }, "bottom"].each do |bad|
        assert_raise(ArgumentError, bad.inspect) { entry_point.call(&dsl.call(bad)) }
        assert_raise(ArgumentError, bad.inspect) { entry_point.call { |w| w.sheet("S") { |s| s.chart(:bar) { |c| c.legend = bad } } } }
      end
      assert_raise(ArgumentError) { entry_point.call { |w| w.sheet("S") { |s| s.chart(:bar) { |c| c.legend(layout: { left: 1 }) } } } }
    end
  end

  def test_adr_0037_the_source_rectangle_of_an_image_is_a_value_object
    png = "\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x02\x00\x00\x00\x90wS\xde".b
    dsl = ->(rect) { ->(w) { w.sheet("S") { |s| s.image(png, source_rect: rect) } } }
    holder = ->(workbook) { workbook.sheet(0).images.first }
    rect = Xlsxrb::Elements::SourceRect.new(top: 10.0, left: 0.0)
    read = lambda(&:source_rect)
    assert_adr_0037_part(rect, :source_rect, dsl.call({ top: 10, left: 0 }), holder: holder, read: read)
    assert_adr_0037_part(rect, :source_rect, dsl.call(rect), holder: holder, read: read)
    # A rectangle without a side is read back as no rectangle, so a built image has none either.
    empty = dsl.call({})
    [Xlsxrb.build(&empty), Xlsxrb.load(StringIO.new(Xlsxrb.write(&empty))), Xlsxrb.load(StringIO.new(Xlsxrb.write(Xlsxrb.build(&empty))))].each do |workbook|
      assert_nil(read.call(holder.call(workbook)))
    end

    # A rectangle with an unknown key, or of another kind, raises where it is given, in both modes.
    [Xlsxrb.method(:build), Xlsxrb.method(:write)].each do |entry|
      assert_raise(ArgumentError) { entry.call(&dsl.call({ l: 1 })) }
      assert_raise(ArgumentError) { entry.call(&dsl.call("A1")) }
    end
  end

  def test_adr_0037_the_number_format_of_a_differential_format_is_a_value_object
    dsl = lambda do |w|
      w.sheet("S") do |s|
        s.row([1, 2])
        s.conditional_format("A1:B1", type: :cell_is, operator: :greater_than, formulas: "1", differential_format: { number_format: { number_format_id: 164, format_code: "0.00" } })
      end
    end
    format = Xlsxrb::Elements::NumberFormat.new(number_format_id: 164, format_code: "0.00")
    assert_adr_0037_part(format, :number_format, dsl, holder: ->(workbook) { workbook.styles.differential_formats.last }, read: lambda(&:number_format))
    assert_equal({ number_format_id: 164, format_code: "0.00" }, format.to_h)

    assert_raise(ArgumentError) { Xlsxrb::Elements::DifferentialFormat.new(number_format: { number_format_id: 164, code: "0.00" }) }
    assert_raise(ArgumentError) { Xlsxrb::Elements::DifferentialFormat.new(number_format: "0.00") } unless defined?(RBS::Test)
  end

  def test_adr_0037_the_font_of_a_rich_text_run_is_a_font_element
    options = {
      bold: true, italic: false, strike: true, outline: false, shadow: true, condense: false, extend: true,
      underline: :double, vertical_align: :superscript, size: 12.5, color: "FF0000", name: "Arial", family: 2, scheme: :minor
    }
    font = Xlsxrb::Elements::Font.new(**options)
    colors = [{ theme: 4, tint: 0.5 }, { theme: 1 }, { indexed: 10 }, { auto: true }]
    text = Xlsxrb.rich_text(["styled", options], "plain", ["empty", {}], *colors.map { |color| ["colored", { color: color }] })
    dsl = ->(w) { w.sheet("S") { |s| s.row([text]) } }
    expected = [font, nil, nil, *colors.map { |color| Xlsxrb::Elements::Font.new(color: Xlsxrb::Elements::Color.new(**color)) }]

    built = Xlsxrb.build(&dsl).sheet(0)["A1"].value
    assert_equal(expected, built.runs.map(&:font))
    assert_true(built.runs[0].font.frozen?)
    files = { build: Xlsxrb.write(Xlsxrb.build(&dsl)), stream: Xlsxrb.write(&dsl), inline: Xlsxrb.write(shared_strings: false, &dsl) }
    files.each do |label, bytes|
      loaded = Xlsxrb.load(StringIO.new(bytes)).sheet(0)["A1"].value
      assert_equal(built, loaded, label)
      assert_equal(expected, loaded.runs.map(&:font), label)
      Xlsxrb.read(StringIO.new(bytes)) { |sheet| sheet.each_row { |row| assert_equal(built, row.cells[0].value, label) } }
    end

    # A font is given as a Hash by to_h, in the form the constructor takes.
    run = built.runs[0]
    assert_equal({ rgb: "FFFF0000" }, run.to_h.fetch(:font).fetch(:color))
    assert_equal(run, Xlsxrb::Elements::RichTextRun.new(**run.to_h))
    assert_raise(ArgumentError) { Xlsxrb::Elements::RichTextRun.new(text: "x", font: { bogus: 1 }) }
  end

  def test_adr_0068_a_part_is_written_with_one_nested_keyword
    png = "\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x02\x00\x00\x00\x90wS\xde".b
    image = ->(**options) { ->(w) { w.sheet("S") { |s| s.image(png, **options) } } }
    helpers = Xlsxrb::DslHelpers
    line = { color: { scheme: :accent1, alpha: 50 }, width: 1.5 }
    # Rules 1, 5, and 8: the line is one keyword, its color holds the opacity, and the keyword takes the value object a holder returns.
    [Xlsxrb.build(&image.call(line: line)), Xlsxrb.load(StringIO.new(Xlsxrb.write(&image.call(line: line))))].each do |workbook|
      images = workbook.sheet(0).images
      assert_equal(Xlsxrb::Elements::DrawingLine.new(**line), images.first.line)
      assert_equal(images, Xlsxrb.build(&image.call(line: images.first.line)).sheet(0).images)
    end
    # Rule 2: the Hash of a part is read in the same way for every holder.
    assert_equal(helpers.drawing_line(line, [:line], "image"), helpers.drawing_line(line, [[:series], :line], "chart"))
    # Rules 3 and 4: none: true takes the place of a color, and a fill has one kind.
    assert_equal({ none: true }, helpers.drawing_line({ none: true }, [:line], "shape"))
    assert_equal({ none: true, width: 12_700, width_points: 1 }, helpers.drawing_line({ none: true, width: 1 }, [:line], "shape"))
    assert_raise(ArgumentError.new("shape line: takes none: true or color:, not both")) { helpers.drawing_line({ none: true, color: "FF0000" }, [:line], "shape") }
    assert_raise(ArgumentError.new("shape fill: takes one of color:, none:, gradient:, and pattern:, not none: and color:")) do
      helpers.drawing_fill({ none: true, color: "FF0000" }, [:fill], "shape")
    end
    [Xlsxrb.method(:build), Xlsxrb.method(:write)].each do |entry|
      # Rule 6: an image has no fill.
      assert_raise(ArgumentError.new("unknown keyword: :fill for image")) { entry.call(&image.call(fill: { color: "FF0000" })) }
      # Rule 7: a key is named by its path.
      assert_raise(ArgumentError.new("unknown keyword: :colour for image line:; did you mean :color?")) { entry.call(&image.call(line: { colour: "FF0000" })) }
      assert_raise(ArgumentError.new("Invalid image line: { width: }: 12700 (expected a number from 0 to 1584, in points)")) { entry.call(&image.call(line: { width: 12_700 })) }
      # Rule 9: a flat keyword is rejected, and the message names the nested one.
      assert_raise(ArgumentError.new("unknown keyword: :line_width for image; use line: { width: } in points")) { entry.call(&image.call(line: { color: "FF0000" }, line_width: 12_700)) }
      # Rule 10: a key that a holder cannot write yet is rejected, not dropped.
      assert_raise(ArgumentError.new("image line: { dash: } is not available for an image yet; its line takes color: and width:")) { entry.call(&image.call(line: { dash: :dash })) }
    end
  end

  def test_adr_0047_a_drawing_number_is_in_points_percent_or_degrees
    helpers = Xlsxrb::DslHelpers
    # Rules 1, 2, and 7: one unit for each kind of quantity, a fraction is taken, and an angle is stored inside a full turn.
    line = helpers.drawing_line({ width: 0.75, color: { scheme: :accent1, alpha: 50 }, join: :miter, miter_limit: 800 }, [:line], "shape")
    assert_equal([9525, 50_000, 800_000], [line[:width], line[:color][:alpha], line[:miter_limit]])
    stops = [{ position: 0, color: "FF0000" }, { position: 100, color: "0000FF" }]
    gradient = helpers.drawing_fill({ gradient: { stops: stops, angle: -90 } }, [:fill], "shape")[:gradient]
    assert_equal([16_200_000, 100_000], [gradient[:angle], gradient[:stops].last[:pos]])
    # Rule 6: a number outside the range of its unit raises at the keyword and names the range and the unit.
    {
      { width: 12_700 } => "Invalid shape line: { width: }: 12700 (expected a number from 0 to 1584, in points)",
      { color: { rgb: "FF0000", alpha: 50_000 } } => "Invalid shape line: { color: { alpha: } }: 50000 (expected a number from 0 to 100, in percent)"
    }.each { |value, message| assert_raise(ArgumentError.new(message)) { helpers.drawing_line(value, [:line], "shape") } }
    error = assert_raise(ArgumentError) { helpers.drawing_fill({ gradient: { stops: stops, angle: 5_400_000 } }, [:fill], "shape") }
    assert_equal("Invalid shape fill: { gradient: { angle: } }: 5400000 (expected a number from -360 to 360, in degrees)", error.message)
    # Rule 2: a value that is read is a Float in the same units.
    read = Xlsxrb::Elements::DrawingLine.from_ooxml(width: 9525, color: { scheme: "accent1", transforms: [{ type: "alpha", val: 50_000 }] }, join: "miter", miter_limit: 800_000)
    assert_equal([0.75, 50.0, 800.0], [read.width, read.color.alpha, read.miter_limit])
    assert_equal(90.0, Xlsxrb::Elements::DrawingGradient.from_ooxml({ angle: 5_400_000 }).angle)
  end

  def test_adr_0048_a_line_a_fill_and_a_color_of_drawingml_are_value_objects
    elements = Xlsxrb::Elements
    line = elements::DrawingLine.new(color: { scheme: :accent1, alpha: 50, transforms: [{ type: :luminance_modulation, value: 75 }] }, width: 1, dash: :system_dash, head_end: { type: :triangle })
    fill = elements::DrawingFill.new(gradient: { stops: [{ position: 0, color: "FF0000" }, { position: 100, color: "0000FF" }], angle: 90 })
    # Rule 2: frozen, shareable, equal by value, with `with`, `to_h`, and pattern matching.
    [line, fill, line.color, fill.gradient, elements::DrawingPattern.new(preset: :light_horizontal)].each do |part|
      assert_true(Ractor.shareable?(part), part.class.name)
      assert_equal(part, part.class.new(**part.to_h))
      assert_same(part, part.with)
    end
    assert_equal(2.0, line.with(width: 2).width)
    matched = case line
              in { color: Xlsxrb::Elements::DrawingColor, width: 1.0 } then true
              end
    assert_true(matched)
    # Rules 3 to 5: members are named as the keys of the nested keyword, in its units and canonical Symbols, and a color holds its opacity and transforms.
    assert_equal(%i[color none width dash custom_dash cap compound alignment join miter_limit head_end tail_end], line.deconstruct_keys(nil).keys)
    assert_equal(%i[color none gradient pattern], fill.deconstruct_keys(nil).keys)
    assert_equal(%i[rgb scheme alpha transforms], line.color.deconstruct_keys(nil).keys)
    assert_equal([:accent1, 50.0, [{ type: :luminance_modulation, value: 75.0 }]], [line.color.scheme, line.color.alpha, line.color.transforms])
    assert_equal([1.0, :system_dash, elements::DrawingLineEnd.new(type: :triangle)], [line.width, line.dash, line.head_end])
    assert_equal("newDash", elements::DrawingLine.new(dash: "newDash").dash)
    # Rule 6: the keyword takes the value object and its to_h alike.
    helpers = Xlsxrb::DslHelpers
    assert_equal(helpers.drawing_line(line.to_h, [:line], "shape"), helpers.drawing_line(line, [:line], "shape"))
    assert_equal(helpers.drawing_fill(fill.to_h, [:fill], "shape"), helpers.drawing_fill(fill, [:fill], "shape"))
    # Rules 7 and 8: no part gives nil, an absent part is the member none, and of two kinds of fill the written one is read.
    assert_nil(elements::DrawingLine.from_ooxml)
    assert_true(elements::DrawingLine.from_ooxml(none: true, width: 12_700).none?)
    assert_equal(elements::DrawingFill.new(color: "FF0000"), elements::DrawingFill.from_ooxml(color: "FF0000", pattern: { preset: "pct5" }))
    # Rule 10: a constructor keeps a number that the keyword rejects.
    assert_equal(5000.0, elements::DrawingLine.new(width: 5000).width)
    # Rule 11: the parts inside have classes of their own, but for a transform of a color, which is a frozen Hash.
    assert_equal(elements::DrawingGradientStop.new(position: 100, color: "0000FF"), fill.gradient.stops.last)
    assert_equal([Hash, true], [line.color.transforms.last.class, line.color.transforms.last.frozen?])
  end

  def test_adr_0048_the_effects_and_the_text_of_a_shape_are_value_objects
    elements = Xlsxrb::Elements
    given = {
      effects: { glow: { radius: 5, color: { scheme: :accent1, alpha: 40 } } }, font: { size: 10.5, bold: true },
      paragraph_properties: { alignment: :center, tab_stops: [{ position: 72 }], bullet: { type: :character, character: "*" } }, text_body: { anchor: :center, autofit: { type: :shape } }
    }
    shape = elements::Shape.new(text: "x", **given)
    classes = { effects: elements::DrawingEffects, font: elements::DrawingFont, paragraph_properties: elements::DrawingParagraph, text_body: elements::DrawingTextBody }
    # Rules 2, 6, and 9: frozen, equal by value, taken back by the keyword, and the same for a loaded shape.
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write { |w| w.sheet("S") { |s| s.shape(text: "x", **given) } })).sheet(0).shapes.first
    classes.each do |name, klass|
      part = shape.public_send(name)
      assert_instance_of(klass, part)
      assert_true(Ractor.shareable?(part), name)
      assert_equal(part, klass.new(**part.to_h))
      assert_equal(shape, shape.with(name => part))
      assert_equal(part, loaded.public_send(name))
    end
    # Rules 3 to 5: members are named as the keys of the nested keyword, in its units and canonical Symbols.
    assert_equal([5.0, 40.0, 10.5, 72.0], [shape.effects.glow.radius, shape.effects.glow.color.alpha, shape.font.size, shape.paragraph_properties.tab_stops.first.position])
    assert_equal(%i[center character center shape], [shape.paragraph_properties.alignment, shape.paragraph_properties.bullet.type, shape.text_body.anchor, shape.text_body.autofit.type])
    # Rule 7: a shape that does not have the part gives nil.
    classes.each_key { |name| assert_nil(elements::Shape.new(text: "x").public_send(name)) }
  end

  def test_adr_documents_have_valid_status_headers
    adr_files = Dir.glob(File.join(ADR_DIR, "[0-9][0-9][0-9][0-9]-*.md"))
    refute_empty(adr_files)

    adr_files.each do |path|
      header = File.read(path, encoding: Encoding::UTF_8).lines.first(10).join
      assert_match(/^(?:\*|-) Status:\s+(Accepted|Proposed|Superseded by .+)\s*$/, header, "Invalid ADR status header in #{File.basename(path)}")
    end
  end

  def test_adr_0010_built_cells_report_the_style_metadata_of_loaded_cells
    metadata = ->(workbook) { workbook.sheet(0).rows.map { |row| row.cells.map { |cell| [cell.to_h[:style], cell.style_index, cell.number_format] } } }

    # Excel does not open a file with an index of a style that is not there, so these are made for other programs.
    built = Xlsxrb.build(strict_excel_mode: false) do |w|
      w.style(:money, number_format: "#,##0.00")
      w.style(:bold, bold: true)
      w.sheet("S") do |s|
        s.style(:percent, number_format: 10)
        s.column(1, column_style: :money)
        s.column(2, column_style: :default)
        s.row([1, 2, 3, 4, 5, 6, 7, nil], cell_styles: [:money, :bold, :default, :none, "none", 1, { number_format: "0.0" }, :percent])
        s.row([1, 2, 3], cell_styles: :bold)
        s.row([1, 2, 3])
        s.row([1, nil, 3], row_style: :money)
        s.row([1, 2], cell_styles: 2)
        s.row([Xlsxrb.formula("1+1", cached_value: 2), Xlsxrb.formula("A1", cached_value: 1)], cell_styles: [:money, 1])
        s.row([1], cell_styles: [99])
      end
    end
    expected = [
      [[nil, 1, "#,##0.00"], [nil, 2, "General"], [nil, 0, "General"], [nil, 0, "General"], [nil, 0, "General"],
       [nil, 1, "#,##0.00"], [nil, 4, "0.0"], [nil, 3, "0.00%"]],
      [[nil, 2, "General"], [nil, 2, "General"], [nil, 2, "General"]],
      [[nil, nil, nil], [nil, 1, "#,##0.00"], [nil, 0, "General"]],
      [[nil, 1, "#,##0.00"], [nil, 1, "#,##0.00"]],
      [[nil, 2, "General"], [nil, 2, "General"]],
      [[nil, 1, "#,##0.00"], [nil, 1, "#,##0.00"]],
      [[nil, 99, nil]]
    ]
    assert_equal(expected, metadata.call(built))
    assert_equal(expected, metadata.call(Xlsxrb.load(StringIO.new(Xlsxrb.write(built)))))

    # A workbook without styles is written with the default cell format alone.
    plain = Xlsxrb.build(strict_excel_mode: false) { |w| w.sheet("S") { |s| s.row([1, 2, 3, 4], cell_styles: [:default, nil, 0, 5]) } }
    expected = [[[nil, 0, "General"], [nil, nil, nil], [nil, 0, "General"], [nil, 5, nil]]]
    assert_equal(expected, metadata.call(plain))
    assert_equal(expected, metadata.call(Xlsxrb.load(StringIO.new(Xlsxrb.write(plain)))))

    # A cell with an error is made by Cell.new, and holds an index in the same way.
    invalid = Xlsxrb.build do |w|
      w.style(:bold, bold: true)
      w.sheet("S") { |s| s.row([Xlsxrb.formula("0/0", cached_value: Float::NAN)] * 2, cell_styles: [1, :default]) }
    end
    cells = invalid.sheet(0).rows.first.cells
    assert_equal([false, false], cells.map(&:valid?))
    assert_equal([[nil, 1, "General"], [nil, 0, "General"]], cells.map { |cell| [cell.to_h[:style], cell.style_index, cell.number_format] })
  end

  def test_adr_0010_built_workbook_matches_loaded_workbook
    built = Xlsxrb.build(&KitchenSinkWorkbook.build_dsl(large_rows: 12))
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(built)))

    %i[
      core_properties app_properties custom_properties workbook_properties
      workbook_view calculation_properties workbook_protection defined_names
    ].each do |attr|
      assert_equal(built.public_send(attr), loaded.public_send(attr), "Workbook##{attr} mismatch between build and load")
    end
    assert_equal(built.styles, loaded.styles, "Workbook#styles mismatch between build and load")

    # Package-level write-time fields are excluded: Shape#id, Chart auto-populated
    # caches/defaults, and PivotTable generated cache metadata.
    sheet_attrs = %i[
      name state sheet_properties sheet_view sheet_format page_margins page_setup
      print_options header_footer sheet_protection freeze_pane split_pane selections
      auto_filter sort_state print_area print_titles outline_properties columns
      merged_cells hyperlinks comments threaded_comments data_validations
      conditional_formats tables sparkline_groups images row_breaks column_breaks
      protected_ranges ignored_errors cell_watches
    ]
    built.sheets.each_with_index do |bs, idx|
      ls = loaded.sheets[idx]
      sheet_attrs.each do |attr|
        assert_equal(bs.public_send(attr), ls.public_send(attr), "Sheet #{bs.name}##{attr} mismatch between build and load")
      end
      assert_equal(bs.shapes.map { |sh| sh.with(id: nil) }, ls.shapes.map { |sh| sh.with(id: nil) }, "Sheet #{bs.name}#shapes mismatch (ignoring write-time id)")
    end

    # Extra features: protection defaults, breaks, split pane, sort_state, sparklines,
    # background/HF images, RichTextRun, CellError, Formula cached_value.
    extra_built = Xlsxrb.build do |w|
      w.sheet("A") do |s|
        s.sheet_properties(tab_color: "FF0000", fit_to_page: true)
        s.sheet_protection(allow_sort: true)
        s.row_break(5)
        s.column_break(2)
        s.split_pane(x_split: 1000, y_split: 2000)
        s.auto_filter = "A1:B3"
        s.sort_state("A1:B3", [{ ref: "A1:A3" }])
        s.sparkline_group(type: :line, sparklines: [{ formula: "A!A1:C1", sqref: "D1" }])
        s.background_image = KitchenSinkWorkbook::MINIMAL_PNG
        s.header_footer_image(KitchenSinkWorkbook::MINIMAL_PNG, position: :left_header)
        s.row([1, 2, 3])
        s.row([Xlsxrb.formula("1+2", cached_value: 3), Xlsxrb.rich_text({ text: "a", font: { bold: true } }, { text: "b" }), Xlsxrb.cell_error("#N/A")])
      end
    end
    extra_loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(extra_built)))
    eb = extra_built.sheet("A")
    el = extra_loaded.sheet("A")
    %i[sheet_properties sheet_protection row_breaks column_breaks split_pane auto_filter sort_state sparkline_groups].each do |attr|
      assert_equal(eb.public_send(attr), el.public_send(attr), "Extra Sheet##{attr} mismatch")
    end
    assert_equal(eb.background_image, el.background_image)
    assert_equal(eb.header_footer_images, el.header_footer_images)
    assert_equal(eb[1, 0].formula, el[1, 0].formula)
    assert_equal(eb[1, 1].value, el[1, 1].value)
    assert_equal(eb[1, 2].value, el[1, 2].value)
  end

  # Whole workbooks: the workbook that Xlsxrb.build returns equals the one that Xlsxrb.load reads
  # from the file it is written to, the stylesheet included, and both write the same stylesheet.
  def test_adr_0010_a_built_workbook_equals_the_workbook_loaded_from_its_file
    stylesheet = ->(bytes) { Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.read_entry("xl/styles.xml") } }
    definitions = {
      "no styles" => [{}, ->(w) { w.sheet("S") { |s| s.row([1, "text", true, nil, 1.5]) } }],
      "named styles" => [{}, lambda do |w|
        w.style(:font, bold: true, font_size: 12, font_name: "Arial", font_color: "FF0000")
        w.style(:font_without_name, italic: true, font_size: 10.5)
        w.style(:fill, fill_color: "FFFF00")
        w.style(:border, border_all: { style: :thin, color: "000000" })
        w.style(:number, number_format: "0.00")
        w.style(:alignment) { |style| style.alignment(horizontal: :center, wrap_text: true, text_rotation: 45, reading_order: 1) }
        w.style(:protection) { |style| style.protection(locked: false, hidden: true) }
        w.sheet("S") do |s|
          s.row([1, 2, 3, 4, 5, 6, "text"], cell_styles: %i[font fill border number alignment protection font_without_name])
          s.row([Date.new(2026, 1, 2), Time.utc(2026, 1, 2, 3, 4, 5), 3], cell_styles: %i[font number default])
        end
      end],
      "cell_style" => [{}, lambda do |w|
        w.cell_style("Heading 1", builtin_id: 16, bold: true, font_size: 15)
        w.cell_style("Own", fill_color: "EEEEEE", number_format: "0.0")
        w.sheet("S") { |s| s.row([1, "text"], cell_styles: ["Heading 1", "Own"]) }
      end],
      "conditional format" => [{}, lambda do |w|
        w.sheet("S") do |s|
          s.row([1, "text"])
          s.row([2])
          s.conditional_format("A1:A2", type: :cell_is, operator: :greater_than, formulas: "1", fill_color: "FFEEAA", bold: true, font_size: 12)
        end
      end],
      "default font" => [{ default_font: { name: "Arial", size: 10 } }, lambda do |w|
        w.style(:bold, bold: true)
        w.sheet("S") { |s| s.row([1, "text"], cell_styles: [:bold]) }
      end]
    }

    definitions.each do |label, (options, definition)|
      built = Xlsxrb.build(**options, &definition)
      written = Xlsxrb.write(built)
      loaded = Xlsxrb.load(StringIO.new(written))

      assert_equal(loaded.styles, built.styles, label)
      assert_equal(loaded.styles.to_h, built.styles.to_h, label)
      assert_equal(loaded, built, label)
      assert_equal(loaded.hash, built.hash, label)
      assert_equal(stylesheet.call(written), stylesheet.call(Xlsxrb.write(loaded)), label)
    end

    # What the stylesheet of a built workbook reports is what the file holds: the defaults the
    # writer fills in, and no entry of the builder's own bookkeeping.
    plain = Xlsxrb.build(&definitions.fetch("no styles").last).styles
    named = Xlsxrb.build(&definitions.fetch("named styles").last).styles
    keys = %i[number_formats fonts fills borders cell_formats cell_style_formats cell_styles differential_formats]
    assert_equal([keys, keys], [plain.to_h.keys, named.to_h.keys])
    assert_equal([[11.0, "Calibri"]], plain.fonts.map { |font| [font.size, font.name] })
    assert_equal([1, 1, 2, 1], [plain.cell_formats.size, plain.cell_style_formats.size, plain.fills.size, plain.borders.size])
    assert_equal(%w[Arial Calibri], named.fonts.values_at(1, 2).map(&:name))
    assert_equal([1, 0], [named.cell_style_formats.size, named.cell_styles.size])
    flags = %i[apply_number_format apply_font apply_fill apply_border apply_alignment apply_protection]
    assert_equal([false] * 6, named.cell_formats.first.to_h.values_at(*flags))
    assert_equal([false, true, false, false, false, false], named.cell_formats[1].to_h.values_at(*flags))
    assert_equal({ 164 => "0.00" }, named.number_formats.slice(164))

    # A font size is read as a Float and written as the number it is: 12.0 as 12, 10.5 as 10.5.
    assert_equal([11.0, 12.0, 10.5], named.fonts.first(3).map(&:size))
    written = stylesheet.call(Xlsxrb.write(Xlsxrb.build(&definitions.fetch("named styles").last)))
    assert_equal(%w[11 12 10.5], written.scan(/<sz val="([^"]*)"/).flatten)
    written = stylesheet.call(Xlsxrb.write(Xlsxrb.build(&definitions.fetch("conditional format").last)))
    assert_equal(["12"], written[/<dxf>.*/].scan(/<sz val="([^"]*)"/).flatten)
  end

  # What the writer fills in or names when it writes is what the built workbook reports: the style
  # of a table, the part names of background and header or footer images, and the stylesheet each
  # sheet refers to.
  def test_adr_0010_a_built_workbook_reports_the_table_styles_and_image_parts_of_its_file
    png = KitchenSinkWorkbook::MINIMAL_PNG
    definition = lambda do |w|
      w.style(:bold, bold: true)
      w.sheet("First") do |s|
        s.row(%w[a b], row_style: :bold)
        s.row([1, 2])
        s.table("A1:B2", name: "Plain", columns: %w[a b])
        s.header_footer_image(png, position: :left_header)
        s.header_footer_image(png, position: :right_footer)
      end
      w.sheet("Second") do |s|
        s.row(["c", "d", nil, "e", "f"])
        s.row([3, 4])
        s.table("A1:B2", name: "Flagged", columns: %w[c d], style_info: { show_row_stripes: false, show_first_column: true })
        s.table("D1:E2", name: "Named", columns: %w[e f], style_info: { name: "TableStyleLight1", show_column_stripes: true })
        s.background_image = { data: png, extension: "PNG" }
        s.header_footer_image(png, position: :center_header)
      end
      w.sheet("Third") { |s| s.row([5]) }
    end
    built = Xlsxrb.build(&definition)
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(built)))
    streamed = Xlsxrb.load(StringIO.new(StringIO.new.tap { |io| Xlsxrb.write(io, &definition) }.string))

    assert_equal(loaded, built)
    assert_equal(loaded.hash, built.hash)
    assert_equal(loaded.sheets.map(&:to_h), built.sheets.map(&:to_h))
    assert_equal(loaded, Xlsxrb.load(StringIO.new(Xlsxrb.write(loaded))))

    # A table has the style it is written with: the default name, row stripes unless they are
    # turned off, and the flags given with the style.
    styles = {
      "Plain" => { name: "TableStyleMedium2", show_row_stripes: true },
      "Flagged" => { name: "TableStyleMedium2", show_first_column: true, show_row_stripes: false },
      "Named" => { name: "TableStyleLight1", show_row_stripes: true, show_column_stripes: true }
    }
    # An image has the name of the part it is written to. Header and footer images are counted
    # across the sheets of the workbook.
    [built, loaded, streamed].each do |workbook|
      assert_equal(styles, workbook.sheets.flat_map(&:tables).to_h { |table| [table.name, table.style_info.to_h] })
      assert_equal([nil, "sheet2_bg.png", nil], workbook.sheets.map { |sheet| sheet.background_image&.filename })
      assert_equal([%w[hf_image1.png hf_image2.png], %w[hf_image3.png], []], workbook.sheets.map { |sheet| sheet.header_footer_images.map(&:filename) })
    end
    assert_equal(loaded.sheets.map(&:background_image), built.sheets.map(&:background_image))
    assert_equal(loaded.sheets.map(&:header_footer_images), built.sheets.map(&:header_footer_images))

    # Each sheet refers to the stylesheet of its workbook.
    [built, loaded].each do |workbook|
      workbook.sheets.each { |sheet| assert_same(workbook.styles, sheet.styles) }
    end
  end

  # The stripe and column flags of a table are written whether or not the table names a style, by
  # the builder as by the streaming writer.
  def test_adr_0010_table_flags_are_written_with_and_without_a_style_name_when_built_and_streamed
    flags = { show_first_column: true, show_last_column: false, show_row_stripes: false, show_column_stripes: true }
    written_flags = 'showFirstColumn="1" showLastColumn="0" showRowStripes="0" showColumnStripes="1"'
    cases = {
      [nil, flags] => %(<tableStyleInfo name="TableStyleMedium2" #{written_flags}/>),
      [nil, { show_row_stripes: false }] => '<tableStyleInfo name="TableStyleMedium2" showRowStripes="0"/>',
      [nil, {}] => '<tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/>',
      ["TableStyleLight1", flags] => %(<tableStyleInfo name="TableStyleLight1" #{written_flags}/>),
      ["TableStyleLight1", { show_first_column: true }] => '<tableStyleInfo name="TableStyleLight1" showFirstColumn="1" showRowStripes="1"/>',
      ["TableStyleLight1", {}] => '<tableStyleInfo name="TableStyleLight1" showRowStripes="1"/>'
    }
    table_part = ->(bytes) { Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.read_entry("xl/tables/table1.xml") }[/<tableStyleInfo[^>]*>/] }

    cases.each do |(style, options), expected|
      definition = lambda do |w|
        w.sheet("S") do |s|
          s.row(%w[a b])
          s.row([1, 2])
          s.table("A1:B2", name: "Tbl", columns: %w[a b], style_info: { name: style, **options }.compact)
        end
      end
      built = Xlsxrb.write(Xlsxrb.build(&definition))
      streamed = StringIO.new.tap { |io| Xlsxrb.write(io, &definition) }.string

      assert_equal([expected, expected], [table_part.call(built), table_part.call(streamed)], [style, options].inspect)
      assert_equal(
        Xlsxrb.load(StringIO.new(streamed)).sheet(0).tables.map(&:style_info),
        Xlsxrb.load(StringIO.new(built)).sheet(0).tables.map(&:style_info),
        [style, options].inspect
      )
    end
  end

  # A workbook flag that is set is written and read back, false as well as true, so the built
  # workbook, the workbook loaded from its file, and the one loaded from a streamed file agree.
  def test_adr_0010_workbook_flags_set_to_false_are_written_and_read_back
    flags = { date1904: false, filter_privacy: false, refresh_all_connections: false }
    protection = { lock_structure: false, lock_windows: false, lock_revision: false }
    part = ->(bytes) { Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.read_entry("xl/workbook.xml") } }
    attributes = ->(xml, tag) { xml[/<#{tag}[^>]*>/].scan(/(\w+)="([^"]*)"/).to_h }

    [false, true].each do |value|
      definition = lambda do |w|
        w.workbook_properties(**flags.transform_values { value })
        w.calculation_properties(full_calculation_on_load: value)
        w.workbook_protection(**protection.transform_values { value })
        w.sheet("S") { |s| s.row([1]) }
      end
      built = Xlsxrb.build(&definition)
      written = Xlsxrb.write(built)
      streamed = StringIO.new.tap { |io| Xlsxrb.write(io, &definition) }.string
      text = value ? "1" : "0"

      [written, streamed].each do |bytes|
        xml = part.call(bytes)
        assert_equal(
          { "date1904" => text, "filterPrivacy" => text, "refreshAllConnections" => text },
          attributes.call(xml, "workbookPr").slice("date1904", "filterPrivacy", "refreshAllConnections")
        )
        assert_equal({ "lockStructure" => text, "lockWindows" => text, "lockRevision" => text }, attributes.call(xml, "workbookProtection"))
        assert_equal({ "fullCalcOnLoad" => text }, attributes.call(xml, "calcPr"))
      end
      loaded = Xlsxrb.load(StringIO.new(written))
      [built, loaded, Xlsxrb.load(StringIO.new(streamed))].each do |workbook|
        assert_equal(flags.transform_values { value }, workbook.workbook_properties.to_h.slice(*flags.keys))
        assert_equal({ full_calculation_on_load: value }, workbook.calculation_properties.to_h)
        assert_equal(protection.transform_values { value }, workbook.workbook_protection.to_h)
      end
      assert_equal(loaded, built)
      assert_equal(loaded, Xlsxrb.load(StringIO.new(Xlsxrb.write(loaded))))
    end

    # A flag that is not set is not written, and the loaded workbook does not report it.
    plain = Xlsxrb.build { |w| w.sheet("S") { |s| s.row([1]) } }
    plain_written = Xlsxrb.write(plain)
    assert_equal(['<workbookPr updateLinks="never"/>'], part.call(plain_written).scan(/<(?:workbookPr|workbookProtection|calcPr)[^>]*>/))
    plain_loaded = Xlsxrb.load(StringIO.new(plain_written))
    assert_equal(
      [{ update_links: :never }, {}, {}],
      [plain_loaded.workbook_properties.to_h, plain_loaded.calculation_properties.to_h, plain_loaded.workbook_protection.to_h]
    )
    assert_equal(plain_loaded, plain)
  end

  # The public methods of the library that can be called without an argument, by the class or
  # module that defines them, from the snapshot of the public API. inspect and to_s follow Ruby
  # in returning a new String, and hash is a number.
  ADR_0015_READERS = begin
    members = JSON.parse(File.read(File.expand_path("../fixtures/public_api_snapshot.json", __dir__)))["members"]
    readers = Hash.new { |hash, owner| hash[owner] = [] }
    members.each do |member, entry|
      owner, name = member.split("#", 2)
      next if name.nil? || name.end_with?("=", "!") || %w[inspect to_s hash initialize close load each].include?(name) || name.start_with?("each_")

      no_argument = entry["kind"] == "attr_reader" || entry.fetch("signatures", []).any? do |signature|
        parameters = signature[/\A\(([^()]*)\) -> /, 1]
        parameters&.split(", ")&.all? { |parameter| parameter.start_with?("?", "*") }
      end
      readers[owner] << name.to_sym if no_argument
    end
    readers.freeze
  end

  def test_adr_0015_a_loaded_and_a_built_workbook_are_deeply_frozen
    built = Xlsxrb.build(&KitchenSinkWorkbook.build_dsl(large_rows: 12))
    bytes = Xlsxrb.write(built)
    assert_false(bytes.frozen?, "the bytes Xlsxrb.write returns are the caller's buffer")
    loaded = Xlsxrb.load(StringIO.new(bytes))

    { "built" => built, "loaded" => loaded }.each do |label, book|
      assert_true(Ractor.shareable?(book), label)
      assert_public_readers_return_frozen_values(book, label)
      sheet = book.sheets.first
      row = sheet.rows.first
      [book.sheet_names, book.to_h, sheet.cells, sheet.to_h, row.values, row.values(type_cast: true), row.to_h, sheet.each_row_values.first].each do |value|
        assert_true(Ractor.shareable?(value), "#{label}: #{value.inspect[0, 80]}")
      end
      assert_raise(FrozenError, label) { book.sheet_names << "Extra" }
      assert_raise(FrozenError, label) { row.values << 1 }
      assert_raise(FrozenError, label) { sheet.name << "!" }
      assert_raise(FrozenError, label) { sheet.to_h[:name] = "Other" }
    end
  end

  def test_adr_0015_a_cell_value_the_caller_gave_stays_the_callers
    text = +"caller"
    book = Xlsxrb.build { |w| w.sheet("S") { |s| s.row([text, 1]) } }
    assert_false(text.frozen?)
    assert_equal("caller", book.sheet(0)["A1"].value)
    # Everything but that String is frozen: the values of the row are an Array made here.
    assert_true(book.sheet(0).rows.first.values.frozen?)
    assert_true(Ractor.shareable?(Xlsxrb.build { |w| w.sheet("S") { |s| s.row(["literal", 1, Date.new(2026, 1, 2)]) } }))
  end

  # ADR 0062, rules 1 to 3: which readers of an element can return nil for a list, because a file says something with it.
  LISTS_THAT_CAN_BE_NIL = {
    "ChartSeries" => %w[bubble_sizes_cache categories_cache name_cache values_cache],
    "DrawingLine" => %w[custom_dash], "DrawingParagraph" => %w[tab_stops], "PivotCache" => %w[records], "PivotTable" => %w[field_names]
  }.freeze

  def test_adr_0062_a_list_with_nothing_in_it_is_an_empty_array
    readers = Dir[File.join(SIG_DIR, "xlsxrb/elements/*.rbs")].flat_map do |path|
      File.read(path, encoding: Encoding::UTF_8).split(/^ {4}class /).drop(1).flat_map do |body|
        # Not a method that takes something, or that is not public.
        body.scan(/^((?: *#.*\n)*) *(?:attr_reader (\w+):|def (\w+): \(\) ->) \(?Array\[.*\]\)?\?$/).reject { |comment, *| comment.include?("@api private") }.map { |_comment, *names| [body[/\A\w+/], names.compact.first] }
      end
    end
    assert_equal(LISTS_THAT_CAN_BE_NIL, readers.group_by(&:first).transform_values { |found| found.map(&:last).sort })

    elements = Xlsxrb::Elements
    classes = elements.constants.map { |name| elements.const_get(name) }.select { |klass| klass.is_a?(Class) && klass.include?(elements::MetadataRecord) && !klass.const_get(:VALUE_LISTS).empty? }
    assert_equal(18, classes.size)
    classes.each do |klass|
      plain = klass.new
      klass.const_get(:VALUE_LISTS).each do |name|
        given = klass.new(name => [])
        assert_equal([[], [], []], [plain, given, klass.new(name => nil)].map { |made| made.public_send(name) }, "#{klass}##{name}")
        assert_true(Ractor.shareable?(given.public_send(name)))
        assert_equal([plain, plain, plain.hash], [given, plain.with(name => []), given.hash], "#{klass}##{name}")
        assert_equal([plain.to_h, false, []], [given.to_h, given.to_h.key?(name), given.deconstruct_keys([name])[name]], "#{klass}##{name}")
      end
    end
  end

  def test_adr_0015_streaming_handles_stay_mutable_and_return_frozen_values
    bytes = Xlsxrb.write(&KitchenSinkWorkbook.build_dsl(large_rows: 12))
    sheets = 0
    Xlsxrb.read(StringIO.new(bytes)) do |sheet|
      sheets += 1
      assert_false(sheet.frozen?)
      assert_public_readers_return_frozen_values(sheet, "streamed #{sheet.name}", except: %i[to_h])
      sheet.each_row.first(2).each do |row|
        assert_false(row.frozen?)
        assert_public_readers_return_frozen_values(row, "streamed row of #{sheet.name}")
        assert_raise(FrozenError) { row.values << 1 }
      end
      sheet.each_row_values(type_cast: true).first(2).each { |values| assert_true(Ractor.shareable?(values), values.inspect) }
      sheet.each_cell.first(2).each { |cell| assert_true(Ractor.shareable?(cell), cell.inspect) }
    end
    assert_operator(sheets, :>, 1)
  end

  def test_adr_0015_builders_stay_mutable_and_their_getters_return_frozen_values
    handles = [Xlsxrb::StyleBuilder, Xlsxrb::ChartBuilder, Xlsxrb::ChartBuilder::SeriesBuilder, Xlsxrb::TableBuilder, Xlsxrb::ConditionalFormatBuilder, Xlsxrb::DataValidationBuilder]
    { Xlsxrb::WorkbookBuilder => Xlsxrb::WorksheetBuilder, Xlsxrb::StreamWriter => Xlsxrb::StreamWriter::WorksheetProxy }.each do |workbook_handle, sheet_handle|
      checked = []
      unfrozen = []
      check = lambda do |handle|
        assert_false(handle.frozen?, handle.class.name)
        # sheet and [] return the handle of a worksheet, which stays mutable.
        names = handle.class.ancestors.flat_map { |ancestor| ADR_0015_READERS.fetch(ancestor.name.to_s, []) }.uniq - %i[sheet []]
        names.each do |name|
          result = nil
          capture_warnings { result = handle.public_send(name) }
          unfrozen << "#{handle.class}##{name}" unless Ractor.shareable?(result)
        end
        checked << handle.class
      end
      # Every String, Array, and Hash given here is one the caller could still change.
      dsl = lambda do |w|
        w.core_properties(title: +"Title", creator: +"Author")
        w.app_properties(application: +"App", company: +"Company")
        w.custom_property(+"Key", +"Value")
        w.workbook_properties(code_name: +"Book")
        w.style(+"money") do |style|
          style.font(bold: true, name: +"Arial", size: 11, color: +"FF0000")
          style.number_format = +"0.00"
          style.fill_color = +"FFFF00"
          style.border(left: { style: :thin, color: +"000000" })
          check.call(style)
        end
        w.sheet(+"Data") do |s|
          s.column(0, width: 10)
          s.print_area = +"A1:C2"
          s.print_titles(rows: +"1:1")
          s.auto_filter = +"A1:C2"
          s.tab_color = +"00FF00"
          s.code_name = +"DataSheet"
          s.header_footer(odd_header: +"&CHeader")
          s.sheet_view(top_left_cell: +"A1")
          s.selection(+"B2", sqref: +"B2")
          s.row([1, +"a", 3])
          s.row([2, +"b", 4])
          s.chart do |chart|
            chart.type = :line
            chart.title = +"Sales"
            chart.style = 2
            chart.legend(position: :bottom, font: { name: +"Arial" })
            chart.plot_area(fill: { color: +"FFFFFF" })
            chart.chart_space(fill: { color: +"FFFFFF" })
            chart.data_table(font: { name: +"Arial" })
            chart.category_axis(title: +"Category")
            chart.value_axis(title: +"Value", number_format: +"0.0")
            chart.data_labels(show_value: true, number_format: +"0")
            chart.series(name: +"Plain", categories: +"Data!$A$1:$A$2", values: +"Data!$B$1:$B$2")
            chart.series do |series|
              series.name = +"Series"
              series.categories = +"Data!$A$1:$A$2"
              series.values = +"Data!$C$1:$C$2"
              series.fill(color: +"FF0000")
              series.line(color: +"00FF00")
              series.marker(symbol: :circle, fill: { color: +"0000FF" })
              series.data_labels(show_value: true, number_format: +"0")
              series.trendlines = { name: +"Trend", type: :linear }
              check.call(series)
            end
            unfrozen << "Xlsxrb::ChartBuilder#series" unless Ractor.shareable?(chart.series)
            check.call(chart)
          end
          s.table(+"E1:G2") do |table|
            table.name = +"Table1"
            table.display_name = +"Table1"
            table.style_info = +"TableStyleMedium2"
            table.columns = [+"a", +"b", +"c"]
            table.header_row_count = 0
            check.call(table)
          end
          s.conditional_format(+"A1:A2") do |format|
            format.type = :cell_is
            format.operator = :greater_than
            format.formulas = [+"1"]
            format.fill_color = +"FF0000"
            format.font_color = +"00FF00"
            format.font_name = +"Arial"
            check.call(format)
          end
          s.conditional_format(+"B1:B2") do |format|
            format.type = :color_scale
            format.color_scale = { colors: [+"FF0000", +"00FF00"] }
            check.call(format)
          end
          s.conditional_format(+"C1:C2") do |format|
            format.type = :data_bar
            format.data_bar = { color: +"FF0000" }
            check.call(format)
          end
          s.conditional_format(+"A1:A2") do |format|
            format.type = :contains_text
            format.text = +"a"
            format.font = { bold: true, name: +"Arial" }
            format.fill = { pattern_type: :solid, foreground_color: +"FF0000" }
            check.call(format)
          end
          s.data_validation(+"B1:B2") do |validation|
            validation.type = :list
            validation.list = [+"a", +"b"]
            validation.prompt = +"Prompt"
            validation.prompt_title = +"Prompt title"
            validation.error = +"Error"
            validation.error_title = +"Error title"
            check.call(validation)
          end
          s.data_validation(+"C1:C2") do |validation|
            validation.type = :whole
            validation.operator = :between
            validation.formula1 = +"1"
            validation.formula2 = +"2"
            check.call(validation)
          end
          check.call(s)
        end
        w.defined_name(+"Total", +"Data!$A$1")
        w.active_sheet = +"Data"
        w.first_sheet = +"Data"
        check.call(w)
      end
      workbook_handle == Xlsxrb::WorkbookBuilder ? Xlsxrb.build(&dsl) : Xlsxrb.write(StringIO.new, &dsl)
      assert_equal([[], [*handles, sheet_handle, workbook_handle].sort_by(&:name)], [unfrozen, checked.uniq.sort_by(&:name)])
    end
  end

  # ADR 0067: a table and a chart have the look that they are written with.
  def test_adr_0067_a_table_and_a_chart_have_the_look_they_are_written_with
    elements = Xlsxrb::Elements
    options = { ref: "A1:B3", columns: %w[a b] }
    medium = elements::TableStyleInfo.new(name: "TableStyleMedium2", show_row_stripes: true)
    look = ->(table) { [table.style_info, table.auto_filter&.ref] }
    # The style, and the range of the filter.
    cases = {
      {} => [medium, "A1:B3"], { id: 4 } => [medium, "A1:B3"], { style_info: nil, auto_filter: nil, id: 4 } => [medium, "A1:B3"],
      { style_info: false } => [nil, "A1:B3"], { auto_filter: false, id: 4 } => [medium, nil], { header_row_count: 0 } => [medium, nil], { style_info: false, auto_filter: false } => [nil, nil]
    }
    rows = [%w[a b], [1, 2], [3, 4]]
    cases.each do |given, expected|
      table = elements::Table.new(**options, **given)
      assert_equal(expected, look.call(table), given)
      # A loaded table is equal to the one that the workbook holds, however it was given, and to one made from its Hash.
      plain = Xlsxrb.build { |workbook| workbook.sheet("S") { |sheet| rows.each { |row| sheet.row(row) } } }
      definition = ->(workbook) { workbook.sheet("S") { |sheet| rows.each { |row| sheet.row(row) }.then { sheet.table("A1:B3", columns: %w[a b], **given) } } }
      built = Xlsxrb.build(&definition)
      files = [Xlsxrb.write(plain.with(sheets: [plain.sheets.first.with(tables: [table])])), Xlsxrb.write(built), Xlsxrb.write(&definition)]
      loaded = files.map { |file| Xlsxrb.load(StringIO.new(file)).sheets.first.tables.first }
      assert_equal([expected], loaded.map(&look).uniq, given)
      assert_equal([built.sheets.first.tables.first], [*loaded, elements::Table.new(**loaded.first.to_h)].uniq, given)
    end
    table = elements::Table.new(**options)
    bare = table.with(style_info: false, auto_filter: false)
    assert_equal([[nil, nil], table, [medium, nil]], [look.call(bare), bare.with(style_info: nil, auto_filter: nil), look.call(bare.with(style_info: nil))])
    # The filter goes and comes with the header row.
    headless = [table.with(header_row_count: 0), table.with(header_row_shown: false)]
    assert_equal([[medium, nil], table.ref], [headless.map(&look).uniq.first, headless.last.with(header_row_count: 1).auto_filter.ref])

    chart = elements::Chart.new(type: :line)
    assert_equal([:right, chart, chart], [chart.legend.position, elements::Chart.new(type: :line, legend: { position: :right }), chart.with(legend: false).with(legend: nil)])
    assert_equal([nil, { type: :line, legend: false }], [chart.with(legend: false).legend, elements::Chart.new(type: :line, legend: false).to_h])
  end

  private

  # Checks that the elements which +method+ makes of each of +given+ are equal when they are built, streamed, and
  # loaded, and that +method+ makes an equal one of the to_h of each (rule 8 of ADR 0061). Every attribute of +classes+ has
  # to be given in at least one of them. A setter gets each of +given+ on a sheet of its own, and a method the keywords
  # named by +positional+ also as its first arguments.
  def assert_made_again(method, reader, *given, classes:, except: {}, positional: [], rows: [%w[a b c d e f]])
    setter = method.end_with?("=")
    make = lambda do |calls|
      lambda do |w|
        (setter ? calls.zip : [calls]).each_with_index do |calls_of_sheet, index|
          w.sheet("S#{index}") do |s|
            rows.each { |row| s.row(row) }
            calls_of_sheet.each do |keywords|
              next s.public_send(method, keywords) if setter

              s.public_send(method, *positional.map { |name| keywords.fetch(name) }, **keywords)
            end
          end
        end
      end
    end
    read = ->(workbook) { workbook.sheets.flat_map { |sheet| sheet.public_send(reader) } }
    load = ->(file) { read.call(Xlsxrb.load(StringIO.new(file))) }
    built = Xlsxrb.build(&make.call(given))
    loaded = load.call(Xlsxrb.write(built))
    assert_equal(given.size, loaded.size)
    given.each_with_index do |keywords, index|
      assert_equal(loaded[index], read.call(built)[index], keywords.inspect)
    end
    assert_equal(loaded, load.call(Xlsxrb.write(&make.call(given))))

    calls = loaded.map { |element| element.to_h.except(*except.fetch(:keywords, [])) }
    again = Xlsxrb.build(&make.call(calls))
    [read.call(again), load.call(Xlsxrb.write(again)), load.call(Xlsxrb.write(&make.call(calls)))].each do |elements|
      loaded.zip(elements) { |element, other| assert_equal(element, other, element.to_h.inspect) }
    end

    held = Hash.new { |names, klass| names[klass] = [] }
    collect_held_attributes(loaded, held)
    classes.each do |klass|
      assert_equal([], klass.const_get(:VALUE_ATTRIBUTES, false) - held[klass] - except.fetch(klass, []), "#{klass} has attributes that no element here holds")
    end
  end

  def collect_held_attributes(value, held)
    case value
    when Array then value.each { |entry| collect_held_attributes(entry, held) }
    when Hash then value.each_value { |entry| collect_held_attributes(entry, held) }
    when Xlsxrb::Elements::ValueObject
      value.class.const_get(:VALUE_IVARS).each do |name, ivar|
        attribute = value.instance_variable_get(ivar)
        next if attribute.nil? || (attribute == [] && value.class.const_get(:VALUE_LISTS).include?(name))

        held[value.class] |= [name]
        collect_held_attributes(attribute, held)
      end
    end
  end

  # Calls every public reader of +object+ and of the library's objects those readers return (up
  # to three objects of a class), and fails for a result that is not deeply frozen.
  def assert_public_readers_return_frozen_values(object, label, seen = Hash.new(0), except: [])
    return unless object.class.name.to_s.start_with?("Xlsxrb::")
    return if (seen[object.class] += 1) > 3

    names = object.class.ancestors.flat_map { |ancestor| ADR_0015_READERS.fetch(ancestor.name.to_s, []) }.uniq - except
    names.each do |name|
      result = nil
      capture_warnings { result = object.public_send(name) }
      next if result.is_a?(Enumerator)

      assert_true(Ractor.shareable?(result), "#{label}: #{object.class}##{name} returned a value that is not deeply frozen: #{result.inspect[0, 120]}")
      members = case result
                when Array then result
                when Hash then result.values
                else [result]
                end
      members.each { |member| assert_public_readers_return_frozen_values(member, label, seen) }
    end
  end

  def walk_rbs_decls(decls, namespace, &block)
    decls.each do |decl|
      next unless decl.is_a?(RBS::AST::Declarations::Class) || decl.is_a?(RBS::AST::Declarations::Module)

      full = (namespace + [decl.name.name.to_s]).join("::")
      block.call(full, decl.comment&.string.to_s)
      decl.members.each do |member|
        if member.is_a?(RBS::AST::Declarations::Class) || member.is_a?(RBS::AST::Declarations::Module)
          walk_rbs_decls([member], namespace + [decl.name.name.to_s], &block)
        elsif member.respond_to?(:name) && member.respond_to?(:comment)
          sep = member.respond_to?(:kind) && member.kind == :singleton ? "." : "#"
          block.call("#{full}#{sep}#{member.name}", member.comment&.string.to_s)
        end
      end
    end
  end
end
