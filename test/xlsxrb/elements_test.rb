# frozen_string_literal: true

require "test_helper"
require_relative "../support/chart_samples"

class ElementsTest < Test::Unit::TestCase
  cover Xlsxrb::Elements::Cell
  cover Xlsxrb::Elements::Row
  cover Xlsxrb::Elements::Column
  cover Xlsxrb::Elements::Worksheet
  cover Xlsxrb::Elements::CoordinateAccess
  cover Xlsxrb::Elements::Workbook
  cover Xlsxrb::Elements::CellError
  cover Xlsxrb::Elements::RichText
  cover Xlsxrb::Elements::Formula
  cover Xlsxrb::Elements::Image
  cover Xlsxrb::Elements::Styles
  cover Xlsxrb::Elements::PivotTable
  cover Xlsxrb::Elements::TableColumn
  cover Xlsxrb::Elements::ThreadedComment
  cover Xlsxrb::Elements::Top10Filter
  cover Xlsxrb::Elements::Comment
  cover Xlsxrb::Elements::FilterColumn
  # The classes below have no other test class covering them. Without a cover
  # here, mutant would select tests for them at the Xlsxrb::Elements namespace
  # level: every test class that covers any Elements class, so a cover added
  # elsewhere for one class would also run for all of these.
  cover Xlsxrb::Elements::Alignment
  cover Xlsxrb::Elements::AppProperties
  cover Xlsxrb::Elements::AttributeTypes
  cover Xlsxrb::Elements::AutoFilter
  cover Xlsxrb::Elements::BackgroundImage
  cover Xlsxrb::Elements::Border
  cover Xlsxrb::Elements::BorderSide
  cover Xlsxrb::Elements::CalculationProperties
  cover Xlsxrb::Elements::CellProtection
  cover Xlsxrb::Elements::CellStyle
  cover Xlsxrb::Elements::CellFormat
  cover Xlsxrb::Elements::Chart
  cover Xlsxrb::Elements::Color
  cover Xlsxrb::Elements::ColorPalette
  cover Xlsxrb::Elements::ColorFilter
  cover Xlsxrb::Elements::ColorScale
  cover Xlsxrb::Elements::ConditionalFormat
  cover Xlsxrb::Elements::ConditionalFormatThreshold
  cover Xlsxrb::Elements::CoreProperties
  cover Xlsxrb::Elements::CustomFilter
  cover Xlsxrb::Elements::CustomProperty
  cover Xlsxrb::Elements::DataBar
  cover Xlsxrb::Elements::DataValidation
  cover Xlsxrb::Elements::DateGroupItem
  cover Xlsxrb::Elements::DefinedName
  cover Xlsxrb::Elements::DimensionBounds
  cover Xlsxrb::Elements::DifferentialFormat
  cover Xlsxrb::Elements::DrawingAdjustValue
  cover Xlsxrb::Elements::DrawingAutofit
  cover Xlsxrb::Elements::DrawingBlur
  cover Xlsxrb::Elements::DrawingBullet
  cover Xlsxrb::Elements::DrawingColor
  cover Xlsxrb::Elements::DrawingDashStop
  cover Xlsxrb::Elements::DrawingEffects
  cover Xlsxrb::Elements::DrawingFill
  cover Xlsxrb::Elements::DrawingFont
  cover Xlsxrb::Elements::DrawingGlow
  cover Xlsxrb::Elements::DrawingGradient
  cover Xlsxrb::Elements::DrawingGradientStop
  cover Xlsxrb::Elements::DrawingInnerShadow
  cover Xlsxrb::Elements::DrawingInsets
  cover Xlsxrb::Elements::DrawingLine
  cover Xlsxrb::Elements::DrawingLineEnd
  cover Xlsxrb::Elements::DrawingOuterShadow
  cover Xlsxrb::Elements::DrawingParagraph
  cover Xlsxrb::Elements::DrawingParts
  cover Xlsxrb::Elements::DrawingPattern
  cover Xlsxrb::Elements::DrawingReflection
  cover Xlsxrb::Elements::DrawingSoftEdge
  cover Xlsxrb::Elements::DrawingSpacing
  cover Xlsxrb::Elements::DrawingTabStop
  cover Xlsxrb::Elements::DrawingTextBody
  cover Xlsxrb::Elements::DrawingTextParagraph
  cover Xlsxrb::Elements::DrawingTextRun
  cover Xlsxrb::Elements::DrawingTextWarp
  cover Xlsxrb::Elements::DrawingTileRect
  cover Xlsxrb::Elements::DrawingUnits
  cover Xlsxrb::Elements::DynamicFilter
  cover Xlsxrb::Elements::Enums
  cover Xlsxrb::Elements::Fill
  cover Xlsxrb::Elements::Font
  cover Xlsxrb::Elements::FreezePane
  cover Xlsxrb::Elements::HeaderFooter
  cover Xlsxrb::Elements::HeaderFooterImage
  cover Xlsxrb::Elements::Hyperlink
  cover Xlsxrb::Elements::IconFilter
  cover Xlsxrb::Elements::IconSet
  cover Xlsxrb::Elements::IgnoredError
  cover Xlsxrb::Elements::MetadataRecord
  cover Xlsxrb::Elements::NumberFormat
  cover Xlsxrb::Elements::PageBreak
  cover Xlsxrb::Elements::PageMargins
  cover Xlsxrb::Elements::PageSetup
  cover Xlsxrb::Elements::PhoneticProperties
  cover Xlsxrb::Elements::PrintOptions
  cover Xlsxrb::Elements::PrintTitles
  cover Xlsxrb::Elements::PartKeywords
  cover Xlsxrb::Elements::PartKeywords::New
  cover Xlsxrb::Elements::ProtectedRange
  cover Xlsxrb::Elements::RichTextRun
  cover Xlsxrb::Elements::Selection
  cover Xlsxrb::Elements::Shape
  cover Xlsxrb::Elements::SheetCalculationProperties
  cover Xlsxrb::Elements::SheetFormat
  cover Xlsxrb::Elements::SheetProperties
  cover Xlsxrb::Elements::SheetProtection
  cover Xlsxrb::Elements::SheetView
  cover Xlsxrb::Elements::ChartLayout
  cover Xlsxrb::Elements::ChartLegend
  cover Xlsxrb::Elements::ChartLegendEntry
  cover Xlsxrb::Elements::ChartNumberFormat
  cover Xlsxrb::Elements::GradientFill
  cover Xlsxrb::Elements::GradientStop
  cover Xlsxrb::Elements::PivotDataField
  cover Xlsxrb::Elements::SortCondition
  cover Xlsxrb::Elements::SourceRect
  cover Xlsxrb::Elements::SortState
  cover Xlsxrb::Elements::Sparkline
  cover Xlsxrb::Elements::SparklineGroup
  cover Xlsxrb::Elements::SplitPane
  cover Xlsxrb::Elements::StrictKeywords
  cover Xlsxrb::Elements::Table
  cover Xlsxrb::Elements::TableStyleInfo
  cover Xlsxrb::Elements::PivotTableStyleInfo
  cover Xlsxrb::Elements::TableStyle
  cover Xlsxrb::Elements::TableStyleElement
  cover Xlsxrb::Elements::TableStyles
  cover Xlsxrb::Elements::ValueObject
  cover Xlsxrb::Elements::DeepFreeze
  cover "Xlsxrb::Elements.frozen_value"
  cover Xlsxrb::Elements::ValueObject::ClassMethods
  cover Xlsxrb::Elements::WorkbookProperties
  cover Xlsxrb::Elements::WorkbookProtection
  cover Xlsxrb::Elements::WorkbookView
  # --- Cell ---

  test "Worksheet finds a row and a cell without looking at the others, and the first of two at one place" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    elements = Xlsxrb::Elements
    looked_at = 0
    counted = Class.new(elements::Row) do
      define_method(:index) do
        looked_at += 1
        super()
      end
    end
    make = lambda do |type, index, *values|
      type.new(index: index, cells: values.map { |column, value| elements::Cell.new(row_index: index, column_index: column, value: value) })
    end
    ordered = elements::Worksheet.new(name: "S", rows: Array.new(1000) { |i| make.call(counted, i * 2, [1, i]) })
    looked_at = 0
    assert_equal([7, 7, nil, nil], [ordered["B15"].value, ordered.row_at(14).cells[0].value, ordered["B16"], ordered.row_at(5000)])
    assert_operator(looked_at, :<, 100)

    rows = [make.call(elements::Row, 4, [2, "c"], [0, "a"]), make.call(elements::Row, 1, [1, "first"], [1, "second"]), make.call(elements::Row, 4, [0, "other"], [3, "d"])]
    [rows, rows.rotate, [rows[1], rows[0], rows[2]]].each do |given|
      sheet = elements::Worksheet.new(name: "S", rows: given)
      first = given.find { |row| row.index == 4 }
      assert_equal([rows[1], first, first], [sheet.row_at(1), sheet.row_at(4), sheet.row_at(4.0)])
      assert_equal([nil] * 4, [sheet.row_at(0), sheet.row_at(2), sheet.row_at(5), sheet.row_at(nil)])
      assert_equal(["first", first.cell_at(0).value], [sheet["$b$2"].value, sheet["A5"].value])
      assert_equal(["first", first.cell_at(0).value, "c", "d"], sheet.cells.map(&:value))
    end
    sparse = elements::Worksheet.new(name: "S", rows: [make.call(elements::Row, 0, [2, "c"])])
    assert_equal([["c"], [nil, nil, "c"]], [sparse.cells.map(&:value), sparse.each_cell(pad_empty_cells: true).map(&:value)])
  end

  test "cell creates a valid cell" do
    cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "hello")
    assert(cell.valid?)
    assert_predicate(cell, :frozen?)
    assert_equal("hello", cell.value)
    assert_equal(0, cell.row_index)
    assert_equal(0, cell.column_index)
    assert_equal("A1", cell.ref)
  end

  test "cell handles max boundary coordinates (XFD1048576)" do
    max_cell = Xlsxrb::Elements::Cell.new(row_index: 1_048_575, column_index: 16_383, value: "max")
    assert(max_cell.valid?)
    assert_equal("XFD1048576", max_cell.ref)
    assert_equal([1_048_575, 16_383], Xlsxrb.parse_ref("XFD1048576"))

    # Out of boundary
    over_cell = Xlsxrb::Elements::Cell.new(row_index: 1_048_576, column_index: 16_384, value: "over")
    refute(over_cell.valid?)
    assert(over_cell.errors.map(&:to_s).any? { |e| e.include?("row_index must be < 1048576") })
    assert(over_cell.errors.map(&:to_s).any? { |e| e.include?("column_index must be < 16384") })
  end

  test "cell valid_coordinates? checks boundaries and types" do
    # Valid lower and upper boundaries
    assert_true(Xlsxrb::Elements::Cell.valid_coordinates?(0, 0))
    assert_true(Xlsxrb::Elements::Cell.valid_coordinates?(0, 16_383))
    assert_true(Xlsxrb::Elements::Cell.valid_coordinates?(1_048_575, 0))
    assert_true(Xlsxrb::Elements::Cell.valid_coordinates?(1_048_575, 16_383))
    assert_true(Xlsxrb::Elements::Cell.valid_coordinates?(100, 100))

    # Negative boundaries
    assert_false(Xlsxrb::Elements::Cell.valid_coordinates?(-1, 0))
    assert_false(Xlsxrb::Elements::Cell.valid_coordinates?(0, -1))
    assert_false(Xlsxrb::Elements::Cell.valid_coordinates?(-1, -1))

    # Upper boundary limit violations
    assert_false(Xlsxrb::Elements::Cell.valid_coordinates?(1_048_576, 0))
    assert_false(Xlsxrb::Elements::Cell.valid_coordinates?(0, 16_384))
    assert_false(Xlsxrb::Elements::Cell.valid_coordinates?(1_048_576, 16_384))

    # Non-integer types for row_index
    assert_false(Xlsxrb::Elements::Cell.valid_coordinates?("0", 0))
    assert_false(Xlsxrb::Elements::Cell.valid_coordinates?(nil, 0))
    assert_false(Xlsxrb::Elements::Cell.valid_coordinates?(0.0, 0))
    assert_false(Xlsxrb::Elements::Cell.valid_coordinates?(1.5, 0))
    assert_false(Xlsxrb::Elements::Cell.valid_coordinates?(:zero, 0))
    assert_false(Xlsxrb::Elements::Cell.valid_coordinates?([], 0))

    # Non-integer types for column_index
    assert_false(Xlsxrb::Elements::Cell.valid_coordinates?(0, "0"))
    assert_false(Xlsxrb::Elements::Cell.valid_coordinates?(0, nil))
    assert_false(Xlsxrb::Elements::Cell.valid_coordinates?(0, 0.0))
    assert_false(Xlsxrb::Elements::Cell.valid_coordinates?(0, 1.5))
    assert_false(Xlsxrb::Elements::Cell.valid_coordinates?(0, :zero))
    assert_false(Xlsxrb::Elements::Cell.valid_coordinates?(0, []))

    # Both non-integer
    assert_false(Xlsxrb::Elements::Cell.valid_coordinates?(nil, nil))
  end

  test "cell valid_value? checks supported and unsupported value types" do
    formula = Xlsxrb::Elements::Formula.new(expression: "SUM(A1:A10)")
    rich_text = Xlsxrb::Elements::RichText.new(runs: [{ text: "rich" }])
    cell_err = Xlsxrb::Elements::CellError.new(code: "#VALUE!")

    assert_true(Xlsxrb::Elements::Cell.valid_value?(nil))
    assert_true(Xlsxrb::Elements::Cell.valid_value?("test"))
    assert_true(Xlsxrb::Elements::Cell.valid_value?(100))
    assert_true(Xlsxrb::Elements::Cell.valid_value?(100.5))
    assert_true(Xlsxrb::Elements::Cell.valid_value?(2**80))
    assert_true(Xlsxrb::Elements::Cell.valid_value?(BigDecimal("1.5")))
    [Float::NAN, Float::INFINITY, -Float::INFINITY, BigDecimal("NaN"), BigDecimal("Infinity"), 1r / 3, Complex(1, 2)].each do |number|
      assert_false(Xlsxrb::Elements::Cell.valid_value?(number), number.inspect)
      assert_false(Xlsxrb::Elements::Cell.valid_number?(number), number.inspect)
    end
    [0, -1, 2**80, 0.5, -0.5, BigDecimal("1.5")].each { |number| assert_true(Xlsxrb::Elements::Cell.valid_number?(number), number.inspect) }
    [nil, "1", true, :a, Date.new(2026, 1, 1)].each { |other| assert_false(Xlsxrb::Elements::Cell.valid_number?(other), other.inspect) }
    assert_true(Xlsxrb::Elements::Cell.valid_value?(true))
    assert_true(Xlsxrb::Elements::Cell.valid_value?(false))
    assert_true(Xlsxrb::Elements::Cell.valid_value?(Date.new(2026, 1, 1)))
    assert_true(Xlsxrb::Elements::Cell.valid_value?(Time.now))
    assert_true(Xlsxrb::Elements::Cell.valid_value?(formula))
    assert_true(Xlsxrb::Elements::Cell.valid_value?(rich_text))
    assert_true(Xlsxrb::Elements::Cell.valid_value?(cell_err))

    assert_false(Xlsxrb::Elements::Cell.valid_value?({ formula: "A1" }))
    assert_false(Xlsxrb::Elements::Cell.valid_value?([{ text: "rich" }]))
    assert_false(Xlsxrb::Elements::Cell.valid_value?([1, 2, 3]))
    assert_false(Xlsxrb::Elements::Cell.valid_value?(:symbol))
    assert_false(Xlsxrb::Elements::Cell.valid_value?(Object.new))
    assert_false(Xlsxrb::Elements::Cell.valid_value?({ not_formula: 1 }))
  end

  test "cell accessors, type conversions, and formula handling" do
    formula = Xlsxrb::Elements::Formula.new(expression: "SUM(A1:A10)")
    cell = Xlsxrb::Elements::Cell.new(row_index: 2, column_index: 3, value: "123.45", formula: formula, style_index: 5)

    assert_equal("123.45", cell.value)
    assert_equal("123.45", cell.to_s)
    cell_int = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 42)
    assert_equal("42", cell_int.to_s)
    assert_instance_of(String, cell_int.to_s)
    cell_nil = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: nil)
    assert_equal("", cell_nil.to_s)
    assert_equal(123, cell.to_i)
    assert_instance_of(Float, cell.to_f)
    assert_in_delta(123.45, cell.to_f)
    assert_equal("123.45", cell.value)
    assert_equal("SUM(A1:A10)", cell.formula.expression)
    assert_equal(5, cell.style_index)
    assert_equal("D3", cell.ref)
    assert_equal(3, cell.column_index)
    assert_equal(2, cell.row_index)

    # String formula
    cell_str_f = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: true, formula: "A1+1")
    assert_equal("A1+1", cell_str_f.formula_expression)

    # to_date conversions
    date_val = Date.new(2025, 5, 20)
    assert_equal(date_val, Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: date_val).to_date)
    assert_equal(Date.new(2026, 1, 1), Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 46_023).to_date)
    assert_equal(Date.new(2025, 12, 31), Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "2025-12-31").to_date)
    assert_nil(Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "invalid-date").to_date)

    # to_time conversions
    time_val = Time.new(2025, 5, 20, 10, 30, 0, "+00:00")
    assert_equal(time_val, Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: time_val).to_time)
    assert_equal(Time.new(2026, 1, 1, 12, 0, 0, "+00:00"), Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 46_023.5).to_time)
    assert_equal(Time.utc(2025, 12, 31, 15), Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "2025-12-31 15:00:00").to_time)
    assert_nil(Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "invalid-time").to_time)
  end

  test "cell conversions handle all supported value types and out-of-range serials" do
    make = ->(val, **opts) { Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: val, **opts) }

    # Numeric (including negative and non-finite floats)
    assert_equal(42, make.call(42).to_i)
    assert_equal(42.0, make.call(42).to_f)
    assert_equal(123, make.call(123.45).to_i)
    assert_in_delta(123.45, make.call(123.45).to_f)
    assert_equal(-5, make.call(-5).to_i)
    assert_equal(-5.0, make.call(-5).to_f)

    assert_raises(FloatDomainError) { make.call(Float::NAN).to_i }
    assert_predicate(make.call(Float::NAN).to_f, :nan?)
    assert_raises(FloatDomainError) { make.call(Float::INFINITY).to_i }
    assert_predicate(make.call(Float::INFINITY).to_f, :infinite?)

    # String
    assert_equal(123, make.call("123.45").to_i)
    assert_in_delta(123.45, make.call("123.45").to_f)
    assert_equal(0, make.call("abc").to_i)
    assert_equal(0.0, make.call("abc").to_f)
    assert_equal(0, make.call("").to_i)
    assert_equal(0.0, make.call("").to_f)

    # Time (the serial number)
    time_val = Time.utc(2026, 1, 1, 12, 0, 0)
    assert_equal(46_023, make.call(time_val).to_i)
    assert_equal(46_023.5, make.call(time_val).to_f)
    assert_equal(Date.new(2026, 1, 1), make.call(time_val).to_date)
    assert_equal(time_val, make.call(time_val).to_time)

    # Date (to_time yields UTC midnight)
    date_val = Date.new(2026, 1, 1)
    assert_equal(46_023, make.call(date_val).to_i)
    assert_equal(46_023.0, make.call(date_val).to_f)
    assert_equal(date_val, make.call(date_val).to_date)
    converted_time = make.call(date_val).to_time
    assert_equal(Time.utc(2026, 1, 1), converted_time)
    assert_true(converted_time.utc?)

    # A file has no time zone, so the hour stays.
    dt_val = DateTime.new(2026, 1, 1, 9, 30, 0, "+09:00")
    assert_equal(Time.utc(2026, 1, 1, 9, 30), make.call(dt_val).to_time)

    # RichText (A1: plain text conversion)
    rt_num = Xlsxrb.rich_text("42.5")
    assert_equal(42, make.call(rt_num).to_i)
    assert_equal(42.5, make.call(rt_num).to_f)
    assert_equal("42.5", make.call(rt_num).to_s)
    rt_date = Xlsxrb.rich_text("2026-01-01")
    assert_equal(Date.new(2026, 1, 1), make.call(rt_date).to_date)
    assert_equal(Time.utc(2026, 1, 1), make.call(rt_date).to_time)

    # Formula (B1: delegate to cached_value)
    f_num = Xlsxrb.formula("1+1", cached_value: 42)
    assert_equal(42, make.call(f_num).to_i)
    assert_equal(42.0, make.call(f_num).to_f)
    f_str = Xlsxrb.formula("1+1", cached_value: "7.5")
    assert_equal(7, make.call(f_str).to_i)
    assert_in_delta(7.5, make.call(f_str).to_f)
    f_nil = Xlsxrb.formula("1+1")
    assert_equal(0, make.call(f_nil).to_i)
    assert_equal(0.0, make.call(f_nil).to_f)
    assert_nil(make.call(f_nil).to_date)
    assert_nil(make.call(f_nil).to_time)
    f_date = Xlsxrb.formula("TODAY()", cached_value: 46_023)
    assert_equal(Date.new(2026, 1, 1), make.call(f_date).to_date)
    assert_equal(Time.utc(2026, 1, 1), make.call(f_date).to_time)

    # nil, booleans, CellError (C1: 0 / 0.0 / nil)
    [nil, true, false, Xlsxrb::Elements::CellError::DIV0].each do |v|
      c = make.call(v)
      assert_equal(0, c.to_i, "Expected 0 for #{v.inspect}.to_i")
      assert_equal(0.0, c.to_f, "Expected 0.0 for #{v.inspect}.to_f")
      assert_instance_of(Integer, c.to_i)
      assert_instance_of(Float, c.to_f)
      assert_nil(c.to_date, "Expected nil for #{v.inspect}.to_date")
      assert_nil(c.to_time, "Expected nil for #{v.inspect}.to_time")
    end

    # Out-of-range numeric serials return nil for to_date / to_time
    [-1, Float::NAN, Float::INFINITY, 10_000_000].each do |bad_serial|
      c = make.call(bad_serial)
      assert_nil(c.to_date, "Expected nil for #{bad_serial.inspect}.to_date")
      assert_nil(c.to_time, "Expected nil for #{bad_serial.inspect}.to_time")
    end

    # date1904 support on to_date / to_time
    c1904 = make.call(0, date1904: true)
    assert_equal(Date.new(1904, 1, 1), c1904.to_date)
    assert_equal(Time.utc(1904, 1, 1), c1904.to_time)
  end

  # Values of which each keyword of a value object takes one, and those for the keywords that need another.
  KEYWORD_VALUES = [
    true, false, 1, 2, 0.5, "A1", "a", "0", "b", "FF0000", Time.at(0).utc, :x, ["a"], { 0 => ["a"] }, { color: "FF0000" }, { color: "FF0000", radius: 1 }, { color: "FF0000", distance: 1 }, { rgb: "FF0000" }, { bold: true }, { none: true },
    { name: "a" }, { text: "a" }, { size: 10 }, { width: 1 }, { width: 0.5 }, { left: 1 }, { radius: 1 }, { value: 1 }, { show_value: true }, { format_code: "0" }, { symbol: :dot }, { type: :none }, { preset: :percent5 }, { index: 0 },
    { ref: "A1:A2" }, { stops: [{ position: 0, color: "FF0000" }] }, [{ index: 0 }], [{ values: "S!$A$1" }], [{ ref: "A1:A2" }], [{ name: "a" }], [{ sqref: "A2" }]
  ].freeze
  KEYWORD_VALUES_BY_NAME = {
    code: %w[#REF!], type: %i[string date above_average percent], layout: [{ x: 0.5 }], color_scale: [{ thresholds: [{ type: :min }, { type: :max }], colors: %w[FF0000 00FF00] }], thresholds: [[{ type: :min }, { type: :max }]], colors: [%w[FF0000 00FF00]],
    up_bars: [{}], down_bars: [{}], label: [{}], reflection: [{}], header_footer: [{ odd_header: "a" }], page_setup: [{ orientation: :landscape }], records: [[[1]]], effects: [{ glow: { color: "FF0000", radius: 1 } }],
    styles: [{ fonts: [] }], defined_names: [[{ name: "a", value: "1" }]], workbook_properties: [{ code_name: "a" }], workbook_view: [{ show_sheet_tabs: false }], calculation_properties: [{ full_calculation_on_load: true }],
    core_properties: [{ title: "a" }], app_properties: [{ company: "a" }], workbook_protection: [{ lock_structure: true }], sparklines: [[{ location_ref: "A1", data_ref: "A2:A3" }]], category_ref_type: %i[number],
    stops: [[{ position: 0, color: "FF0000" }]], custom_dash: [[{ dash: 1, space: 1 }]], recent: [[{ rgb: "FF0000" }]], elements: [[{ type: :blank_row }]], transforms: [[{ type: :tint, value: 1 }]], spacing: [{ before: 1 }], tab_stops: [[{ position: 1 }]], runs: [[{ text: "a" }]], paragraph_properties: [{ level: 1 }], paragraphs: [[{ text: "a" }]],
    text_body: [{ wrap: :none }], adjust_values: [[{ name: "a", formula: "val 1" }]], custom_filters: [[{ operator: :equal, value: "1" }]], color_filter: [{ differential_format_id: 1 }], icon_filter: [{ icon_set: :three_arrows }],
    date_group_items: [[{ year: 2024, date_time_grouping: :year }]], icon_style: %i[three_arrows], icon_set: %i[three_arrows], operator: %i[equal], date_time_grouping: %i[year], legend: [{ position: :left }],
    category_axis: [{ delete: true }], value_axis: [{ delete: true }], series_axis: [{ delete: true }], view_3d: [{ rotation_x: 1 }], protection: [{ data: true }], print_settings: [{ page_margins: { left: 1 } }], custom_split: [[1]],
    plot_area: [{ fill: { none: true } }], chart_space: [{ fill: { none: true } }], floor: [{ fill: { none: true } }], warp: [{ preset: :text_plain }], print_titles: [{ rows: "1:1" }], phonetic_properties: [{ font_id: 1 }], side_wall: [{ fill: { none: true } }], back_wall: [{ fill: { none: true } }], freeze_pane: [{ row: 1 }],
    print_options: [{ headings: true }], sheet_protection: [{ sheet: true }], sheet_view: [{ zoom_scale: 80 }], sheet_properties: [{ code_name: "a" }], sheet_format: [{ default_row_height: 20 }], split_pane: [{ x_split: 1 }],
    protected_ranges: [[{ name: "a", sqref: "A1" }]], ignored_errors: [[{ sqref: "A1", formula: true }]], sheet_calculation_properties: [{ full_calculation_on_load: true }], background_image: [{ data: "x".b }],
    header_footer_images: [[{ position: :left_header }]], cache: [{ source_ref: "A1:A2" }], row_fields: [[1]], column_fields: [[1]], page_fields: [[{ field: 1 }]], data_fields: [[{ field: 1 }]]
  }.freeze
  # A comment has its place with all of these, and the others are taken from a file under other names, or not at all. paragraph
  # is the name of paragraph_properties before 0.5.1, which test/contract/deprecations_test.rb tests.
  KEYWORDS_APART = {
    Comment: %i[from_column from_column_offset from_row from_row_offset to_column to_column_offset to_row to_row_offset], PivotTable: %i[source_name items field_attrs], Worksheet: %i[selection],
    Shape: %i[custom_geometry paragraph], DrawingTextParagraph: %i[paragraph]
  }.freeze
  # The attributes of a file that are on where they are not given, by the class that has them.
  PREDICATES_ON_BY_DEFAULT = {
    HeaderFooter: %i[scale_with_document align_with_margins], PivotCache: %i[save_data enable_refresh], PrintOptions: %i[grid_lines_set], PivotField: %i[subtotal_top outline default_subtotal compact],
    SheetProtection: %i[allow_objects allow_scenarios allow_select_locked_cells allow_select_unlocked_cells], Border: %i[outline], DrawingReflection: %i[rotate_with_shape], DrawingBlur: %i[grow], DrawingOuterShadow: %i[rotate_with_shape],
    CellProtection: %i[locked], DrawingParagraph: %i[east_asian_line_break latin_line_break], Shape: %i[locks_text locks_with_sheet prints_with_sheet], Image: %i[locks_with_sheet prints_with_sheet],
    SheetProperties: %i[enable_format_conditions_calculation auto_page_breaks published summary_below show_outline_symbols summary_right], FilterColumn: %i[show_button], DrawingFont: %i[dirty smart_tag_clean], Table: %i[header_row_shown],
    PivotTable: %i[row_grand_totals column_grand_totals compact_data show_headers show_missing show_multiple_label show_data_drop_down show_data_tips show_member_property_tips show_drill visual_totals enable_drill preserve_formatting multiple_field_filters compact],
    OutlineProperties: %i[summary_below summary_right show_outline_symbols], ConditionalFormatThreshold: %i[greater_than_or_equal], DataBar: %i[show_value], IconSet: %i[show_value percent], ColorFilter: %i[cell_color], Top10Filter: %i[top],
    Chart: %i[locks_with_sheet prints_with_sheet], TableStyle: %i[pivot table], WorkbookView: %i[show_sheet_tabs], PageSetup: %i[use_printer_defaults],
    SheetView: %i[show_grid_lines show_row_column_headers show_zeros show_ruler default_grid_color show_outline_symbols show_white_space]
  }.freeze

  # Yields each class of value objects, its keywords, and the least that it can be made of.
  def each_value_class
    Xlsxrb::Elements.constants.sort.each do |name|
      klass = Xlsxrb::Elements.const_get(name)
      next unless klass.is_a?(Class) && klass.instance_methods(false).any?

      parameters = klass.instance_method(:initialize).parameters
      required = parameters.filter_map { |kind, key| key if kind == :keyreq }
      least = [1, "A1", "a", [], :x, "#N/A"].repeated_permutation(required.size).lazy.map { |values| required.zip(values).to_h }.find { |given| made(klass, given) }
      assert_not_nil(least, name)
      yield name, klass, parameters.filter_map { |kind, key| key if %i[key keyreq].include?(kind) }, least
    end
  end

  # Returns the object, or nil for a value that the keyword does not take, as most of the values are.
  def made(klass, given)
    klass.new(**given)
  rescue ArgumentError, TypeError, NoMethodError
    nil
  end

  test "each keyword of a value object gives the attribute of its name" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    lost = []
    each_value_class do |name, klass, keywords, least|
      (keywords - KEYWORDS_APART.fetch(name, [])).each do |keyword|
        reader = [:"#{keyword}?", :"#{keyword}s?"].find { |name| klass.method_defined?(name) } || keyword
        without = klass.new(**least).public_send(reader)
        values = KEYWORD_VALUES_BY_NAME.fetch(keyword, []) + KEYWORD_VALUES
        lost << "#{name} #{keyword}" if values.none? { |value| made(klass, { **least, keyword => value })&.then { |made| made.public_send(reader) != without } }
      end
    end
    assert_equal([], lost)
  end

  test "a predicate of a value object is true or false, and what the file format says where nothing is given" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    others = { Cell: %i[formula hyperlink comment] }
    each_value_class do |name, klass, keywords, least|
      (keywords.select { |keyword| klass.method_defined?(:"#{keyword}?") } - others.fetch(name, [])).each do |keyword|
        on = PREDICATES_ON_BY_DEFAULT.fetch(name, []).include?(keyword)
        assert_equal([true, false, on, on], [{ keyword => true }, { keyword => false }, { keyword => nil }, {}].map { |given| klass.new(**least, **given).public_send(:"#{keyword}?") }, "#{name} #{keyword}")
      end
    end
  end

  test "cell formula predicate and expression methods" do
    cell_no_f = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 42)
    assert_false(cell_no_f.formula?)
    assert_nil(cell_no_f.formula_expression)

    cell_str_f = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 42, formula: "SUM(A1:A10)")
    assert_true(cell_str_f.formula?)
    assert_equal("SUM(A1:A10)", cell_str_f.formula_expression)

    f_obj = Xlsxrb::Elements::Formula.new(expression: "B1*2", cached_value: 100)
    cell_obj_f = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 100, formula: f_obj)
    assert_true(cell_obj_f.formula?)
    assert_equal("B1*2", cell_obj_f.formula_expression)

    cell_empty_f = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 42, formula: "")
    assert_false(cell_empty_f.formula?)
    assert_nil(cell_empty_f.formula_expression)
  end

  test "cell equality, hashing, with copy, and pattern matching" do
    c1 = Xlsxrb::Elements::Cell.new(row_index: 1, column_index: 1, value: 10, formula: "A1", style_index: 1)
    c2 = Xlsxrb::Elements::Cell.new(row_index: 1, column_index: 1, value: 10, formula: "A1", style_index: 1)
    c3 = Xlsxrb::Elements::Cell.new(row_index: 1, column_index: 1, value: 20, formula: "A1", style_index: 1)

    assert_equal(c1, c2)
    assert(c1.eql?(c2))
    assert_equal(c1.hash, c2.hash)
    refute_equal(c1, c3)
    refute_equal(c1, "not-a-cell")

    # with
    c1_modified = c1.with(value: 99, style_index: 2)
    assert_equal(99, c1_modified.value)
    assert_equal(2, c1_modified.style_index)
    assert_equal(c1.row_index, c1_modified.row_index)
    assert_equal(c1.formula, c1_modified.formula)

    # pattern matching
    assert_equal(1, c1.deconstruct_keys(%i[row_index value])[:row_index])
    assert_equal(10, c1.deconstruct_keys(%i[row_index value])[:value])
    assert_equal({ ref: "B2", row_index: 1, column_index: 1, value: 10, formula: Xlsxrb::Elements::Formula.new(expression: "A1"), style_index: 1, number_format: nil, hyperlink: nil, comment: nil, threaded_comments: [] }, c1.deconstruct_keys(nil))
    case c1
    in { ref: "B2", value: 10 }
      assert_true(true)
    else
      flunk "pattern matching failed on Cell"
    end
  end

  test "cell hyperlink predicate and url accessor" do
    cell_no_link = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "Text")
    assert_false(cell_no_link.hyperlink?)
    assert_nil(cell_no_link.url)
    assert_nil(cell_no_link.hyperlink)

    cell_link = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "Google", hyperlink: { url: "https://google.com", tooltip: "Search" })
    assert_true(cell_link.hyperlink?)
    assert_equal("https://google.com", cell_link.url)
    assert_equal("Search", cell_link.tooltip)
    assert_instance_of(Xlsxrb::Elements::Hyperlink, cell_link.hyperlink)
    assert_equal(Xlsxrb::Elements::Hyperlink.new(url: "https://google.com", tooltip: "Search"), cell_link.hyperlink)
    assert_equal({ url: "https://google.com", tooltip: "Search" }, cell_link.hyperlink.to_h)

    cell_loc = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, hyperlink: { location: "Sheet2!A1" })
    assert_true(cell_loc.hyperlink?)
    assert_equal("Sheet2!A1", cell_loc.url)
    assert_nil(cell_loc.tooltip)

    cell_str = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, hyperlink: "https://ruby-lang.org")
    assert_true(cell_str.hyperlink?)
    assert_equal("https://ruby-lang.org", cell_str.url)
    assert_nil(cell_str.tooltip)

    # First-class Elements::Hyperlink and Xlsxrb.hyperlink
    hl = Xlsxrb.hyperlink("https://example.com", display: "Example Site", tooltip: "Visit website", location: "Sheet1!A1")
    assert_instance_of(Xlsxrb::Elements::Hyperlink, hl)
    assert_equal("https://example.com", hl.url)
    assert_equal("Example Site", hl.display)
    assert_equal("Visit website", hl.tooltip)
    assert_equal("Sheet1!A1", hl.location)
    assert_equal("https://example.com", hl.url)
    assert_equal("Visit website", hl.tooltip)
    assert_equal("https://example.com", hl.to_s)
    assert_equal({ url: "https://example.com", display: "Example Site", tooltip: "Visit website", location: "Sheet1!A1" }, hl.to_h)

    cell_hl = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, hyperlink: hl)
    assert_true(cell_hl.hyperlink?)
    assert_equal("https://example.com", cell_hl.url)
    assert_equal("Visit website", cell_hl.tooltip)

    assert_false(Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, hyperlink: "").hyperlink?)
    assert_false(Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, hyperlink: {}).hyperlink?)
    assert_nil(Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, hyperlink: "").url)
    assert_nil(Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, hyperlink: "").tooltip)
  end

  test "cell comment predicate and text accessor" do
    cell_no_comment = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "Text")
    assert_false(cell_no_comment.comment?)
    assert_nil(cell_no_comment.comment)
    assert_nil(cell_no_comment.comment_text)

    cell_comment = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "Text", comment: { author: "Author", text: "Important Note" })
    assert_true(cell_comment.comment?)
    assert_equal("Important Note", cell_comment.comment_text)
    expected_comment = Xlsxrb::Elements::Comment.new(author: "Author", text: "Important Note")
    assert_equal(expected_comment, cell_comment.comment)
    assert_equal("Author", cell_comment.comment.author)
    assert_equal("Important Note", cell_comment.comment.text)

    cell_str = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, comment: "Inline note")
    assert_true(cell_str.comment?)
    assert_equal("Inline note", cell_str.comment_text)

    assert_false(Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, comment: "").comment?)
    assert_false(Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, comment: {}).comment?)
    assert_nil(Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, comment: "").comment_text)
  end

  test "worksheet hyperlinks and hyperlink coordinate lookup" do
    links = { "A1" => { url: "https://example.com" }, "B2" => { location: "Sheet2!A1" } }
    ws = Xlsxrb::Elements::Worksheet.new(name: "Sheet1", hyperlinks: links)

    assert_equal(links.map { |ref, h| Xlsxrb::Elements::Hyperlink.new(**h, ref: ref) }, ws.hyperlinks)
    assert_equal("https://example.com", ws.hyperlink("A1").url)
    assert_equal("https://example.com", ws.hyperlink("a1").url)
    assert_equal("https://example.com", ws.hyperlink(:A1).url)
    assert_equal("https://example.com", ws.hyperlink(0, 0).url)
    assert_equal("hyperlink takes the index of a row from 0 with a column, got nil", rejection { ws.hyperlink(nil, 0) }) unless defined?(RBS::Test)
    assert_equal("https://example.com", ws.hyperlink(0, "A").url)
    assert_equal("https://example.com", ws.hyperlink(0, :A).url)
    assert_equal("Sheet2!A1", ws.hyperlink("B2").location)
    assert_equal("Sheet2!A1", ws.hyperlink(1, 1).location)
    assert_equal("Sheet2!A1", ws.hyperlink(1, "B").location)
    assert_equal("Sheet2!A1", ws.hyperlink(1, :B).location)
    assert_nil(ws.hyperlink("C3"))
    assert_nil(ws.hyperlink(2, 2))
    assert_nil(ws.hyperlink(2, "C"))
    assert_nil(ws.hyperlink(2, :C))
  end

  test "worksheet comments and comment coordinate lookup" do
    comments = [{ ref: "A1", author: "Tester", text: "Hello" }, { ref: "B2", author: "Reviewer", text: "Check this" }]
    ws = Xlsxrb::Elements::Worksheet.new(name: "Sheet1", comments: comments)

    wrapped = comments.map { |c| Xlsxrb::Elements::Comment.new(**c) }
    assert_equal(wrapped, ws.comments)
    assert_equal(wrapped[0], ws.comment("A1"))
    assert_equal("Hello", ws.comment("A1").text)
    assert_equal("Hello", ws.comment("a1").text)
    assert_equal("Hello", ws.comment(:A1).text)
    assert_equal("Hello", ws.comment(0, 0).text)
    assert_equal("comment takes the index of a row from 0 with a column, got nil", rejection { ws.comment(nil, 0) }) unless defined?(RBS::Test)
    assert_equal("Hello", ws.comment(0, "A").text)
    assert_equal("Hello", ws.comment(0, :A).text)
    assert_equal(wrapped[1], ws.comment("B2"))
    assert_equal("Check this", ws.comment(1, 1).text)
    assert_equal("Check this", ws.comment(1, "B").text)
    assert_equal("Check this", ws.comment(1, :B).text)
    assert_nil(ws.comment("C3"))
    assert_nil(ws.comment(2, 2))
    assert_nil(ws.comment(2, "C"))
    assert_nil(ws.comment(2, :C))
  end

  test "cell with negative row_index is invalid" do
    cell = Xlsxrb::Elements::Cell.new(row_index: -1, column_index: 0, value: "x")
    assert(cell.errors.map(&:to_s).any? { |e| e.include?("row_index must be a non-negative Integer") && e.include?("-1") })
  end

  test "cell with negative column_index is invalid" do
    cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: -1, value: "x")
    assert(cell.errors.map(&:to_s).any? { |e| e.include?("column_index must be a non-negative Integer") && e.include?("-1") })
  end

  test "cell with too large row_index is invalid" do
    cell = Xlsxrb::Elements::Cell.new(row_index: 1_048_576, column_index: 0)
    assert(cell.errors.map(&:to_s).any? { |e| e.include?("row_index must be < 1048576") && e.include?("1048576") })
  end

  test "cell with too large column_index is invalid" do
    cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 16_384)
    assert(cell.errors.map(&:to_s).any? { |e| e.include?("column_index must be < 16384") && e.include?("16384") })
  end

  test "cell validate edge cases and all supported/unsupported types" do
    # Non-integer indices
    errs1 = Xlsxrb::Elements::Cell.validate("0", :zero, "val").map(&:to_s)
    assert(errs1.any? { |e| e.include?("row_index must be a non-negative Integer") })
    assert(errs1.any? { |e| e.include?("column_index must be a non-negative Integer") })

    # Unsupported value type
    errs2 = Xlsxrb::Elements::Cell.validate(0, 0, Object.new).map(&:to_s)
    assert(errs2.any? { |e| e.include?("unsupported value type: Object") })

    # All valid types return empty errors
    assert_empty(Xlsxrb::Elements::Cell.validate(0, 0, nil))
    assert_empty(Xlsxrb::Elements::Cell.validate(0, 0, "text"))
    assert_empty(Xlsxrb::Elements::Cell.validate(0, 0, 100))
    assert_empty(Xlsxrb::Elements::Cell.validate(0, 0, 12.34))
    assert_empty(Xlsxrb::Elements::Cell.validate(0, 0, true))
    assert_empty(Xlsxrb::Elements::Cell.validate(0, 0, false))
    assert_empty(Xlsxrb::Elements::Cell.validate(0, 0, Date.today))
    assert_empty(Xlsxrb::Elements::Cell.validate(0, 0, Time.now))
    assert_empty(Xlsxrb::Elements::Cell.validate(0, 0, "\xE9".dup.force_encoding("ISO-8859-1")))
    broken = "caf\xE9#{"a" * 60}"
    assert_equal(["cell text has bytes that are no characters in UTF-8 (got #{broken[0, 60].inspect})"], Xlsxrb::Elements::Cell.validate(0, 0, broken).map(&:message))
    assert_empty(Xlsxrb::Elements::Cell.validate(0, 0, Xlsxrb::Elements::Formula.new(expression: "SUM(A1)")))
    errs_hash = Xlsxrb::Elements::Cell.validate(0, 0, { formula: "SUM(A1)" }).map(&:to_s)
    assert_equal(1, errs_hash.size)
    assert_include(errs_hash.first, "unsupported value type")
    assert_empty(Xlsxrb::Elements::Cell.validate(0, 0, Xlsxrb::Elements::RichText.new(runs: [])))
    assert_empty(Xlsxrb::Elements::Cell.validate(0, 0, Xlsxrb::Elements::CellError.new(code: "#REF!")))

    # Combined: invalid row with supported Formula value should only report row error
    [Class.new(String).new("a\xFF"), "a\xFF".b].each { |text| assert_equal(1, Xlsxrb::Elements::Cell.validate(0, 0, text).size) }

    # A number that a Float does not hold, and text that is too long, are reported by themselves.
    require "bigdecimal"
    max = Float::MAX.to_i
    large = ["cell number is larger than #{Float::MAX}, and Excel does not open a file with it"]
    [10**400, -(10**400), BigDecimal("1e400")].each { |number| assert_equal(large, Xlsxrb::Elements::Cell.validate(0, 0, number).map(&:message)) }
    [max, -max, BigDecimal("1.5"), Rational(1, 3)].each { |number| assert_same(Xlsxrb::Elements::EMPTY_ERRORS, Xlsxrb::Elements::Cell.validate(0, 0, number)) if Xlsxrb::Elements::Cell.valid_value?(number) }
    [Float::NAN, Float::INFINITY].each { |number| assert_equal(["unsupported value type: Float (#{number})"], Xlsxrb::Elements::Cell.validate(0, 0, number).map { |error| error.message[/\A.*?\)/] }) }
    assert_equal(["cell text exceeds Excel limit of 32,767 characters (counted in UTF-16 code units, got 32768)"], Xlsxrb::Elements::Cell.validate(0, 0, "x" * 32_768).map(&:message))
    ["x" * 32_767, "\u3042" * 32_767].each { |text| assert_same(Xlsxrb::Elements::EMPTY_ERRORS, Xlsxrb::Elements::Cell.validate(0, 0, text)) }

    errs3 = Xlsxrb::Elements::Cell.validate(-1, 0, Xlsxrb::Elements::Formula.new(expression: "A1")).map(&:to_s)
    assert_equal(1, errs3.size)
    assert(errs3.first.include?("row_index must be a non-negative Integer"))
  end

  test "cell column_letter converts index to Excel column" do
    assert_equal("A", Xlsxrb.column_letter(0))
    assert_equal("Z", Xlsxrb.column_letter(25))
    assert_equal("AA", Xlsxrb.column_letter(26))
    assert_equal("AZ", Xlsxrb.column_letter(51))
    assert_equal("XFD", Xlsxrb.column_letter(16_383))
    [16_384, 18_277].each { |index| assert_raise(ArgumentError) { Xlsxrb.column_letter(index) } }

    # Cached array identity
    assert_same(Xlsxrb.column_letter(0), Xlsxrb.column_letter(0))
    assert_same(Xlsxrb.column_letter(25), Xlsxrb.column_letter(25))
  end

  test "cell column_letter raises ArgumentError for invalid index" do
    omit "RBS runtime hooks intercept ArgumentError" if defined?(RBS::Test)

    err_neg = assert_raises(ArgumentError) { Xlsxrb.column_letter(-1) }
    assert_equal("Column index must be a non-negative Integer, got -1", err_neg.message)

    err_str = assert_raises(ArgumentError) { Xlsxrb.column_letter("0") }
    assert_equal('Column index must be a non-negative Integer, got "0"', err_str.message)

    err_sym = assert_raises(ArgumentError) { Xlsxrb.column_letter(:foo) }
    assert_equal("Column index must be a non-negative Integer, got :foo", err_sym.message)

    err_flt = assert_raises(ArgumentError) { Xlsxrb.column_letter(1.5) }
    assert_equal("Column index must be a non-negative Integer, got 1.5", err_flt.message)
  end

  test "column_index rejects a String of digits and a column beyond XFD" do
    %w[0 25 16384].each do |digits|
      error = assert_raises(ArgumentError) { Xlsxrb.column_index(digits) }
      assert_equal("Invalid column letter: #{digits.inspect}; pass an Integer for a column index", error.message)
    end

    assert_equal(16_383, Xlsxrb.column_index(16_383))
    assert_equal(16_383, Xlsxrb.column_index(:XFD))
    { 16_384 => "16384", "XFE" => '"XFE"', :xfe => ":xfe", "AAAA" => '"AAAA"' }.each do |column, shown|
      error = assert_raises(ArgumentError) { Xlsxrb.column_index(column) }
      assert_equal("Column #{shown} is beyond the last column, XFD (index 16383)", error.message)
    end
  end

  test "cell column_index converts letters, symbols, and integers correctly" do
    # Integer pass-through
    assert_equal(0, Xlsxrb.column_index(0))
    assert_equal(26, Xlsxrb.column_index(26))
    err_neg_int = assert_raises(ArgumentError) { Xlsxrb.column_index(-1) }
    assert_equal("Column index must be >= 0, got -1", err_neg_int.message)

    # Symbol conversion
    assert_equal(0, Xlsxrb.column_index(:A))
    assert_equal(25, Xlsxrb.column_index(:Z))
    assert_equal(26, Xlsxrb.column_index(:AA))

    # Letter string conversion (both upper and lowercase)
    assert_equal(0, Xlsxrb.column_index("A"))
    assert_equal(0, Xlsxrb.column_index("a"))
    assert_equal(25, Xlsxrb.column_index("z"))
    assert_equal(26, Xlsxrb.column_index("aa"))
    assert_equal(51, Xlsxrb.column_index("AZ"))
    assert_equal(16_383, Xlsxrb.column_index("XFD"))
  end

  test "cell column_index raises ArgumentError for invalid values" do
    err_neg_str = assert_raises(ArgumentError) { Xlsxrb.column_index("-1") }
    assert_equal('Invalid column letter: "-1"; pass an Integer for a column index', err_neg_str.message)

    err_excl = assert_raises(ArgumentError) { Xlsxrb.column_index("!") }
    assert_equal('Invalid column letter: "!"', err_excl.message)

    err_mixed = assert_raises(ArgumentError) { Xlsxrb.column_index("A1") }
    assert_equal('Invalid column letter: "A1"', err_mixed.message)

    err_empty = assert_raises(ArgumentError) { Xlsxrb.column_index("") }
    assert_equal('Invalid column letter: ""', err_empty.message)

    err_sym = assert_raises(ArgumentError) { Xlsxrb.column_index(:bad!) }
    assert_equal("Invalid column letter: :bad!", err_sym.message)
  end

  test "cell parse_ref converts A1-style to indices" do
    assert_equal([0, 0], Xlsxrb.parse_ref("A1"))
    assert_equal([9, 1], Xlsxrb.parse_ref("B10"))
    assert_equal([0, 26], Xlsxrb.parse_ref("AA1"))
  end

  test "cell parse_ref handles lowercase, edge cases, and invalid inputs" do
    assert_raise(ArgumentError) { Xlsxrb.parse_ref(nil) } unless defined?(RBS::Test)
    ["", "123", "1A", "A", "ABC", "A0", "A-1", "invalid_ref", "A1_trailing"].each do |bad|
      assert_raise(ArgumentError, "expected ArgumentError for #{bad.inspect}") { Xlsxrb.parse_ref(bad) }
    end

    # Lowercase reference
    assert_equal([0, 0], Xlsxrb.parse_ref("a1"))
    assert_equal([9, 1], Xlsxrb.parse_ref("b10"))
    assert_equal([99, 26], Xlsxrb.parse_ref("aa100"))
  end

  test "cell ref round-trips" do
    cell = Xlsxrb::Elements::Cell.new(row_index: 5, column_index: 27, value: 42)
    parsed = Xlsxrb.parse_ref(cell.ref)
    assert_equal([5, 27], parsed)
  end

  test "cell unmapped_data defaults to empty hash" do
    cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0)
    assert_equal({}, cell.unmapped_data)
  end

  test "cell supports various value types" do
    [42, 3.14, "text", true, false, nil].each do |val|
      cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: val)
      assert(cell.valid?, "Expected valid cell for value \#{val.inspect}")
    end
  end

  test "cell with unsupported value type is invalid" do
    cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: [1, 2, 3])
    assert(cell.errors.map(&:to_s).any? { |e| e.include?("unsupported value type") })
  end

  test "cell with formula" do
    cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 10, formula: "SUM(A2:A5)")
    assert_equal(Xlsxrb::Elements::Formula.new(expression: "SUM(A2:A5)"), cell.formula)
    assert(cell.valid?)
  end

  # --- Row ---

  test "row creates a valid row" do
    cells = [Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "a")]
    row = Xlsxrb::Elements::Row.new(index: 0, cells: cells)
    assert(row.valid?)
    assert_equal(0, row.index)
    assert_equal(1, row.cells.size)
  end

  test "row with negative index is invalid" do
    row = Xlsxrb::Elements::Row.new(index: -1)
    refute(row.valid?)
    assert(row.errors.map(&:to_s).any? { |e| e.include?("index must be a non-negative Integer") })
  end

  test "row with too large index is invalid" do
    row = Xlsxrb::Elements::Row.new(index: 1_048_576)
    refute(row.valid?)
    assert(row.errors.map(&:to_s).any? { |e| e.include?("index must be < 1048576") && e.include?("max row is 1048575") })
  end

  test "row validate checks non-integer index and non-array cells" do
    errs = Xlsxrb::Elements::Row.validate("invalid", "not-an-array").map(&:to_s)
    assert_equal(["index must be a non-negative Integer (got \"invalid\")", "cells must be an Array (got String)"], errs)
    assert_equal(["index must be a non-negative Integer (got nil)"], Xlsxrb::Elements::Row.validate(nil, []).map(&:to_s))
    assert_equal(["index must be a non-negative Integer (got -1)"], Xlsxrb::Elements::Row.validate(-1, []).map(&:to_s))
    assert_equal(["index must be < 1048576 (got 1048576, max row is 1048575)"], Xlsxrb::Elements::Row.validate(1_048_576, []).map(&:to_s))
    assert_equal(["index must be < 1048576 (got 1048577, max row is 1048575)"], Xlsxrb::Elements::Row.validate(1_048_577, []).map(&:to_s))
    assert_same(Xlsxrb::Elements::EMPTY_ERRORS, Xlsxrb::Elements::Row.validate(0, Class.new(Array).new))
    assert_equal([], Xlsxrb::Elements::Row.validate(0, []))
    assert_equal([], Xlsxrb::Elements::Row.validate(1_048_575, []))
  end

  test "Row.valid_index? checks OOXML row bounds" do
    assert_equal(true, Xlsxrb::Elements::Row.valid_index?(0))
    assert_equal(true, Xlsxrb::Elements::Row.valid_index?(1_048_575))
    assert_equal(false, Xlsxrb::Elements::Row.valid_index?(-1))
    assert_equal(false, Xlsxrb::Elements::Row.valid_index?(1_048_576))
    assert_equal(false, Xlsxrb::Elements::Row.valid_index?("0"))
    assert_equal(false, Xlsxrb::Elements::Row.valid_index?(nil))
  end

  test "row cell_at returns cell by column index" do
    c1 = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "A")
    c2 = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 2, value: "C")
    row = Xlsxrb::Elements::Row.new(index: 0, cells: [c1, c2])

    assert_equal("A", row.cell_at(0).value)
    assert_equal("C", row.cell_at(2).value)
    assert_nil(row.cell_at(1))
  end

  test "row values returns array with nils for gaps" do
    c1 = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 1)
    c2 = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 2, value: 3)
    row = Xlsxrb::Elements::Row.new(index: 0, cells: [c1, c2])

    assert_equal([1, nil, 3], row.values)
  end

  test "row accessors, enumeration, and conversion to_a" do
    c1 = Xlsxrb::Elements::Cell.new(row_index: 2, column_index: 0, value: "hello")
    c2 = Xlsxrb::Elements::Cell.new(row_index: 2, column_index: 2, value: "world")
    row = Xlsxrb::Elements::Row.new(index: 2, cells: [c1, c2], height: 30.0, hidden: true, custom_height: true, collapsed: true, outline_level: 1)

    assert(row.valid?)
    assert_equal(c1, row[0])
    assert_nil(row[1])
    assert_equal(c2, row[2])
    assert_equal(c1, row["A"])
    assert_nil(row["B"])
    assert_equal(c2, row["C"])

    # cell_at looks up by column_index
    assert_equal(c1, row.cell_at(0))
    assert_nil(row.cell_at(1))
    assert_equal(c2, row.cell_at(2))

    # Attribute getters & predicates
    assert_equal(2, row.index)
    assert_in_delta(30.0, row.height)
    assert_equal(true, row.hidden?)
    assert_equal(true, row.custom_height?)
    assert_equal(true, row.collapsed?)
    assert_equal(1, row.outline_level)

    expected_attrs = {
      index: 2,
      height: 30.0,
      hidden: true,
      custom_height: true,
      collapsed: true,
      outline_level: 1
    }
    assert_equal(expected_attrs, row.attributes)
    assert(row.attributes.frozen?)

    # Defaults and false predicates
    default_row = Xlsxrb::Elements::Row.new(index: 0)
    assert_equal(false, default_row.hidden?)
    assert_equal(false, default_row.custom_height?)
    assert_equal(false, default_row.collapsed?)
    assert_equal({ index: 0, height: nil, hidden: false, custom_height: false, collapsed: false, outline_level: nil }, default_row.attributes)
    assert(default_row.attributes.frozen?)

    # Enumeration
    assert_kind_of(Enumerator, row.each)
    assert_kind_of(Enumerator, row.each_cell)
    assert_equal(%w[hello world], row.map(&:value))

    collected_cells = []
    row.each_cell { |c| collected_cells << c.value }
    assert_equal(%w[hello world], collected_cells)

    # to_a (Enumerable of cells) and values (array of values)
    assert_equal([c1, c2], row.to_a)
    assert_equal(["hello", nil, "world"], row.values)

    # empty row
    empty_row = Xlsxrb::Elements::Row.new(index: 0, cells: [])
    assert_equal([], empty_row.to_a)
    assert_equal([], empty_row.values)
  end

  test "row style_index and attrs with style_index" do
    row_without_style = Xlsxrb::Elements::Row.new(index: 0)
    assert_nil(row_without_style.style_index)

    row_with_style = Xlsxrb::Elements::Row.new(index: 1, style_index: 4)
    assert_equal(4, row_with_style.style_index)
    assert_equal({ index: 1, height: nil, hidden: false, custom_height: false, collapsed: false, outline_level: nil, style_index: 4 }, row_with_style.attributes)
    assert(row_with_style.attributes.frozen?)
  end

  # --- Column ---

  test "column creates a valid column" do
    col = Xlsxrb::Elements::Column.new(index: 0, width: 15.5, hidden: true, custom_width: true, outline_level: 2)
    assert(col.valid?)
    assert_equal(0, col.index)
    assert_in_delta(15.5, col.width)
    assert_equal(true, col.hidden?)
    assert_equal(true, col.custom_width?)
    assert_equal(2, col.outline_level)
  end

  test "column style_index returns style from keyword" do
    col1 = Xlsxrb::Elements::Column.new(index: 0)
    assert_nil(col1.style_index)

    col_kw = Xlsxrb::Elements::Column.new(index: 0, style_index: 7)
    assert_equal(7, col_kw.style_index)
  end

  test "column with negative index is invalid" do
    col = Xlsxrb::Elements::Column.new(index: -1)
    refute(col.valid?)
    assert(col.errors.map(&:to_s).any? { |e| e.include?("index must be a non-negative Integer") && e.include?("-1") })
  end

  test "column with too large index is invalid" do
    col = Xlsxrb::Elements::Column.new(index: 16_384)
    refute(col.valid?)
    assert(col.errors.map(&:to_s).any? { |e| e.include?("index must be < 16384") && e.include?("16384") })
  end

  test "column validate checks non-integer index" do
    errs = Xlsxrb::Elements::Column.validate("bad_index").map(&:to_s)
    assert_equal(["index must be a non-negative Integer (got \"bad_index\")"], errs)
    assert_equal(["index must be a non-negative Integer (got nil)"], Xlsxrb::Elements::Column.validate(nil).map(&:to_s))
    assert_equal(["index must be a non-negative Integer (got -1)"], Xlsxrb::Elements::Column.validate(-1).map(&:to_s))
    assert_equal(["index must be < 16384 (got 16384, max column is XFD=16383)"], Xlsxrb::Elements::Column.validate(16_384).map(&:to_s))
    validated = assert_deprecated("Elements::Column.validate is not part of the public API, and will not be public in version 0.6.0.") { Xlsxrb::Elements::Column.validate(0) }
    assert_equal([], validated)
    assert_equal([], Xlsxrb::Elements::Column.validate(16_383))
  end

  test "Column.valid_index? checks OOXML column bounds" do
    assert_equal(true, Xlsxrb::Elements::Column.valid_index?(0))
    assert_equal(true, Xlsxrb::Elements::Column.valid_index?(16_383))
    assert_equal(false, Xlsxrb::Elements::Column.valid_index?(-1))
    assert_equal(false, Xlsxrb::Elements::Column.valid_index?(16_384))
    assert_equal(false, Xlsxrb::Elements::Column.valid_index?("0"))
    assert_equal(false, Xlsxrb::Elements::Column.valid_index?(nil))
  end

  test "column end_index stores multi-column spans without duplicating min/max/style in unmapped_data" do
    direct = Xlsxrb::Elements::Column.new(index: 0, end_index: 4, width: 14.0, style_index: 2)
    assert_equal(0, direct.index)
    assert_equal(4, direct.end_index)
    assert_equal({}, direct.unmapped_data)

    xml = <<~XML
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <cols>
          <col min="1" max="10" width="15.5" customWidth="1" style="2"/>
          <col min="12" max="12" width="12.0" customWidth="1"/>
        </cols>
        <sheetData>
          <row r="1"><c r="A1"><v>1</v></c></row>
        </sheetData>
      </worksheet>
    XML

    buf = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(buf) do |zip|
      zip.add_entry("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
      zip.add_entry("_rels/.rels", '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
      zip.add_entry("xl/workbook.xml", '<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>')
      zip.add_entry("xl/_rels/workbook.xml.rels", '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>')
      zip.add_entry("xl/worksheets/sheet1.xml", xml)
    end
    xlsx_bytes = buf.string

    wb = Xlsxrb.load(StringIO.new(xlsx_bytes))
    cols = wb.sheet(0).columns
    assert_equal(2, cols.size)
    assert_equal(0, cols[0].index)
    assert_equal(9, cols[0].end_index)
    assert_equal(2, cols[0].style_index)
    assert_equal({}, cols[0].unmapped_data)
    assert_equal(11, cols[1].index)
    assert_nil(cols[1].end_index)
    assert_equal({}, cols[1].unmapped_data)

    Xlsxrb.read(StringIO.new(xlsx_bytes)) do |stream_sheet|
      assert_equal(cols, stream_sheet.columns)
    end

    resaved = Xlsxrb.write(wb)
    wb2 = Xlsxrb.load(StringIO.new(resaved))
    cols2 = wb2.sheet(0).columns
    assert_equal(0, cols2[0].index)
    assert_equal(9, cols2[0].end_index)
    assert_equal({}, cols2[0].unmapped_data)
    assert_equal(11, cols2[1].index)
    assert_nil(cols2[1].end_index)
  end

  # --- Worksheet ---

  test "worksheet creates a valid worksheet" do
    c = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "test")
    r = Xlsxrb::Elements::Row.new(index: 0, cells: [c])
    ws = Xlsxrb::Elements::Worksheet.new(name: "Sheet1", rows: [r])
    assert(ws.valid?)
    assert_equal("Sheet1", ws.name)
  end

  test "worksheet with empty name is invalid" do
    ws = Xlsxrb::Elements::Worksheet.new(name: "")
    refute(ws.valid?)
    assert(ws.errors.map(&:to_s).any? { |e| e.include?("worksheet name must be a non-empty String") })
  end

  test "worksheet validate checks name length and forbidden characters" do
    # Name longer than 31 characters
    long_name = "A" * 32
    errs_long = Xlsxrb::Elements::Worksheet.validate(long_name, []).map(&:to_s)
    assert(errs_long.any? { |e| e.include?("cannot exceed 31 characters") && e.include?("32") })

    # Exactly 31 characters is valid
    assert_empty(Xlsxrb::Elements::Worksheet.validate("A" * 31, []))

    # Forbidden characters: \ / ? * [ ] :
    %w[\\ / ? * [ ] :].each do |char|
      errs_char = Xlsxrb::Elements::Worksheet.validate("Sheet#{char}1", []).map(&:to_s)
      assert(errs_char.any? { |e| e.include?("cannot contain \\, /, ?, *, [, ], or :") }, "Expected error for character: #{char}")
    end

    # Apostrophe at start or end
    errs_start_quote = Xlsxrb::Elements::Worksheet.validate("'Sheet1", []).map(&:to_s)
    assert(errs_start_quote.any? { |e| e.include?("cannot start or end with an apostrophe") })
    errs_end_quote = Xlsxrb::Elements::Worksheet.validate("Sheet1'", []).map(&:to_s)
    assert(errs_end_quote.any? { |e| e.include?("cannot start or end with an apostrophe") })

    # Reserved History name
    errs_history = Xlsxrb::Elements::Worksheet.validate("History", []).map(&:to_s)
    assert(errs_history.any? { |e| e.include?("'History' is reserved") })
    errs_history_lower = Xlsxrb::Elements::Worksheet.validate("history", []).map(&:to_s)
    assert(errs_history_lower.any? { |e| e.include?("'History' is reserved") })

    # Non-array rows
    errs_rows = Xlsxrb::Elements::Worksheet.validate("Sheet1", "invalid_rows").map(&:to_s)
    assert(errs_rows.any? { |e| e.include?("rows must be an Array") })
  end

  test "worksheet with duplicate row indices is invalid" do
    r1 = Xlsxrb::Elements::Row.new(index: 0)
    r2 = Xlsxrb::Elements::Row.new(index: 0)
    ws = Xlsxrb::Elements::Worksheet.new(name: "Sheet1", rows: [r1, r2])
    assert(ws.errors.map(&:to_s).any? { |e| e.include?("duplicate row index") && e.include?("0") })
  end

  test "worksheet row_at returns row by index" do
    r0 = Xlsxrb::Elements::Row.new(index: 0)
    r5 = Xlsxrb::Elements::Row.new(index: 5)
    ws = Xlsxrb::Elements::Worksheet.new(name: "Sheet1", rows: [r0, r5])

    assert_equal(0, ws.row_at(0).index)
    assert_equal(5, ws.row_at(5).index)
    assert_nil(ws.row_at(1))
  end

  test "worksheet cell_value with A1 reference" do
    c = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 1, value: 42)
    r = Xlsxrb::Elements::Row.new(index: 0, cells: [c])
    ws = Xlsxrb::Elements::Worksheet.new(name: "S", rows: [r])

    assert_equal(42, ws["B1"]&.value)
    assert_nil(ws["A1"]&.value)
  end

  test "coordinate access methods on worksheet (cells, bracket access, first_row, last_row)" do
    c1 = Xlsxrb::Elements::Cell.new(row_index: 3, column_index: 1, value: "B4")
    c2 = Xlsxrb::Elements::Cell.new(row_index: 1, column_index: 0, value: "A2")
    c3 = Xlsxrb::Elements::Cell.new(row_index: 1, column_index: 2, value: "C2")
    c4 = Xlsxrb::Elements::Cell.new(row_index: 2, column_index: 0, value: "A3")
    r1 = Xlsxrb::Elements::Row.new(index: 1, cells: [c3, c2]) # col 2 before col 0
    r2 = Xlsxrb::Elements::Row.new(index: 2, cells: [c4])
    r3 = Xlsxrb::Elements::Row.new(index: 3, cells: [c1])
    ws = Xlsxrb::Elements::Worksheet.new(name: "Sheet1", rows: [r3, r2, r1])

    # first_row and last_row
    assert_equal(1, ws.first_row.index)
    assert_equal(3, ws.last_row.index)

    # computed dimension
    assert_equal("A2:C4", ws.dimension)
    assert_equal(0..2, ws.column_range)
    assert_equal(1..3, ws.row_range)

    # cells strictly sorted by [row_index, column_index]
    assert_equal([c2, c3, c4, c1], ws.cells)

    # [] bracket access with String and Symbol (case insensitive)
    assert_equal(c2, ws["A2"])
    assert_equal(c2, ws["a2"])
    assert_equal(c1, ws[:B4])
    assert_equal(c1, ws[:b4])
    assert_nil(ws["Z99"])

    # [] bracket access with 0-based coordinate indices [row, col]
    assert_equal(c2, ws[1, 0])
    assert_equal(c2, ws[1, "A"])
    assert_equal(c1, ws[3, 1])
    assert_equal(c1, ws[3, "B"])
    assert_nil(ws[1, 1])
    assert_nil(ws[99, 0])

    # row_range and column_range
    assert_equal(1..3, ws.row_range)
    assert_equal(0..2, ws.column_range)
    assert_equal(Xlsxrb::Elements::DimensionBounds.new(min_row: 1, max_row: 3, min_column: 0, max_column: 2), ws.dimension_bounds)
    assert_equal({ min_row: 1, max_row: 3, min_column: 0, max_column: 2 }, ws.dimension_bounds.to_h)
    assert_true(ws.dimension_bounds.frozen?)

    # cell_value edge cases
    assert_equal("A2", ws["A2"]&.value)
    assert_equal("A2", ws["a2"]&.value)
    assert_nil(ws["A4"]&.value)
    assert_nil(ws["B2"]&.value)
    assert_raises(ArgumentError) { ws["invalid_ref"] }

    # Empty worksheet
    empty_ws = Xlsxrb::Elements::Worksheet.new(name: "Empty", rows: [])
    assert_nil(empty_ws.first_row)
    assert_nil(empty_ws.last_row)
    assert_nil(empty_ws.row_range)
    assert_nil(empty_ws.column_range)
    assert_nil(empty_ws.dimension)
    assert_equal([], empty_ws.cells)
    assert_nil(empty_ws["A1"])
    assert_nil(empty_ws[0, 0])
  end

  test "a column letter is calculated for one, two, and three letters" do
    letters = { 0 => "A", 25 => "Z", 26 => "AA", 51 => "AZ", 52 => "BA", 701 => "ZZ", 702 => "AAA", 16_383 => "XFD", 16_384 => "XFE", 18_277 => "ZZZ" }
    letters.each { |index, letter| assert_equal(letter, Xlsxrb::Elements::Cell.calculate_column_letter(index)) }
  end

  test "worksheet dimension property, with, and deconstruct_keys" do
    ws = Xlsxrb::Elements::Worksheet.new(name: "Sheet1", dimension: "A1:Z100")
    assert_equal("A1:Z100", ws.dimension)

    # with replaces dimension
    ws2 = ws.with(dimension: "B2:D10")
    assert_equal("B2:D10", ws2.dimension)
    assert_equal("A1:Z100", ws.dimension)

    # deconstruct_keys includes dimension
    assert_equal("A1:Z100", ws.deconstruct_keys(nil)[:dimension])

    # single cell dimension computation
    single_cell = Xlsxrb::Elements::Cell.new(row_index: 2, column_index: 2, value: 42)
    single_row = Xlsxrb::Elements::Row.new(index: 2, cells: [single_cell])
    single_ws = Xlsxrb::Elements::Worksheet.new(name: "Single", rows: [single_row])
    assert_equal("C3", single_ws.dimension)
    assert_equal(Xlsxrb::Elements::DimensionBounds.new(min_row: 0, max_row: 99, min_column: 0, max_column: 25), ws.dimension_bounds)
    assert_equal(Xlsxrb::Elements::DimensionBounds.new(min_row: 1, max_row: 9, min_column: 1, max_column: 3), ws2.dimension_bounds)
    assert_equal(Xlsxrb::Elements::DimensionBounds.new(min_row: 2, max_row: 2, min_column: 2, max_column: 2), single_ws.dimension_bounds)
    empty_ws = Xlsxrb::Elements::Worksheet.new(name: "Empty")
    assert_nil(empty_ws.dimension_bounds)

    invalid_ws1 = Xlsxrb::Elements::Worksheet.new(name: "Invalid1", dimension: "INVALID")
    assert_nil(invalid_ws1.dimension_bounds)
    invalid_ws2 = Xlsxrb::Elements::Worksheet.new(name: "Invalid2", dimension: "A1:INVALID")
    assert_nil(invalid_ws2.dimension_bounds)
    invalid_ws3 = Xlsxrb::Elements::Worksheet.new(name: "Invalid3", dimension: "INVALID:B2")
    assert_nil(invalid_ws3.dimension_bounds)
    invalid_ws4 = Xlsxrb::Elements::Worksheet.new(name: "Invalid4", dimension: "A1:B2:C3")
    assert_nil(invalid_ws4.dimension_bounds)
    invalid_ws5 = Xlsxrb::Elements::Worksheet.new(name: "Invalid5", dimension: "")
    assert_nil(invalid_ws5.dimension_bounds)

    no_dim_obj = Object.new.extend(Xlsxrb::Elements::CoordinateAccess)
    assert_nil(no_dim_obj.dimension_bounds)
  end

  test "coordinate access with custom non-enumerable host" do
    custom_class = Class.new do
      include Xlsxrb::Elements::CoordinateAccess

      attr_accessor :rows, :dimension

      def initialize(rows, dimension = nil)
        @rows = rows
        @dimension = dimension
      end

      def cells
        raise "cells should not be called by coordinate queries"
      end
    end

    c_a = Xlsxrb::Elements::Cell.new(row_index: 1, column_index: 0, value: 1)
    c_b = Xlsxrb::Elements::Cell.new(row_index: 3, column_index: 2, value: 2)
    r1 = Xlsxrb::Elements::Row.new(index: 1, cells: [c_a])
    r2 = Xlsxrb::Elements::Row.new(index: 3, cells: [c_b])
    r_mid = Xlsxrb::Elements::Row.new(index: 2, cells: [])
    host = custom_class.new([r_mid, r2, r1], "A2:C4")

    # The cells come from rows, in their order, and each does not have to be there.
    every_cell = Xlsxrb::Elements::CoordinateAccess.instance_method(:cells).bind_call(host)
    assert_equal([c_a, c_b], every_cell)
    assert_equal(r1, host.row_at(1))
    assert_nil(host.row_at(99))
    assert_equal(r1, host.first_row)
    assert_equal(r2, host.last_row)
    assert_equal(1..3, host.row_range)
    assert_equal(0..2, host.column_range)
    assert_equal(0..2, custom_class.new([r1, r2], "A2:C4").column_range)
    assert_equal(Xlsxrb::Elements::DimensionBounds.new(min_row: 1, max_row: 3, min_column: 0, max_column: 2), host.dimension_bounds)

    # cell_value deprecated method
    assert_equal(1, host["A2"]&.value)
    assert_raises(ArgumentError) { host["invalid"] }
    assert_nil(host["Z99"]&.value)
    assert_nil(host["B2"]&.value)

    # row_range when first_row or last_row is nil
    empty_host = custom_class.new([])
    assert_nil(empty_host.first_row)
    assert_nil(empty_host.last_row)
    assert_nil(empty_host.row_range)

    # mock where only first_row is nil or only last_row is nil
    half_host = custom_class.new([r1])
    half_host.define_singleton_method(:first_row) { nil }
    assert_nil(half_host.row_range)
    half_host2 = custom_class.new([r1])
    half_host2.define_singleton_method(:last_row) { nil }
    assert_nil(half_host2.row_range)

    # host with rows with empty cells
    empty_cells_host = custom_class.new([Xlsxrb::Elements::Row.new(index: 0, cells: [])])
    assert_nil(empty_cells_host.column_range)
    assert_equal(0..0, empty_cells_host.row_range)

    # row without #each to ensure cells is accessed
    row_without_each = Struct.new(:index, :cells).new(5, [Xlsxrb::Elements::Cell.new(row_index: 5, column_index: 4, value: 5)])
    host_without_each = custom_class.new([row_without_each])
    assert_equal(4..4, host_without_each.column_range)
  end

  test "worksheet handles first-class conditional_formatting and data_validations" do
    ws = Xlsxrb::Elements::Worksheet.new(name: "Sheet1")
    assert_equal([], ws.conditional_formats)
    assert_equal([], ws.data_validations)
    assert_predicate(ws.conditional_formats, :frozen?)
    assert_predicate(ws.data_validations, :frozen?)

    cf_rule = [{ sqref: "A1:A10", type: :cell_is, operator: :greater_than, formulas: ["100"] }]
    dv_rule = [{ sqref: "B1:B10", type: :whole, operator: :between, formula1: "1", formula2: "10" }]

    ws_with_rules = Xlsxrb::Elements::Worksheet.new(
      name: "Sheet1",
      conditional_formats: cf_rule,
      data_validations: dv_rule
    )
    wrapped_cf = cf_rule.map { |r| Xlsxrb::Elements::ConditionalFormat.new(**r) }
    wrapped_dv = dv_rule.map { |r| Xlsxrb::Elements::DataValidation.new(**r) }
    assert_equal(wrapped_cf, ws_with_rules.conditional_formats)
    assert_equal(wrapped_dv, ws_with_rules.data_validations)

    # with
    new_cf = [{ sqref: "C1:C10", type: :contains_text }]
    wrapped_new_cf = new_cf.map { |r| Xlsxrb::Elements::ConditionalFormat.new(**r) }
    ws_updated = ws_with_rules.with(conditional_formats: new_cf)
    assert_equal(wrapped_new_cf, ws_updated.conditional_formats)
    assert_equal(wrapped_dv, ws_updated.data_validations)

    new_dv = [{ sqref: "D1:D10", type: :list, formula1: '"A,B,C"' }]
    wrapped_new_dv = new_dv.map { |r| Xlsxrb::Elements::DataValidation.new(**r) }
    ws_updated_dv = ws_with_rules.with(data_validations: new_dv)
    assert_equal(wrapped_cf, ws_updated_dv.conditional_formats)
    assert_equal(wrapped_new_dv, ws_updated_dv.data_validations)

    # deconstruct_keys
    keys = ws_with_rules.deconstruct_keys(nil)
    assert_equal(wrapped_cf, keys[:conditional_formats])
    assert_equal(wrapped_dv, keys[:data_validations])

    # == and hash
    same_ws = Xlsxrb::Elements::Worksheet.new(name: "Sheet1", conditional_formats: cf_rule, data_validations: dv_rule)
    diff_cf_ws = Xlsxrb::Elements::Worksheet.new(name: "Sheet1", conditional_formats: new_cf, data_validations: dv_rule)
    diff_dv_ws = Xlsxrb::Elements::Worksheet.new(name: "Sheet1", conditional_formats: cf_rule, data_validations: new_dv)

    assert_equal(ws_with_rules, same_ws)
    assert_equal(ws_with_rules.hash, same_ws.hash)
    refute_equal(ws_with_rules, diff_cf_ws)
    refute_equal(ws_with_rules, diff_dv_ws)
  end

  test "worksheet handles visibility state and hidden/visible predicates" do
    ws_default = Xlsxrb::Elements::Worksheet.new(name: "VisibleSheet")
    assert_equal(:visible, ws_default.state)
    assert_true(ws_default.visible?)
    assert_false(ws_default.hidden?)

    ws_hidden = Xlsxrb::Elements::Worksheet.new(name: "HiddenSheet", state: :hidden)
    assert_equal(:hidden, ws_hidden.state)
    assert_false(ws_hidden.visible?)
    assert_true(ws_hidden.hidden?)

    ws_very_hidden = Xlsxrb::Elements::Worksheet.new(name: "VeryHiddenSheet", state: :very_hidden)
    assert_equal(:very_hidden, ws_very_hidden.state)
    assert_false(ws_very_hidden.visible?)
    assert_true(ws_very_hidden.hidden?)

    # with
    ws_toggled = ws_default.with(state: :hidden)
    assert_equal(:hidden, ws_toggled.state)
    assert_true(ws_toggled.hidden?)

    # deconstruct_keys
    assert_equal(:hidden, ws_hidden.deconstruct_keys(nil)[:state])

    # == and hash
    refute_equal(ws_default, ws_default.with(state: :hidden))
    same_hidden = Xlsxrb::Elements::Worksheet.new(name: "HiddenSheet", state: :hidden)
    assert_equal(ws_hidden, same_hidden)
    assert_equal(ws_hidden.hash, same_hidden.hash)
  end

  test "worksheet handles merged_cells and auto_filter" do
    ws = Xlsxrb::Elements::Worksheet.new(name: "MergedSheet", merged_cells: ["A1:B2"], auto_filter: "A1:E10")
    assert_equal(["A1:B2"], ws.merged_cells)
    assert_equal("A1:E10", ws.auto_filter.ref)

    ws_empty = Xlsxrb::Elements::Worksheet.new(name: "EmptySheet")
    assert_equal([], ws_empty.merged_cells)
    assert_nil(ws_empty.auto_filter)

    # with
    ws_updated = ws_empty.with(merged_cells: ["C1:D3"], auto_filter: "B2:F20")
    assert_equal(["C1:D3"], ws_updated.merged_cells)
    assert_equal("B2:F20", ws_updated.auto_filter.ref)

    # deconstruct_keys
    keys = ws.deconstruct_keys(nil)
    assert_equal(["A1:B2"], keys[:merged_cells])
    assert_equal(Xlsxrb::Elements::AutoFilter.new(ref: "A1:E10"), keys[:auto_filter])

    # == and hash
    same_ws = Xlsxrb::Elements::Worksheet.new(name: "MergedSheet", merged_cells: ["A1:B2"], auto_filter: "A1:E10")
    diff_merge = Xlsxrb::Elements::Worksheet.new(name: "MergedSheet", merged_cells: ["A1:C3"], auto_filter: "A1:E10")
    diff_filter = Xlsxrb::Elements::Worksheet.new(name: "MergedSheet", merged_cells: ["A1:B2"], auto_filter: "A1:G10")

    assert_equal(ws, same_ws)
    assert_equal(ws.hash, same_ws.hash)
    refute_equal(ws, diff_merge)
    refute_equal(ws, diff_filter)
  end

  test "worksheet handles sheet structure, print, and view metadata" do
    tables = [{ id: 1, name: "Table1", ref: "A1:C10" }]
    shapes = [{ name: "Box", id: 2 }]
    freeze = { row: 1, column: 0 }
    page_setup = { orientation: :landscape }
    page_margins = { left: 0.7, right: 0.7 }
    header_footer = { odd_header: "Header" }
    print_options = { grid_lines: true }
    protection = { sheet: true }
    view = { show_grid_lines: false }
    props = { tab_color: "FFFF0000" }
    fmt = { default_row_height: 24.0, default_column_width: 15.0 }
    row_brks = [10]
    col_brks = [5]

    ws = Xlsxrb::Elements::Worksheet.new(
      name: "StructSheet",
      tables: tables,
      shapes: shapes,
      freeze_pane: freeze,
      page_setup: page_setup,
      page_margins: page_margins,
      header_footer: header_footer,
      print_options: print_options,
      sheet_protection: protection,
      sheet_view: view,
      sheet_properties: props,
      sheet_format: fmt,
      row_breaks: row_brks,
      column_breaks: col_brks
    )

    assert_equal(1, ws.tables.size)
    assert_equal("Table1", ws.tables.first.name)
    assert_equal(1, ws.shapes.size)
    assert_equal("Box", ws.shapes.first.name)
    assert_equal(1, ws.freeze_pane.row)
    assert_equal(:landscape, ws.page_setup.orientation)
    assert_equal(0.7, ws.page_margins.left)
    assert_equal("Header", ws.header_footer.odd_header)
    assert_equal(true, ws.print_options.grid_lines?)
    assert_equal(true, ws.sheet_protection.sheet?)
    assert_equal(false, ws.sheet_view.show_grid_lines?)
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), ws.sheet_properties.tab_color)
    assert_equal(24.0, ws.sheet_format.default_row_height)
    assert_equal([{ id: 10, max: 16_383, manual: true }], ws.row_breaks.map(&:to_h))
    assert_equal([{ id: 5, max: 1_048_575, manual: true }], ws.column_breaks.map(&:to_h))

    # Defaults on empty worksheet
    ws_empty = Xlsxrb::Elements::Worksheet.new(name: "EmptyStruct")
    assert_equal([], ws_empty.tables)
    assert_equal([], ws_empty.shapes)
    assert_nil(ws_empty.freeze_pane)
    assert_true(ws_empty.page_setup.empty?)
    assert_nil(ws_empty.page_margins)
    assert_true(ws_empty.header_footer.empty?)
    assert_true(ws_empty.print_options.empty?)
    assert_nil(ws_empty.sheet_protection)
    assert_true(ws_empty.sheet_view.empty?)
    assert_true(ws_empty.sheet_properties.empty?)
    assert_true(ws_empty.sheet_format.empty?)
    assert_equal([], ws_empty.row_breaks)
    assert_equal([], ws_empty.column_breaks)

    # with
    ws_updated = ws_empty.with(freeze_pane: { row: 2, column: 1 }, sheet_properties: { tab_color: "00FF00" }, sheet_format: { default_row_height: 20 })
    assert_equal(2, ws_updated.freeze_pane.row)
    assert_equal(1, ws_updated.freeze_pane.column)
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FF00FF00"), ws_updated.sheet_properties.tab_color)
    assert_equal(20, ws_updated.sheet_format.default_row_height)

    # deconstruct_keys
    keys = ws.deconstruct_keys(nil)
    assert_equal(ws.tables, keys[:tables])
    assert_equal(ws.freeze_pane, keys[:freeze_pane])
    assert_equal(ws.page_setup, keys[:page_setup])
    assert_equal(ws.sheet_format, keys[:sheet_format])

    # == and hash
    same_ws = Xlsxrb::Elements::Worksheet.new(
      name: "StructSheet",
      tables: tables, shapes: shapes, freeze_pane: freeze,
      page_setup: page_setup, page_margins: page_margins,
      header_footer: header_footer, print_options: print_options,
      sheet_protection: protection, sheet_view: view,
      sheet_properties: props, sheet_format: fmt, row_breaks: row_brks, column_breaks: col_brks
    )
    diff_ws = ws.with(freeze_pane: nil)
    diff_ws_fmt = ws.with(sheet_format: {})

    assert_equal(ws, same_ws)
    assert_equal(ws.hash, same_ws.hash)
    refute_equal(ws, diff_ws)
    refute_equal(ws, diff_ws_fmt)
  end

  # --- Workbook ---

  test "workbook creates a valid workbook" do
    ws = Xlsxrb::Elements::Worksheet.new(name: "Sheet1")
    wb = Xlsxrb::Elements::Workbook.new(sheets: [ws])
    assert(wb.valid?)
  end

  test "workbooks are compared by their content, without the shared strings table" do
    types = Xlsxrb::Elements
    make = ->(**attributes) { types::Workbook.new(sheets: [types::Worksheet.new(name: "S")], **attributes) }
    workbook = make.call(shared_strings: ["a"])
    other = make.call(shared_strings: %w[b c])

    assert_equal(workbook, other)
    assert(workbook.eql?(other))
    assert_equal(workbook.hash, other.hash)
    assert_instance_of(Integer, workbook.hash)
    assert_equal(%w[b c], other.shared_strings)

    {
      sheets: [types::Worksheet.new(name: "T")], styles: { fonts: [{ bold: true }] }, unmapped_data: { key: 1 },
      errors: ["message"], defined_names: [{ name: "N", value: "S!$A$1" }], workbook_properties: { date1904: true },
      workbook_view: { tab_ratio: 500 }, calculation_properties: { full_calculation_on_load: true }, core_properties: { title: "T" },
      app_properties: { company: "C" }, workbook_protection: { lock_structure: true },
      custom_properties: [{ name: "P", value: 1 }]
    }.each do |name, value|
      changed = make.call(shared_strings: ["a"], name => value)

      refute_equal(workbook, changed, name.to_s)
      refute(workbook.eql?(changed), name.to_s)
      refute_equal(workbook.hash, changed.hash, name.to_s)
    end

    integer = make.call(unmapped_data: { key: 1 })
    float = make.call(unmapped_data: { key: 1.0 })
    assert_equal(integer, float)
    refute(integer.eql?(float))

    subclassed = Class.new(types::Workbook).new(sheets: [types::Worksheet.new(name: "S")])
    refute_equal(workbook, subclassed)
    refute_equal(subclassed, workbook)
    refute(workbook.eql?(subclassed))
    refute_equal(workbook.hash, subclassed.hash)
    refute_equal(workbook, workbook.to_h)
    refute(workbook.eql?(workbook.to_h))
  end

  test "a workbook equals the one read from the file it is written to, with or without shared strings" do
    built = Xlsxrb::Elements::Workbook.new(
      sheets: [Xlsxrb::Elements::Worksheet.new(name: "S", rows: [Xlsxrb::Elements::Row.new(index: 0, cells: [Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "text")])])]
    )
    shared = Xlsxrb.load(StringIO.new(Xlsxrb.write(built)))
    inline = Xlsxrb.load(StringIO.new(Xlsxrb.write(built, shared_strings: false)))

    assert_equal(["text"], shared.shared_strings)
    assert_empty(inline.shared_strings)
    assert_equal(shared, inline)
    assert_equal("text", inline.sheets.first.rows.first.cells.first.value)
  end

  test "workbook with no sheets is invalid" do
    wb = Xlsxrb::Elements::Workbook.new(sheets: [])
    refute(wb.valid?)
    assert_include(wb.errors.map(&:to_s), "workbook must have at least one sheet")
  end

  test "workbook with duplicate sheet names is invalid" do
    ws1 = Xlsxrb::Elements::Worksheet.new(name: "Sheet1")
    ws2 = Xlsxrb::Elements::Worksheet.new(name: "Sheet1")
    wb = Xlsxrb::Elements::Workbook.new(sheets: [ws1, ws2])
    refute(wb.valid?)
    assert(wb.errors.map(&:to_s).any? { |e| e.include?("duplicate sheet name") && e.include?("Sheet1") })
  end

  test "workbook sheet by index" do
    ws = Xlsxrb::Elements::Worksheet.new(name: "Data")
    wb = Xlsxrb::Elements::Workbook.new(sheets: [ws])
    assert_equal("Data", wb.sheet(0).name)
  end

  test "workbook sheet by name" do
    ws1 = Xlsxrb::Elements::Worksheet.new(name: "Summary")
    ws2 = Xlsxrb::Elements::Worksheet.new(name: "Details")
    wb = Xlsxrb::Elements::Workbook.new(sheets: [ws1, ws2])
    assert_equal("Details", wb.sheet("Details").name)
  end

  test "workbook sheet_names returns all sheet names" do
    ws1 = Xlsxrb::Elements::Worksheet.new(name: "A")
    ws2 = Xlsxrb::Elements::Worksheet.new(name: "B")
    wb = Xlsxrb::Elements::Workbook.new(sheets: [ws1, ws2])
    assert_equal(%w[A B], wb.sheet_names)
  end

  test "workbook defined_names and defined_name lookup" do
    ws1 = Xlsxrb::Elements::Worksheet.new(name: "Summary")
    ws2 = Xlsxrb::Elements::Worksheet.new(name: "Details")
    dns = [
      { name: "TotalRevenue", value: "Summary!$B$10", local_sheet_id: nil },
      { name: "LocalRate", value: "Details!$A$1", local_sheet_id: 1 }
    ]
    wb = Xlsxrb::Elements::Workbook.new(sheets: [ws1, ws2], defined_names: dns)

    # The name of the sheet comes from the workbook.
    assert_equal([Xlsxrb::Elements::DefinedName.new(**dns[0]), Xlsxrb::Elements::DefinedName.new(**dns[1], local_sheet_name: "Details")], wb.defined_names)
    assert_equal("Summary!$B$10", wb.defined_name("TotalRevenue").value)
    assert_nil(wb.defined_name("NonExistent"))

    # Sheet-specific lookup
    assert_equal("Details!$A$1", wb.defined_name("LocalRate", scope: "Details").value)
    assert_equal("Details!$A$1", wb.defined_name("LocalRate", scope: 1).value)
    assert_nil(wb.defined_name("LocalRate", scope: "Summary"))

    # Fallback to unmapped_data if defined_names not passed explicitly
    wb_unmapped = Xlsxrb::Elements::Workbook.new(sheets: [ws1], unmapped_data: { defined_names: dns })
    assert_equal(dns.map { |d| Xlsxrb::Elements::DefinedName.new(**d) }, wb_unmapped.defined_names)
  end

  test "workbook validate checks non-array sheets" do
    errs = Xlsxrb::Elements::Workbook.validate("invalid_sheets").map(&:to_s)
    assert(errs.any? { |e| e.include?("sheets must be an Array") })
  end

  test "workbook sheet lookups, bracket access, and enumeration" do
    ws1 = Xlsxrb::Elements::Worksheet.new(name: "Sales")
    ws2 = Xlsxrb::Elements::Worksheet.new(name: "Expenses")
    wb = Xlsxrb::Elements::Workbook.new(sheets: [ws1, ws2])

    # index lookup
    assert_equal(ws1, wb.sheet(0))
    assert_equal(ws2, wb.sheet(1))
    assert_nil(wb.sheet(2))

    # name lookup and bracket alias
    assert_equal(ws1, wb.sheet("Sales"))
    assert_equal(ws2, wb["Expenses"])
    assert_nil(wb.sheet("Missing"))
    assert_nil(wb[:symbol_not_supported])

    # Enumerable each
    assert_equal(%w[Sales Expenses], wb.map(&:name))
    collected = wb.map(&:name)
    assert_equal(%w[Sales Expenses], collected)
  end

  test "workbook#with clears and updates print_area and print_titles without stale defined_names" do
    bytes = Xlsxrb.write do |w|
      w.defined_name("UserRange", range: "A1:B2", sheet: "Report")
      w.sheet("Report") do |s|
        s.row(%w[H1 H2])
        s.row([1, 2])
        s.print_area = "A1:B2"
        s.print_titles(rows: "1:1")
      end
    end
    loaded = Xlsxrb.load(StringIO.new(bytes))

    cleared_ws = loaded.sheet(0).with(print_area: nil, print_titles: nil)
    cleared_wb = loaded.with(sheets: [cleared_ws])
    assert_equal(["UserRange"], cleared_wb.defined_names.map(&:name))

    reloaded_cleared = Xlsxrb.load(StringIO.new(Xlsxrb.write(cleared_wb)))
    assert_nil(reloaded_cleared.sheet(0).print_area)
    assert_nil(reloaded_cleared.sheet(0).print_titles)
    assert_equal(["UserRange"], reloaded_cleared.defined_names.map(&:name))

    updated_ws = cleared_ws.with(print_area: "A1:B2,D1:E2", print_titles: { rows: "2:3", columns: "A:B" })
    updated_wb = loaded.with(sheets: [updated_ws])
    reloaded_updated = Xlsxrb.load(StringIO.new(Xlsxrb.write(updated_wb)))
    assert_equal("A1:B2,D1:E2", reloaded_updated.sheet(0).print_area)
    assert_equal("2:3", reloaded_updated.sheet(0).print_titles&.rows)
    assert_equal("A:B", reloaded_updated.sheet(0).print_titles&.columns)
    assert_equal(["UserRange"], reloaded_updated.defined_names.reject { |dn| dn.name.start_with?("_xlnm.") }.map(&:name))
  end

  test "workbook#with clears stale facade metadata while leaving original workbook unchanged" do
    built = Xlsxrb.build do |w|
      w.core_properties(title: "OriginalTitle")
      w.workbook_protection(lock_structure: true)
      w.defined_name("UserRange", range: "A1:B1", sheet: "S")
      w.sheet("S") { |s| s.row([1]) }
    end

    edited = built.with(
      defined_names: [],
      workbook_protection: nil,
      core_properties: { title: "EditedTitle" }
    )

    assert_equal("OriginalTitle", built.core_properties.title)
    assert_not_nil(built.workbook_protection)
    assert_equal(["UserRange"], built.defined_names.map(&:name))

    reloaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(edited)))
    assert_equal("EditedTitle", reloaded.core_properties.title)
    assert_nil(reloaded.workbook_protection)
    assert_empty(reloaded.defined_names)
  end

  test "WorksheetBuilder#print_area= survives Xlsxrb.write without sheet edit" do
    built = Xlsxrb.build do |b|
      b.sheet("S") do |s|
        s.row([1])
        s.print_area = "A1:B10"
      end
    end
    reloaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(built)))
    assert_equal("A1:B10", reloaded.sheet(0).print_area)
  end

  test "workbook document properties and protection accessors" do
    ws = Xlsxrb::Elements::Worksheet.new(name: "Sheet1")

    wb_empty = Xlsxrb::Elements::Workbook.new(sheets: [ws])
    assert_true(wb_empty.core_properties.empty?)
    assert_true(wb_empty.app_properties.empty?)
    assert_equal({}, wb_empty.custom_properties)
    assert_nil(wb_empty.workbook_protection)

    core_props = { title: "Report", creator: "Alice" }
    app_props = { app_name: "xlsxrb" }
    custom_props = [{ name: "Environment", type: :string, value: "Production" }]
    wb_prot = { lock_structure: true }

    wb_direct = Xlsxrb::Elements::Workbook.new(
      sheets: [ws],
      unmapped_data: {
        core_properties: core_props,
        app_properties: app_props,
        custom_properties: custom_props,
        workbook_protection: wb_prot
      }
    )
    assert_equal("Report", wb_direct.core_properties.title)
    assert_equal("Alice", wb_direct.core_properties.creator)
    assert_equal("xlsxrb", wb_direct.app_properties.app_name)
    assert_equal("Production", wb_direct.custom_properties["Environment"].value)
    assert_equal(true, wb_direct.workbook_protection.lock_structure?)

    wb_kwargs = Xlsxrb::Elements::Workbook.new(
      sheets: [ws],
      core_properties: core_props,
      app_properties: app_props,
      custom_properties: custom_props,
      workbook_protection: wb_prot
    )
    assert_equal("Report", wb_kwargs.core_properties.title)
    assert_equal("Alice", wb_kwargs.core_properties.creator)
    assert_equal("xlsxrb", wb_kwargs.app_properties.app_name)
    assert_equal("Production", wb_kwargs.custom_properties["Environment"].value)
    assert_true(wb_kwargs.workbook_protection.lock_structure?)
    assert_equal({}, wb_kwargs.unmapped_data)
  end

  test "Xlsxrb.formula creates a Formula without cached value" do
    f = Xlsxrb.formula("SUM(A1:A10)")
    assert_instance_of(Xlsxrb::Elements::Formula, f)
    assert_equal("SUM(A1:A10)", f.expression)
    assert_nil(f.cached_value)
    assert_true(f.calculate_always?)
  end

  test "Xlsxrb.formula creates a Formula with cached value" do
    f = Xlsxrb.formula("SUM(A1:A10)", cached_value: "55")
    assert_equal("SUM(A1:A10)", f.expression)
    assert_equal("55", f.cached_value)
    assert_false(f.calculate_always?)
  end

  test "Xlsxrb.formula supports type and ref" do
    f = Xlsxrb.formula("SUM(A1:A10)", type: :shared, ref: "A1:A10")
    assert_equal(:shared, f.type)
    assert_equal("A1:A10", f.ref)
  end

  test "Xlsxrb.array_formula creates an array Formula" do
    f = Xlsxrb.array_formula("SUM(B1:B10*C1:C10)", ref: "A1:C1", cached_value: 0)
    assert_instance_of(Xlsxrb::Elements::Formula, f)
    assert_equal("SUM(B1:B10*C1:C10)", f.expression)
    assert_equal(:array, f.type)
    assert_equal("A1:C1", f.ref)
    assert_equal(0, f.cached_value)
  end

  # --- CellError & RichText ---

  test "cell_error valid error codes, to_s, equality, and validation" do
    Xlsxrb::Elements::VALID_ERROR_CODES.each do |code|
      err = Xlsxrb::Elements::CellError.new(code: code)
      assert_equal(code, err.code)
      assert_equal(code, err.to_s)
    end

    err1 = Xlsxrb::Elements::CellError.new(code: "#REF!")
    err2 = Xlsxrb::Elements::CellError.new(code: "#REF!")
    err3 = Xlsxrb::Elements::CellError.new(code: "#N/A")
    assert_equal(err1, err2)
    refute_equal(err1, err3)

    assert_raises(ArgumentError) { Xlsxrb::Elements::CellError.new(code: "#INVALID!") }
    assert_raises(ArgumentError) { Xlsxrb::Elements::CellError.new(code: "") }
  end

  test "rich_text to_s concatenation and runs handling" do
    rt = Xlsxrb::Elements::RichText.new(runs: [
                                          { text: "Hello ", font: { bold: true } },
                                          { text: "World", font: { italic: true } }
                                        ])
    assert_equal("Hello World", rt.to_s)

    empty_rt = Xlsxrb::Elements::RichText.new(runs: [])
    assert_equal("", empty_rt.to_s)
  end

  test "RichText takes an Array of runs and of Hashes with the keys :text and :font" do
    rich_text = Xlsxrb::Elements::RichText
    run = Xlsxrb::Elements::RichTextRun.new(text: "a")
    made = rich_text.new(runs: [run, { text: "b", font: { bold: true } }, { text: 1 }, {}, Class.new(Hash)[text: "c"]])
    assert_same(run, made.runs[0])
    assert_equal([{ text: "a", font: nil }, { text: "b", font: { bold: true } }, { text: "1", font: nil }, { text: "", font: nil }, { text: "c", font: nil }], made.runs.map(&:to_h))
    assert_true(made.runs.frozen?)
    subclassed = Class.new(Xlsxrb::Elements::RichTextRun).new(text: "a")
    assert_same(subclassed, rich_text.new(runs: [subclassed]).runs[0])
    assert_equal([run], rich_text.new(runs: Class.new(Array).new([run])).runs)

    unknown = "in a rich text run; a run takes :text and :font, and the options of a font go in font:"
    assert_equal("unknown key :bold #{unknown}", assert_raise(ArgumentError) { rich_text.new(runs: [{ text: "a", bold: true }]) }.message)
    assert_nil(Xlsxrb::Elements::RichTextRun.check_keys!({ text: "a", font: nil }))
    assert_nil(Xlsxrb::Elements::RichTextRun.check_keys!({}))

    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    {
      nil => "runs must be an Array of Elements::RichTextRun or Hash (got nil)",
      "a" => 'runs must be an Array of Elements::RichTextRun or Hash (got "a")',
      { text: "a" } => "runs must be an Array of Elements::RichTextRun or Hash (got #{{ text: "a" }.inspect})",
      ["a"] => 'a run must be an Elements::RichTextRun or a Hash (got "a")',
      [nil] => "a run must be an Elements::RichTextRun or a Hash (got nil)",
      [{ text: "a", bold: true, "size" => 1, font: {} }] => %(unknown keys :bold, "size" #{unknown}),
      [{ "text" => "a" }] => %(unknown key "text" #{unknown})
    }.each do |runs, message|
      assert_equal(message, assert_raise(ArgumentError) { rich_text.new(runs: runs) }.message)
    end
  end

  test "a rich text run of a file equals the run that a caller makes" do
    [["a", nil], ["", nil], ["a", { bold: true, size: 12 }]].each do |text, font|
      run = Xlsxrb::Elements::RichTextRun.loaded(text, font)

      assert_instance_of Xlsxrb::Elements::RichTextRun, run
      assert_equal Xlsxrb::Elements::RichTextRun.new(text: text, font: font), run
      assert_true run.frozen?
    end
  end

  test "rich_text_run initialization, attributes, and to_s" do
    run = Xlsxrb::Elements::RichTextRun.new(text: "Hello", font: { bold: true })
    assert_equal("Hello", run.text)
    assert_equal(Xlsxrb::Elements::Font.new(bold: true), run.font)
    assert_true(run.font.bold?)
    assert_equal("Hello", run.to_s)

    # empty run
    empty_run = Xlsxrb::Elements::RichTextRun.new
    assert_equal("", empty_run.text)
    assert_nil(empty_run.font)

    # combined in RichText
    rt = Xlsxrb::Elements::RichText.new(runs: [run, { text: " World" }])
    assert_equal("Hello World", rt.to_s)

    # Xlsxrb.rich_text helper accepting RichTextRun
    rt2 = Xlsxrb.rich_text(run, { text: " World" })
    assert_equal("Hello World", rt2.to_s)
  end

  test "core value types are frozen ValueObjects rather than Data subclasses" do
    f = Xlsxrb::Elements::Formula.new(expression: "A1+1", cached_value: 2, calculate_always: true)
    assert_predicate(f, :frozen?)
    refute_kind_of(Data, f)
    assert_true(f.calculate_always?)
    refute_respond_to(f, :calculate_always)
    assert_same(f, f.with)
    f2 = f.with(cached_value: 2.0)
    assert_equal(f, f2)
    refute(f.eql?(f2))
    assert_equal({ expression: "A1+1", cached_value: 2 }, f.deconstruct_keys(%i[expression cached_value missing_key]))
    assert_equal(13, f.deconstruct_keys(nil).size)
    assert_equal(13, f.to_h.size)
    assert_match(/\A#<Xlsxrb::Elements::Formula expression="A1\+1"/, f.inspect)

    err = Xlsxrb::Elements::CellError.new(code: "#REF!")
    assert_predicate(err, :frozen?)
    refute_kind_of(Data, err)
    assert_equal(err, err.with)
    assert_equal(Xlsxrb::Elements::CellError::NA, err.with(code: "#N/A"))
    assert_equal(Xlsxrb::Elements::CellError::REF.hash, err.hash)
    assert_equal({ code: "#REF!" }, err.deconstruct_keys(nil))
    assert_equal('#<Xlsxrb::Elements::CellError code="#REF!">', err.inspect)

    run = Xlsxrb::Elements::RichTextRun.new(text: "Hi", font: { bold: true })
    assert_predicate(run, :frozen?)
    refute_kind_of(Data, run)
    assert_equal(run, run.with(text: "Hi"))
    assert_equal("Bye", run.with(text: "Bye").text)
    assert_equal({ text: "Hi", font: { bold: true } }, run.to_h)

    rt = Xlsxrb::Elements::RichText.new(runs: [run])
    assert_predicate(rt, :frozen?)
    refute_kind_of(Data, rt)
    assert_equal(rt, Xlsxrb::Elements::RichText.new(runs: [run]))
    assert_equal({ runs: [run] }, rt.deconstruct_keys([:runs]))

    hl = Xlsxrb::Elements::Hyperlink.new(url: "https://example.com", tooltip: "Tip")
    assert_predicate(hl, :frozen?)
    refute_kind_of(Data, hl)
    assert_equal({ url: "https://example.com", tooltip: "Tip" }, hl.to_h)
    assert_equal({ url: "https://example.com", display: nil, tooltip: "Tip", location: nil, ref: nil }, hl.deconstruct_keys(nil))
    assert_equal("NewTip", hl.with(tooltip: "NewTip").tooltip)
    refute_equal(hl, "not a hyperlink")
  end

  # --- Error message quality ---

  test "cell error message includes actual value for unsupported type" do
    cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: [1, 2, 3])
    err = cell.errors.map(&:to_s).find { |e| e.include?("unsupported value type") }
    assert_not_nil(err, "Expected error about unsupported value type")
    assert_match(/Array/, err)
    assert_match(/supported types/, err)
  end

  test "cell error message includes actual row_index value" do
    cell = Xlsxrb::Elements::Cell.new(row_index: "bad", column_index: 0)
    err = cell.errors.map(&:to_s).find { |e| e.include?("row_index") }
    assert_not_nil(err)
    assert_match(/"bad"/, err)
  end

  test "cell error message includes actual column_index value for out of range" do
    cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 20_000)
    err = cell.errors.map(&:to_s).find { |e| e.include?("column_index must be < 16384") }
    assert_not_nil(err)
    assert_match(/20000/, err)
    assert_match(/XFD/, err)
  end

  test "row error message includes actual index value" do
    row = Xlsxrb::Elements::Row.new(index: -5)
    err = row.errors.map(&:to_s).find { |e| e.include?("index must be a non-negative Integer") }
    assert_not_nil(err)
    assert_match(/-5/, err)
  end

  test "column error message includes actual index for out of range" do
    col = Xlsxrb::Elements::Column.new(index: 99_999)
    err = col.errors.map(&:to_s).find { |e| e.include?("index must be < 16384") }
    assert_not_nil(err)
    assert_match(/99999/, err)
  end

  test "worksheet error message includes actual name value" do
    ws = Xlsxrb::Elements::Worksheet.new(name: nil)
    err = ws.errors.map(&:to_s).find { |e| e.include?("worksheet name") }
    assert_not_nil(err)
    assert_match(/nil/, err)
  end

  test "worksheet error message shows which row indices are duplicated" do
    r1 = Xlsxrb::Elements::Row.new(index: 3)
    r2 = Xlsxrb::Elements::Row.new(index: 3)
    ws = Xlsxrb::Elements::Worksheet.new(name: "S", rows: [r1, r2])
    err = ws.errors.map(&:to_s).find { |e| e.include?("duplicate row index") }
    assert_not_nil(err)
    assert_match(/3/, err)
    assert_match(/unique/, err)
  end

  test "workbook error message shows which sheet names are duplicated" do
    ws1 = Xlsxrb::Elements::Worksheet.new(name: "Sales")
    ws2 = Xlsxrb::Elements::Worksheet.new(name: "Sales")
    wb = Xlsxrb::Elements::Workbook.new(sheets: [ws1, ws2])
    err = wb.errors.map(&:to_s).find { |e| e.include?("duplicate sheet name") }
    assert_not_nil(err)
    assert_match(/Sales/, err)
    assert_match(/unique/, err)
  end

  test "build_row_from_raw includes source location in error context" do
    raw_cell = {
      ref: "A1",
      type: "n",
      style_index: 0,
      value: [1, 2, 3],
      source: { part: "xl/worksheets/sheet1.xml", row: 0, cell: "A1" }
    }
    raw_row = {
      index: 0,
      cells: [raw_cell],
      attrs: {},
      source: { part: "xl/worksheets/sheet1.xml", row: 0 }
    }

    row = Xlsxrb.send(:build_row_from_raw, raw_row)
    assert_equal(1, row.cells.size)
    cell = row.cells.first
    assert_false(cell.valid?)
    assert_match(%r{at xl/worksheets/sheet1.xml row 1 cell A1}, cell.errors.map(&:to_s).first)
  end

  test "inspect of a conditional format shows what it holds besides its attributes only if it holds something" do
    rule = Xlsxrb::Elements::ConditionalFormat.new(sqref: "A1", type: :unique_values)
    assert_match(/, pivot=nil>\z/, rule.inspect)
    held = nil
    Xlsxrb.build { |w| w.sheet("S") { |s| held = s.conditional_format("A1", type: :unique_values, bold: true) || s.conditional_formats.last } }
    assert_match(/, pivot=nil, options=\{.*bold.*\}>\z/, held.inspect)
  end

  test "normalize_input! names the closest symbol only where DidYouMean is loaded" do
    refused = lambda do
      Xlsxrb::Elements::Enums.normalize_input!(:pane, :botom_right)
    rescue ArgumentError => e
      e.message
    end
    named = refused.call
    checker = DidYouMean.send(:remove_const, :SpellChecker)
    begin
      assert_equal("#{refused.call}; did you mean :bottom_right?", named)
    ensure
      DidYouMean.const_set(:SpellChecker, checker)
    end
  end

  test "an image takes its data as a String" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    [1, :a, []].each do |data|
      assert_raise(ArgumentError.new("Elements::Image data: takes a String, got #{data.inspect}")) { Xlsxrb::Elements::Image.new(filename: "a.png", data: data) }
    end
    assert_nil(Xlsxrb::Elements::Image.new(filename: "a.png").data)
  end

  test "inspect of a workbook, worksheet, row, and cell is a one-line summary" do
    elements = Xlsxrb::Elements
    formula = elements::Formula.new(expression: "A1*2")
    plain = elements::Cell.new(row_index: 0, column_index: 0, value: 1)
    full = elements::Cell.new(row_index: 0, column_index: 2, value: 2, formula: formula, style_index: 3, number_format: "0.00")
    text = elements::Cell.new(row_index: 0, column_index: 3, value: "x")
    invalid = elements::Cell.new(row_index: -1, column_index: 0)
    assert_equal("#<Xlsxrb::Elements::Cell row_index=0, column_index=0, value=1>", plain.inspect)
    assert_equal('#<Xlsxrb::Elements::Cell row_index=0, column_index=2, value=2, formula="A1*2", style_index=3, number_format="0.00">', full.inspect)
    assert_equal(
      '#<Xlsxrb::Elements::Cell row_index=-1, column_index=0, value=nil, errors=["row_index must be a non-negative Integer (got -1)"]>',
      invalid.inspect
    )

    row = elements::Row.new(index: 0, cells: [plain, full, text])
    assert_equal('#<Xlsxrb::Elements::Row index=0, cell_values=[1, 2, "x"]>', row.inspect)
    assert_equal("#<Xlsxrb::Elements::Row index=4, cell_values=[]>", elements::Row.new(index: 4).inspect)

    sheet = elements::Worksheet.new(name: "S", rows: [row], columns: [elements::Column.new(index: 0)], state: :hidden)
    assert_equal('#<Xlsxrb::Elements::Worksheet name="S", state=:hidden, dimension="A1:D1", rows=1, columns=1>', sheet.inspect)
    empty = elements::Worksheet.new(name: "E")
    assert_equal('#<Xlsxrb::Elements::Worksheet name="E", state=:visible, dimension=nil, rows=0, columns=0>', empty.inspect)

    workbook = elements::Workbook.new(sheets: [sheet, empty])
    assert_equal('#<Xlsxrb::Elements::Workbook sheets=["S", "E"]>', workbook.inspect)
    assert_equal("#{workbook.inspect}\n", PP.pp(workbook, +""))
    assert_equal("#<Xlsxrb::Elements::Workbook sheets=[]>", elements::Workbook.new(sheets: []).inspect)
  end

  test "Cell._raw_value_for gives the text a file stores for a value" do
    raw = Xlsxrb::Elements::Cell.method(:_raw_value_for)
    assert_equal(["1", "0", nil], [raw.call(true), raw.call(false), raw.call(nil)])
    assert_equal(["2.5", "100000000000000000000.0", "-0.25"], [raw.call(BigDecimal("2.5")), raw.call(BigDecimal("1e20")), raw.call(BigDecimal("-0.25"))])
    assert_equal(["1", "1.5", "1.0e+20", "text", "#N/A"], [raw.call(1), raw.call(1.5), raw.call(1.0e20), raw.call("text"), raw.call(Xlsxrb::Elements::CellError.new(code: "#N/A"))])
    assert_equal("rich", raw.call(Xlsxrb.rich_text("rich")))
    text = "same"
    assert_same(text, raw.call(text))
  end

  test "cell raw_value, number_format, and formatted_value" do
    c_empty = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: nil)
    assert_nil(c_empty.formatted_value)
    assert_nil(c_empty.raw_value)
    assert_nil(c_empty.number_format)

    c_num = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 1042, raw_value: "1042", number_format: "#,##0.00")
    assert_equal("1042", c_num.raw_value)
    assert_equal("#,##0.00", c_num.number_format)
    assert_equal("1,042.00", c_num.formatted_value)
    assert_equal("$1,042.00", c_num.formatted_value("\"$\"#,##0.00"))

    assert_false(c_num.respond_to?(:format_code))

    c_date = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 1, value: Date.new(2014, 6, 1), number_format: "yyyy-mm-dd")
    assert_equal("2014-06-01", c_date.formatted_value)
    assert_equal("06-01-14", c_date.formatted_value("mm-dd-yy"))

    c_bool = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 2, value: true)
    assert_equal("TRUE", c_bool.formatted_value)

    c_err = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 3, value: Xlsxrb::Elements::CellError::DIV0)
    assert_equal("#DIV/0!", c_err.formatted_value)
  end

  test "row raw_values and formatted_values" do
    c1 = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 1042, raw_value: "1042", number_format: "#,##0")
    c2 = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 2, value: 50, raw_value: "50", formula: "A1*2")
    row = Xlsxrb::Elements::Row.new(index: 0, cells: [c1, c2])

    assert_equal([1042, nil, 50], row.values)
    assert_equal(["1042", nil, "50"], row.raw_values)
    assert_equal(["1,042", nil, "50"], row.formatted_values)
  end

  test "worksheet and workbook cell and formatted_value lookups" do
    c1 = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 20.51, number_format: "\"$\"#,##0.00")
    row = Xlsxrb::Elements::Row.new(index: 0, cells: [c1])
    ws = Xlsxrb::Elements::Worksheet.new(name: "Data", rows: [row])
    wb = Xlsxrb::Elements::Workbook.new(sheets: [ws])

    assert_equal(c1, ws[0, 0])
    assert_equal(c1, ws["A1"])
    assert_nil(ws[1, 0])
    assert_nil(ws["B2"])
    assert_equal("$20.51", ws.formatted_value(0, 0))
    assert_equal("$20.51", ws.formatted_value("A1"))
    assert_nil(ws.formatted_value(1, 0))
    refute_respond_to(wb, :formatted_value)
    assert_equal("$20.51", wb.sheet("Data").formatted_value("A1"))
  end

  test "row values and worksheet each_row_values with type_cast: true" do
    c1 = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 44_927, number_format: "yyyy-mm-dd")
    c2 = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 1, value: "hello")
    row = Xlsxrb::Elements::Row.new(index: 0, cells: [c1, c2])

    assert_equal([44_927, "hello"], row.values)
    assert_equal([44_927, "hello"], row.values(type_cast: false))
    assert_equal([Date.new(2023, 1, 1), "hello"], row.values(type_cast: true))

    ws = Xlsxrb::Elements::Worksheet.new(name: "Data", rows: [row])
    assert_kind_of(Enumerator, ws.each_row_values)
    assert_equal([[44_927, "hello"]], ws.each_row_values.to_a)
    assert_equal([[Date.new(2023, 1, 1), "hello"]], ws.each_row_values(type_cast: true).to_a)

    collected = []
    ws.each_row_values(type_cast: true) { |v| collected << v }
    assert_equal([[Date.new(2023, 1, 1), "hello"]], collected)
  end

  test "row empty? and worksheet trim_empty_rows" do
    empty_row1 = Xlsxrb::Elements::Row.new(index: 0, cells: [])
    assert_true(empty_row1.empty?)

    c_nil = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: nil)
    empty_row2 = Xlsxrb::Elements::Row.new(index: 0, cells: [c_nil])
    assert_true(empty_row2.empty?)

    c_empty_str = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "")
    empty_row3 = Xlsxrb::Elements::Row.new(index: 0, cells: [c_empty_str])
    assert_true(empty_row3.empty?)

    c_zero = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 0)
    assert_false(Xlsxrb::Elements::Row.new(index: 0, cells: [c_zero]).empty?)

    c_false = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: false)
    assert_false(Xlsxrb::Elements::Row.new(index: 0, cells: [c_false]).empty?)

    c_val1 = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "R1")
    r1 = Xlsxrb::Elements::Row.new(index: 0, cells: [c_val1])

    c_val3 = Xlsxrb::Elements::Cell.new(row_index: 2, column_index: 0, value: "R3")
    r3 = Xlsxrb::Elements::Row.new(index: 2, cells: [c_val3])

    r2 = empty_row1
    r4 = empty_row2
    r5 = empty_row3

    ws = Xlsxrb::Elements::Worksheet.new(name: "Test", rows: [r1, r2, r3, r4, r5])
    assert_equal(5, ws.each_row.to_a.size)
    assert_equal(3, ws.each_row(trim_empty_rows: true).to_a.size)
    assert_equal([["R1"], [], ["R3"]], ws.each_row_values(trim_empty_rows: true).to_a)
  end

  test "Worksheet rejects row iteration options on new and with and omits them from predicates, to_h, and deconstruct_keys" do
    worksheet = Xlsxrb::Elements::Worksheet
    options = %i[trim_empty_rows pad_empty_rows pad_empty_cells]
    plain = worksheet.new(name: "S")

    options.each do |name|
      unless defined?(RBS::Test)
        [true, false].each do |value|
          assert_raise(ArgumentError, "new #{name}: #{value}") { worksheet.new(name: "S", name => value) }
          assert_raise(ArgumentError, "with #{name}: #{value}") { plain.with(name => value) }
        end
      end
      assert_false(plain.respond_to?(:"#{name}?"), "Worksheet##{name}?")
      assert_not_include(plain.to_h, name)
      assert_not_include(plain.deconstruct_keys(nil), name)
    end
  end

  test "image element properties and methods" do
    data = "PNG_SAMPLE_DATA".b
    img = Xlsxrb::Elements::Image.new(
      filename: "logo.png",
      name: "Company Logo",
      data: data,
      from_column: 1,
      from_row: 2,
      to_column: 4,
      to_row: 6,
      width_emu: 150_000,
      height_emu: 200_000
    )

    assert_equal("logo.png", img.filename)
    assert_equal("Company Logo", img.name)
    assert_equal("image/png", img.content_type)
    assert_equal(data, img.data)
    assert_equal(1, img.from_column)
    assert_equal(2, img.from_row)
    assert_equal(4, img.to_column)
    assert_equal(6, img.to_row)
    assert_equal(150_000, img.width_emu)
    assert_equal(200_000, img.height_emu)
    assert_match(/:width_emu/, assert_raise(ArgumentError) { Xlsxrb::Elements::Image.new(filename: "a.png", cx: 10) }.message)
    assert_match(/:height_emu/, assert_raise(ArgumentError) { Xlsxrb::Elements::Image.new(filename: "a.png", cy: 10) }.message)
    assert_equal("B3", img.ref)
    assert_equal("E7", img.to_cell_ref)
    assert_true(img.two_cell_anchor?)
    assert_false(img.one_cell_anchor?)
    assert_equal(15, img.bytesize)

    # 1-cell anchor
    img_1cell = Xlsxrb::Elements::Image.new(
      filename: "icon.jpg",
      from_column: 0,
      from_row: 0
    )
    assert_equal("image/jpeg", img_1cell.content_type)
    assert_equal("A1", img_1cell.ref)
    assert_nil(img_1cell.to_cell_ref)
    assert_true(img_1cell.one_cell_anchor?)
    assert_false(img_1cell.two_cell_anchor?)
    assert_equal(0, img_1cell.bytesize)

    # write_to file
    temp = Tempfile.new(["xlsxrb-image-test", ".png"])
    temp.close
    begin
      bytes_written = img.write_to(temp.path)
      assert_equal(15, bytes_written)
      assert_equal(data, File.binread(temp.path))

      # write_to with no data raises Error
      assert_raise(Xlsxrb::Error) { img_1cell.write_to(temp.path) }
    ensure
      temp.unlink
    end
  end

  test "image extraction from streaming and in-memory worksheets and workbook" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-img-reader", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    png_bytes = "\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x02\x00\x00\x00\x90wS\xde\x00\x00\x00\x0cIDAT\x08\xd7c\xf8\xcf\xc0\x00\x00\x00\x02\x00\x01\xe2!\xbc3\x00\x00\x00\x00IEND\xaeB`\x82".b

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "img test")
    writer.insert_image(
      png_bytes,
      ext: "png",
      from_col: 1,
      from_row: 2,
      to_col: 6,
      to_row: 12,
      name: "RoundTrip Pic"
    )
    writer.write(xlsx_path)

    wb = Xlsxrb.load(xlsx_path)
    sheet = wb.sheets.first

    # 1. Elements::Worksheet access
    imgs = sheet.images
    assert_equal(1, imgs.size)
    img = imgs.first
    assert_equal("RoundTrip Pic", img.name)
    assert_equal(png_bytes, img.data)
    assert_equal("B3", img.ref)
    assert_equal("G13", img.to_cell_ref)
    assert_equal("image/png", img.content_type)
    assert_equal("image1.png", img.filename)

    # images_at coordinate lookups
    assert_equal([img], sheet.images_at("B3"))
    assert_equal([img], sheet.images_at("b3"))
    assert_equal([img], sheet.images_at(:b3))
    assert_equal([img], sheet.images_at(2, 1))
    assert_equal([], sheet.images_at("A1"))

    # 2. Workbook level access
    wb_imgs = wb.images
    assert_equal(1, wb_imgs.size)
    assert_equal(img, wb_imgs.first)
    refute_respond_to(wb, :images_at)
    assert_equal([img], wb.sheet("Sheet1").images_at("B3"))

    # 3. StreamSheet access and sheet.load
    Xlsxrb.read(xlsx_path) do |stream_sheet|
      assert_equal(1, stream_sheet.images.size)
      assert_equal([img], stream_sheet.images_at("B3"))
      loaded_ws = stream_sheet.load
      assert_equal(1, loaded_ws.images.size)
      assert_equal([img], loaded_ws.images_at("B3"))
    end
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "image exposes structured drawing attributes and predicates with empty unmapped_data" do
    png_bytes = "\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x02\x00\x00\x00\x90wS\xde\x00\x00\x00\x0cIDAT\x08\xd7c\xf8\xcf\xc0\x00\x00\x00\x02\x00\x01\xe2!\xbc3\x00\x00\x00\x00IEND\xaeB`\x82".b
    direct = Xlsxrb::Elements::Image.new(
      filename: "logo.png",
      name: "Logo",
      data: png_bytes,
      from_column: 1,
      from_row: 2,
      to_column: 4,
      to_row: 6,
      from_column_offset: 1,
      from_row_offset: 2.5,
      to_column_offset: 3,
      to_row_offset: 4.75,
      description: "Company logo",
      title: "Logo Title",
      hidden: true,
      macro: "OnLogoClick",
      no_change_aspect: true,
      no_crop: true,
      line: { color: { scheme: :accent1 }, width: 2 },
      rotation: 22.5,
      source_rect: { top: 10, bottom: 20, left: 5, right: 15 },
      alpha_modulation: 75,
      edit_as: :two_cell,
      locks_with_sheet: false,
      prints_with_sheet: false,
      published: true
    )

    assert_equal(1, direct.from_column_offset)
    assert_equal(2.5, direct.from_row_offset)
    assert_equal(3, direct.to_column_offset)
    assert_equal(4.75, direct.to_row_offset)
    assert_equal("Company logo", direct.description)
    assert_equal("Logo Title", direct.title)
    assert_true(direct.hidden?)
    assert_equal("OnLogoClick", direct.macro)
    assert_true(direct.no_change_aspect?)
    assert_true(direct.no_crop?)
    assert_equal(Xlsxrb::Elements::DrawingLine.new(color: { scheme: :accent1 }, width: 2), direct.line)
    assert_equal(22.5, direct.rotation)
    assert_equal(Xlsxrb::Elements::SourceRect.new(top: 10.0, bottom: 20.0, left: 5.0, right: 15.0), direct.source_rect)
    assert_equal(75.0, direct.alpha_modulation)
    assert_equal(:two_cell, direct.edit_as)
    assert_false(direct.locks_with_sheet?)
    assert_false(direct.prints_with_sheet?)
    assert_true(direct.published?)
    assert_equal({}, direct.unmapped_data)

    image_opts = {
      extension: "png",
      from_column: 1,
      from_row: 2,
      to_column: 4,
      to_row: 6,
      from_column_offset: 1,
      from_row_offset: 2.5,
      to_column_offset: 3,
      to_row_offset: 4.75,
      name: "Logo",
      description: "Company logo",
      title: "Logo Title",
      hidden: true,
      macro: "OnLogoClick",
      no_change_aspect: true,
      no_crop: true,
      line: { color: "FF3366", width: 2 },
      rotation: 22.5,
      source_rect: { top: 10, bottom: 20, left: 5, right: 15 },
      alpha_modulation: 75,
      edit_as: :two_cell,
      locks_with_sheet: false,
      prints_with_sheet: false,
      published: true
    }

    build_bytes = Xlsxrb.write(Xlsxrb.build { |wb| wb.sheet("Images") { |s| s.image(png_bytes, **image_opts) } })
    stream_bytes = Xlsxrb.write { |wb| wb.sheet("Images") { |s| s.image(png_bytes, **image_opts) } }

    [build_bytes, stream_bytes].each do |initial_bytes|
      wb1 = Xlsxrb.load(StringIO.new(initial_bytes))
      resaved_bytes = Xlsxrb.write(without_kept_parts(wb1))
      wb2 = Xlsxrb.load(StringIO.new(resaved_bytes))

      [wb1.sheet(0).images.first, wb2.sheet(0).images.first].each do |loaded|
        assert_equal({}, loaded.unmapped_data)
        assert_equal(1, loaded.from_column_offset)
        assert_equal(2.5, loaded.from_row_offset)
        assert_equal(3, loaded.to_column_offset)
        assert_equal(4.75, loaded.to_row_offset)
        assert_equal("Company logo", loaded.description)
        assert_equal("Logo Title", loaded.title)
        assert_true(loaded.hidden?)
        assert_equal("OnLogoClick", loaded.macro)
        assert_true(loaded.no_change_aspect?)
        assert_true(loaded.no_crop?)
        assert_equal(Xlsxrb::Elements::DrawingLine.new(color: "FF3366", width: 2), loaded.line)
        assert_equal(22.5, loaded.rotation)
        assert_equal(Xlsxrb::Elements::SourceRect.new(top: 10.0, bottom: 20.0, left: 5.0, right: 15.0), loaded.source_rect)
        assert_equal(75.0, loaded.alpha_modulation)
        assert_equal(:two_cell, loaded.edit_as)
        assert_false(loaded.locks_with_sheet?)
        assert_false(loaded.prints_with_sheet?)
        assert_true(loaded.published?)
      end

      Xlsxrb.read(StringIO.new(resaved_bytes)) do |stream_sheet|
        s_img = stream_sheet.images.first
        assert_equal(wb1.sheet(0).images.first, s_img)
        assert_equal({}, s_img.unmapped_data)
      end
    end
  end

  test "worksheet print_area and print_titles initialization and accessors" do
    ws = Xlsxrb::Elements::Worksheet.new(
      name: "PrintTest",
      print_area: "A1:D10",
      print_titles: { rows: "1:2", columns: "A:B" }
    )
    assert_equal("A1:D10", ws.print_area)
    assert_equal("1:2", ws.print_titles.rows)
    assert_equal("A:B", ws.print_titles.columns)

    ws_empty = Xlsxrb::Elements::Worksheet.new(name: "EmptyPrint")
    assert_nil(ws_empty.print_area)
    assert_nil(ws_empty.print_titles)
  end

  test "worksheet sparkline_groups initialization, with, and deconstruct_keys" do
    sgs = [{ type: :line, sparklines: [{ formula: "A1:E1", sqref: "F1" }] }]
    ws = Xlsxrb::Elements::Worksheet.new(name: "SparkTest", sparkline_groups: sgs, print_area: "A1:F10")
    wrapped_sgs = sgs.map do |sg|
      sls = sg[:sparklines].map { |s| Xlsxrb::Elements::Sparkline.new(**s) }
      Xlsxrb::Elements::SparklineGroup.new(**sg, sparklines: sls)
    end
    assert_equal(wrapped_sgs, ws.sparkline_groups)
    assert_true(ws.sparkline_groups.frozen?)

    # default
    ws_empty = Xlsxrb::Elements::Worksheet.new(name: "EmptySpark")
    assert_equal([], ws_empty.sparkline_groups)

    # with
    new_sgs = [{ type: :column, sparklines: [{ formula: "A2:E2", sqref: "F2" }] }]
    wrapped_new_sgs = new_sgs.map do |sg|
      sls = sg[:sparklines].map { |s| Xlsxrb::Elements::Sparkline.new(**s) }
      Xlsxrb::Elements::SparklineGroup.new(**sg, sparklines: sls)
    end
    ws2 = ws.with(sparkline_groups: new_sgs)
    assert_equal(wrapped_new_sgs, ws2.sparkline_groups)
    assert_equal("A1:F10", ws2.print_area)

    # deconstruct_keys
    keys = ws.deconstruct_keys(nil)
    assert_equal(wrapped_sgs, keys[:sparkline_groups])
    assert_equal("A1:F10", keys[:print_area])
  end

  test "cell threaded_comments accessors, fast_create, equality, and deconstruct" do
    tc1 = { text: "Hello", author: "Alice", id: "{11111111-1111-1111-1111-111111111111}" }
    tc2 = { text: "World", author: "Bob", parent_id: "{11111111-1111-1111-1111-111111111111}" }
    wrapped_tc = [tc1, tc2].map { |t| Xlsxrb::Elements::ThreadedComment.new(**t) }
    cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 42, threaded_comments: [tc1, tc2])

    assert_true(cell.threaded_comment?)
    assert_equal(wrapped_tc, cell.threaded_comments)
    assert_equal(wrapped_tc.first, cell.threaded_comment)

    empty_cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 42)
    assert_false(empty_cell.threaded_comment?)
    assert_equal([], empty_cell.threaded_comments)
    assert_nil(empty_cell.threaded_comment)

    fast_cell = Xlsxrb::Elements::Cell.fast_create(0, 0, 42, nil, nil)
    assert_predicate(fast_cell, :frozen?)
    assert_false(fast_cell.threaded_comment?)
    assert_equal([], fast_cell.threaded_comments)

    cell_clone = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 42, threaded_comments: [tc1, tc2])
    assert_equal(cell, cell_clone)
    assert_equal(cell.hash, cell_clone.hash)
    refute_equal(cell, empty_cell)

    with_cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 42, threaded_comments: [tc1])
    assert_equal([wrapped_tc.first], with_cell.threaded_comments)
    assert_equal(wrapped_tc.first, with_cell.threaded_comment)

    keys = cell.deconstruct_keys([:threaded_comments])
    assert_equal(wrapped_tc, keys[:threaded_comments])
  end

  test "worksheet threaded_comments accessors, ref lookup, with, equality, and hash" do
    tc1 = { ref: "B2", text: "Note 1", author: "Alice" }
    tc2 = { ref: "B2", text: "Reply 1", author: "Bob" }
    tc3 = { ref: "C3", text: "Other", author: "Charlie" }
    ws = Xlsxrb::Elements::Worksheet.new(name: "Sheet1", threaded_comments: [tc1, tc2, tc3])

    wrapped = [tc1, tc2, tc3].map { |tc| Xlsxrb::Elements::ThreadedComment.new(**tc) }
    assert_equal(wrapped, ws.threaded_comments)
    assert_equal(wrapped[0], ws.threaded_comment("B2"))
    assert_equal(wrapped[0], ws.threaded_comment(1, 1)) # row 1, col 1 is B2
    assert_equal([wrapped[0], wrapped[1]], ws.threaded_comments_at("B2"))
    assert_equal([wrapped[0], wrapped[1]], ws.threaded_comments_at(1, 1))
    assert_equal(wrapped[2], ws.threaded_comment("C3"))
    assert_equal([wrapped[2]], ws.threaded_comments_at("C3"))
    assert_nil(ws.threaded_comment("A1"))
    assert_equal([], ws.threaded_comments_at("A1"))

    by_ref = ws.threaded_comments_by_ref
    assert_equal([wrapped[0], wrapped[1]], by_ref["B2"])
    assert_equal([wrapped[2]], by_ref["C3"])

    ws_copy = Xlsxrb::Elements::Worksheet.new(name: "Sheet1", threaded_comments: [tc1, tc2, tc3])
    assert_equal(ws, ws_copy)
    assert_equal(ws.hash, ws_copy.hash)

    ws_empty = Xlsxrb::Elements::Worksheet.new(name: "Sheet1")
    refute_equal(ws, ws_empty)

    ws_with = ws_empty.with(threaded_comments: [tc3])
    assert_equal([wrapped[2]], ws_with.threaded_comments)

    keys = ws.deconstruct_keys(nil)
    assert_equal(wrapped, keys[:threaded_comments])
  end

  def capture_stderr(&)
    capture_warnings(&)
  end

  # --- PivotTable ---

  test "pivot_table initialization with its parts and attributes" do
    empty = Xlsxrb::Elements::PivotTable.new(name: "Pivot1", destination: "A1:D10")
    assert_equal(%w[Pivot1 A1:D10], [empty.name, empty.destination])
    assert_equal([[]] * 5, [empty.row_fields, empty.column_fields, empty.data_fields, empty.page_fields, empty.fields])
    assert_equal([nil] * 6, [empty.source_ref, empty.field_names, empty.data_caption, empty.page_wrap, empty.style_info, empty.cache])
    assert_true(empty.column_grand_totals?)
    assert_true(empty.row_grand_totals?)

    pivot = Xlsxrb::Elements::PivotTable.new(
      name: "Pivot2", destination: "B2:E20", source_ref: "Source!A1:Z100", row_fields: [0], column_fields: [1], data_fields: [{ name: "Sales", field: 2, subtotal: :sum }],
      page_fields: [3], data_caption: "Data", page_wrap: 2, column_grand_totals: true, row_grand_totals: false, style_info: { name: "PivotStyleLight16", show_row_headers: true }
    )
    assert_equal(["Pivot2", "B2:E20", "Source!A1:Z100", [0], [1], "Data", 2], [pivot.name, pivot.destination, pivot.source_ref, pivot.row_fields, pivot.column_fields, pivot.data_caption, pivot.page_wrap])
    assert_equal([Xlsxrb::Elements::PivotDataField.new(name: "Sales", field: 2, subtotal: :sum)], pivot.data_fields)
    assert_equal([Xlsxrb::Elements::PivotPageField.new(field: 3)], pivot.page_fields)
    assert_true(pivot.column_grand_totals?)
    assert_false(pivot.row_grand_totals?)
    assert_equal(Xlsxrb::Elements::PivotTableStyleInfo.new(name: "PivotStyleLight16", show_row_headers: true), pivot.style_info)
    assert_equal(Xlsxrb::Elements::PivotCache.new(source_sheet: "Source", source_ref: "A1:Z100"), pivot.cache)
    assert_equal({ source_sheet: "Source", source_ref: "A1:Z100", fields: [] }, pivot.to_h[:cache])
  end

  # --- PageMargins ---

  test "page_margins holds a margin given as an Integer as the Float a file gives for it" do
    margins = Xlsxrb::Elements::PageMargins.new(left: 1, right: 2, top: 3, bottom: 4, header: 5, footer: 6)
    assert_equal({ left: 1.0, right: 2.0, top: 3.0, bottom: 4.0, header: 5.0, footer: 6.0 }, margins.to_h)
    assert_equal([Float] * 6, margins.to_h.values.map(&:class))
    assert_true(margins.eql?(Xlsxrb::Elements::PageMargins.new(left: 1.0, right: 2.0, top: 3.0, bottom: 4.0, header: 5.0, footer: 6.0)))
    assert_equal({ left: 0.7 }, Xlsxrb::Elements::PageMargins.new(left: 0.7).to_h)
    # A value of a file that is not a number is kept, so that Workbook#errors can report it.
    # It is outside the signature, which RBS runtime checks reject first.
    return if defined?(RBS::Test)

    %i[left right top bottom header footer].each { |name| assert_equal("2cm", loaded_object(Xlsxrb::Elements::PageMargins, name => "2cm").public_send(name), name) }
  end

  # --- TableColumn ---

  test "table_column initialization and calculated_column_formula" do
    tc1 = Xlsxrb::Elements::TableColumn.new(
      id: 1,
      name: "Total",
      totals_row_function: :sum,
      totals_row_label: "Sum",
      totals_row_formula: "SUM([Total])",
      data_differential_format_id: 5,
      calculated_column_formula: "[@[Price]]*[@[Qty]]"
    )
    assert_equal(1, tc1.id)
    assert_equal("Total", tc1.name)
    assert_equal(:sum, tc1.totals_row_function)
    assert_equal("Sum", tc1.totals_row_label)
    assert_equal("SUM([Total])", tc1.totals_row_formula)
    assert_equal(5, tc1.data_differential_format_id)
    assert_equal("[@[Price]]*[@[Qty]]", tc1.calculated_column_formula)

    # defaults
    tc2 = Xlsxrb::Elements::TableColumn.new(id: 2, name: "Plain")
    assert_nil(tc2.calculated_column_formula)
  end

  test "table_column holds the name and the header and totals formatting of a column" do
    attributes = { unique_name: "u1", header_row_differential_format_id: 3, totals_row_differential_format_id: 4, header_row_cell_style: "Heading 1", totals_row_cell_style: "Total" }
    column = Xlsxrb::Elements::TableColumn.new(name: "a", data_cell_style: "Normal", **attributes)

    assert_equal("u1", column.unique_name)
    assert_equal(3, column.header_row_differential_format_id)
    assert_equal(4, column.totals_row_differential_format_id)
    assert_equal("Heading 1", column.header_row_cell_style)
    assert_equal("Total", column.totals_row_cell_style)
    assert_equal({ name: "a", data_cell_style: "Normal", **attributes }, column.to_h)
    assert_equal(column, Xlsxrb::Elements::TableColumn.new(**column.to_h))
    attributes.each_key do |name|
      assert_not_equal(column, column.with(name => nil), name)
      assert_nil(Xlsxrb::Elements::TableColumn.new(name: "a").deconstruct_keys([name]).fetch(name), name)
    end
  end

  # --- ThreadedComment ---

  test "ThreadedComment#created reads a timestamp without a time zone as UTC in any local time zone" do
    zone = ENV.fetch("TZ", nil)
    ENV["TZ"] = "Asia/Tokyo"
    created = ->(held) { Xlsxrb::Elements::ThreadedComment.new(created: held).created }
    assert_equal(Time.utc(2026, 1, 1, 18, 4, 5), created.call("2026-01-01T18:04:05"))
    assert_equal(Time.utc(2026, 1, 1, 18, 4, 5.5r), created.call("2026-01-01T18:04:05.5"))
    assert_equal(Time.utc(2026, 1, 1), created.call("2026-01-01"))
    assert_equal(Time.utc(2026, 1, 1, 9, 4, 5), created.call("2026-01-01T18:04:05+09:00"))
    assert_true(created.call("2026-01-01T18:04:05+09:00").utc?)
  ensure
    ENV["TZ"] = zone
  end

  test "threaded_comment initialization and accessors" do
    tc_ref = Xlsxrb::Elements::ThreadedComment.new(ref: "A1")
    assert_equal("A1", tc_ref.ref)

    tc1 = Xlsxrb::Elements::ThreadedComment.new(text: "Hello", resolved: true)
    assert_true(tc1.resolved?)

    tc2 = Xlsxrb::Elements::ThreadedComment.new(text: "Hello", resolved: false)
    assert_false(tc2.resolved?)

    tc3 = Xlsxrb::Elements::ThreadedComment.new(text: "Hello")
    assert_false(tc3.resolved?)

    tc4 = Xlsxrb::Elements::ThreadedComment.new(author_id: "auth1")
    assert_equal("auth1", tc4.author_id)

    # A comment holds created as a Time.
    klass = Xlsxrb::Elements::ThreadedComment
    tc5 = klass.new(created: "2026-01-01")
    assert_equal({ created: Time.utc(2026, 1, 1) }, tc5.to_h)
    assert_equal([tc5, tc5.hash], [klass.new(**tc5.to_h), klass.new(created: Time.utc(2026, 1, 1)).hash])
    assert_equal(Time.utc(2026, 1, 2), tc5.with(created: "2026-01-02").created)
    assert_equal([Time.utc(2026, 2, 3), true], tc5.with(created: Date.new(2026, 2, 3)).created.then { |time| [time, time.frozen?] })
    # created is a Time in UTC. A time without a zone is UTC.
    {
      "2026-01-01" => Time.utc(2026, 1, 1), "2026-01-01T18:04:05Z" => Time.utc(2026, 1, 1, 18, 4, 5),
      "2019-05-14T16:20:26.52" => Time.utc(2019, 5, 14, 16, 20, Rational(2652, 100)), "2019-05-14T16:20:26" => Time.utc(2019, 5, 14, 16, 20, 26),
      "2026-01-02T03:04:05+09:00" => Time.utc(2026, 1, 1, 18, 4, 5), "2026-01-01T13:04:05-05:00" => Time.utc(2026, 1, 1, 18, 4, 5),
      Time.new(2026, 1, 2, 3, 4, 5, "+09:00") => Time.utc(2026, 1, 1, 18, 4, 5), "2026-01-01T18:04:05.5Z" => Time.utc(2026, 1, 1, 18, 4, Rational(11, 2)),
      nil => nil, Date.new(2026, 1, 1) => Time.utc(2026, 1, 1), DateTime.new(2026, 1, 2, 3, 4, 5, "+9") => Time.utc(2026, 1, 1, 18, 4, 5)
    }.each do |given, time|
      created = klass.new(created: given).created
      assert_equal([time, time&.utc?, true], [created, created&.utc?, created.frozen?], given.inspect)
    end
    # A value that is no time raises, and one of a file is nil.
    ["", "yesterday", "T12:00:00", "2026-13-01T00:00:00", "2026-13-01", "x2026-01-01", "2026-01-01x", "2026-01-01T18:04:05Zx", 45_000, :now].each do |value|
      assert_equal("Elements::ThreadedComment created: takes a Time, a Date, or a String in ISO 8601, got #{value.inspect}", rejection { klass.new(created: value) })
      assert_equal({ created: nil }, loaded_object(klass, created: value).deconstruct_keys(%i[created]), value.inspect)
    end
    comment = klass.new(created: "2026-01-01T18:04:05Z", text: "t")
    assert_equal({ created: Time.utc(2026, 1, 1, 18, 4, 5), text: "t" }, comment.deconstruct_keys(%i[created text]))
    assert_true(comment.deconstruct_keys(%i[created]).frozen?)
    assert_equal({ text: "t" }, comment.deconstruct_keys(%i[text]))
    assert_equal({}, comment.deconstruct_keys(%i[created_at]))
    matched = case comment
              in { created: Time => time } then time
              end
    assert_equal(Time.utc(2026, 1, 1, 18, 4, 5), matched)

    tc6 = Xlsxrb::Elements::ThreadedComment.new(id: "tc_id", text: "Comm", author: "User", parent_id: "pid")
    assert_equal("tc_id", tc6.id)
    assert_equal("Comm", tc6.text)
    assert_equal("User", tc6.author)
    assert_equal("pid", tc6.parent_id)
  end

  # --- Comment ---

  test "the library reads a value object as a Hash through to_h" do
    elements = Xlsxrb::Elements
    font = elements::Font.new(bold: true)
    image = elements::Image.new(filename: "a.png", source_rect: elements::SourceRect.new(left: 10))
    sheet = elements::Worksheet.new(name: "S", sheet_properties: { summary_below: false }, sheet_view: { show_grid_lines: false })
    quiet = capture_warnings do
      assert_equal({ text: "x", font: { bold: true } }, elements::RichTextRun.new(text: "x", font: font).to_h)
      assert_equal({ text: "x", font: nil }, elements::RichTextRun.new(text: "x").to_h)
      assert_equal({ left: 10.0 }, image.to_h[:source_rect])
      assert_equal(elements::OutlineProperties.new(summary_below: false), sheet.outline_properties)
      workbook = elements::Workbook.new(sheets: [sheet], workbook_view: elements::WorkbookView.new(tab_ratio: 500))
      assert_equal([], workbook.errors)
      assert_equal({ ref: "A1", conditions: [{ ref: "A1", descending: true }] }, Xlsxrb::DslHelpers.sort_state_options({ ref: "A1", conditions: [elements::SortCondition.new(ref: "A1", descending: true)] }))
    end
    assert_equal("", quiet)
  end

  test "Column reads its style as style_index" do
    column = Xlsxrb::Elements::Column.new(index: 1, style_index: 3)
    assert_equal([3, 3, 3], [column.style_index, column.to_h[:style_index], column.deconstruct_keys(nil)[:style_index]])
    assert_equal(column, Xlsxrb::Elements::Column.new(**column.to_h))
    assert_equal([column.hash, 4], [column.with(width: nil).hash, column.with(style_index: 4).style_index])
  end

  test "a part of an element names the attribute it was given to" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    elements = Xlsxrb::Elements
    {
      elements::AutoFilter => %i[sort_state], elements::Table => %i[sort_state auto_filter],
      elements::FilterColumn => %i[dynamic_filter top10 color_filter icon_filter], elements::ConditionalFormat => %i[color_scale data_bar icon_set],
      elements::Shape => %i[fill line effects text_body]
    }.each do |klass, names|
      required = klass == elements::FilterColumn ? { column_id: 0 } : {}
      names.each do |name|
        error = assert_raise(ArgumentError) { loaded_object(klass, **required, name => 5) }
        assert_match(/\A#{name}:? (?:must be an|takes) .*5/, error.message, "#{klass}##{name}")
      end
    end
    {
      elements::FilterColumn => %i[custom_filters date_group_items], elements::ColorScale => %i[thresholds], elements::DataBar => %i[thresholds], elements::IconSet => %i[thresholds],
      elements::Shape => %i[paragraphs]
    }.each do |klass, names|
      required = klass == elements::FilterColumn ? { column_id: 0 } : {}
      names.each do |name|
        [5, [5]].each { |value| assert_match(/\A#{name}:? (?:must|takes) .*5/, assert_raise(ArgumentError) { loaded_object(klass, **required, name => value) }.message, "#{klass}##{name}") }
      end
    end
    { sparkline_groups: 5, merged_cells: 5, tables: 5, row_breaks: 5, column_breaks: 5, cell_watches: 5, columns: 5, conditional_formats: 5, images: 5 }.each do |name, value|
      assert_raise(ArgumentError.new("#{name} must be an Array (got 5)")) { elements::Worksheet.new(name: "S", name => value) }
    end
    assert_raise(ArgumentError.new("filter_columns must be a Hash by column index or nil (got :a)")) { elements::AutoFilter.new(filter_columns: :a) }
    [:a, 1, nil.to_a.first.inspect].each do |value|
      assert_raise(ArgumentError.new("hyperlinks must be an Array of links, or a Hash with cell references as keys (got #{value.inspect})")) { elements::Worksheet.new(name: "S", hyperlinks: value) }
    end
  end

  test "an element takes objects of a class of its own under Hash, Array, and String" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    elements = Xlsxrb::Elements
    hash = Class.new(Hash)
    list = Class.new(Array)
    text = Class.new(String)
    assert_equal(elements::AutoFilter.new(ref: "A1:B2"), elements::AutoFilter.of(text.new("A1:B2")))
    assert_equal(elements::AutoFilter.new(filter_columns: { 0 => ["a"] }), elements::AutoFilter.new(filter_columns: hash[0, ["a"]]))
    assert_equal(elements::ColorScale.new(colors: %w[FF0000 00FF00]), elements::ColorScale.new(colors: list.new(%w[FF0000 00FF00])))
    assert_equal(elements::FilterColumn.new(column_id: 0, filters: ["a"]), elements::FilterColumn.new(column_id: 0, filters: list.new(["a"])))
    assert_equal(elements::DynamicFilter.new(type: :today), elements::FilterColumn.new(column_id: 0, dynamic_filter: hash[:dynamic_type, :today]).dynamic_filter)
    assert_equal(elements::DynamicFilter.new(type: :today), elements::FilterColumn.new(column_id: 0, dynamic_filter: { type: :today }).dynamic_filter)
    links = [elements::Hyperlink.new(ref: "A1", url: "u")]
    [hash["a1", "u"], hash["a1", text.new("u")], list.new(links), [list.new(%w[A1 u])]].each { |given| assert_equal(links, elements::Worksheet.new(name: "S", hyperlinks: given).hyperlinks) }
    held = elements::AutoFilter.new(ref: "A1:B2", filter_columns: { 1 => ["x"] })
    sheet = elements::Worksheet.new(name: "S", auto_filter: held)
    assert_equal(elements::AutoFilter.new(ref: "A1:C2"), sheet.with(auto_filter: hash[:ref, "A1:C2", :filter_columns, {}]).auto_filter)
    assert_equal(sheet.auto_filter, sheet.with(auto_filter: Class.new(elements::AutoFilter).new(**held.to_h)).auto_filter.with)
  end

  test "a filter holds its criteria under the index of their column" do
    elements = Xlsxrb::Elements
    column = elements::FilterColumn.new(column_id: 1, filters: ["x"])
    filter = elements::AutoFilter.new(ref: "A1:C3", filter_columns: { 1 => column, 2 => column, 0 => "y" })
    assert_same(column, filter.filter_columns[1])
    assert_equal([[1, ["x"]], [2, ["x"]], [0, ["y"]]], filter.filter_columns.values.map { |one| [one.column_id, one.filters] })
    assert_equal([[true, {}], true], [elements::AutoFilter.new.then { |empty| [empty.filter_columns.frozen?, empty.filter_columns] }, filter.filter_columns.frozen?])
    assert_equal(["5"], elements::AutoFilter.new(filter_columns: { 0 => 5 }).filter_columns[0].filters) unless defined?(RBS::Test)

    spec = { type: :filters, values: ["x"] }
    assert_same(spec, elements::FilterColumn.spec_of(1, spec))
    [column, Class.new(elements::FilterColumn).new(column_id: 1, filters: ["x"]), { filters: ["x"] }].each { |given| assert_equal(spec, elements::FilterColumn.spec_of(1, given)) }

    # A sheet keeps its criteria for a new range, and takes those of a filter that has some.
    sort = elements::SortState.new(ref: "A2:C3", conditions: [{ ref: "A2:A3" }])
    sheet = elements::Worksheet.new(name: "S", auto_filter: { ref: "A1:C3", filter_columns: { 1 => ["x"] }, sort_state: sort })
    assert_equal([sheet.auto_filter.filter_columns, sheet.auto_filter.sort_state, sort], [sheet.filter_columns, sheet.sort_state, sort])
    kept = elements::AutoFilter.new(ref: "A1:C9", filter_columns: { 1 => ["x"] }, sort_state: sort)
    ["A1:C9", { ref: "A1:C9" }].each { |given| assert_equal(kept, sheet.with(auto_filter: given).auto_filter) }
    assert_equal(elements::AutoFilter.new(ref: "A1:C9", sort_state: sort), sheet.with(auto_filter: { ref: "A1:C9", sort_state: sort }).auto_filter)
    assert_equal([sheet.auto_filter, "T"], sheet.with(name: "T").then { |one| [one.auto_filter, one.name] })
    assert_equal(["y"], sheet.with(filter_columns: { 1 => ["y"] }).auto_filter.filter_columns[1].filters)
    assert_equal([nil, [1]], sheet.with(auto_filter: nil).then { |one| [one.auto_filter, one.filter_columns.keys] })
    assert_equal([{}, nil], elements::Worksheet.new(name: "S").then { |one| [one.filter_columns, one.sort_state] })
  end

  test "a table gives the filter of its range, one it is given, or none" do
    elements = Xlsxrb::Elements
    table = ->(**attributes) { elements::Table.new(name: "T", columns: %w[a], **attributes) }
    range = elements::AutoFilter.new(ref: "A1:A4")
    {
      { ref: "A1:A5", totals_row_count: 1, auto_filter: true } => range, { ref: "A1:A4", auto_filter: true } => range, { auto_filter: true } => nil,
      { ref: "A1:A4", auto_filter: false } => nil, { ref: "A1:A4" } => range, { id: 1, ref: "A1:A4" } => range, { ref: "A1:A4", header_row_count: 0 } => nil, { ref: "A1:A9", auto_filter: { ref: "A1:A4" } } => range
    }.each { |attributes, filter| assert_equal([filter], [table.call(**attributes).auto_filter], attributes) }
    # false is held apart from a table that cannot have a filter.
    assert_equal([false, nil], [{ auto_filter: false }, { header_row_count: 0 }].map { |one| table.call(ref: "A1:A4", **one).instance_variable_get(:@auto_filter) })
    style = elements::TableStyleInfo.new(name: "TableStyleLight1")
    assert_equal([style] * 2, [nil, 1].map { |id| table.call(id: id, ref: "A1:A4", style_info: style).style_info })
    filtered = table.call(ref: "A1:A4", filter_columns: { 0 => ["x"] })
    assert_equal([true, ["x"]], [filtered.filter_columns.frozen?, filtered.filter_columns[0].filters])
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    named = Class.new(String) { undef_method :to_str }.new("c")
    assert_equal([%w[a b c], [String]], [["a", :b, elements::TableColumn.new(name: "c")], [named]].then { |given, own| [table.call(columns: given).columns.map(&:name), table.call(columns: own).columns.map { |one| one.name.class }] })
  end

  test "a value object checks what it is given from outside the library, and to_h leaves out what is nil" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    elements = Xlsxrb::Elements
    assert_equal({ ref: "A1", location: "S!A1" }, elements::Hyperlink.new(ref: "A1", location: "S!A1").to_h)
    assert_equal([true, true, false], [nil, true, false].map { |given| elements::IconSet.new(icon_style: :three_arrows, percent: given).percent? })
    bar = elements::DataBar.new(color: "FF0000", min_length: 5)
    assert_raise(ArgumentError) { elements::DataBar.new(min_length: "x") }
    assert_raise(ArgumentError) { bar.with(min_length: "x") }
    assert_equal(7, bar.with(min_length: 7).min_length)
    shape = elements::Shape.new(text: "x")
    assert_raise(ArgumentError.new("Invalid Elements::Shape fill: 5 (expected a Hash)")) { shape.with(fill: 5) }
    assert_raise(ArgumentError.new("unknown keyword: :fil for Xlsxrb::Elements::Shape; did you mean :fill?")) { shape.with(fil: nil) }
  end

  test "a shape holds its text as paragraphs, and the settings of a text for one that is given later" do
    elements = Xlsxrb::Elements
    font = elements::DrawingFont.new(size: 9)
    paragraph = elements::DrawingParagraph.new(alignment: :center)
    settings = { font: font, paragraph_properties: paragraph, end_paragraph_font: font.with(size: 8), text_body: elements::DrawingTextBody.new(wrap: :none) }
    empty = loaded_object(elements::Shape, name: "n", **settings)
    assert_equal([{ name: "n" }, true, []], [empty.to_h, empty.to_h.frozen?, empty.paragraphs])
    assert_equal(settings, empty.instance_variable_get(:@settings))
    assert_true(empty.instance_variable_get(:@settings).frozen?)
    assert_equal({ font: font }, loaded_object(elements::Shape, font: font).instance_variable_get(:@settings))
    assert_equal("", elements::Shape.new(font: font).text)
    full = empty.with(text: "x")
    assert_equal([{ name: "n", text: "x", **settings.transform_values(&:to_h).transform_keys(paragraph_properties: :paragraph) }, nil], [full.to_h, full.instance_variable_get(:@settings)])
    assert_equal([{ name: "n", text: "x", **settings.except(:text_body).transform_values(&:to_h).transform_keys(paragraph_properties: :paragraph), text_body: { wrap: :square } }], [empty.with(text: "x", text_body: { wrap: :square }).to_h])
    assert_equal({ name: "n", text: "x", font: { size: 5.0 } }, elements::Shape.new(name: "n").with(text: "x", font: { size: 5 }).to_h)
    # A setting that is given without a text gives an empty text with the others.
    held = settings.transform_values(&:to_h).transform_keys(paragraph_properties: :paragraph)
    assert_equal({ name: "n", text: "", **held, font: { size: 5.0 } }, empty.with(font: { size: 5 }).to_h)
    assert_equal({ name: "n", text: "", **held, text_body: { wrap: :square } }, empty.with(text_body: { wrap: :square }).to_h)
    assert_equal([{ name: "m" }, { name: "n" }], [empty.with(name: "m").to_h, empty.with(font: nil, text_body: nil).to_h])

    many = elements::Shape.new(paragraphs: [{ text: "a", font: font }, { text: "", end_paragraph_font: font }, { runs: [{ text: "b" }, { text: "c", font: font.with(size: 7) }], paragraph_properties: paragraph }])
    assert_equal(["a\n\nbc", nil, nil, nil, 3], [many.text, many.font, many.paragraph_properties, many.end_paragraph_font, many.paragraphs.size])
    one = many.with(text: "z")
    assert_equal([{ text: "z", font: { size: 7.0 }, paragraph: { alignment: :center }, end_paragraph_font: { size: 9.0 } }], [one.to_h])
    assert_equal(many, many.with(name: nil))
    assert_raise(ArgumentError.new("Elements::Shape takes :paragraphs or :font, not both")) { many.with(font: { size: 1 }) }
    lone = elements::Shape.new(paragraphs: [{ runs: [{ text: "b", font: { size: 3 } }, { text: "c" }], paragraph_properties: paragraph }])
    assert_equal([{ text: "bc", font: { size: 4.0 }, paragraph: { alignment: :center } }], [lone.with(font: { size: 4 }).to_h])
    assert_equal({ paragraphs: [{ runs: [{ text: "b", font: { size: 3.0 } }, { text: "c" }], paragraph: { alignment: :right } }] }, lone.with(paragraph_properties: { alignment: :right }).to_h)
    assert_equal([[], [], []], [many.with(text: nil).paragraphs, many.with(paragraphs: nil).paragraphs, many.with(paragraphs: []).paragraphs])
    assert_equal([%w[new], %w[new]], [[], nil].map { |none| many.with(paragraphs: none, text: "new").paragraphs.map(&:text) })
    assert_raise(ArgumentError) { many.with(paragraphs: [{ text: "a" }], text: "new") }
    one = elements::DrawingTextParagraph.new(text: "a", font: { size: 3 })
    several = elements::DrawingTextParagraph.new(runs: [{ text: "b" }, { text: "c" }])
    assert_equal([one, several], elements::Shape.new(paragraphs: [one.deconstruct_keys(nil).compact, several.deconstruct_keys(nil).compact]).paragraphs)
    assert_equal([[], []], loaded_object(elements::Shape, paragraphs: []).then { |none| [none.to_h.keys, none.paragraphs] })
    assert_equal({ paragraphs: [{ runs: [{ text: "b" }, { text: "c" }] }] }, elements::Shape.new(paragraphs: [{ runs: [{ text: "b" }, { text: "c" }] }]).to_h)
    assert_equal("5", elements::Shape.new(text: 5).text)
    assert_equal([90.0, Float], elements::Shape.new(rotation: 90).then { |shape| [shape.rotation, shape.rotation.class] })
    # A new size takes the place of the end.
    ended = elements::Shape.new(width_emu: 5, height_emu: 6, from_column: 1, to_column: 3, to_row: 4)
    assert_equal({ from_column: 1, width_emu: 7, height_emu: 6 }, ended.with(width_emu: 7).to_h)
  end

  test "Shape.paragraph gives a paragraph as a file has it" do
    elements = Xlsxrb::Elements
    given = ->(**attributes) { elements::Shape.paragraph(elements::DrawingTextParagraph.new(**attributes)) }
    font = { size: 9.0 }
    {
      { text: "a" } => { text: "a" }, {} => { text: "" }, { runs: [] } => { text: "" }, { text: "a", runs: [] } => { text: "a" },
      { runs: [{ text: "a", font: font }] } => { text: "a", font: font }, { runs: [{ font: font }] } => { text: "", font: font },
      { runs: [{ text: "a" }, { font: font }] } => { runs: [{ text: "a" }, { text: "", font: font }] }
    }.each { |attributes, held| assert_equal([held, held.key?(:text)], [given.call(**attributes).to_h, given.call(**attributes).runs.empty?], attributes) }
    [{ text: "a" }, { runs: [{ text: "a" }, { text: "b" }] }].each do |attributes|
      entry = elements::DrawingTextParagraph.new(**attributes)
      assert_same(entry, elements::Shape.paragraph(entry))
    end
    entry = elements::DrawingTextParagraph.new(runs: [{ text: "a" }, {}])
    assert_same(entry.runs.first, elements::Shape.paragraph(entry).runs.first)
  end

  test "a shape goes to the units of a file and back, and has one outline" do
    elements = Xlsxrb::Elements
    held = { name: "n", preset: "roundRect", text: "x", rotation: 90, line_width: 12_700, line_color: "FF0000", hidden: false }
    shape = elements::Shape.from_ooxml(held)
    assert_equal({ name: "n", preset: :round_rect, text: "x", rotation: 90.0, line: { color: { rgb: "FF0000", transforms: [] }, width: 1.0 } }, shape.to_h)
    assert_equal([90.0, 12_700, "FF0000", [{ text: "x" }]], shape.to_ooxml.values_at(:rotation, :line_width, :line_color, :text_paragraphs))
    outline = { name: "custGeom", attributes: {}, children: [] }
    freeform = elements::Shape.new(custom_geometry: outline)
    assert_equal([outline, nil], [freeform.custom_geometry, freeform.with(preset: :ellipse).custom_geometry])
    assert_raise(ArgumentError.new("Invalid shape custom_geometry: {} (expected the one of a shape that was read)")) { elements::Shape.new(custom_geometry: {}) }
  end

  test "errors names the sheet of a part that is not written or filters nothing" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    elements = Xlsxrb::Elements
    row = elements::Row.new(index: 0, cells: [elements::Cell.new(row_index: 0, column_index: 0, value: "a")])
    sheet = elements::Worksheet.new(name: "S", rows: [row])
    size = ->(name, got) { "#{name} must be a number of 0 or more (got #{got})" }
    {
      { auto_filter: nil, filter_columns: { 0 => ["a"] } } => ["filter_columns are given without an auto_filter, and are not written"],
      { auto_filter: "A1:B9", filter_columns: { 1 => ["a"], 2 => ["b"] } } => ["filter_columns 2 is beside the auto_filter A1:B9, and filters nothing"],
      { auto_filter: "B1:B2", filter_columns: { "1" => ["a"], 0 => ["b"] } } => ["filter_columns 1 is beside the auto_filter B1:B2, and filters nothing"],
      { auto_filter: "zz", filter_columns: { 1 => ["a"] } } => ['Invalid auto_filter range: "zz"'], { auto_filter: "A1:B2" } => [], { filter_columns: {} } => [],
      { freeze_pane: { row: -1, column: "B" } } => [size.call("freeze_pane row", -1), size.call("freeze_pane column", '"B"')],
      { split_pane: { x_split: "1", y_split: -2 } } => [size.call("split_pane y_split", -2.0), size.call("split_pane x_split", '"1"')],
      { freeze_pane: { row: 0, column: 1 } } => [], { split_pane: { x_split: 5 } } => [],
      { tables: [{ name: "T", columns: %w[a] }] } => ['table "T" has no ref'], { tables: [{ name: "T", ref: "A1:B2" }] } => ['table "T" has no columns'],
      { tables: [{ name: "T", ref: "A1:B2", columns: %w[a] }] } => ['table columns count (1) does not match range "A1:B2" width (2)'],
      { comments: [{ text: "x" }] } => ["a comment has no ref"], { images: [{ filename: "a.png" }] } => ["an image has no data"],
      { images: [{ filename: "a.png", unmapped_data: { link: "x" } }] } => [], { images: [{ filename: "a.png", unmapped_data: { link: nil } }] } => ["an image has no data"],
      { hyperlinks: [{ url: "u" }] } => ["Invalid hyperlink range: nil"], { hyperlinks: [{ url: "u", ref: "A1:B2" }] } => [],
      { hyperlinks: [{ url: 5, ref: "A1" }] } => ["hyperlink url: takes a String or a Symbol, got 5"],
      { conditional_formats: [{ sqref: "??", type: :unique_values }] * 2 } => ['Invalid conditional_format range: "??"'] * 2
    }.each do |changes, messages|
      found = elements::Workbook.new(sheets: [loaded_with(sheet, **changes)]).errors
      assert_equal(messages.map { |message| "Sheet \"S\" (index 0): #{message}" }, found.map(&:to_s), changes)
    end
  end

  test "a worksheet with other links, comments, or panes shows them in its cells and selections" do
    elements = Xlsxrb::Elements
    cell = ->(row, column, **attributes) { elements::Cell.new(row_index: row, column_index: column, value: 1, **attributes) }
    link = elements::Hyperlink.new(ref: "A1", url: "u")
    comment = elements::Comment.new(ref: "B1", text: "c")
    thread = elements::ThreadedComment.new(ref: "A2", text: "t")
    rows = [elements::Row.new(index: 0, cells: [cell.call(0, 0), cell.call(0, 1)]), elements::Row.new(index: 1, cells: [cell.call(1, 0)]), elements::Row.new(index: 2, cells: [cell.call(2, 0)])]
    sheet = elements::Worksheet.new(name: "S", rows: rows, unmapped_data: { x: 1 }, errors: ["e"])
    linked = sheet.with(hyperlinks: [link], comments: [comment], threaded_comments: [thread])
    shown = ->(ws) { ws.rows.flat_map(&:cells).map { |one| [one.hyperlink, one.comment, one.threaded_comments] } }
    assert_equal([[link, nil, []], [nil, comment, []], [nil, nil, [thread]], [nil, nil, []]], shown.call(linked))
    assert_equal([sheet.rows[2], [link], [comment], [thread]], [linked.rows[2], linked.hyperlinks, linked.comments, linked.threaded_comments])
    assert_same(sheet.rows[2], linked.rows[2])
    assert_same(linked.rows[0].cells[1], linked.with(hyperlinks: []).rows[0].cells[1])
    assert_equal([{ x: 1 }, sheet.errors], [linked.unmapped_data, linked.errors])
    assert_equal([[nil, nil, []]] * 4, shown.call(linked.with(hyperlinks: nil, comments: nil, threaded_comments: nil)))
    { hyperlinks: 0, comments: 1, threaded_comments: 2 }.each { |name, index| assert_equal([[[nil, nil, []][index]], 1], [shown.call(linked.with(name => [])).map { |all| all[index] }.uniq, sheet.with(name => linked.public_send(name)).then { |ws| shown.call(ws).count { |all| ![nil, []].include?(all[index]) } }]) }
    # Rows that are given are taken as they are, and cells that show what the sheet has stay.
    assert_same(rows[0], sheet.with(hyperlinks: [link], rows: rows).rows[0])
    assert_same(linked.rows, linked.with(hyperlinks: linked.hyperlinks).rows)
    assert_same(sheet.rows, sheet.with(state: :hidden).rows)

    ranged = sheet.with(hyperlinks: [{ ref: "a2:$B$3", url: "r" }, link])
    assert_equal([%w[A2:B3 A1], "r", "r", "u", nil], [ranged.hyperlinks.map(&:ref), *["B3", "A2:B3", "A1", "C3"].map { |ref| ranged.hyperlink(ref)&.url }])

    selections = [{ pane: :top_right, active_cell: "C1" }, { pane: :bottom_left, active_cell: "A3" }, { pane: :bottom_right, active_cell: "C3" }]
    frozen = sheet.with(freeze_pane: { row: 1, column: 1 }, selections: selections)
    split = { x_split: 100, y_split: 100 }
    panes = ->(ws) { ws.selections.map { |one| [one.pane, one.active_cell] } }
    {
      { freeze_pane: nil } => [[nil, "C3"]], { freeze_pane: { row: 1, column: 0 } } => [[:bottom_left, "A3"]], { freeze_pane: nil, split_pane: split } => selections.map(&:values),
      { freeze_pane: nil, selections: selections.last(1) } => [[:bottom_right, "C3"]], { freeze_pane: nil, selection: { active_cell: "B2" } } => [[nil, "B2"]], { name: "T" } => selections.map(&:values),
      { freeze_pane: { row: 1 }, selections: selections.first(1) } => [[:top_right, "C1"]], { split_pane: { x_split: 1 } } => selections.map(&:values)
    }.each { |changes, held| assert_equal(held, panes.call(frozen.with(**changes)), changes) }
    divided = frozen.with(freeze_pane: nil, split_pane: split)
    assert_equal([[[nil, "C3"]], selections.map(&:values)], [divided.with(split_pane: nil), divided.with(freeze_pane: nil)].map(&panes))
    fit = sheet.with(page_setup: { fit_to_width: 1 })
    assert_true(fit.sheet_properties.fit_to_page?)
  end

  test "to_h gives the value objects of a Hash as Hashes, and what is held is frozen" do
    elements = Xlsxrb::Elements
    filter = elements::AutoFilter.new(ref: "A1:B9", filter_columns: { 0 => ["a"], 1 => { top10: { value: 3 } } })
    columns = filter.to_h[:filter_columns]
    assert_equal([[0, 1], [Hash, Hash], ["a"], { value: 3 }], [columns.keys, columns.values.map(&:class), columns[0][:filters], columns[1][:top10].slice(:value)])
    table = elements::Table.new(name: "T", ref: "A1:B9", columns: %w[a b], filter_columns: { 1 => ["a"] })
    bare = elements::AutoFilter.new(ref: "A1:B9", filter_columns: nil)
    assert_equal([{}, {}], [bare.filter_columns, elements::AutoFilter.new(ref: "A1:B9").filter_columns])
    rule = elements::ConditionalFormat.new(sqref: "A1", type: :expression, formulas: [1])
    assert_equal(["1"], rule.formulas)
    assert_true([columns, filter.filter_columns, bare.filter_columns, table.filter_columns, rule.formulas].all?(&:frozen?))
    assert_equal(["5"], elements::AutoFilter.new(ref: "A1:B9", filter_columns: { 0 => 5 }).filter_columns[0].filters)
  end

  test "Hyperlink holds the reference it is given as one of its attributes" do
    klass = Xlsxrb::Elements::Hyperlink
    link = klass.new(url: "https://example.com", ref: "A1")
    assert_equal(["A1", true, nil], [link.ref, link.ref.frozen?, klass.new(url: "https://example.com").ref])
    assert_equal({ url: "https://example.com", ref: "A1" }, link.to_h)
    assert_equal([klass.new(**link.to_h), klass.new(**link.to_h).hash], [link, link.hash])
    assert_equal([false, false], [link.eql?(klass.new(url: "https://example.com", ref: "B2")), link == klass.new(url: "https://example.com")])
    assert_equal('#<Xlsxrb::Elements::Hyperlink url="https://example.com", display=nil, tooltip=nil, location=nil, ref="A1">', link.inspect)
    # A link with a reference alone leads nowhere.
    parts = [{ ref: "A1" }, { url: "u" }, { display: "d" }, { tooltip: "t" }, { location: "S!A1" }]
    assert_equal([true, false, false, false, false], parts.map { |part| klass.new(**part).empty? })
    assert_equal(["https://example.com", "S!A1", "https://example.com", ""], [link.to_s, klass.new(location: "S!A1").to_s, klass.new(url: "https://example.com", location: "S!A1").to_s, klass.new.to_s])
    assert_equal([["A1", "t"], ["B2", "https://example.com"], [nil, "https://example.com"]], [link.with(tooltip: "t"), link.with(ref: "B2"), link.with(ref: nil)].map { |copy| [copy.ref, copy.tooltip || copy.url] })
    assert_equal({ url: "https://example.com", display: nil, tooltip: nil, location: nil, ref: "A1" }, link.deconstruct_keys(nil))
    matched = case link
              in { ref: String => ref, url: } then [ref, url]
              end
    assert_equal(["A1", "https://example.com"], matched)
  end

  test "BackgroundImage and HeaderFooterImage hold the name of their file without its directory" do
    [Xlsxrb::Elements::BackgroundImage, Xlsxrb::Elements::HeaderFooterImage].each do |klass|
      image = klass.new(filename: "xl/media/image1.png", extension: "png")
      assert_equal(["image1.png", true, nil], [image.filename, image.filename.frozen?, klass.new.filename])
      assert_equal({ filename: "image1.png", extension: "png" }, image.to_h)
      assert_equal([image, image.hash], [klass.new(**image.to_h), klass.new(filename: "image1.png", extension: "png").hash])
      assert_equal({ filename: "b.png", extension: "png" }, image.with(filename: "a/b.png").to_h)
      assert_equal([{ filename: "image1.png" }, {}], [image.deconstruct_keys(%i[filename]), image.deconstruct_keys(%i[path])])
    end
  end

  test "the extension and the content type of an image follow its new name" do
    held = ->(image) { [image.filename, image.extension, image.content_type] }
    [Xlsxrb::Elements::BackgroundImage, Xlsxrb::Elements::HeaderFooterImage].each do |klass|
      png = klass.new(filename: "a.png", extension: "png", content_type: "image/png")
      {
        { filename: "b.jpg" } => ["b.jpg", "jpg", "image/jpeg"], { filename: "b" } => ["b", "png", "image/png"], { filename: nil } => [nil, "png", "image/png"], { extension: "gif" } => ["a.png", "gif", "image/gif"],
        { filename: "b.jpg", extension: "gif" } => ["b.jpg", "gif", "image/gif"], { filename: "b.jpg", content_type: "image/jpeg" } => ["b.jpg", "jpg", "image/jpeg"],
        { content_type: "image/png" } => ["a.png", "png", "image/png"], { filename: "b.jpg", content_type: "image/png" } => ["b.jpg", "jpg", "image/jpeg"], { content_type: nil } => ["a.png", "png", nil]
      }.each { |changes, expected| assert_equal(expected, held.call(png.with(**changes)), changes.inspect) }
      assert_equal("The content_type given to #{klass.name.delete_prefix("Xlsxrb::")}#with is not written; the extension of filename: gives it, \"image/png\"", rejection { png.with(content_type: "image/gif") })
      # An image without a content type gets one only from a call that gives it.
      bare = klass.new(filename: "a.png", extension: "png")
      assert_equal([["b.jpg", "jpg", nil], ["b.jpg", "jpg", "image/jpeg"]], [{}, { content_type: "image/jpeg" }].map { |type| held.call(bare.with(filename: "b.jpg", **type)) })
    end
  end

  test "Image#with takes the content type from a new name and keeps what the call leaves out" do
    image = Xlsxrb::Elements::Image.new(filename: "a.png", data: "x", from_column: 1, from_row: 1, width_emu: 5, height_emu: 6, unmapped_data: { link: "z", other: "o" })
    assert_same(image, image.with)
    {
      { filename: "b.jpg" } => "image/jpeg", { filename: "b.xyz" } => "application/octet-stream", { filename: "b.jpg", content_type: "image/jpeg" } => "image/jpeg",
      { content_type: "image/png" } => "image/png", { content_type: nil } => "image/png", { title: "t" } => "image/png"
    }.each { |changes, type| assert_equal([changes.fetch(:filename, "a.png"), type], image.with(**changes).then { |changed| [changed.filename, changed.content_type] }, changes.inspect) }
    assert_equal('The content_type given to Elements::Image#with is not written; the extension of filename: gives it, "image/png"', rejection { image.with(content_type: "image/gif") })
    # The link of a picture is to the file of its old data.
    links = { { data: "y" } => { other: "o" }, { data: "x" } => { link: "z", other: "o" }, { title: "t" } => { link: "z", other: "o" } }
    links.each { |changes, held| assert_equal(held, image.with(**changes).unmapped_data, changes.inspect) }
    ended = Xlsxrb::Elements::Image.new(filename: "a.png", to_column: 4, to_row: 5)
    assert_equal([nil, nil, 5, 6], ended.with(width_emu: 5, height_emu: 6).then { |changed| [changed.to_column, changed.to_row, changed.width_emu, changed.height_emu] })
    assert_equal("No image binary data available to write", assert_raise(Xlsxrb::Error) { ended.write_to("a.png") }.message)
  end

  test "comment initialization with visible attribute" do
    c_default = Xlsxrb::Elements::Comment.new(text: "Note")
    assert_false(c_default.visible?)
    assert_nil(c_default.ref)

    c_visible = Xlsxrb::Elements::Comment.new(
      ref: "C5",
      text: "Note",
      author: "Alice",
      author_id: 2,
      visible: true
    )
    assert_equal("C5", c_visible.ref)
    assert_equal("Note", c_visible.text)
    assert_equal("Alice", c_visible.author)
    assert_false(c_visible.respond_to?(:r_id))
    assert_false(c_visible.respond_to?(:shape_id))
    assert_equal(2, c_visible.author_id)
    assert_true(c_visible.visible?)

    assert_false(Xlsxrb::Elements::Chart.new.respond_to?(:r_id))
    assert_false(Xlsxrb::Elements::Chart.new.respond_to?(:target))
    assert_false(Xlsxrb::Elements::BackgroundImage.new.respond_to?(:r_id))
    assert_false(Xlsxrb::Elements::HeaderFooterImage.new.respond_to?(:r_id))

    wb_h = Xlsxrb::Elements::Workbook.new(sheets: [Xlsxrb::Elements::Worksheet.new(name: "S")]).to_h
    assert_false(wb_h.key?(:shared_strings))
    assert_false(wb_h.key?(:errors))
    assert_false(wb_h.key?(:unmapped_data))

    c_hidden = Xlsxrb::Elements::Comment.new(ref: "D6", visible: false)
    assert_equal("D6", c_hidden.ref)
    assert_false(c_hidden.visible?)
  end

  # --- FilterColumn ---

  test "filter_column initialization with hidden_button, show_button, and column_id normalization" do
    fc_default = Xlsxrb::Elements::FilterColumn.new(column_id: 0)
    assert_equal(0, fc_default.column_id)
    assert_false(fc_default.hidden_button?)
    assert_true(fc_default.show_button?)
    refute_respond_to(fc_default, :hidden?)
    assert_raises(ArgumentError) { Xlsxrb::Elements::FilterColumn.new(column_id: 0, hidden: true) } unless defined?(RBS::Test)

    fc_nil_false = Xlsxrb::Elements::FilterColumn.new(column_id: 0, hidden_button: nil)
    assert_false(fc_nil_false.hidden_button?)
    fc_explicit_false = Xlsxrb::Elements::FilterColumn.new(column_id: 0, hidden_button: false)
    assert_false(fc_explicit_false.hidden_button?)

    fc_all = loaded_object(
      Xlsxrb::Elements::FilterColumn,
      column_id: 1,
      filters: ["A"],
      custom_filters: [{ operator: "greaterThan", value: 10 }],
      dynamic_filter: { type: "aboveAverage" },
      top10: { value: 5 },
      color_filter: { differential_format_id: 0 },
      icon_filter: { icon_id: 1 },
      hidden_button: true,
      show_button: true
    )
    assert_equal(1, fc_all.column_id)
    assert_equal(["A"], fc_all.filters)
    assert_equal([Xlsxrb::Elements::CustomFilter.new(operator: :greater_than, value: "10")], fc_all.custom_filters)
    assert_equal(Xlsxrb::Elements::DynamicFilter.new(type: :above_average), fc_all.dynamic_filter)
    assert_equal(Xlsxrb::Elements::Top10Filter.new(value: 5), fc_all.top10)
    assert_equal(Xlsxrb::Elements::ColorFilter.new(differential_format_id: 0), fc_all.color_filter)
    assert_equal(Xlsxrb::Elements::IconFilter.new(icon_id: 1), fc_all.icon_filter)
    assert_true(fc_all.hidden_button?)
    assert_true(fc_all.show_button?)

    fc_spec_true = Xlsxrb::Elements::FilterColumn.from_spec(0, { type: :filters, values: ["A"], hidden_button: true })
    assert_true(fc_spec_true.hidden_button?)
    assert_equal({ type: :filters, values: ["A"], hidden_button: true }, fc_spec_true.to_spec)

    fc_spec_false = Xlsxrb::Elements::FilterColumn.from_spec(0, { type: :filters, values: ["A"], hidden_button: false })
    assert_false(fc_spec_false.hidden_button?)
    assert_equal({ type: :filters, values: ["A"] }, fc_spec_false.to_spec)

    fc_hide_button = Xlsxrb::Elements::FilterColumn.new(column_id: 3, show_button: false)
    assert_false(fc_hide_button.show_button?)

    fc_show_button = Xlsxrb::Elements::FilterColumn.new(column_id: 4, show_button: true)
    assert_true(fc_show_button.show_button?)
  end

  test "filter_column from_spec and to_spec carry every kind of filter" do
    fc = Xlsxrb::Elements::FilterColumn
    date_groups = [{ date_time_grouping: :month, year: 2024, month: 3 }]

    filters = fc.from_spec(1, { type: :filters, values: %w[A B], blank: true, calendar_type: "gregorian", date_group_items: date_groups, show_button: false })
    assert_equal([1, %w[A B], true, :gregorian, date_groups], [filters.column_id, filters.filters, filters.blanks?, filters.calendar_type, filters.date_group_items.map(&:to_h)])
    assert_equal([false, false], [filters.hidden_button?, filters.show_button?])
    assert_equal({ type: :filters, values: %w[A B], blank: true, calendar_type: :gregorian, date_group_items: date_groups, show_button: false }, filters.to_spec)
    assert_equal(filters, fc.from_spec(1, filters.to_spec))
    assert_equal(["A"], fc.from_spec(0, { type: "filters", values: "A" }).filters)
    assert_equal([], fc.from_spec(0, { type: :filters }).filters)

    assert_equal({ type: :filters, values: [], blank: true }, fc.new(column_id: 0, blank: true).to_spec)
    assert_equal({ type: :filters, values: [], blank: true }, fc.new(column_id: 0, filters: [], blank: true).to_spec)
    assert_equal({ type: :filters, values: [], calendar_type: :japan }, fc.new(column_id: 0, calendar_type: :japan).to_spec)
    assert_equal({ type: :filters, values: [], date_group_items: date_groups }, fc.new(column_id: 0, filters: [], date_group_items: date_groups).to_spec)
    assert_equal({ type: :filters, values: ["A"] }, fc.new(column_id: 0, filters: ["A"], date_group_items: []).to_spec)
    assert_equal({}, fc.new(column_id: 0).to_spec)
    assert_equal({}, fc.new(column_id: 0, filters: [], custom_filters: [], date_group_items: []).to_spec)
    assert_equal({ hidden_button: true }, fc.new(column_id: 0, hidden_button: true).to_spec)
    # An empty list of values or date groups does not hide the filter that follows it.
    assert_equal({ type: :top10, value: 3 }, fc.new(column_id: 0, filters: [], date_group_items: [], top10: { value: 3 }).to_spec)

    single = fc.from_spec(2, { type: :custom, operator: "greaterThan", value: "3", hidden_button: true })
    assert_equal([[{ operator: :greater_than, value: "3" }], false, true], [single.custom_filters.map(&:to_h), single.custom_filters_and?, single.hidden_button?])
    assert_equal({ type: :custom, operator: :greater_than, value: "3", hidden_button: true }, single.to_spec)
    pair = [{ operator: :greater_than, value: "3" }, { operator: :less_than, value: "9" }]
    both = fc.from_spec(2, { type: :custom, filters: pair, and: true })
    assert_equal([pair, true], [both.custom_filters.map(&:to_h), both.custom_filters_and?])
    assert_equal({ type: :custom, filters: pair, and: true }, both.to_spec)
    assert_equal({ type: :custom, filters: pair }, fc.new(column_id: 2, custom_filters: pair).to_spec)

    {
      dynamic: [:dynamic_filter, { dynamic_type: :today, value: 1.0 }],
      top10: [:top10, { top: false, percent: true, value: 5 }],
      color_filter: [:color_filter, { differential_format_id: 2, cell_color: false }],
      icon_filter: [:icon_filter, { icon_set: :three_arrows, icon_id: 1 }]
    }.each do |type, (reader, detail)|
      column = fc.from_spec(3, { type: type, hidden_button: true, show_button: false, **detail })
      assert_equal(detail.transform_keys(dynamic_type: :type), column.public_send(reader).to_h)
      assert_equal([3, true, false], [column.column_id, column.hidden_button?, column.show_button?])
      assert_equal({ type: type, **detail, hidden_button: true, show_button: false }, column.to_spec)
      assert_equal({ type: type, **detail }, fc.new(column_id: 3, reader => detail).to_spec)
    end

    # A Hash without :type holds the attributes themselves; its column_id gives way to the argument.
    plain = fc.from_spec(4, { column_id: 9, filters: ["A"], hidden_button: true })
    assert_equal([4, ["A"], true], [plain.column_id, plain.filters, plain.hidden_button?])

    error = assert_raises(ArgumentError) { fc.from_spec(0, { type: :bogus }) }
    assert_equal("unknown filter type: :bogus", error.message)
  end

  # --- Worksheet print_titles ---

  test "worksheet builder print_titles accepts 0-based rows and columns without deprecation warnings" do
    wb = Xlsxrb::WorkbookBuilder.new
    sheet_builder = nil
    wb.sheet("Data") { |s| sheet_builder = s }

    warnings = capture_stderr do
      sheet_builder.print_titles(rows: 0..1, columns: 0..1)
    end
    assert_empty(warnings)
    assert_instance_of(Xlsxrb::Elements::PrintTitles, sheet_builder.print_titles)
    assert_equal("1:2", sheet_builder.print_titles.rows)
    assert_equal("A:B", sheet_builder.print_titles.columns)
  end

  # --- Worksheet#full_calculation_on_load? ---

  test "worksheet full_calculation_on_load? evaluates sheet_calculation_properties" do
    ws1 = Xlsxrb::Elements::Worksheet.new(name: "S1", sheet_calculation_properties: { full_calculation_on_load: true })
    assert_true(ws1.full_calculation_on_load?)

    ws2 = Xlsxrb::Elements::Worksheet.new(name: "S2", sheet_calculation_properties: { full_calculation_on_load: false })
    assert_false(ws2.full_calculation_on_load?)

    ws3 = Xlsxrb::Elements::Worksheet.new(name: "S3")
    assert_false(ws3.full_calculation_on_load?)

    ws4 = Xlsxrb::Elements::Worksheet.new(name: "S4", sheet_calculation_properties: Xlsxrb::Elements::SheetCalculationProperties.new(full_calculation_on_load: true))
    assert_true(ws4.full_calculation_on_load?)

    ws5 = Xlsxrb::Elements::Worksheet.new(name: "S5", sheet_calculation_properties: Xlsxrb::Elements::SheetCalculationProperties.new(full_calculation_on_load: false))
    assert_false(ws5.full_calculation_on_load?)

    ws6 = Xlsxrb::Elements::Worksheet.new(name: "S6", sheet_calculation_properties: Xlsxrb::Elements::SheetCalculationProperties.new)
    assert_false(ws6.full_calculation_on_load?)
  end

  # --- Styles#font_size ---

  test "styles font_size resolution handles numeric and non-numeric values" do
    styles = Xlsxrb::Elements::Styles.new(
      fonts: [
        { name: "Calibri", size: 11 },
        { name: "Arial", size: 10.5 },
        { name: "Consolas", size: nil },
        { name: "Courier", size: "invalid" }
      ]
    )
    assert_equal(11, styles.font_size(0))
    assert_equal(10.5, styles.font_size(1))
    assert_nil(styles.font_size(2))
    assert_nil(styles.font_size(3))
    assert_nil(styles.font_size(99))
  end

  # --- Cell and Worksheet Value Object Consistency in Xlsxrb.build ---

  test "Xlsxrb.build attaches Elements Value Objects for hyperlink, comment, and threaded_comment" do
    wb = Xlsxrb.build do |b|
      b.sheet "Report" do |s|
        s.row ["Cell A1", "Cell B1"]
        s.hyperlink "A1", "https://example.com", tooltip: "Link tip", display: "Link display"
        s.comment "A1", "Comment note", author: "Auditor"
        s.threaded_comment "B1", "Thread message", author: "Reviewer"
      end
    end

    sheet = wb.sheet("Report")
    cell_a1 = sheet["A1"]

    assert_instance_of(Xlsxrb::Elements::Hyperlink, cell_a1.hyperlink)
    assert_instance_of(Xlsxrb::Elements::Hyperlink, sheet.hyperlink("A1"))
    assert_equal(sheet.hyperlink("A1"), cell_a1.hyperlink)
    assert_equal("https://example.com", cell_a1.hyperlink.url)
    assert_equal("Link tip", cell_a1.hyperlink.tooltip)
    assert_equal("Link display", cell_a1.hyperlink.display)

    assert_instance_of(Xlsxrb::Elements::Comment, cell_a1.comment)
    assert_instance_of(Xlsxrb::Elements::Comment, sheet.comment("A1"))
    assert_equal(sheet.comment("A1"), cell_a1.comment)
    assert_equal("Comment note", cell_a1.comment.text)
    assert_equal("Auditor", cell_a1.comment.author)

    cell_b1 = sheet["B1"]
    assert_instance_of(Xlsxrb::Elements::ThreadedComment, cell_b1.threaded_comment)
    assert_instance_of(Xlsxrb::Elements::ThreadedComment, sheet.threaded_comment("B1"))
    assert_equal(sheet.threaded_comment("B1"), cell_b1.threaded_comment)
    assert_equal("Thread message", cell_b1.threaded_comment.text)
    assert_equal("Reviewer", cell_b1.threaded_comment.author)
    assert_equal([cell_b1.threaded_comment], cell_b1.threaded_comments)

    assert_nil(cell_b1.hyperlink)
    assert_nil(cell_b1.comment)
    assert_nil(cell_a1.threaded_comment)
    assert_equal([], cell_a1.threaded_comments)
  end

  # --- Boolean Predicate Methods on Metadata Records, Row, and Column ---

  test "elements metadata value object boolean predicate methods" do
    # Font
    f1 = Xlsxrb::Elements::Font.new(bold: true, italic: true, strike: true, outline: true, shadow: true, condense: true, extend: true)
    assert_true(f1.bold?)
    assert_true(f1.italic?)
    assert_true(f1.strike?)
    assert_true(f1.outline?)
    assert_true(f1.shadow?)
    assert_true(f1.condense?)
    assert_true(f1.extend?)

    f0 = Xlsxrb::Elements::Font.new(bold: false, italic: false, strike: false, outline: false, shadow: false, condense: false, extend: false)
    assert_false(f0.bold?)
    assert_false(f0.italic?)
    assert_false(f0.strike?)
    assert_false(f0.outline?)
    assert_false(f0.shadow?)
    assert_false(f0.condense?)
    assert_false(f0.extend?)

    f_nil = Xlsxrb::Elements::Font.new
    assert_false(f_nil.bold?)
    assert_false(f_nil.italic?)
    assert_false(f_nil.strike?)
    assert_false(f_nil.outline?)
    assert_false(f_nil.shadow?)
    assert_false(f_nil.condense?)
    assert_false(f_nil.extend?)

    # Alignment
    a1 = Xlsxrb::Elements::Alignment.new(wrap_text: true, shrink_to_fit: true, justify_last_line: true)
    assert_true(a1.wrap_text?)
    assert_true(a1.shrink_to_fit?)
    assert_true(a1.justify_last_line?)

    a0 = Xlsxrb::Elements::Alignment.new(wrap_text: false, shrink_to_fit: false, justify_last_line: false)
    assert_false(a0.wrap_text?)
    assert_false(a0.shrink_to_fit?)
    assert_false(a0.justify_last_line?)

    # CellProtection
    assert_false(Xlsxrb::Elements.const_defined?(:Protection))
    p1 = Xlsxrb::Elements::CellProtection.new(locked: true, hidden: true)
    assert_true(p1.locked?)
    assert_true(p1.hidden?)

    p0 = Xlsxrb::Elements::CellProtection.new(locked: false, hidden: false)
    assert_false(p0.locked?)
    assert_false(p0.hidden?)

    p_def = Xlsxrb::Elements::CellProtection.new
    assert_true(p_def.locked?)
    assert_false(p_def.hidden?)

    # CellFormat
    xf1 = Xlsxrb::Elements::CellFormat.new(
      quote_prefix: true, pivot_button: true,
      apply_number_format: true, apply_font: true, apply_fill: true,
      apply_border: true, apply_alignment: true, apply_protection: true
    )
    assert_true(xf1.quote_prefix?)
    assert_true(xf1.pivot_button?)
    assert_true(xf1.apply_number_format?)
    assert_true(xf1.apply_font?)
    assert_true(xf1.apply_fill?)
    assert_true(xf1.apply_border?)
    assert_true(xf1.apply_alignment?)
    assert_true(xf1.apply_protection?)

    xf0 = Xlsxrb::Elements::CellFormat.new(
      quote_prefix: false, pivot_button: false,
      apply_number_format: false, apply_font: false, apply_fill: false,
      apply_border: false, apply_alignment: false, apply_protection: false
    )
    assert_false(xf0.quote_prefix?)
    assert_false(xf0.pivot_button?)
    assert_false(xf0.apply_number_format?)
    assert_false(xf0.apply_font?)
    assert_false(xf0.apply_fill?)
    assert_false(xf0.apply_border?)
    assert_false(xf0.apply_alignment?)
    assert_false(xf0.apply_protection?)

    # PageSetup
    ps1 = Xlsxrb::Elements::PageSetup.new(black_and_white: true, draft: true)
    assert_true(ps1.black_and_white?)
    assert_true(ps1.draft?)

    ps0 = Xlsxrb::Elements::PageSetup.new(black_and_white: false, draft: false)
    assert_false(ps0.black_and_white?)
    assert_false(ps0.draft?)

    # HeaderFooter
    hf1 = Xlsxrb::Elements::HeaderFooter.new(different_first: true, different_odd_even: true, scale_with_document: true, align_with_margins: true)
    assert_true(hf1.different_first?)
    assert_true(hf1.different_odd_even?)
    assert_true(hf1.scale_with_document?)
    assert_true(hf1.align_with_margins?)

    hf0 = Xlsxrb::Elements::HeaderFooter.new(different_first: false, different_odd_even: false, scale_with_document: false, align_with_margins: false)
    assert_false(hf0.different_first?)
    assert_false(hf0.different_odd_even?)
    assert_false(hf0.scale_with_document?)
    assert_false(hf0.align_with_margins?)

    hf_def = Xlsxrb::Elements::HeaderFooter.new
    assert_false(hf_def.different_first?)
    assert_false(hf_def.different_odd_even?)
    assert_true(hf_def.scale_with_document?)
    assert_true(hf_def.align_with_margins?)

    # PrintOptions
    po1 = Xlsxrb::Elements::PrintOptions.new(grid_lines: true, grid_lines_set: true, headings: true, horizontal_centered: true, vertical_centered: true)
    assert_true(po1.grid_lines?)
    assert_true(po1.grid_lines_set?)
    assert_true(po1.headings?)
    assert_true(po1.horizontal_centered?)
    assert_true(po1.vertical_centered?)

    po0 = Xlsxrb::Elements::PrintOptions.new(grid_lines: false, grid_lines_set: false, headings: false, horizontal_centered: false, vertical_centered: false)
    assert_false(po0.grid_lines?)
    assert_false(po0.grid_lines_set?)
    assert_false(po0.headings?)
    assert_false(po0.horizontal_centered?)
    assert_false(po0.vertical_centered?)

    po_def = Xlsxrb::Elements::PrintOptions.new
    assert_false(po_def.grid_lines?)
    assert_true(po_def.grid_lines_set?)
    assert_false(po_def.headings?)

    # SheetProperties
    spr1 = Xlsxrb::Elements::SheetProperties.new(fit_to_page: true, apply_styles: true, summary_below: true, summary_right: true, show_outline_symbols: true)
    assert_true(spr1.fit_to_page?)
    assert_true(spr1.apply_styles?)
    assert_true(spr1.summary_below?)
    assert_true(spr1.summary_right?)
    assert_true(spr1.show_outline_symbols?)

    spr0 = Xlsxrb::Elements::SheetProperties.new(fit_to_page: false, apply_styles: false, summary_below: false, summary_right: false, show_outline_symbols: false)
    assert_false(spr0.fit_to_page?)
    assert_false(spr0.apply_styles?)
    assert_false(spr0.summary_below?)
    assert_false(spr0.summary_right?)
    assert_false(spr0.show_outline_symbols?)

    spr_def = Xlsxrb::Elements::SheetProperties.new
    assert_false(spr_def.fit_to_page?)
    assert_false(spr_def.apply_styles?)
    assert_true(spr_def.summary_below?)
    assert_true(spr_def.summary_right?)
    assert_true(spr_def.show_outline_symbols?)

    # OutlineProperties
    names = %i[apply_styles summary_below summary_right show_outline_symbols]
    predicates = ->(outline) { names.map { |name| outline.public_send(:"#{name}?") } }
    assert_equal([false, true, true, true], predicates.call(Xlsxrb::Elements::OutlineProperties.new))
    names.each do |name|
      expected = names.to_h { |other| [other, other != :apply_styles] }
      on = Xlsxrb::Elements::OutlineProperties.new(name => true)
      assert_equal(expected.merge(name => true).values, predicates.call(on), name.to_s)
      assert_equal({ name => true }, on.to_h)
      off = Xlsxrb::Elements::OutlineProperties.new(name => false)
      assert_equal(expected.merge(name => false).values, predicates.call(off), name.to_s)
      assert_equal({ name => false }, off.to_h)
    end
    assert_true(Xlsxrb::Elements::OutlineProperties.new.frozen?)
    assert_raise(ArgumentError) { Xlsxrb::Elements::OutlineProperties.new(summary: true) }

    # SheetFormat
    sf1 = Xlsxrb::Elements::SheetFormat.new(custom_height: true, zero_height: true, thick_top: true, thick_bottom: true)
    assert_true(sf1.custom_height?)
    assert_true(sf1.zero_height?)
    assert_true(sf1.thick_top?)
    assert_true(sf1.thick_bottom?)

    sf0 = Xlsxrb::Elements::SheetFormat.new(custom_height: false, zero_height: false, thick_top: false, thick_bottom: false)
    assert_false(sf0.custom_height?)
    assert_false(sf0.zero_height?)
    assert_false(sf0.thick_top?)
    assert_false(sf0.thick_bottom?)

    # A default size given as an Integer is the Float a file gives for it; the other attributes stay as given.
    sizes = Xlsxrb::Elements::SheetFormat.new(default_row_height: 15, default_column_width: 10, base_column_width: 8, outline_level_row: 1, outline_level_column: 2)
    assert_equal([15.0, 10.0], [sizes.default_row_height, sizes.default_column_width])
    assert_equal([Float, Float], [sizes.default_row_height.class, sizes.default_column_width.class])
    assert_equal([Integer, Integer, Integer], [sizes.base_column_width.class, sizes.outline_level_row.class, sizes.outline_level_column.class])
    assert_equal(Xlsxrb::Elements::SheetFormat.new(default_row_height: 15.0, default_column_width: 10.0).hash, Xlsxrb::Elements::SheetFormat.new(default_row_height: 15, default_column_width: 10).hash)
    # Not a number, which a file can hold: outside the signature, which RBS runtime checks reject first.
    unless defined?(RBS::Test)
      assert_equal(["15", nil], loaded_object(Xlsxrb::Elements::SheetFormat, default_row_height: "15").to_h.values_at(:default_row_height, :default_column_width))
      assert_equal("8", loaded_object(Xlsxrb::Elements::SheetFormat, default_column_width: "8").default_column_width)
    end

    # SheetView
    sv1 = Xlsxrb::Elements::SheetView.new(
      window_protection: true, show_formulas: true, show_grid_lines: true,
      show_row_column_headers: true, show_zeros: true, right_to_left: true,
      tab_selected: true, show_ruler: true, show_outline_symbols: true,
      default_grid_color: true, show_white_space: true
    )
    assert_true(sv1.window_protection?)
    assert_true(sv1.show_formulas?)
    assert_true(sv1.show_grid_lines?)
    assert_true(sv1.show_row_column_headers?)
    assert_true(sv1.show_zeros?)
    assert_true(sv1.right_to_left?)
    assert_true(sv1.tab_selected?)
    assert_true(sv1.show_ruler?)
    assert_true(sv1.show_outline_symbols?)
    assert_true(sv1.default_grid_color?)
    assert_true(sv1.show_white_space?)

    sv0 = Xlsxrb::Elements::SheetView.new(
      window_protection: false, show_formulas: false, show_grid_lines: false,
      show_row_column_headers: false, show_zeros: false, right_to_left: false,
      tab_selected: false, show_ruler: false, show_outline_symbols: false,
      default_grid_color: false, show_white_space: false
    )
    assert_false(sv0.window_protection?)
    assert_false(sv0.show_formulas?)
    assert_false(sv0.show_grid_lines?)
    assert_false(sv0.show_row_column_headers?)
    assert_false(sv0.show_zeros?)
    assert_false(sv0.right_to_left?)
    assert_false(sv0.tab_selected?)
    assert_false(sv0.show_ruler?)
    assert_false(sv0.show_outline_symbols?)
    assert_false(sv0.default_grid_color?)
    assert_false(sv0.show_white_space?)

    sv_def = Xlsxrb::Elements::SheetView.new
    assert_false(sv_def.window_protection?)
    assert_false(sv_def.show_formulas?)
    assert_true(sv_def.show_grid_lines?)
    assert_true(sv_def.show_row_column_headers?)
    assert_true(sv_def.show_zeros?)
    assert_false(sv_def.right_to_left?)
    assert_false(sv_def.tab_selected?)
    assert_true(sv_def.show_ruler?)
    assert_true(sv_def.show_outline_symbols?)
    assert_true(sv_def.default_grid_color?)
    assert_true(sv_def.show_white_space?)

    err = assert_raise(ArgumentError) { Xlsxrb::Elements::SheetView.new(show_row_col_headers: false) }
    assert_include(err.message, ":show_row_column_headers")

    # SheetCalculationProperties
    scp1 = Xlsxrb::Elements::SheetCalculationProperties.new(full_calculation_on_load: true)
    assert_true(scp1.full_calculation_on_load?)
    scp0 = Xlsxrb::Elements::SheetCalculationProperties.new(full_calculation_on_load: false)
    assert_false(scp0.full_calculation_on_load?)

    # PageBreak
    pb1 = Xlsxrb::Elements::PageBreak.new(id: 1, manual: true, pivot_table: true)
    assert_true(pb1.manual?)
    assert_true(pb1.pivot_table?)
    pb0 = Xlsxrb::Elements::PageBreak.new(id: 1, manual: false, pivot_table: false)
    assert_false(pb0.manual?)
    assert_false(pb0.pivot_table?)
    assert_false(pb1.respond_to?(:man))
    assert_false(pb1.respond_to?(:pt))
    assert_include(assert_raise(ArgumentError) { Xlsxrb::Elements::PageBreak.new(id: 1, man: true) }.message, ":manual")
    assert_include(assert_raise(ArgumentError) { Xlsxrb::Elements::PageBreak.new(id: 1, pt: true) }.message, ":pivot_table")

    # Formula abbreviated aliases removed
    f = Xlsxrb::Elements::Formula.new(expression: "A1", always_calculate_array: true, assign_to_name: true, data_table_2d: true, data_table_row: true, data_table_ref1: "A1", data_table_ref2: "B1")
    %i[aca bx dt2d dtr r1 r2].each do |old_attr|
      assert_false(f.respond_to?(old_attr), "Formula should not respond to #{old_attr}")
    end
    assert_true(f.always_calculate_array?)
    assert_true(f.assign_to_name?)
    assert_true(f.data_table_2d?)
    assert_true(f.data_table_row?)
    assert_equal("A1", f.data_table_ref1)
    assert_equal("B1", f.data_table_ref2)
    assert_include(assert_raise(ArgumentError) { Xlsxrb::Elements::Formula.new(expression: "A1", aca: true) }.message, ":always_calculate_array")
    assert_include(assert_raise(ArgumentError) { Xlsxrb::Elements::Formula.new(expression: "A1", r1: "A1") }.message, ":data_table_ref1")

    # DefinedName
    dn1 = Xlsxrb::Elements::DefinedName.new(name: "Test", value: "A1", hidden: true)
    assert_true(dn1.hidden?)
    dn0 = Xlsxrb::Elements::DefinedName.new(name: "Test", value: "A1", hidden: false)
    assert_false(dn0.hidden?)

    # WorkbookProperties
    wbp1 = Xlsxrb::Elements::WorkbookProperties.new(
      date1904: true, filter_privacy: true, refresh_all_connections: true,
      default_theme_version: 166_925
    )
    assert_true(wbp1.date1904?)
    assert_true(wbp1.filter_privacy?)
    assert_true(wbp1.refresh_all_connections?)
    assert_equal(166_925, wbp1.default_theme_version)
    refute_respond_to(wbp1, :refresh_all?)
    assert_raises(ArgumentError) { Xlsxrb::Elements::WorkbookProperties.new(refresh_all: true) } unless defined?(RBS::Test)
    wbp_str = Xlsxrb::Elements::WorkbookProperties.new(default_theme_version: "166925")
    assert_equal("166925", wbp_str.default_theme_version)
    wbp0 = Xlsxrb::Elements::WorkbookProperties.new(
      date1904: false, filter_privacy: false, refresh_all_connections: false
    )
    assert_false(wbp0.date1904?)
    assert_false(wbp0.filter_privacy?)
    assert_false(wbp0.refresh_all_connections?)
    wbp_default = Xlsxrb::Elements::WorkbookProperties.new
    assert_false(wbp_default.date1904?)
    assert_false(wbp_default.filter_privacy?)
    assert_false(wbp_default.refresh_all_connections?)

    # WorkbookView
    wbv1 = Xlsxrb::Elements::WorkbookView.new(
      active_sheet_index: 1, first_sheet_index: 2, show_sheet_tabs: true, tab_ratio: 500
    )
    assert_equal(1, wbv1.active_sheet_index)
    assert_equal(2, wbv1.first_sheet_index)
    assert_true(wbv1.show_sheet_tabs?)
    assert_equal(500, wbv1.tab_ratio)
    wbv0 = Xlsxrb::Elements::WorkbookView.new(show_sheet_tabs: false)
    assert_false(wbv0.show_sheet_tabs?)
    wbv_default = Xlsxrb::Elements::WorkbookView.new
    assert_true(wbv_default.show_sheet_tabs?)

    # CalculationProperties
    cp1 = Xlsxrb::Elements::CalculationProperties.new(full_calculation_on_load: true)
    assert_true(cp1.full_calculation_on_load?)
    cp0 = Xlsxrb::Elements::CalculationProperties.new(full_calculation_on_load: false)
    assert_false(cp0.full_calculation_on_load?)
    cp_default = Xlsxrb::Elements::CalculationProperties.new
    assert_false(cp_default.full_calculation_on_load?)

    # WorkbookProtection
    wpr1 = Xlsxrb::Elements::WorkbookProtection.new(lock_structure: true, lock_windows: true, lock_revision: true)
    assert_true(wpr1.lock_structure?)
    assert_true(wpr1.lock_windows?)
    assert_true(wpr1.lock_revision?)
    wpr0 = Xlsxrb::Elements::WorkbookProtection.new(lock_structure: false, lock_windows: false, lock_revision: false)
    assert_false(wpr0.lock_structure?)
    assert_false(wpr0.lock_windows?)
    assert_false(wpr0.lock_revision?)

    # SheetProtection
    shp_default = Xlsxrb::Elements::SheetProtection.new
    assert_false(shp_default.sheet?)
    assert_true(shp_default.allow_objects?)
    assert_true(shp_default.allow_scenarios?)
    assert_false(shp_default.allow_format_cells?)
    assert_false(shp_default.allow_format_columns?)
    assert_false(shp_default.allow_format_rows?)
    assert_false(shp_default.allow_insert_columns?)
    assert_false(shp_default.allow_insert_rows?)
    assert_false(shp_default.allow_insert_hyperlinks?)
    assert_false(shp_default.allow_delete_columns?)
    assert_false(shp_default.allow_delete_rows?)
    assert_true(shp_default.allow_select_locked_cells?)
    assert_false(shp_default.allow_sort?)
    assert_false(shp_default.allow_auto_filter?)
    assert_false(shp_default.allow_pivot_tables?)
    assert_true(shp_default.allow_select_unlocked_cells?)

    shp1 = Xlsxrb::Elements::SheetProtection.new(
      sheet: true, allow_objects: true, allow_scenarios: true, allow_format_cells: true,
      allow_format_columns: true, allow_format_rows: true, allow_insert_columns: true,
      allow_insert_rows: true, allow_insert_hyperlinks: true, allow_delete_columns: true,
      allow_delete_rows: true, allow_select_locked_cells: true, allow_sort: true,
      allow_auto_filter: true, allow_pivot_tables: true, allow_select_unlocked_cells: true
    )
    assert_true(shp1.sheet?)
    assert_true(shp1.allow_objects?)
    assert_true(shp1.allow_scenarios?)
    assert_true(shp1.allow_format_cells?)
    assert_true(shp1.allow_format_columns?)
    assert_true(shp1.allow_format_rows?)
    assert_true(shp1.allow_insert_columns?)
    assert_true(shp1.allow_insert_rows?)
    assert_true(shp1.allow_insert_hyperlinks?)
    assert_true(shp1.allow_delete_columns?)
    assert_true(shp1.allow_delete_rows?)
    assert_true(shp1.allow_select_locked_cells?)
    assert_true(shp1.allow_sort?)
    assert_true(shp1.allow_auto_filter?)
    assert_true(shp1.allow_pivot_tables?)
    assert_true(shp1.allow_select_unlocked_cells?)

    shp0 = Xlsxrb::Elements::SheetProtection.new(
      sheet: false, allow_objects: false, allow_scenarios: false, allow_format_cells: false,
      allow_format_columns: false, allow_format_rows: false, allow_insert_columns: false,
      allow_insert_rows: false, allow_insert_hyperlinks: false, allow_delete_columns: false,
      allow_delete_rows: false, allow_select_locked_cells: false, allow_sort: false,
      allow_auto_filter: false, allow_pivot_tables: false, allow_select_unlocked_cells: false
    )
    assert_false(shp0.sheet?)
    assert_false(shp0.allow_objects?)
    assert_false(shp0.allow_scenarios?)
    assert_false(shp0.allow_format_cells?)
    assert_false(shp0.allow_format_columns?)
    assert_false(shp0.allow_format_rows?)
    assert_false(shp0.allow_insert_columns?)
    assert_false(shp0.allow_insert_rows?)
    assert_false(shp0.allow_insert_hyperlinks?)
    assert_false(shp0.allow_delete_columns?)
    assert_false(shp0.allow_delete_rows?)
    assert_false(shp0.allow_select_locked_cells?)
    assert_false(shp0.allow_sort?)
    assert_false(shp0.allow_auto_filter?)
    assert_false(shp0.allow_pivot_tables?)
    assert_false(shp0.allow_select_unlocked_cells?)

    # FilterColumn
    fc1 = Xlsxrb::Elements::FilterColumn.new(column_id: 0, hidden_button: true, show_button: true)
    assert_true(fc1.hidden_button?)
    assert_true(fc1.show_button?)
    fc0 = Xlsxrb::Elements::FilterColumn.new(column_id: 0, hidden_button: false, show_button: false)
    assert_false(fc0.hidden_button?)
    assert_false(fc0.show_button?)

    # Comment
    c_vis = Xlsxrb::Elements::Comment.new(text: "Hi", visible: true)
    assert_true(c_vis.visible?)
    c_invis = Xlsxrb::Elements::Comment.new(text: "Hi", visible: false)
    assert_false(c_invis.visible?)

    # ThreadedComment
    tc_res = Xlsxrb::Elements::ThreadedComment.new(text: "Note", resolved: true)
    assert_true(tc_res.resolved?)
    tc_unres = Xlsxrb::Elements::ThreadedComment.new(text: "Note", resolved: false)
    assert_false(tc_unres.resolved?)

    # DataValidation
    dv1 = Xlsxrb::Elements::DataValidation.new(sqref: "A1", allow_blank: true, show_input_message: true, show_error_message: true, hide_drop_down: true)
    assert_true(dv1.allow_blank?)
    assert_true(dv1.show_input_message?)
    assert_true(dv1.show_error_message?)
    assert_true(dv1.hide_drop_down?)

    dv0 = Xlsxrb::Elements::DataValidation.new(sqref: "A1", allow_blank: false, show_input_message: false, show_error_message: false, hide_drop_down: false)
    assert_false(dv0.allow_blank?)
    assert_false(dv0.show_input_message?)
    assert_false(dv0.show_error_message?)
    assert_false(dv0.hide_drop_down?)

    refute_respond_to(dv1, :show_drop_down?)
    error = assert_raise(ArgumentError) { Xlsxrb::Elements::DataValidation.new(sqref: "A1", show_drop_down: true) }
    assert_equal("unknown keyword: :show_drop_down for Xlsxrb::Elements::DataValidation", error.message)

    # Table
    tbl1 = Xlsxrb::Elements::Table.new(id: 1, name: "SalesTable", display_name: "SalesTable", ref: "A1:B2", totals_row_shown: true, header_row_shown: true)
    assert_true(tbl1.totals_row_shown?)
    assert_true(tbl1.header_row_shown?)

    tbl0 = Xlsxrb::Elements::Table.new(id: 1, name: "SalesTable", display_name: "SalesTable", ref: "A1:B2", totals_row_count: 0, header_row_count: 0)
    assert_false(tbl0.totals_row_shown?)
    assert_false(tbl0.header_row_shown?)

    tbl_hidden_totals = Xlsxrb::Elements::Table.new(id: 1, name: "SalesTable", ref: "A1:B2", totals_row_count: 1, totals_row_shown: false)
    assert_false(tbl_hidden_totals.totals_row_shown?)
    assert_equal(false, tbl_hidden_totals.to_h[:totals_row_shown])

    # SparklineGroup
    sg1 = Xlsxrb::Elements::SparklineGroup.new(markers: true, high: true, low: true, first: true, last: true, negative: true)
    assert_true(sg1.markers?)
    assert_true(sg1.high?)
    assert_true(sg1.low?)
    assert_true(sg1.first?)
    assert_true(sg1.last?)
    assert_true(sg1.negative?)

    sg0 = Xlsxrb::Elements::SparklineGroup.new(markers: false, high: false, low: false, first: false, last: false, negative: false)
    assert_false(sg0.markers?)
    assert_false(sg0.high?)
    assert_false(sg0.low?)
    assert_false(sg0.first?)
    assert_false(sg0.last?)
    assert_false(sg0.negative?)

    # PivotTable
    pt1 = Xlsxrb::Elements::PivotTable.new(
      name: "P1", data_caption: "Sum",
      column_grand_totals: true, row_grand_totals: true
    )
    assert_true(pt1.column_grand_totals?)
    assert_true(pt1.row_grand_totals?)

    pt0 = Xlsxrb::Elements::PivotTable.new(
      name: "P1", data_caption: "Sum",
      column_grand_totals: false, row_grand_totals: false
    )
    assert_false(pt0.column_grand_totals?)
    assert_false(pt0.row_grand_totals?)

    # IgnoredError
    ie1 = Xlsxrb::Elements::IgnoredError.new(
      sqref: "A1:B2", evaluation_error: true, two_digit_text_year: true,
      number_stored_as_text: true, formula: true, formula_range: true,
      unlocked_formula: true, empty_cell_reference: true,
      list_data_validation: true, calculated_column: true
    )
    assert_true(ie1.evaluation_error?)
    assert_true(ie1.two_digit_text_year?)
    assert_true(ie1.number_stored_as_text?)
    assert_true(ie1.formula?)
    assert_true(ie1.formula_range?)
    assert_true(ie1.unlocked_formula?)
    assert_true(ie1.empty_cell_reference?)
    assert_true(ie1.list_data_validation?)
    assert_true(ie1.calculated_column?)

    ie0 = Xlsxrb::Elements::IgnoredError.new(
      sqref: "A1:B2", evaluation_error: false, two_digit_text_year: false,
      number_stored_as_text: false, formula: false, formula_range: false,
      unlocked_formula: false, empty_cell_reference: false,
      list_data_validation: false, calculated_column: false
    )
    assert_false(ie0.evaluation_error?)
    assert_false(ie0.two_digit_text_year?)
    assert_false(ie0.number_stored_as_text?)
    assert_false(ie0.formula?)

    # CellStyle
    cs1 = Xlsxrb::Elements::CellStyle.new(name: "Heading 1", cell_style_format_id: 1, builtin_id: 16, outline_level: 1, hidden: true, custom_builtin: true)
    assert_equal("Heading 1", cs1.name)
    assert_equal(1, cs1.outline_level)
    assert_true(cs1.hidden?)
    assert_true(cs1.custom_builtin?)

    cs0 = Xlsxrb::Elements::CellStyle.new(name: "Normal", cell_style_format_id: 0, builtin_id: 0)
    assert_false(cs0.hidden?)
    assert_false(cs0.custom_builtin?)
    assert_false(ie0.formula_range?)
    assert_false(ie0.unlocked_formula?)
    assert_false(ie0.empty_cell_reference?)
    assert_false(ie0.list_data_validation?)
    assert_false(ie0.calculated_column?)
  end

  test "row, column, and stream_row boolean predicates" do
    row = Xlsxrb::Elements::Row.new(index: 1, custom_height: true)
    assert_true(row.custom_height?)
    row_def = Xlsxrb::Elements::Row.new(index: 1)
    assert_false(row_def.custom_height?)

    col = Xlsxrb::Elements::Column.new(index: 0, custom_width: true, best_fit: true, collapsed: true)
    assert_true(col.custom_width?)
    assert_true(col.best_fit?)
    assert_true(col.collapsed?)

    col_def = Xlsxrb::Elements::Column.new(index: 0)
    assert_false(col_def.custom_width?)
    assert_false(col_def.best_fit?)
    assert_false(col_def.collapsed?)
  end

  test "elements workbook enumerable support and blockless each" do
    ws1 = Xlsxrb::Elements::Worksheet.new(name: "A")
    ws2 = Xlsxrb::Elements::Worksheet.new(name: "B")
    wb = Xlsxrb::Elements::Workbook.new(sheets: [ws1, ws2])

    assert_true(Xlsxrb::Elements::Workbook.include?(Enumerable))

    enum = wb.each
    assert_instance_of(Enumerator, enum)
    assert_equal(wb.sheets, enum.to_a)
    assert_equal([ws1, ws2], enum.to_a)

    assert_equal(%w[A B], wb.map(&:name))
    assert_equal(ws1, wb.find { |s| s.name == "A" })
    assert_equal(1, wb.count { |s| s.name == "B" })
    assert_true(wb.any? { |s| s.name == "A" })
    assert_false(wb.none? { |s| s.name == "A" })
  end

  test "pattern matching deconstruct and deconstruct_keys on cell, row, and column" do
    # Cell
    hl = Xlsxrb::Elements::Hyperlink.new(url: "https://example.com", tooltip: "tip")
    cm = Xlsxrb::Elements::Comment.new(text: "comment")
    tc = Xlsxrb::Elements::ThreadedComment.new(text: "thread")
    full_cell = Xlsxrb::Elements::Cell.new(
      row_index: 2,
      column_index: 1,
      value: "hello",
      formula: "=A1+1",
      style_index: 4,
      number_format: "yyyy-mm-dd",
      hyperlink: hl,
      comment: cm,
      threaded_comments: [tc]
    )
    expected_cell_keys = {
      ref: "B3",
      row_index: 2,
      column_index: 1,
      value: "hello",
      formula: Xlsxrb::Elements::Formula.new(expression: "A1+1"),
      style_index: 4,
      number_format: "yyyy-mm-dd",
      hyperlink: hl,
      comment: cm,
      threaded_comments: [tc]
    }
    assert_equal(expected_cell_keys, full_cell.deconstruct_keys(nil))
    case full_cell
    in { ref: "B3", value: "hello", formula: Xlsxrb::Elements::Formula, number_format: "yyyy-mm-dd" }
      assert_true(true)
    else
      flunk("Cell pattern match failed")
    end

    # Row
    c1 = Xlsxrb::Elements::Cell.new(row_index: 1, column_index: 0, value: "hello")
    c2 = Xlsxrb::Elements::Cell.new(row_index: 1, column_index: 1, value: 99)
    row = Xlsxrb::Elements::Row.new(
      index: 1,
      cells: [c1, c2],
      height: 25.0,
      hidden: true,
      custom_height: true,
      collapsed: true,
      outline_level: 2
    )

    assert_equal(["hello", 99], row.deconstruct)
    case row
    in ["hello", 99]
      assert_true(true)
    else
      flunk("Row array pattern match failed")
    end

    expected_row_keys = {
      index: 1,
      cells: [c1, c2],
      values: ["hello", 99],
      height: 25.0,
      hidden: true,
      custom_height: true,
      collapsed: true,
      outline_level: 2,
      style_index: nil
    }
    assert_equal(expected_row_keys, row.deconstruct_keys(nil))
    case row
    in { index: 1, values: ["hello", 99], custom_height: true, outline_level: 2 }
      assert_true(true)
    else
      flunk("Row hash pattern match failed")
    end

    row_false = Xlsxrb::Elements::Row.new(
      index: 0,
      cells: [],
      height: nil,
      hidden: false,
      custom_height: false,
      collapsed: false,
      outline_level: nil
    )
    assert_equal(
      { index: 0, cells: [], values: [], height: nil, hidden: false, custom_height: false, collapsed: false, outline_level: nil, style_index: nil },
      row_false.deconstruct_keys(nil)
    )

    # Column
    col = Xlsxrb::Elements::Column.new(
      index: 3,
      width: 18.0,
      hidden: true,
      custom_width: true,
      best_fit: true,
      collapsed: true,
      outline_level: 1,
      style_index: 5
    )
    expected_col_keys = {
      index: 3,
      width: 18.0,
      hidden: true,
      custom_width: true,
      best_fit: true,
      collapsed: true,
      outline_level: 1,
      style_index: 5
    }
    assert_equal(expected_col_keys, col.deconstruct_keys(nil))
    case col
    in { index: 3, width: 18.0, custom_width: true, best_fit: true, collapsed: true }
      assert_true(true)
    else
      flunk("Column hash pattern match failed")
    end

    col_false = Xlsxrb::Elements::Column.new(
      index: 0,
      width: nil,
      hidden: false,
      custom_width: false,
      best_fit: false,
      collapsed: false,
      outline_level: nil,
      style_index: nil
    )
    assert_equal(
      { index: 0, width: nil, hidden: false, custom_width: false, best_fit: false, collapsed: false, outline_level: nil, style_index: nil },
      col_false.deconstruct_keys(nil)
    )
  end

  test "value objects reject equality comparison with Hash" do
    hl = Xlsxrb::Elements::Hyperlink.new(url: "https://example.com", tooltip: "tip")
    refute_equal(hl, { url: "https://example.com", tooltip: "tip" })

    cp = Xlsxrb::Elements::CustomProperty.new(name: "Author", value: "Test", type: :string)
    refute_equal(cp, { name: "Author", value: "Test", type: :string })

    st = Xlsxrb::Elements::Styles.new
    refute_equal(st, st.to_h)
  end

  test "value objects reject unknown keys and old key names" do
    error = assert_raise(ArgumentError) { Xlsxrb::Elements::FreezePane.new(colum: 1) }
    assert_equal("unknown keyword: :colum for Xlsxrb::Elements::FreezePane; did you mean :column?", error.message)

    error = assert_raise(ArgumentError) { Xlsxrb::Elements::FreezePane.new(col: 1) }
    assert_equal("unknown keyword: :col for Xlsxrb::Elements::FreezePane; use :column", error.message)

    error = assert_raise(ArgumentError) { Xlsxrb::Elements::Sparkline.new(location_ref: "E1", data_ref: "A1:D1") }
    assert_match(/\Aunknown keyword: :(location_ref|data_ref) for Xlsxrb::Elements::Sparkline; use :(sqref|formula)\z/, error.message)

    assert_raise_message(/\Aunknown keyword: :cell for Xlsxrb::Elements::Hyperlink/) { Xlsxrb::Elements::Hyperlink.new(url: "https://example.com", cell: "A1") }
    assert_raise(ArgumentError) { Xlsxrb::Elements::FreezePane.new(row: 1).with(colum: 2) }
  end

  test "value objects drop an old key name given together with its member" do
    pane = Xlsxrb::Elements::FreezePane.new(row: 1, column: 2, col: 2)
    assert_equal({ row: 1, column: 2, state: :frozen }, pane.to_h)
  end

  test "value objects with an options member hold the keywords of the builder besides the attributes, and take no other keyword" do
    rule = Xlsxrb::Elements::ConditionalFormat
    unknown = "unknown keyword: :operater for Xlsxrb::Elements::ConditionalFormat; did you mean :operator?"
    [-> { rule.new(sqref: "A1", operater: 480) }, -> { loaded_object(rule, sqref: "A1", operater: 480) }].each { |call| assert_equal(unknown, rejection(&call)) }
    held = loaded_object(rule, sqref: "A1", bold: true)
    assert_equal({ bold: true }, options_of(held))
    changed = held.with(priority: 2)
    assert_equal([{ bold: true }, 2], [options_of(changed), changed.priority])
    [rule, Xlsxrb::Elements::Shape].each do |klass|
      assert_equal("unknown keyword: :options for #{klass}; pass its keys as keywords", rejection { klass.new(options: { a: 1 }) })
    end
  end

  test "MetadataRecord#to_h keeps nested arrays such as heading pairs" do
    assert_nil(Xlsxrb::Elements::MetadataRecord.plain(nil))
    app = Xlsxrb::Elements::AppProperties.new(heading_pairs: [["Worksheets", 2]], titles_of_parts: %w[Data Summary])
    assert_equal({ heading_pairs: [["Worksheets", 2]], titles_of_parts: %w[Data Summary] }, app.to_h)
  end

  test "ADR 0004 & 0006 metadata predicates and normalization" do
    # AppProperties predicates
    app_t = Xlsxrb::Elements::AppProperties.new(scale_crop: true, links_up_to_date: true, shared_document: true, hyperlinks_changed: true)
    assert_true(app_t.scale_crop?)
    assert_true(app_t.links_up_to_date?)
    assert_true(app_t.shared_document?)
    assert_true(app_t.hyperlinks_changed?)

    app_f = Xlsxrb::Elements::AppProperties.new(scale_crop: false, links_up_to_date: false, shared_document: false, hyperlinks_changed: false)
    assert_false(app_f.scale_crop?)
    assert_false(app_f.links_up_to_date?)
    assert_false(app_f.shared_document?)
    assert_false(app_f.hyperlinks_changed?)

    # PageSetup predicates
    ps_t = Xlsxrb::Elements::PageSetup.new(use_first_page_number: true, use_printer_defaults: true)
    assert_true(ps_t.use_first_page_number?)
    assert_true(ps_t.use_printer_defaults?)
    refute_respond_to(ps_t, :horizontal_centered?)
    refute_respond_to(ps_t, :vertical_centered?)
    unless defined?(RBS::Test)
      assert_raises(ArgumentError) { Xlsxrb::Elements::PageSetup.new(horizontal_centered: true) }
      assert_raises(ArgumentError) { Xlsxrb::Elements::PageSetup.new(vertical_centered: true) }
    end

    ps_f = Xlsxrb::Elements::PageSetup.new
    assert_false(ps_f.use_first_page_number?)
    assert_true(ps_f.use_printer_defaults?)
    ps_off = Xlsxrb::Elements::PageSetup.new(use_printer_defaults: false)
    assert_false(ps_off.use_printer_defaults?)

    # SheetProperties predicates
    sp_t = Xlsxrb::Elements::SheetProperties.new(
      filter_mode: true, enable_format_conditions_calculation: true,
      tab_color: { auto: true }, auto_page_breaks: true, sync_horizontal: true, sync_vertical: true,
      transition_evaluation: true, transition_entry: true, published: true
    )
    assert_true(sp_t.filter_mode?)
    assert_true(sp_t.enable_format_conditions_calculation?)
    refute_respond_to(sp_t, :full_calculation_on_load?)
    assert_raises(ArgumentError) { Xlsxrb::Elements::SheetProperties.new(full_calculation_on_load: true) } unless defined?(RBS::Test)
    assert_true(sp_t.tab_color.auto?)
    assert_true(sp_t.auto_page_breaks?)
    assert_true(sp_t.sync_horizontal?)
    assert_true(sp_t.sync_vertical?)
    assert_true(sp_t.transition_evaluation?)
    assert_true(sp_t.transition_entry?)
    assert_true(sp_t.published?)

    sp_f = Xlsxrb::Elements::SheetProperties.new
    assert_false(sp_f.filter_mode?)
    assert_true(sp_f.enable_format_conditions_calculation?)
    assert_nil(sp_f.tab_color)
    assert_true(sp_f.auto_page_breaks?)
    assert_false(sp_f.sync_horizontal?)
    assert_false(sp_f.sync_vertical?)
    assert_false(sp_f.transition_evaluation?)
    assert_false(sp_f.transition_entry?)
    assert_true(sp_f.published?)

    sp_off = Xlsxrb::Elements::SheetProperties.new(
      enable_format_conditions_calculation: false, auto_page_breaks: false, published: false
    )
    assert_false(sp_off.enable_format_conditions_calculation?)
    assert_false(sp_off.auto_page_breaks?)
    assert_false(sp_off.published?)

    # SortState predicates
    ss_t = Xlsxrb::Elements::SortState.new(case_sensitive: true)
    assert_true(ss_t.case_sensitive?)
    ss_f = Xlsxrb::Elements::SortState.new
    assert_false(ss_f.case_sensitive?)

    # ConditionalFormat predicates and flattened representation
    assert_false(Xlsxrb::Elements.const_defined?(:ConditionalFormatRule))
    cf_t = Xlsxrb::Elements::ConditionalFormat.new(above_average: true, equal_average: true, bottom: true, percent: true, stop_if_true: true, pivot: true, formulas: 42)
    assert_false(cf_t.respond_to?(:rules))
    assert_false(cf_t.respond_to?(:formula))
    assert_equal(["42"], cf_t.formulas)
    assert_false(cf_t.to_h.key?(:formula))
    assert_false(cf_t.to_h.key?(:format_id))
    assert_true(cf_t.above_average?)
    assert_true(cf_t.equal_average?)
    assert_true(cf_t.bottom?)
    assert_true(cf_t.percent?)
    assert_true(cf_t.stop_if_true?)
    assert_true(cf_t.pivot?)

    cf_f = Xlsxrb::Elements::ConditionalFormat.new
    assert_false(cf_f.above_average?)
    assert_false(cf_f.equal_average?)
    assert_false(cf_f.bottom?)
    assert_false(cf_f.percent?)
    assert_false(cf_f.stop_if_true?)
    assert_false(cf_f.pivot?)
    assert_true(Xlsxrb::Elements::ConditionalFormat.new(type: :above_average).above_average?)
    assert_false(Xlsxrb::Elements::ConditionalFormat.new(type: :above_average, above_average: false).above_average?)
    assert_false(Xlsxrb::Elements::ConditionalFormat.new(type: :cell_is).above_average?)

    # Border predicates and extended properties
    b_t = Xlsxrb::Elements::Border.new(diagonal_up: true, diagonal_down: true, outline: true)
    assert_true(b_t.diagonal_up?)
    assert_true(b_t.diagonal_down?)
    assert_true(b_t.outline?)

    b_f = Xlsxrb::Elements::Border.new(outline: false)
    assert_false(b_f.diagonal_up?)
    assert_false(b_f.diagonal_down?)
    assert_false(b_f.outline?)

    b_default = Xlsxrb::Elements::Border.new
    assert_true(b_default.outline?)

    b_ext = Xlsxrb::Elements::Border.new(
      start: { style: :thin },
      end: { style: :medium },
      vertical: { style: :dotted },
      horizontal: { style: :dashed },
      outline: false
    )
    assert_equal(%i[thin medium dotted dashed], [b_ext.start, b_ext.end, b_ext.vertical, b_ext.horizontal].map(&:style))
    assert_false(b_ext.outline?)

    # TableStyleInfo predicates
    tsi_t = Xlsxrb::Elements::TableStyleInfo.new(show_first_column: true, show_last_column: true, show_row_stripes: true, show_column_stripes: true)
    assert_true(tsi_t.show_first_column?)
    assert_true(tsi_t.show_last_column?)
    assert_true(tsi_t.show_row_stripes?)
    assert_true(tsi_t.show_column_stripes?)

    tsi_f = Xlsxrb::Elements::TableStyleInfo.new
    assert_false(tsi_f.show_first_column?)
    assert_false(tsi_f.show_last_column?)
    assert_false(tsi_f.show_row_stripes?)
    assert_false(tsi_f.show_column_stripes?)

    # Font size only
    font = Xlsxrb::Elements::Font.new(name: "Arial", size: 12)
    assert_equal(12, font.size)
    assert_false(font.respond_to?(:sz))

    # Cell.normalize_formula
    formula = Xlsxrb::Elements::Cell.normalize_formula({ formula: "A1+B1", shared_index: 2, type: :shared, calculate_always: true })
    assert_equal("A1+B1", formula.expression)
    assert_equal(2, formula.shared_index)
    assert_equal(:shared, formula.type)
    assert_true(formula.calculate_always?)

    # RichTextRun font_size
    run = Xlsxrb::Elements::RichTextRun.new(text: "Hello", font: { size: 14 })
    assert_equal(14, run.font_size)
  end

  test "Styles#fill and #number_format_code look an entry up and return nil for anything that is not its index" do
    # Keys and indexes outside the signature, which RBS runtime checks reject first.
    other_keys, other_ids = defined?(RBS::Test) ? [{}, []] : [{ "164" => "0", nil => "0" }, [1.0, "1", 164.0, "164"]]
    styles = Xlsxrb::Elements::Styles.new({ fills: [{ pattern_type: "none" }, { pattern_type: "solid", foreground_color: "FFFF0000" }], number_formats: { 164 => "0.0", -1 => "0.00", **other_keys } })
    assert_equal(2, styles.fills.size)
    assert_equal(styles.fills, [styles.fill(0), styles.fill(1)])
    assert_not_equal(styles.fill(0), styles.fill(1))
    assert_equal([nil], [2, -1, nil, *other_ids].map { |id| styles.fill(id) }.uniq)
    assert_equal(["0.0", "0.00"], [styles.number_format_code(164), styles.number_format_code(-1)])
    assert_equal([nil], [165, nil, *other_ids].map { |id| styles.number_format_code(id) }.uniq)
  end

  test "Workbook#errors reports enumeration values that OOXML does not have" do
    elements = Xlsxrb::Elements
    book = Xlsxrb.build do |w|
      w.style(:bold, bold: true)
      w.sheet("S") { |s| s.row(["a"], row_style: :bold) }
    end
    sheet = book.sheet(0)
    styles = book.styles
    assert_equal([], book.errors)
    messages = ->(changed) { changed.errors.map(&:message).grep(/Invalid|unknown/).map { |message| message[/\A.*?(?= \(expected|;|\z)/] } }
    {
      { page_setup: loaded_object(elements::PageSetup, orientation: :foo) } => "page_setup: Invalid orientation: :foo",
      { sheet_view: loaded_object(elements::SheetView, view: "foo") } => "sheet_view: Invalid view: \"foo\"",
      { freeze_pane: loaded_object(elements::FreezePane, row: 1, state: :foo) } => "freeze_pane: Invalid state: :foo",
      { data_validations: [loaded_object(elements::DataValidation, sqref: "A1", type: :foo, formula1: "1")] } => "data_validation: Invalid type: :foo",
      { conditional_formats: [loaded_object(elements::ConditionalFormat, sqref: "A1", type: :cell_is, operator: :foo, formulas: ["1"])] } =>
        "conditional_format: Invalid operator: :foo",
      { auto_filter: "A1:A3", filter_columns: { 0 => loaded_object(elements::FilterColumn, custom_filters: [{ operator: :foo, value: "1" }]) } } =>
        "filter_column: Invalid operator: :foo",
      { tables: [elements::Table.new(ref: "A1:A3", name: "tab_a", columns: [loaded_object(elements::TableColumn, name: "a", totals_row_function: :foo)])] } =>
        "table: Invalid totals_row_function: :foo",
      { sparkline_groups: [loaded_object(elements::SparklineGroup, type: :foo, sparklines: [{ formula: "S!A1:A2", sqref: "B1" }])] } =>
        "sparkline_group: Invalid type: :foo",
      { charts: [loaded_object(elements::Chart, type: :line, grouping: :foo)] } => "chart: Invalid grouping: :foo",
      { shapes: [loaded_object(elements::Shape, preset: :foo)] } => "shape: Invalid preset: :foo",
      { images: [loaded_object(elements::Image, filename: "a.png", data: "x", edit_as: :foo)] } => "image: Invalid edit_as: :foo",
      { rows: [sheet.rows[0].with(cells: [sheet.rows[0].cells[0].with(value: elements::RichText.new(runs: [{ text: "a", font: loaded_object(elements::Font, underline: :foo) }]))])] } =>
        "Invalid underline: :foo"
    }.each do |change, message|
      assert_equal([message], messages.call(book.with(sheets: [sheet.with(**change)])))
    end
    {
      { fonts: [loaded_object(elements::Font, underline: :foo)] } => "font: Invalid underline: :foo",
      { fills: [loaded_object(elements::Fill, pattern_type: :foo)] } => "fill: Invalid pattern_type: :foo",
      { borders: [loaded_object(elements::Border, top: { style: :foo })] } => "border: Invalid style: :foo",
      { cell_formats: styles.cell_formats.map { |format| loaded_with(format, alignment: { horizontal: :foo }) } } => "cell_format: Invalid horizontal: :foo",
      { differential_formats: [{ font: { underline: :foo } }] } => "differential_format: Invalid underline: :foo",
      { table_styles: { styles: [{ name: "Mine", elements: [{ type: :foo }] }] } } => "table_style: Invalid type: :foo"
    }.each do |change, message|
      assert_equal([message], messages.call(book.with(styles: loaded_with(styles, **change))).uniq)
    end
    assert_equal(["workbook_properties: Invalid update_links: :foo"], messages.call(book.with(workbook_properties: loaded_object(elements::WorkbookProperties, update_links: :foo))))
    assert_equal([], messages.call(book.with(sheets: [sheet.with(page_setup: { orientation: :landscape })])))
    assert_equal([], messages.call(book.with(styles: styles.with(fonts: [elements::Font.new(underline: true)]))))
  end

  # A workbook in which everything that can name a sheet names Data, as a reference and in a text.
  def workbook_of_references
    Xlsxrb.build do |b|
      b.sheet("Data") do |s|
        s.row(%w[Region Amount])
        s.row(["North", 1])
        s.row(["South", 2])
        s.print_area = "A1:B3"
        s.table("A1:B3", name: "Sales", columns: ["Region", { name: "Amount", calculated_column_formula: "Data!$B$2*2", totals_row_formula: "SUM(Data!B2:B3)" }])
      end
      b.sheet("Report") do |s|
        s.row(["Data!A1", Xlsxrb.formula("SUM(data!B2:B3)"), Xlsxrb.formula('INDIRECT("Data!A1")')])
        s.row(["linked"])
        s.row(["kept", Xlsxrb.formula("B1+1")])
        s.hyperlink("A1", location: "Data!A1", display: "Data!A1")
        s.hyperlink("A2", location: "#Data!A1")
        s.data_validation("C1", type: :whole, operator: :between, formula1: "Data!$B$2", formula2: "Data!$B$3")
        s.conditional_format("A1:A2", type: :expression, formulas: ["Data!$B$2>0", "A1>0"], fill_color: "FF0000")
        s.conditional_format("B1:B2", type: :data_bar, data_bar: { thresholds: [{ type: :formula, value: "Data!$B$2" }, { type: :max }], color: "FF0000" })
        s.sparkline_group(sparklines: [{ sqref: "D1", formula: "Data!B2:B3" }])
        s.chart(type: :bubble, series: [{ name: "Data!$B$1", categories: "Data!$A$2:$A$3", values: "Data!$B$2:$B$3", bubble_sizes: "Data!$B$2:$B$3",
                                          error_bars: { direction: :y, value_type: :custom, plus: "Data!$B$2:$B$3", minus: "Data!$B$2:$B$3" } }, { name: "Data! 1", values: "Report!$B$1:$B$2" }])
        s.shape(preset: :rect, text: "Data!A1", text_link: "Data!$A$1")
        s.pivot_table("Data!A1:B3", row_fields: [0], data_fields: [{ field: 1 }], destination: "H3")
      end
      b.defined_name("Total", "Data!$B$2:$B$3", scope: "Data")
      b.defined_name("All", "SUM(Data!$B$2,Report!$B$1)")
      b.app_properties(titles_of_parts: ["Data", "Report", "Data!Print_Area"])
    end
  end

  test "Workbook#rename_sheet gives the sheet its name wherever the workbook refers to it" do
    workbook = workbook_of_references
    before = workbook.inspect
    renamed = workbook.rename_sheet("Data", "My Data")
    assert_equal ["My Data", "Report"], renamed.sheet_names
    assert_equal before, workbook.inspect
    assert_predicate renamed, :frozen?
    assert_empty renamed.errors

    data, report = renamed.sheets
    assert_equal(["'My Data'!$B$2*2", "SUM('My Data'!B2:B3)"], data.tables.first.columns.last.then { |column| [column.calculated_column_formula, column.totals_row_formula] })
    assert_equal(["Data!A1", "SUM('My Data'!B2:B3)", 'INDIRECT("Data!A1")', "linked", "kept", "B1+1"], report.rows.flat_map { |row| row.cells.map { |cell| cell.formula_expression || cell.value } })
    assert_equal ["'My Data'!A1", "#'My Data'!A1"], report.hyperlinks.map(&:location)
    assert_equal "Data!A1", report.hyperlinks.first.display
    assert_equal(["'My Data'!A1", "#'My Data'!A1"], report.rows.first(2).map { |row| row.cells.first.hyperlink.location })
    assert_equal(["'My Data'!$B$2", "'My Data'!$B$3"], report.data_validations.first.then { |rule| [rule.formula1, rule.formula2] })
    assert_equal ["'My Data'!$B$2>0", "A1>0"], report.conditional_formats[0].formulas
    assert_equal ["'My Data'!$B$2", nil], report.conditional_formats[1].data_bar.thresholds.map(&:value)
    assert_equal ["'My Data'!B2:B3"], report.sparkline_groups.first.sparklines.map(&:formula)
    series = report.charts.first.series
    assert_equal ["'My Data'!$B$1", "'My Data'!$A$2:$A$3", "'My Data'!$B$2:$B$3", "'My Data'!$B$2:$B$3"], [series[0].name, series[0].categories, series[0].values, series[0].bubble_sizes]
    assert_equal(["'My Data'!$B$2:$B$3"] * 2, series[0].error_bars.first.then { |bars| [bars.plus, bars.minus] })
    assert_equal ["Data! 1", "Report!$B$1:$B$2"], [series[1].name, series[1].values]
    assert_equal(["Data!A1", "'My Data'!$A$1"], report.shapes.first.then { |shape| [shape.text, shape.text_link] })
    assert_equal(["My Data", "'My Data'!A1:B3"], report.pivot_tables.first.then { |table| [table.cache.source_sheet, table.source_ref] })
    names = renamed.defined_names.to_h { |name| [name.name, name.value] }
    assert_equal({ "Total" => "'My Data'!$B$2:$B$3", "All" => "SUM('My Data'!$B$2,Report!$B$1)", "_xlnm.Print_Area" => "'My Data'!$A$1:$B$3" }, names)
    assert_same(renamed.defined_name("Total", scope: "My Data"), renamed.defined_names.find { |name| name.name == "Total" })
    assert_equal ["My Data", "Report", "My Data!Print_Area"], renamed.app_properties.titles_of_parts

    # No other text has the old name, and the way back gives the same workbook.
    assert_equal 0, renamed.inspect.scan(/(?<!My )Data!\$/).size
    assert_equal workbook.inspect.tr("'", ""), renamed.rename_sheet("My Data", "Data").inspect.tr("'", "")

    written = Xlsxrb.load(StringIO.new(Xlsxrb.write(renamed)))
    assert_equal Xlsxrb.load(StringIO.new(Xlsxrb.write(workbook))).rename_sheet("Data", "My Data"), written
  end

  test "Workbook#rename_sheet leaves what does not name the sheet as the same objects" do
    workbook = workbook_of_references
    renamed = workbook.rename_sheet(0, "New")
    assert_same workbook[0].rows, renamed[0].rows
    assert_same workbook[1].rows[2], renamed[1].rows[2]
    assert_same workbook[1].rows[0].cells[2], renamed[1].rows[0].cells[2]
    assert_same workbook[1].conditional_formats[0].formulas[1], renamed[1].conditional_formats[0].formulas[1]
    assert_same workbook[1].charts[0].series[1], renamed[1].charts[0].series[1]

    other = workbook.rename_sheet("Report", "Data 2")
    assert_same workbook[0], other[0]
    assert_equal "SUM(Data!$B$2,'Data 2'!$B$1)", other.defined_name("All").value
    assert_same workbook.defined_name("Total"), other.defined_name("Total")
  end

  test "Workbook#rename_sheet finds a sheet as Workbook#sheet does, and takes a name that Excel takes" do
    workbook = Xlsxrb.build { |b| %w[Data Report].each { |name| b.sheet(name) { |s| s.row([Xlsxrb.formula("DATA!A1")]) } } }
    [:data, "DATA", 0, -2].each { |sheet| assert_equal %w[New Report], workbook.rename_sheet(sheet, :New).sheet_names }
    assert_same workbook, workbook.rename_sheet("data", "Data")
    assert_equal(["DATA", "DATA!A1"], workbook.rename_sheet("Data", "DATA").then { |renamed| [renamed.sheet_names.first, renamed[1]["A1"].formula_expression] })

    ["None", 2, -3].each do |sheet|
      error = assert_raise(ArgumentError) { workbook.rename_sheet(sheet, "New") }
      assert_equal %(The workbook has no sheet #{sheet.inspect} to rename; it has "Data", "Report"), error.message
    end
    { "" => "non-empty", "a" * 32 => "31 characters", "a/b" => "cannot contain", "'a" => "apostrophe", "History" => "reserved" }.each do |name, message|
      error = assert_raise(ArgumentError) { workbook.rename_sheet("Data", name) }
      assert_include error.message, "The new name of a sheet is not one that Excel takes: "
      assert_include error.message, message
    end
    error = assert_raise(ArgumentError) { workbook.rename_sheet("Data", "REPORT") }
    assert_equal 'The workbook has another sheet with the name "Report", which is "REPORT" for Excel', error.message
  end

  test "Workbook#rename_sheet does not take nil for a sheet or for a name" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    workbook = Xlsxrb.build { |b| b.sheet("Data") { |s| s.row([1]) } }
    assert_include assert_raise(ArgumentError) { workbook.rename_sheet(nil, "New") }.message, "The workbook has no sheet nil to rename"
    assert_include assert_raise(ArgumentError) { workbook.rename_sheet("Data", nil) }.message, "non-empty"
  end

  test "Workbook#rename_sheet renames the sheet of the exact name if two are the same for Excel" do
    sheets = %w[data Data].map { |name| Xlsxrb::Elements::Worksheet.new(name: name) }
    names = ["data!$A$1", "Data!$A$1", "DATA!$A$1"].each_with_index.map { |value, index| Xlsxrb::Elements::DefinedName.new(name: "N#{index}", value: value) }
    renamed = Xlsxrb::Elements::Workbook.new(sheets: sheets, defined_names: names).rename_sheet("Data", "New")
    assert_equal %w[data New], renamed.sheet_names
    assert_equal ["data!$A$1", "New!$A$1", "DATA!$A$1"], renamed.defined_names.map(&:value)
  end

  test "Workbook#rename_sheet keeps the sheets of other workbooks, and what a loaded workbook has beside its attributes" do
    workbook = Xlsxrb::Elements::Workbook.new(
      sheets: [Xlsxrb::Elements::Worksheet.new(name: "Data", rows: [Xlsxrb::Elements::Row.new(index: 0, cells: [Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, formula: "[1]Data!A1+Data!A2")])], unmapped_data: { a: 1 })],
      unmapped_data: { external_links: ["<externalLink/>"] }
    )
    renamed = workbook.rename_sheet("Data", "New")
    assert_equal "[1]Data!A1+New!A2", renamed[0]["A1"].formula_expression
    assert_equal [workbook.unmapped_data, { a: 1 }], [renamed.unmapped_data, renamed[0].unmapped_data]
  end

  # The errors of a workbook that are about a reference to the sheet +name+, as [message without its end, place].
  def missing_sheet_errors(workbook, name)
    ending = " refers to the sheet #{name.inspect}, which the workbook does not have"
    workbook.errors.select { |error| error.message.end_with?(ending) }.map do |error|
      [error.message.delete_suffix(ending), error.sheet_index, error.sheet_name, error.row_index, error.column_index].compact
    end
  end

  test "Workbook#errors has an error for each place that refers to a sheet the workbook does not have" do
    workbook = workbook_of_references
    assert_equal [], workbook.errors

    alone = workbook.with(sheets: [workbook[1]])
    on_report = ["a link", "a data validation", "a conditional format", "a series of a chart", "a pivot table", "a sparkline", "the text of a shape"]
    assert_equal [['the defined name "All"'], *on_report.map { |place| [place, 0, "Report"] }].sort, missing_sheet_errors(alone, "Data").map { |place, *at| [place, *at.first(2)] }.sort
    assert_equal 1, missing_sheet_errors(alone, "data").size
    assert_equal ["the formula", 0, "Report", 0, 1], missing_sheet_errors(alone, "data").first
    assert_equal alone.errors.size, missing_sheet_errors(alone, "Data").size + 1
    assert_false alone.valid?
    assert_equal 'Sheet "Report" (index 0): row 0, column 1: the formula refers to the sheet "data", which the workbook does not have', alone.errors.find(&:row_index).to_s
  end

  test "Workbook#errors reports the references that a sheet with another name leaves behind, and rename_sheet leaves none" do
    workbook = workbook_of_references
    data, report = workbook.sheets
    left = workbook.with(sheets: [data.with(name: "New"), report])
    assert_equal [["a formula of a table", 0, "New"], ['the defined name "All"'], ['the defined name "Total"']], missing_sheet_errors(left, "Data").reject { |_, index| index == 1 }.sort
    assert_equal [], workbook.rename_sheet("Data", "New").errors
    assert_equal [], workbook.rename_sheet("Data", "DATA").errors
  end

  test "Workbook#errors reports a sheet once for a place that names it several times, and each sheet of a run" do
    build = ->(*formulas) { Xlsxrb.build { |b| b.sheet("Data") { |s| formulas.each { |formula| s.row([Xlsxrb.formula(formula)]) } } } }
    assert_equal [["the formula", 0, "Data", 0, 0], ["the formula", 0, "Data", 1, 0]], missing_sheet_errors(build.call("Nope!A1+SUM(Nope!B1:B2)", "Nope!A1"), "Nope")
    { "SUM(Data:Nope!A1)" => ["Nope"], "SUM('Nope:Data'!A1)" => ["Nope"], "SUM(A:B!A1)" => %w[A B], "Nope!A1+Other!A1" => %w[Nope Other], "'O''Brien'!A1" => ["O'Brien"], "Nope!Total" => ["Nope"] }.each do |formula, missing|
      assert_equal(missing.map { |name| %(the formula refers to the sheet #{name.inspect}, which the workbook does not have) }, build.call(formula).errors.map(&:message), formula)
    end
  end

  test "Workbook#errors does not report what refers to no sheet of the workbook" do
    formulas = ["data!A1", "DATA!A1", "'Data'!A1", '"Nope!A1"', 'INDIRECT("Nope!A1")', "Table1[Nope!x]", "Table1[[#This Row],[Nope!]]", "IF(A1,#REF!,0)", "[Book.xlsx]Nope!A1", "'[Book.xlsx]Nope'!A1",
                "SUM([Book.xlsx]Nope:Other!A1)", "Total+Table1[Qty]", "'Hello!'!A1"]
    workbook = Xlsxrb.build do |b|
      b.sheet("Data") do |s|
        formulas.each { |formula| s.row([Xlsxrb.formula(formula)]) }
        s.row(["Nope!A1"])
        s.hyperlink("A1", location: "Total")
        s.chart(type: :bar, series: [{ name: "Q1! results", values: "Data!$A$1:$A$2" }])
      end
      b.sheet("Hello!") { |s| s.row([1]) }
      b.defined_name("Total", "Data!$A$1")
    end
    assert_equal [], workbook.errors

    # A file that is read names another workbook by a number, for which this one has no link.
    numbered = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, formula: "[1]Nope:Other!A1+[0]!Total+#REF!A1")
    errors = Xlsxrb::Elements::Workbook.new(sheets: [Xlsxrb::Elements::Worksheet.new(name: "Data", rows: [Xlsxrb::Elements::Row.new(index: 0, cells: [numbered])])]).errors
    assert_equal([], errors.map(&:message).grep(/does not have/))
  end

  test "Workbook#errors reports the sheet that a defined name has as its scope once" do
    workbook = Xlsxrb::Elements::Workbook.new(sheets: [Xlsxrb::Elements::Worksheet.new(name: "Data")], defined_names: [Xlsxrb::Elements::DefinedName.new(name: "Total", value: "Data!$A$1", local_sheet_name: "Nope")])
    assert_equal ['defined name "Total" references unknown scope sheet "Nope"'], workbook.errors.map(&:message)
    given = Xlsxrb::Elements::Workbook.new(sheets: workbook.sheets, defined_names: workbook.defined_names, errors: [])
    assert_true given.valid?
  end

  test "Workbook#with keeps local names and the active sheet on their sheets" do
    local = ->(name, id) { { name: name, value: "'A'!$A$1", local_sheet_id: id } }
    sheets = %w[A B C].map { |name| Xlsxrb::Elements::Worksheet.new(name: name, print_area: ("A1:B2" if name == "B")) }
    book = Xlsxrb::Elements::Workbook.new(
      sheets: sheets, workbook_view: { active_sheet_index: 1, first_sheet_index: 2, tab_ratio: 500 },
      defined_names: [local["a", 0], local["b", 1], local["c", 2], local["none", nil], local["out", 7], local["next", 3], local["below", -1], { name: "_xlnm.Print_Area", value: "'B'!$A$1:$B$2", local_sheet_id: 1, hidden: true }]
    )
    a, b, c = sheets
    extra = Xlsxrb::Elements::Worksheet.new(name: "N")
    summary = lambda do |changed|
      ids = changed.defined_names.to_h { |name| [name.name.delete_prefix("_xlnm."), name.local_sheet_id] }
      [changed.active_sheet_index, changed.workbook_view.first_sheet_index, ids]
    end
    outside = { "none" => nil, "out" => 7, "next" => 3, "below" => -1 }
    {
      sheets => [1, 2, { "a" => 0, "b" => 1, "c" => 2, **outside, "Print_Area" => 1 }],
      [c, b, a] => [1, 0, { "a" => 2, "b" => 1, "c" => 0, **outside, "Print_Area" => 1 }],
      [b, c] => [0, 1, { "b" => 0, "c" => 1, **outside, "Print_Area" => 0 }],
      [extra, a, b, c] => [2, 3, { "a" => 1, "b" => 2, "c" => 3, **outside, "Print_Area" => 2 }],
      [a, c] => [nil, 1, { "a" => 0, "c" => 1, **outside }],
      [a] => [nil, nil, { "a" => 0, **outside }],
      # A sheet with a new name in the place of an old one is the old one renamed.
      [a, b.with(name: "Bee"), c] => [1, 2, { "a" => 0, "b" => 1, "c" => 2, **outside, "Print_Area" => 1 }],
      [a, b.with(print_area: nil), c] => [1, 2, { "a" => 0, "b" => 1, "c" => 2, **outside }]
    }.each { |new_sheets, expected| assert_equal(expected, summary.call(book.with(sheets: new_sheets)), new_sheets.map(&:name).inspect) }

    moved = book.with(sheets: [b, a])
    assert_equal([500, true], [moved.workbook_view.tab_ratio, moved.defined_names.last.hidden?])
    assert_equal("'Bee'!$A$1:$B$2", book.with(sheets: [a, b.with(name: "Bee"), c]).defined_names.last.value)
    given = book.with(sheets: [b, a], defined_names: [local["x", 1]], workbook_view: { active_sheet_index: 1 })
    assert_equal([1, nil, { "x" => 1 }], summary.call(given))
    # An index that is no sheet of the workbook is kept for errors to report.
    [-1, 3, 7].each do |index|
      beyond = book.with(workbook_view: { active_sheet_index: index, first_sheet_index: 0 }).with(sheets: [b, a])
      assert_equal([index, 1], [beyond.active_sheet_index, beyond.first_sheet_index])
    end
  end

  test "Workbook#errors reports options of another type than the builders take" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    book = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.row(["a", 1])
        s.row([2, 3])
        s.table("A1:A2", name: "tab_a", columns: ["a"])
        s.conditional_format("B1", type: :top10, rank: 1, font: { bold: true })
        s.data_validation("B2", type: :whole, operator: :equal, formula1: 1)
        s.comment("B1", Xlsxrb::Elements::RichText.new(runs: [{ text: "note" }]))
        s.hyperlink("B2", "https://example.com")
        s.ignored_error("B1", number_stored_as_text: true)
        s.protected_range("range", "B1")
        s.sheet_protection(sheet: true)
        s.sort_state("A1:B2")
        s.threaded_comment("A2", "text", author: "x")
        s.image("\x89PNG\r\n\x1A\n".b, extension: :png)
        s.shape(preset: :rect)
        s.chart(type: :bar, bar_direction: :column, gap_width: 50, series: [{ values: "S!$B$1:$B$2" }])
      end
    end
    assert_equal([], book.errors)
    sheet = book.sheet(0)
    {
      { conditional_formats: { rank: -1 } } => "conditional_format rank: takes an Integer in 0..4294967295, got -1",
      { data_validations: { allow_blank: "yes" } } => 'data_validation allow_blank: takes true or false, got "yes"',
      { tables: { data_cell_style: 1 } } => "table data_cell_style: takes a String or a Symbol, got 1",
      { tables: { ref: nil } } => 'table "tab_a" has no ref',
      { comments: { visible: "no" } } => 'comment visible: takes true or false, got "no"',
      { comments: { ref: nil } } => "a comment has no ref",
      { ignored_errors: { formula: 0 } } => "ignored_error formula: takes true or false, got 0",
      { protected_ranges: { hash_value: "x" } } => 'protected_range hash_value: takes a String in Base64, got "x"',
      { threaded_comments: { resolved: 1 } } => "threaded_comment resolved: takes true or false, got 1",
      { images: { rotation: "x" } } => 'image rotation: takes a finite number, got "x"',
      { images: { data: nil } } => "an image has no data",
      { images: { width_emu: -1, height_emu: 5 } } => "Invalid image width_emu: -1 (expected non-negative Integer)",
      { shapes: { name: 7 } } => "shape name: takes a String, got 7",
      { shapes: { height_emu: "9", width_emu: 5 } } => 'Invalid shape height_emu: "9" (expected non-negative Integer)',
      { charts: { gap_width: "x" } } => 'chart gap_width: takes an Integer in 0..4294967295, got "x"'
    }.each do |change, message|
      name, attributes = change.first
      part = sheet.public_send(name).first
      part = loaded_with(part, **attributes)
      assert_equal([message], book.with(sheets: [sheet.with(name => [part])]).errors.map(&:message))
    end
    changed = { sheet_protection: loaded_with(sheet.sheet_protection, allow_sort: 1), sort_state: loaded_with(sheet.sort_state, case_sensitive: 1), hyperlinks: { "B2" => loaded_object(Xlsxrb::Elements::Hyperlink, url: 5) } }
    messages = changed.map { |name, part| book.with(sheets: [sheet.with(name => part)]).errors.map(&:message) }
    assert_equal([["sheet_protection allow_sort: takes true or false, got 1"], ["sort_state case_sensitive: takes true or false, got 1"], ["hyperlink url: takes a String or a Symbol, got 5"]], messages)
  end

  test "Workbook#errors reports custom properties whose names differ only by letter case" do
    workbook = Xlsxrb::Elements::Workbook.new(sheets: [Xlsxrb::Elements::Worksheet.new(name: "S")], custom_properties: { "Owner" => { value: 1 }, "OWNER" => { value: 2 }, "Due" => { value: 3 } })
    clashes = workbook.errors.select { |error| error.message.include?("letter case") }
    assert_equal([[Xlsxrb::Elements::ValidationError, 'custom property names differ only by letter case: "Owner", "OWNER"']], clashes.map { |error| [error.class, error.message] })
  end

  test "Workbook.new preserves false boolean values in Hash and Array custom_properties" do
    wb_hash_sym = Xlsxrb::Elements::Workbook.new(custom_properties: { "Flag" => { value: false, type: :boolean } })
    assert_equal(false, wb_hash_sym.custom_properties["Flag"].value)
    assert_equal(:boolean, wb_hash_sym.custom_properties["Flag"].type)

    wb_hash_str = Xlsxrb::Elements::Workbook.new(
      custom_properties: {
        "Flag" => { "value" => false, "type" => :boolean },
        "Str" => { "value" => "ok", "type" => :string }
      }
    )
    assert_equal(false, wb_hash_str.custom_properties["Flag"].value)
    assert_equal("ok", wb_hash_str.custom_properties["Str"].value)

    wb_arr_sym = Xlsxrb::Elements::Workbook.new(custom_properties: [{ name: "Flag", value: false, type: :boolean }])
    assert_equal(false, wb_arr_sym.custom_properties["Flag"].value)

    wb_arr_str = Xlsxrb::Elements::Workbook.new(
      custom_properties: [
        { "name" => "Flag", "value" => false, "type" => :boolean },
        { "name" => "Str", "value" => "ok", "type" => :string }
      ]
    )
    assert_equal(false, wb_arr_str.custom_properties["Flag"].value)
    assert_equal("ok", wb_arr_str.custom_properties["Str"].value)

    wb_prot = Xlsxrb::Elements::WorkbookProtection.new(
      workbook_password_character_set: "ISO-8859-1",
      revisions_password_character_set: "UTF-8"
    )
    assert_equal("ISO-8859-1", wb_prot.workbook_password_character_set)
    assert_equal("UTF-8", wb_prot.revisions_password_character_set)

    custom_linked = Xlsxrb::Elements::CustomProperty.new(
      name: "BookmarkProp",
      value: "Val",
      type: :string,
      link_target: "Sheet1!$A$1"
    )
    assert_equal("Sheet1!$A$1", custom_linked.link_target)

    wb_hash_link = Xlsxrb::Elements::Workbook.new(
      custom_properties: {
        "LinkedHash" => { value: "v1", type: :string, link_target: "S!$A$1" },
        "LinkedStr" => { "value" => "v2", "type" => :string, "link_target" => "S!$B$1" }
      }
    )
    assert_equal("S!$A$1", wb_hash_link.custom_properties["LinkedHash"].link_target)
    assert_equal("S!$B$1", wb_hash_link.custom_properties["LinkedStr"].link_target)

    wb_arr_link = Xlsxrb::Elements::Workbook.new(
      custom_properties: [
        { name: "LinkedArr", value: "v3", type: :string, link_target: "S!$C$1" },
        { "name" => "LinkedArrStr", "value" => "v4", "type" => :string, "link_target" => "S!$D$1" }
      ]
    )
    assert_equal("S!$C$1", wb_arr_link.custom_properties["LinkedArr"].link_target)
    assert_equal("S!$D$1", wb_arr_link.custom_properties["LinkedArrStr"].link_target)
  end

  test "CoordinateAccess#[] handles lowercase/symbol refs and [non_int_row, col], and rejects invalid and single-integer args" do
    c0 = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "A1")
    c1 = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 1, value: "B1")
    ws = Xlsxrb::Elements::Worksheet.new(name: "Coords", rows: [Xlsxrb::Elements::Row.new(index: 0, cells: [c0, c1])])

    quiet = capture_stderr_elements do
      assert_equal(c0, ws["A1"])
      assert_equal(c0, ws["a1"])
      assert_equal(c0, ws[:a1])
      assert_equal(c0, ws[0, 0])
      assert_equal(c1, ws[0, "B"])
      assert_nil(ws["Z99"])
      assert_nil(ws[1, 0])

      rejected = {
        [0] => "Worksheet#[] takes a cell reference or a row and a column; use row_at(0) for a row",
        [7] => "Worksheet#[] takes a cell reference or a row and a column; use row_at(7) for a row",
        [0, nil] => "Worksheet#[] takes a cell reference or a row and a column; use row_at(0) for a row",
        ["invalid"] => 'Invalid cell reference "invalid" in Worksheet#[]',
        [:a] => "Invalid cell reference :a in Worksheet#[]",
        [""] => 'Invalid cell reference "" in Worksheet#[]',
        [-1] => "Worksheet#[] takes a cell reference or a row and a column; use row_at(-1) for a row"
      }
      rejected.delete([0, nil]) if defined?(RBS::Test)
      rejected.each do |args, message|
        error = assert_raises(ArgumentError, args.inspect) { ws[*args] }
        assert_equal(message, error.message)
      end
      # A column that is not an Integer is the column's to reject, as in Row#cell_at.
      assert_equal('Invalid column letter: "-1"; pass an Integer for a column index', assert_raises(ArgumentError) { ws[0, "-1"] }.message)
      assert_equal('Invalid column letter: "-1"; pass an Integer for a column index', assert_raises(ArgumentError) { ws[-1, "-1"] }.message)
      assert_equal("Invalid column letter: 0..1", assert_raises(ArgumentError) { ws[0, 0..1] }.message) unless defined?(RBS::Test)
    end
    assert_equal("", quiet)
  end

  test "CoordinateAccess#[] raises for a row that is not an Integer beside a column" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "Hello")
    ws = Xlsxrb::Elements::Worksheet.new(name: "Coords", rows: [Xlsxrb::Elements::Row.new(index: 0, cells: [cell])])
    [["A", 0], [:A1, "A"], ["0", 0], ["0", -1], [nil, 0], [0..1, 0], [0.0, 0]].each do |row, column|
      message = "Worksheet#[] takes an Integer row index with a column, got #{row.inspect}"
      assert_equal(message, assert_raises(ArgumentError, row.inspect) { ws[row, column] }.message)
    end
    assert_equal([cell, cell, nil, cell, cell], [ws[0, 0], ws[-1, "A"], ws[7, 0], ws["A1"], ws["A1", nil]])
  end

  test "CoordinateAccess#[] ignores the markers of an absolute reference, as Xlsxrb.parse_ref does" do
    a1 = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "A1")
    ab2 = Xlsxrb::Elements::Cell.new(row_index: 1, column_index: 27, value: "AB2")
    ws = Xlsxrb::Elements::Worksheet.new(
      name: "Coords",
      rows: [Xlsxrb::Elements::Row.new(index: 0, cells: [a1]), Xlsxrb::Elements::Row.new(index: 1, cells: [ab2])]
    )

    ["$A$1", "$A1", "A$1", "$a$1", :"$A$1", :"a$1"].each { |ref| assert_same(a1, ws[ref], ref.inspect) }
    ["$AB$2", "$ab2", "AB$2", :"$AB$2"].each { |ref| assert_same(ab2, ws[ref], ref.inspect) }
    # A reference to a cell that the sheet does not hold is nil with the markers as without them.
    ["$B$1", "$A$3", "$XFD$1048576"].each { |ref| assert_nil(ws[ref], ref) }

    ["$$A1", "$A$$1", "A1$", "$A$", "$1", "$", "$A$0", "$A$1:$B$2", "Coords!$A$1", "$A$1\n", " $A$1", "$A $1"].each do |ref|
      error = assert_raises(ArgumentError, ref.inspect) { ws[ref] }
      assert_equal("Invalid cell reference #{ref.inspect} in Worksheet#[]", error.message)
    end
    # The marker belongs to a reference: a column given beside a row is the row's to take or reject.
    assert_equal('Invalid column letter: "$A"', assert_raises(ArgumentError) { ws[0, "$A"] }.message)

    # Outside the signature, which RBS runtime checks reject first: a value is read by its to_s, as before.
    unless defined?(RBS::Test)
      assert_equal("Invalid cell reference 1.5 in Worksheet#[]", assert_raises(ArgumentError) { ws[1.5] }.message)
      assert_same(a1, ws[Class.new { def to_s = "$a$1" }.new])
    end
  end

  test "CoordinateAccess#[] counts a negative row index and a negative column index from the end" do
    cell = ->(row, column) { Xlsxrb::Elements::Cell.new(row_index: row, column_index: column, value: "#{row}:#{column}") }
    row = ->(index, columns) { Xlsxrb::Elements::Row.new(index: index, cells: columns.map { |column| cell.call(index, column) }) }
    # Rows 1, 2, and 5, given out of order; row 2 has no cell.
    ws = Xlsxrb::Elements::Worksheet.new(name: "S", rows: [row.call(5, [1, 3]), row.call(1, [0, 2]), row.call(2, [])])
    value = ->(*at) { ws[*at]&.value }

    # The row index is relative to one past the last row index that has a row.
    assert_equal("5:1", value.call(-1, 1))
    assert_equal("5:3", value.call(-1, "D"))
    assert_equal("1:0", value.call(-5, 0))
    assert_equal("1:2", value.call(-5, :C))
    # A row index that the count reaches may have no row, or a row without the cell.
    assert_nil(value.call(-2, 0))
    assert_nil(value.call(-4, 0))
    assert_nil(value.call(-1, 0))
    # Index 0 has no row here, and an index before it has none in any sheet.
    assert_nil(value.call(-6, 0))
    assert_nil(value.call(-7, 0))
    assert_nil(value.call(-1_048_577, 0))

    # The column index is relative to one past the column index of the last cell of the row.
    assert_equal("5:3", value.call(5, -1))
    assert_equal("5:1", value.call(5, -3))
    assert_nil(value.call(5, -2))
    assert_nil(value.call(5, -4))
    assert_nil(value.call(5, -5))
    assert_equal("1:2", value.call(1, -1))
    assert_equal("1:0", value.call(1, -3))
    assert_nil(value.call(1, -4))
    assert_nil(value.call(2, -1))
    assert_nil(value.call(0, -1))

    # Both at once: the last cell of the last row.
    assert_equal("5:3", value.call(-1, -1))
    assert_equal("1:2", value.call(-5, -1))
    assert_nil(value.call(-4, -1))
    assert_nil(value.call(-6, -1))

    # A sheet without rows has no last row.
    empty = Xlsxrb::Elements::Worksheet.new(name: "Empty")
    assert_nil(empty[-1, 0])
    assert_nil(empty[-1, -1])
    assert_nil(empty[0, -1])

    # A row that is held with an index below 0, which is not valid, is not reached by counting from the end.
    invalid = Xlsxrb::Elements::Worksheet.new(name: "Invalid", rows: [row.call(-1, [0]), row.call(0, [0])])
    assert_equal("0:0", invalid[-1, 0].value)
    assert_nil(invalid[-2, 0])
    assert_nil(invalid[-3, 0])
  end

  test "Row#[] supports letter/symbol ranges, keeps the positions of a sparse row, and counts a negative index from the end" do
    c0 = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "A")
    c1 = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 1, value: "B")
    c2 = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 2, value: "C")
    dense_row = Xlsxrb::Elements::Row.new(index: 0, cells: [c0, c1, c2])

    quiet = capture_stderr_elements do
      assert_equal([c0, c1, c2], dense_row["A".."C"])
      assert_equal([c0, c1], dense_row["A"..."C"])
      assert_equal([c0, c1, c2], dense_row[:A..:C])
      assert_equal([c1, c2], dense_row["B"..])
      assert_equal([c0, c1], dense_row[.."B"])
    end
    assert_equal("", quiet)

    sparse_row = Xlsxrb::Elements::Row.new(index: 0, cells: [c0, Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 3, value: "D")])
    assert_equal("", capture_stderr_elements { assert_equal([c0, nil, nil, sparse_row["D"]], sparse_row["A".."D"]) })

    assert_equal(c0, sparse_row[0])
    assert_nil(sparse_row[1])
    # A negative index is relative to one past the column index of the last cell: columns 0 and 3 here.
    assert_same(sparse_row["D"], sparse_row[-1])
    assert_nil(sparse_row[-2])
    assert_nil(sparse_row[-3])
    assert_same(c0, sparse_row[-4])
    assert_nil(sparse_row[-5])
    assert_nil(sparse_row[-16_384])
    assert_equal([c2, c1, c0, nil], [-1, -2, -3, -4].map { |index| dense_row[index] })
    # The cells are looked at by their column, in whatever order the row holds them.
    unordered = Xlsxrb::Elements::Row.new(index: 0, cells: [c2, c0])
    assert_equal([c2, nil, c0, nil], [-1, -2, -3, -4].map { |index| unordered[index] })
    assert_nil(Xlsxrb::Elements::Row.new(index: 0, cells: [])[-1])
    assert_same(c0, Xlsxrb::Elements::Row.new(index: 0, cells: [c0])[-1])
    # A cell that is held with a column index below 0, which is not valid, is not reached by counting from the end.
    invalid = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: -1, value: "?")
    with_invalid = Xlsxrb::Elements::Row.new(index: 0, cells: [invalid, c0, c1])
    assert_equal([c1, c0, nil, nil], [-1, -2, -3, -4].map { |index| with_invalid[index] })
    assert_nil(Xlsxrb::Elements::Row.new(index: 0, cells: [invalid])[-1])

    assert_raise(ArgumentError) { Xlsxrb.parse_ref("not_a_ref") }
    assert_raise(ArgumentError) { Xlsxrb.parse_ref(nil) } unless defined?(RBS::Test)
  end

  test "Cell#typed_value coerces date, datetime, and time cells and Row#values(type_cast: true) reuses it" do
    date_cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 44_927, number_format: "yyyy-mm-dd")
    dt_cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 1, value: 44_927.5, number_format: "yyyy-mm-dd hh:mm:ss")
    time_cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 2, value: 0.5, number_format: "hh:mm:ss")
    d1904_cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 3, value: 43_465, number_format: "yyyy-mm-dd", date1904: true)
    num_cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 4, value: 42.5, number_format: "#,##0.00")
    str_cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 5, value: "text", number_format: "yyyy-mm-dd")
    bad_serial = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 6, value: -100_000_000, number_format: "yyyy-mm-dd")

    assert_equal(Date.new(2023, 1, 1), date_cell.typed_value)
    assert_equal(Time.utc(2023, 1, 1, 12, 0, 0), dt_cell.typed_value)
    assert_equal(Time.utc(1899, 12, 31, 12, 0, 0), time_cell.typed_value)
    assert_equal(Date.new(2023, 1, 1), d1904_cell.typed_value)
    assert_equal(42.5, num_cell.typed_value)
    assert_equal("text", str_cell.typed_value)
    assert_equal(-100_000_000, bad_serial.typed_value)

    row = Xlsxrb::Elements::Row.new(index: 0, cells: [date_cell, num_cell, str_cell])
    assert_equal([44_927, nil, nil, nil, 42.5, "text"], row.values)
    assert_equal([Date.new(2023, 1, 1), nil, nil, nil, 42.5, "text"], row.values(type_cast: true))
  end

  test "Cell.validate enforces 32,767 UTF-16 code unit limit and Workbook.validate aggregates invalid child sheet errors" do
    # Exact boundary: 32,767 ASCII chars valid, 32,768 invalid
    valid_ascii = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "a" * 32_767)
    assert_true(valid_ascii.valid?)

    over_ascii = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "a" * 32_768)
    assert_false(over_ascii.valid?)
    assert_true(over_ascii.errors.map(&:to_s).any? { |e| e.include?("32,767") && e.include?("32768") })

    # 3-byte UTF-8 char (1 UTF-16 code unit each) above 32,767 bytes but <= 32,767 UTF-16 units is valid
    valid_utf8 = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "あ" * 11_000)
    assert_true(valid_utf8.valid?)

    # 4-byte emoji (2 UTF-16 code units each) * 16,384 = 32,768 UTF-16 code units is invalid
    over_emoji = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "😀" * 16_384)
    assert_false(over_emoji.valid?)

    # Workbook aggregates child sheet errors
    invalid_ws = Xlsxrb::Elements::Worksheet.new(name: "")
    assert_false(invalid_ws.valid?)
    wb = Xlsxrb::Elements::Workbook.new(sheets: [invalid_ws])
    assert_false(wb.valid?)
    assert_true(wb.errors.map(&:to_s).any? { |e| e.include?("Sheet \"\" (index 0):") })
  end

  test "Cell#to_h returns all cell attributes and round-trips through Cell.new" do
    formula = Xlsxrb::Elements::Formula.new(expression: "SUM(A1:A2)", cached_value: 3)
    hyperlink = Xlsxrb::Elements::Hyperlink.new(url: "https://example.com", display: "Example")
    comment = Xlsxrb::Elements::Comment.new(ref: "B3", text: "Note", author: "Alice")
    tc = Xlsxrb::Elements::ThreadedComment.new(ref: "B3", text: "Reply", author: "Bob")
    cell = Xlsxrb::Elements::Cell.new(
      row_index: 2,
      column_index: 1,
      value: 42,
      formula: formula,
      style_index: 3,
      unmapped_data: { extra: "1" },
      hyperlink: hyperlink,
      comment: comment,
      raw_value: "42",
      number_format: "0.00",
      date1904: true,
      threaded_comments: [tc]
    )

    h = cell.to_h
    assert_equal(
      %i[row_index column_index value formula style_index hyperlink comment raw_value number_format date1904 threaded_comments],
      h.keys
    )
    assert_equal(true, h[:date1904])
    refute_includes(h.keys, :errors)
    refute_includes(h.keys, :unmapped_data)
    assert_equal(cell.with(unmapped_data: {}), Xlsxrb::Elements::Cell.new(**h))

    err_init = assert_raise(ArgumentError) { Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, format_code: "0.00") }
    assert_include(err_init.message, ":number_format")
    err_with = assert_raise(ArgumentError) { cell.with(format_code: "0.00") }
    assert_include(err_with.message, ":number_format")

    # Fast-created cell loaded from XLSX also round-trips via to_h
    bytes = Xlsxrb.write { |w| w.sheet("S") { |s| s.row(["hello", 123]) } }
    loaded_ws = Xlsxrb.load(StringIO.new(bytes)).sheet(0)
    loaded_cell = loaded_ws["B1"]
    assert_equal(loaded_cell, Xlsxrb::Elements::Cell.new(**loaded_cell.to_h))
    assert_equal(false, loaded_cell.to_h[:date1904])

    # Row#to_h, Column#to_h, and Worksheet#to_h omit internal :errors and :unmapped_data.
    row_h = loaded_ws.row_at(0).to_h
    refute_includes(row_h.keys, :errors)
    refute_includes(row_h.keys, :unmapped_data)
    assert_equal(0, row_h[:index])

    ws_h = loaded_ws.to_h
    refute_includes(ws_h.keys, :errors)
    refute_includes(ws_h.keys, :unmapped_data)
    assert_equal("S", ws_h[:name])
  end

  test "Workbook#sheet counts a negative Integer index from the end among the sheets" do
    ws = Xlsxrb::Elements::Worksheet.new(name: "First")
    wb = Xlsxrb::Elements::Workbook.new(sheets: [ws])

    assert_equal(ws, wb.sheet(0))
    assert_nil(wb.sheet(1))
    assert_equal(ws, wb.sheet("First"))
    assert_equal(ws, wb.sheet(:First))
    assert_same(ws, wb.sheet(-1))
    assert_same(ws, wb[-1])
    assert_nil(wb.sheet(-2))
    assert_nil(wb[-2])
    assert_nil(Xlsxrb::Elements::Workbook.new(sheets: []).sheet(-1))
  end

  test "Elements::Chart and Elements::Shape omit removed anchor, from, and to attributes" do
    chart = Xlsxrb::Elements::Chart.new(type: :bar, from_column: 0, from_row: 0)
    shape = Xlsxrb::Elements::Shape.new(preset: :rect, from_column: 1, from_row: 2)

    %i[anchor from to].each do |attr|
      assert_false(chart.respond_to?(attr), "Chart should not respond to #{attr}")
      assert_false(shape.respond_to?(attr), "Shape should not respond to #{attr}")
      assert_false(chart.to_h.key?(attr), "Chart#to_h should omit #{attr}")
      assert_false(shape.to_h.key?(attr), "Shape#to_h should omit #{attr}")
    end
  end

  test "Xlsxrb.build and supported Formula cached values do not warn" do
    no_warn = capture_stderr_elements do
      wb = Xlsxrb.build do |b|
        b.sheet("S1") { |s| s.row([1]) }
      end
      assert_equal(1, wb.sheets.size)
    end
    assert_equal("", no_warn)

    quiet_formula_err = capture_stderr_elements do
      Xlsxrb::Elements::Formula.new(expression: "TODAY()", cached_value: Date.new(2026, 1, 1))
      Xlsxrb::Elements::Formula.new(expression: "NOW()", cached_value: Time.utc(2026, 1, 1, 12, 0, 0))
    end
    assert_equal("", quiet_formula_err)

    assert_raise(ArgumentError) { Xlsxrb::Elements::Formula.new(expression: "A1", cached_value: Object.new) }

    time_like = Data.define(:year, :month, :day, :hour, :min_val, :sec, :utc_offset) do
      def min = min_val

      def is_a?(klass)
        klass == Time || super
      end
    end.new(2026, 1, 15, 12, 0, 0, 0)

    assert_true(Xlsxrb::Elements::Cell.valid_value?(Date.new(2026, 1, 15)))
    assert_true(Xlsxrb::Elements::Cell.valid_value?(Time.utc(2026, 1, 15)))
    assert_true(Xlsxrb::Elements::Cell.valid_value?(time_like))
    assert_false(Xlsxrb::Elements::Cell.valid_value?(Object.new))
    assert_true(Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: time_like).valid?)
  end

  test "Workbook, Row, Column, and Image are frozen ValueObjects rather than Data subclasses" do
    ws = Xlsxrb::Elements::Worksheet.new(name: "S1")
    wb = Xlsxrb::Elements::Workbook.new(sheets: [ws])
    assert_predicate(wb, :frozen?)
    refute_kind_of(Data, wb)
    assert_same(wb, wb.with)
    assert_equal(wb, Xlsxrb::Elements::Workbook.new(sheets: [ws]))
    assert_equal(wb.hash, Xlsxrb::Elements::Workbook.new(sheets: [ws]).hash)
    assert_equal({ sheets: [ws] }, wb.deconstruct_keys([:sheets]))
    assert_match(/\A#<Xlsxrb::Elements::Workbook /, wb.inspect)

    row = Xlsxrb::Elements::Row.new(index: 0, height: 18, hidden: true)
    assert_predicate(row, :frozen?)
    refute_kind_of(Data, row)
    assert_true(row.hidden?)
    refute_respond_to(row, :hidden)
    assert_same(row, row.with)
    assert_equal(20, row.with(height: 20).height)
    assert_match(/\A#<Xlsxrb::Elements::Row /, row.inspect)

    col = Xlsxrb::Elements::Column.new(index: 0, width: 15, hidden: true, custom_width: true, best_fit: true, collapsed: true)
    assert_predicate(col, :frozen?)
    refute_kind_of(Data, col)
    assert_true(col.hidden?)
    assert_true(col.custom_width?)
    assert_true(col.best_fit?)
    assert_true(col.collapsed?)
    refute_respond_to(col, :hidden)
    refute_respond_to(col, :custom_width)
    refute_respond_to(col, :best_fit)
    refute_respond_to(col, :collapsed)
    assert_same(col, col.with)
    assert_equal(22, col.with(width: 22).width)
    assert_equal(9, col.to_h.size)
    refute_includes(col.to_h.keys, :errors)
    refute_includes(col.to_h.keys, :unmapped_data)

    img = Xlsxrb::Elements::Image.new(filename: "pic.png", data: "PNG", hidden: true, no_change_aspect: true, no_crop: true, published: true)
    assert_predicate(img, :frozen?)
    refute_kind_of(Data, img)
    assert_true(img.hidden?)
    assert_true(img.no_change_aspect?)
    assert_true(img.no_crop?)
    assert_true(img.published?)
    assert_true(img.locks_with_sheet?)
    assert_true(img.prints_with_sheet?)
    refute_respond_to(img, :hidden)
    refute_respond_to(img, :no_change_aspect)
    refute_respond_to(img, :no_crop)
    refute_respond_to(img, :locks_with_sheet)
    refute_respond_to(img, :prints_with_sheet)
    refute_respond_to(img, :published)
    assert_same(img, img.with)
    assert_equal("renamed.png", img.with(filename: "renamed.png").filename)
    assert_equal(img, img.class.new(**img.to_h))
    assert_empty(img.to_h.select { |_, value| value.nil? })
  end

  test "all MetadataRecord classes are frozen non-Data value objects supporting ValueObject and to_h contracts" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    bool_attrs = %i[blank custom_filters_and hide_drop_down totals_row_shown pt no_line].freeze
    float_attrs = %i[header footer tab_color_tint tint manual_max manual_min line_weight x_split y_split default_row_height default_column_width base_column_width width height].freeze
    int_attrs = %i[
      document_security active_sheet_index first_sheet_index tab_ratio spin_count revisions_spin_count
      paper_size scale fit_to_width fit_to_height first_page_number copies horizontal_dpi vertical_dpi
      active_cell_id row outline_level_row outline_level_column workbook_view_id
      zoom_scale zoom_scale_normal zoom_scale_page_layout_view zoom_scale_sheet_layout_view color_id
      tab_color_theme tab_color_indexed font_id column_id local_sheet_id id max min man shape_id author_id
      differential_format_id data_differential_format_id header_row_differential_format_id totals_row_differential_format_id priority rank std_dev totals_row_count header_row_count page_wrap family charset
      text_rotation indent relative_indent reading_order number_format_id fill_id border_id cell_style_format_id
      builtin_id outline_level indexed theme
      from_column from_row to_column to_row
      from_column_offset from_row_offset to_column_offset to_row_offset
      min_row max_row min_column max_column
    ].freeze
    hash_attrs = %i[
      color_scale data_bar icon_set options cache color foreground_color background_color gradient
      protection
    ].freeze
    array_attrs = %i[
      heading_pairs titles_of_parts conditions styles indexed recent filters
      series row_fields column_fields data_fields page_fields
    ].freeze
    drawing_classes = [
      Xlsxrb::Elements::DrawingColor, Xlsxrb::Elements::DrawingPattern, Xlsxrb::Elements::DrawingGradient, Xlsxrb::Elements::DrawingFill,
      Xlsxrb::Elements::DrawingLine
    ].freeze
    drawing_members = drawing_part_members
    drawing_value_for = lambda do |attr, seed|
      drawing_color = Xlsxrb::Elements::DrawingColor.new(rgb: format("%06X", seed))
      case attr
      when :color, :foreground_color, :background_color then drawing_color
      when :transforms then [{ type: :tint, value: seed + 0.5 }]
      when :stops then [Xlsxrb::Elements::DrawingGradientStop.new(position: seed + 0.5, color: drawing_color)]
      when :custom_dash then [Xlsxrb::Elements::DrawingDashStop.new(dash: seed + 0.5, space: seed + 1.5)]
      when :head_end, :tail_end then Xlsxrb::Elements::DrawingLineEnd.new(type: :triangle, width: :small)
      when :tile_rect then Xlsxrb::Elements::DrawingTileRect.new(left: seed + 0.5)
      when :gradient then Xlsxrb::Elements::DrawingGradient.new(angle: seed)
      when :pattern then Xlsxrb::Elements::DrawingPattern.new(preset: :wave)
      when :alpha, :angle, :width, :miter_limit then seed + 0.5
      when :none, :scaled, :rotate_with_shape then seed.even?
      else "v#{seed}"
      end
    end
    sample_value_for = lambda do |klass, attr, seed|
      return drawing_value_for.call(attr, seed) if drawing_classes.include?(klass)

      if klass.include?(Xlsxrb::Elements::ChartRecord)
        kind = klass == Xlsxrb::Elements::ChartAxis ? :axis : ChartSamples::PARTS.find { |_kind, spec| spec.fetch(:class) == klass.name[/\w+\z/].to_sym }.first
        return ChartSamples.value(kind, attr, seed)
      end

      if drawing_members.key?(klass)
        held = drawing_members.dig(klass, attr).last
        case held
        when Float then return seed + 0.5
        when Integer then return seed
        when true, false then return seed.even?
        when Symbol, String then return "v#{seed}"
        when Xlsxrb::Elements::DrawingBlur then return Xlsxrb::Elements::DrawingBlur.new(radius: seed)
        else return held
        end
      end
      if klass == Xlsxrb::Elements::Shape
        drawing_font = Xlsxrb::Elements::DrawingFont.new(size: seed)
        case attr
        when :line then return Xlsxrb::Elements::DrawingLine.new(width: seed)
        when :fill then return Xlsxrb::Elements::DrawingFill.new(color: format("%06X", seed))
        when :effects then return Xlsxrb::Elements::DrawingEffects.new(blur: { radius: seed })
        when :text_body then return Xlsxrb::Elements::DrawingTextBody.new(column_count: seed)
        when :paragraphs
          return [Xlsxrb::Elements::DrawingTextParagraph.new(text: "v#{seed}", font: drawing_font, paragraph_properties: { level: 1 }, end_paragraph_font: drawing_font)]
        when :adjust_values then return [Xlsxrb::Elements::DrawingAdjustValue.new(name: "adj", formula: "val #{seed}")]
        when :rotation then return seed.to_f
        end
      end
      return ["f#{seed}"] if attr == :formulas
      return [Xlsxrb::Elements::ConditionalFormatThreshold.new(value: seed)] if attr == :thresholds
      return [Xlsxrb::Elements::Color.new(rgb: format("FF%06X", seed))] if attr == :colors && klass == Xlsxrb::Elements::ColorScale
      return Xlsxrb::Elements::DataBar.new(min_length: seed) if attr == :data_bar
      return Xlsxrb::Elements::ColorScale.new(colors: [format("%06X", seed)]) if attr == :color_scale
      return Xlsxrb::Elements::IconSet.new(icon_style: :three_arrows, reverse: seed.even?) if attr == :icon_set && klass == Xlsxrb::Elements::ConditionalFormat
      return [{ id: 1, name: "Col#{seed}" }] if attr == :columns && klass == Xlsxrb::Elements::Table
      return { name: "Style#{seed}" } if attr == :style_info
      return Time.utc(2000 + seed) if attr == :created && klass == Xlsxrb::Elements::ThreadedComment
      return [{ sqref: "A#{seed}", formula: "B#{seed}" }] if attr == :sparklines
      return format("FF%06X", seed) if attr == :rgb && klass == Xlsxrb::Elements::Color
      return format("%04X", seed) if %i[legacy_password_hash legacy_revisions_password_hash].include?(attr)
      return ((seed % 10) - 5) / 10.0 if attr == :tint && klass == Xlsxrb::Elements::Color
      return Xlsxrb::Elements::Color.new(rgb: format("FF%06X", seed)) if %i[color foreground_color background_color tab_color color_series color_negative color_axis color_markers color_first color_last color_high color_low].include?(attr)
      return Xlsxrb::Elements::Font.new(name: "Font#{seed}", bold: seed.odd?) if attr == :font
      return Xlsxrb::Elements::Fill.new(pattern_type: :solid) if attr == :fill
      return Xlsxrb::Elements::Border.new(left: { style: :thin }) if attr == :border
      return Xlsxrb::Elements::Alignment.new(horizontal: :center) if attr == :alignment && [Xlsxrb::Elements::DifferentialFormat, Xlsxrb::Elements::CellFormat].include?(klass)
      return Xlsxrb::Elements::CellProtection.new(locked: true) if attr == :protection
      return Xlsxrb::Elements::NumberFormat.new(number_format_id: seed) if attr == :number_format
      return [Xlsxrb::Elements::SortCondition.new(ref: "A#{seed}")] if attr == :conditions && klass == Xlsxrb::Elements::SortState
      return seed if attr == :idx || klass == Xlsxrb::Elements::SourceRect
      return Xlsxrb::Elements::GradientFill.new(degree: seed) if attr == :gradient
      return [Xlsxrb::Elements::GradientStop.new(position: seed)] if attr == :stops
      return seed + 0.5 if [Xlsxrb::Elements::GradientFill, Xlsxrb::Elements::GradientStop].include?(klass) && attr != :type && attr != :color
      return [Xlsxrb::Elements::PivotDataField.new(field: seed)] if attr == :data_fields
      return [seed] if %i[row_fields column_fields].include?(attr)

      if klass.name.include?("::Pivot")
        # A flag that is as the default is held as nil.
        return !klass.new.public_send(:"#{attr}?") if klass.method_defined?(:"#{attr}?") && klass != Xlsxrb::Elements::PivotTableStyleInfo
        return [["r#{seed}", seed]] if attr == :records
        return [Xlsxrb::Elements::PivotItem.new(index: seed)] if attr == :items
        return [Xlsxrb::Elements::PivotPageField.new(field: seed)] if attr == :page_fields
        return Xlsxrb::Elements::PivotCache.new(source_ref: "A1:B#{seed}") if attr == :cache
        return [(klass == Xlsxrb::Elements::PivotCache ? Xlsxrb::Elements::PivotCacheField : Xlsxrb::Elements::PivotField).new(name: "F#{seed}")] if attr == :fields
        return ["i#{seed}"] if attr == :shared_items
        return seed if attr == :index
      end
      return seed if %i[field base_field base_item].include?(attr) && klass == Xlsxrb::Elements::PivotDataField
      return Xlsxrb::Elements::Enums.symbols_for(:cf_icon_set)[seed % 17] if attr == :icon_style
      return Xlsxrb::Elements::Enums.symbols_for(:cfvo_type)[seed % 6] if attr == :type && klass == Xlsxrb::Elements::ConditionalFormatThreshold

      filters = Xlsxrb::Elements
      return Xlsxrb::Elements::Enums.symbols_for(:filter_operator)[seed % 6] if attr == :operator && klass == filters::CustomFilter
      return Xlsxrb::Elements::Enums.symbols_for(:dynamic_filter_type)[seed % 20] if attr == :type && klass == filters::DynamicFilter
      return Xlsxrb::Elements::Enums.symbols_for(:date_time_grouping)[seed % 6] if attr == :date_time_grouping
      return Xlsxrb::Elements::Enums.symbols_for(:cf_icon_set)[seed % 17] if attr == :icon_set && klass == filters::IconFilter
      return [filters::CustomFilter.new(value: seed)] if attr == :custom_filters
      return [filters::DateGroupItem.new(year: seed)] if attr == :date_group_items
      return { 1 => filters::FilterColumn.new(column_id: 1, filters: ["v#{seed}"]) } if attr == :filter_columns
      return filters::SortState.new(ref: "A#{seed}") if attr == :sort_state
      return filters::AutoFilter.new(ref: "A#{seed}") if attr == :auto_filter
      return filters::DynamicFilter.new(value: seed) if attr == :dynamic_filter
      return filters::Top10Filter.new(value: seed) if attr == :top10
      return filters::ColorFilter.new(differential_format_id: seed) if attr == :color_filter
      return filters::IconFilter.new(icon_id: seed) if attr == :icon_filter
      return seed if [filters::Top10Filter, filters::DateGroupItem, filters::IconFilter, filters::DynamicFilter].include?(klass) && %i[value max_value filter_value icon_id year month day hour minute second].include?(attr)
      return "set#{seed}" if attr == :icon_set && klass == Xlsxrb::Elements::SortCondition
      return seed if %i[differential_format_id icon_id].include?(attr) && klass == Xlsxrb::Elements::SortCondition
      return Xlsxrb::Elements::BorderSide.new(style: seed.even? ? :medium : :thin) if %i[left right top bottom diagonal start end vertical horizontal].include?(attr) && klass == Xlsxrb::Elements::Border
      return seed.to_f if %i[left right top bottom].include?(attr) && [Xlsxrb::Elements::PageMargins, Xlsxrb::Elements::Shape].include?(klass)
      return :frozen if attr == :state && klass == Xlsxrb::Elements::FreezePane
      return :string if attr == :type && klass == Xlsxrb::Elements::CustomProperty
      return Time.utc(2026, 1, (seed % 28) + 1) if %i[created modified].include?(attr) && klass == Xlsxrb::Elements::CoreProperties
      return "id#{seed}" if attr == :id && [Xlsxrb::Elements::PageSetup, Xlsxrb::Elements::ThreadedComment].include?(klass)
      return "author#{seed}" if attr == :author_id && klass == Xlsxrb::Elements::ThreadedComment
      return ["i#{seed}"] if attr == :indexed && klass == Xlsxrb::Elements::ColorPalette
      return seed.even? if bool_attrs.include?(attr) || klass.method_defined?(:"#{attr}?")
      return seed + 0.5 if float_attrs.include?(attr)
      return seed if int_attrs.include?(attr)
      return { k: seed } if hash_attrs.include?(attr)
      return [Xlsxrb::Elements::TableStyle.new(name: "v#{seed}")] if attr == :styles
      return [Xlsxrb::Elements::TableStyleElement.new(size: seed)] if attr == :elements
      return [Xlsxrb::Elements::Color.new(theme: seed)] if attr == :recent
      return seed if %i[size differential_format_id].include?(attr) && klass == Xlsxrb::Elements::TableStyleElement
      return [{ k: seed }] if attr == :conditions
      return ["i#{seed}"] if array_attrs.include?(attr)

      "v#{seed}"
    end

    metadata_classes = Xlsxrb::Elements.constants.filter_map do |const_name|
      val = Xlsxrb::Elements.const_get(const_name)
      val if val.is_a?(Class) && val.include?(Xlsxrb::Elements::MetadataRecord)
    end.uniq

    assert_equal(136, metadata_classes.size)

    empty_defaults = {
      [Xlsxrb::Elements::FreezePane, :state] => :frozen,
      [Xlsxrb::Elements::AutoFilter, :filter_columns] => {},
      [Xlsxrb::Elements::FilterColumn, :hidden_button] => false,
      [Xlsxrb::Elements::FilterColumn, :show_button] => true,
      [Xlsxrb::Elements::DefinedName, :value] => "",
      [Xlsxrb::Elements::Comment, :visible] => false,
      [Xlsxrb::Elements::Table, :columns] => [],
      [Xlsxrb::Elements::Table, :style_info] => Xlsxrb::Elements::TableStyleInfo.new(name: "TableStyleMedium2", show_row_stripes: true),
      [Xlsxrb::Elements::Chart, :legend] => Xlsxrb::Elements::ChartLegend.new(position: :right),
      [Xlsxrb::Elements::SparklineGroup, :sparklines] => [],
      **%i[fields row_fields column_fields page_fields data_fields].to_h { |attr| [[Xlsxrb::Elements::PivotTable, attr], []] },
      [Xlsxrb::Elements::PivotField, :show_all] => false,
      [Xlsxrb::Elements::PivotCacheField, :number_format_id] => 0,
      [Xlsxrb::Elements::PivotCache, :fields] => [],
      [Xlsxrb::Elements::GradientFill, :stops] => [],
      [Xlsxrb::Elements::DrawingColor, :transforms] => [],
      [Xlsxrb::Elements::DrawingGradient, :stops] => [],
      [Xlsxrb::Elements::CustomProperty, :type] => :string,
      [Xlsxrb::Elements::DimensionBounds, :min_row] => 0,
      [Xlsxrb::Elements::DimensionBounds, :max_row] => 0,
      [Xlsxrb::Elements::DimensionBounds, :min_column] => 0,
      [Xlsxrb::Elements::DimensionBounds, :max_column] => 0
    }.freeze

    metadata_classes.each do |klass|
      empty_obj = klass.new
      assert_predicate(empty_obj, :frozen?, "#{klass} instance must be frozen")
      refute_kind_of(Data, empty_obj, "#{klass} must not inherit from Data")
      assert_same(empty_obj, empty_obj.with)

      attrs = klass.const_get(:VALUE_ATTRIBUTES, false) - %i[options]
      empty_deconstructed = empty_obj.deconstruct_keys(nil)
      expected_empty_h = {}
      attrs.each do |attr|
        if empty_defaults.key?([klass, attr])
          expected_default = empty_defaults.fetch([klass, attr])
          assert_equal(expected_default, empty_deconstructed[attr], "#{klass}##{attr} default mismatch")
          expected_empty_h[attr] = expected_default.is_a?(Xlsxrb::Elements::ValueObject) ? expected_default.to_h : expected_default
        else
          assert_equal([(klass.const_get(:VALUE_LISTS).include?(attr) ? [] : nil)], [empty_deconstructed[attr]], "#{klass}##{attr} default mismatch")
        end
      end
      assert_equal(expected_empty_h, empty_obj.to_h, "#{klass}.new.to_h mismatch")

      kwargs = {}
      attrs.each_with_index do |attr, idx|
        # The preset of a shape takes the place of an outline.
        next if klass == Xlsxrb::Elements::Shape && attr == :custom_geometry

        kwargs[attr] = sample_value_for.call(klass, attr, idx + 1)
      end
      if klass == Xlsxrb::Elements::Shape
        # The text and the settings of the only paragraph are those of the paragraph.
        only = kwargs[:paragraphs].first
        kwargs.update(text: only.text, font: only.font, paragraph_properties: only.paragraph_properties, end_paragraph_font: only.end_paragraph_font)
      end

      obj = loaded_object(klass, **kwargs)
      obj_dup = loaded_object(klass, **kwargs)
      assert_predicate(obj, :frozen?)
      assert_equal(obj, obj_dup)
      assert_true(obj.eql?(obj_dup))
      assert_equal(obj.hash, obj_dup.hash)
      refute_equal(obj, Object.new)

      deconstructed = obj.deconstruct_keys(nil)
      # A pattern still finds the formatting of a paragraph under the name that it had before 0.5.1.
      assert_equal(attrs, deconstructed.keys - %i[paragraph])
      attrs.each do |attr|
        expected_val = if klass == Xlsxrb::Elements::Table && attr == :columns
                         kwargs[:columns].map { |c| Xlsxrb::Elements::TableColumn.new(**c) }
                       elsif klass == Xlsxrb::Elements::Table && attr == :style_info
                         Xlsxrb::Elements::TableStyleInfo.new(**kwargs[:style_info])
                       elsif klass == Xlsxrb::Elements::Table && attr == :auto_filter
                         kwargs[:auto_filter].with(**kwargs.slice(:filter_columns, :sort_state))
                       elsif klass == Xlsxrb::Elements::PivotTable && attr == :style_info
                         Xlsxrb::Elements::PivotTableStyleInfo.new(**kwargs[:style_info])
                       elsif klass == Xlsxrb::Elements::SparklineGroup && attr == :sparklines
                         kwargs[:sparklines].map { |s| Xlsxrb::Elements::Sparkline.new(**s) }
                       else
                         kwargs[attr]
                       end
        assert_equal(expected_val, deconstructed[attr], "#{klass}##{attr} deconstruct_keys value mismatch")
        # Some readers are deprecated and warn; what they return is still checked.
        capture_warnings { assert_equal(deconstructed[attr], obj.public_send(attr), "#{klass}##{attr} reader mismatch") } if klass.public_method_defined?(attr, false)
      end
      # The id of a table is the workbook's to give.
      first_attr = klass == Xlsxrb::Elements::Table ? :name : attrs.first
      assert_equal({ first_attr => deconstructed[first_attr] }, obj.deconstruct_keys([first_attr, :missing_attr]))
      assert_equal({}, obj.deconstruct_keys([]))

      updated_val = sample_value_for.call(klass, first_attr, 98)
      updated = obj.with(first_attr => updated_val)
      assert_equal(updated_val, updated.deconstruct_keys([first_attr])[first_attr]) unless klass == Xlsxrb::Elements::FreezePane && updated_val == :frozen
      refute_equal(obj, updated)

      assert_match(/\A#<#{Regexp.escape(klass.name)} /, obj.inspect)
    end
  end

  test "ValueObject equality, hashing, inspect, to_h, and StrictKeywords semantics" do
    f_int = Xlsxrb::Elements::Formula.new(expression: "1", cached_value: 1)
    f_float = Xlsxrb::Elements::Formula.new(expression: "1", cached_value: 1.0)
    assert_equal(f_int, f_float)
    assert_false(f_int.eql?(f_float))
    assert_equal(
      {
        expression: "1",
        cached_value: 1,
        type: nil,
        ref: nil,
        shared_index: nil,
        calculate_always: nil,
        always_calculate_array: nil,
        assign_to_name: nil,
        data_table_2d: nil,
        data_table_row: nil,
        data_table_ref1: nil,
        data_table_ref2: nil,
        dynamic: nil
      },
      f_int.to_h
    )

    vo_class_a = Class.new do
      include Xlsxrb::Elements::ValueObject

      value_attributes :val
      attr_reader :val

      def initialize(val: nil)
        @val = val
        freeze
      end
    end
    vo_class_b = Class.new do
      include Xlsxrb::Elements::ValueObject

      value_attributes :val
      attr_reader :val

      def initialize(val: nil)
        @val = val
        freeze
      end
    end
    vo_sub_a = Class.new(vo_class_a)

    inst_a = vo_class_a.new(val: 1)
    inst_b = vo_class_b.new(val: 1)
    inst_sub = vo_sub_a.new(val: 1)
    refute_equal(inst_a, inst_b)
    assert_false(inst_a.eql?(inst_b))
    refute_equal(inst_a, inst_sub)
    assert_false(inst_a.eql?(inst_sub))

    assert_kind_of(Integer, inst_a.hash)
    assert_equal(inst_a.hash, vo_class_a.new(val: 1).hash)
    refute_equal(inst_a.hash, vo_class_a.new(val: 2).hash)
    refute_equal(inst_a.hash, inst_b.hash)
    assert_equal({ inst_a => :a, inst_b => :b }, { vo_class_a.new(val: 1) => :a, vo_class_b.new(val: 1) => :b })

    assert_equal({ code: "#REF!" }, Xlsxrb::Elements::CellError::REF.to_h)
    assert_equal('#<Xlsxrb::Elements::CellError code="#REF!">', Xlsxrb::Elements::CellError::REF.inspect)
    assert_equal("#<Xlsxrb::Elements::CellProtection locked=true, hidden=nil>", Xlsxrb::Elements::CellProtection.new(locked: true).inspect)
    assert_equal("#<#{vo_class_a} val=1>", inst_a.inspect)

    typo_err = assert_raises(ArgumentError) { Xlsxrb::Elements::DataValidation.new(sqre: "A1") }
    assert_includes(typo_err.message, "unknown keyword: :sqre for Xlsxrb::Elements::DataValidation")
    assert_includes(typo_err.message, "did you mean :sqref?")

    unknown_err = assert_raises(ArgumentError) { Xlsxrb::Elements::DataValidation.new(zzz_unknown_key: 1) }
    assert_includes(unknown_err.message, "unknown keyword: :zzz_unknown_key for Xlsxrb::Elements::DataValidation")
    refute_includes(unknown_err.message, "did you mean")

    alias_err = assert_raises(ArgumentError) { Xlsxrb::Elements::Font.new(sz: 12) }
    assert_includes(alias_err.message, "use :size")

    font_with_alias = Xlsxrb::Elements::Font.new(size: 12, sz: 12)
    assert_equal(12, font_with_alias.size)
  end

  test "DataValidation#with keeps hide_drop_down without warnings and preserves options on extensible elements" do
    dv = Xlsxrb::Elements::DataValidation.new(sqref: "A1:A5", type: :list, formula1: '"A,B"', hide_drop_down: true)
    copied = nil
    warn_output = capture_stderr_elements do
      copied = dv.with(type: :whole)
    end
    assert_equal("", warn_output)
    assert_true(copied.hide_drop_down?)
    assert_equal(:whole, copied.type)

    cleared = nil
    clear_warn = capture_stderr_elements do
      cleared = copied.with(hide_drop_down: nil)
    end
    assert_equal("", clear_warn)
    assert_false(cleared.hide_drop_down?)

    explicit_false = nil
    false_warn = capture_stderr_elements do
      explicit_false = dv.with(hide_drop_down: false).with(prompt: "Pick one")
    end
    assert_equal("", false_warn)
    assert_equal({ sqref: "A1:A5", type: :list, prompt: "Pick one", formula1: '"A,B"', hide_drop_down: false }, explicit_false.to_h)

    extended = loaded_object(Xlsxrb::Elements::ConditionalFormat, sqref: "A1", bold: true)
    assert_equal({ bold: true }, options_of(extended.with(priority: 2)))

    cp = Xlsxrb::Elements::CustomProperty.new(name: "Env", value: "prod", type: :string)
    assert_equal(cp, cp.with)
    assert_true(cp == "prod")
    refute_equal(cp, cp.with(name: "Other"))

    # Type inference and canonical validation
    assert_equal(:integer, Xlsxrb::Elements::CustomProperty.new(name: "i", value: 1).type)
    assert_equal(:float, Xlsxrb::Elements::CustomProperty.new(name: "f", value: 1.5).type)
    assert_equal(:boolean, Xlsxrb::Elements::CustomProperty.new(name: "bt", value: true).type)
    assert_equal(:boolean, Xlsxrb::Elements::CustomProperty.new(name: "bf", value: false).type)
    assert_equal(:date, Xlsxrb::Elements::CustomProperty.new(name: "t", value: Time.utc(2026, 1, 2)).type)
    assert_equal(Time.utc(2026, 1, 2), Xlsxrb::Elements::CustomProperty.new(name: "d", value: Date.new(2026, 1, 2)).value)
    assert_equal(:string, Xlsxrb::Elements::CustomProperty.new(name: "s", value: "hi").type)

    { bogus: nil, int: :integer, number: :integer, bool: :boolean, i4: :integer, lpwstr: :string }.each do |bad, hint|
      err = assert_raise(ArgumentError, bad.inspect) { Xlsxrb::Elements::CustomProperty.new(name: "x", value: 1, type: bad) }
      assert_include(err.message, hint.inspect) if hint
    end
    assert_raise(ArgumentError) { Xlsxrb::Elements::CustomProperty.new(name: "d", value: "not-a-date", type: :date) }
    assert_equal("1", Xlsxrb::Elements::CustomProperty.new(name: "s", value: 1, type: :string).value)
    assert_equal(1.0, Xlsxrb::Elements::CustomProperty.new(name: "f", value: 1, type: :float).value)
    assert_raise(ArgumentError) { Xlsxrb::Elements::CustomProperty.new(name: "k", value: "abc", type: :integer) }
    assert_raise(ArgumentError) { Xlsxrb::Elements::CustomProperty.new(name: "k", value: true, type: :integer) }
    assert_raise(ArgumentError) { Xlsxrb::Elements::CustomProperty.new(name: "k", value: 2**40) }
    assert_raise(ArgumentError) { Xlsxrb::Elements::CustomProperty.new(name: "k", value: 2**70) }
    assert_raise(ArgumentError) { Xlsxrb::Elements::CustomProperty.new(name: "k", value: -2_147_483_649, type: :integer) }
    assert_raise(ArgumentError) { Xlsxrb::Elements::CustomProperty.new(name: "k", value: Float::NAN) }
    assert_raise(ArgumentError) { Xlsxrb::Elements::CustomProperty.new(name: "k", value: Float::INFINITY, type: :float) }
    assert_raise(ArgumentError) { Xlsxrb::Elements::CustomProperty.new(name: "k", value: -Float::INFINITY, type: :float) }
    assert_raise(ArgumentError) { Xlsxrb::Elements::CustomProperty.new(name: "k", value: "abc", type: :float) }
    assert_raise(ArgumentError) { Xlsxrb::Elements::CustomProperty.new(name: "k", value: "true", type: :boolean) }

    # CoreProperties timestamp normalization
    cp_time = Xlsxrb::Elements::CoreProperties.new(
      created: Time.new(2026, 1, 2, 12, 0, 0, "+09:00"),
      modified: Date.new(2026, 1, 3)
    )
    assert_equal(Time.utc(2026, 1, 2, 3, 0, 0), cp_time.created)
    assert_equal(Time.utc(2026, 1, 3, 0, 0, 0), cp_time.modified)
    assert_equal(Time.utc(2026, 1, 4, 5, 6, 7), Xlsxrb::Elements::CoreProperties.new(created: "2026-01-04T05:06:07Z").created)
    assert_equal(Time.utc(2026, 1, 5, 0, 0, 0), Xlsxrb::Elements::CoreProperties.new(created: "2026-01-05").created)
    assert_equal(Time.utc(2026, 1, 6, 7, 8, 9), Xlsxrb::Elements::CoreProperties.new(created: DateTime.new(2026, 1, 6, 7, 8, 9)).created)
    assert_raise(ArgumentError) { Xlsxrb::Elements::CoreProperties.new(created: "yesterday") }
    assert_raise(ArgumentError) { Xlsxrb::Elements::CoreProperties.new(modified: 12_345) } unless defined?(RBS::Test)
  end

  test "Workbook#errors and #valid? validate Excel limits on demand and preserve explicit errors" do
    # All-hidden sheets violate the at-least-one-visible-sheet rule
    hidden_ws = Xlsxrb::Elements::Worksheet.new(name: "HiddenOnly", state: :hidden)
    wb_all_hidden = Xlsxrb::Elements::Workbook.new(sheets: [hidden_ws])
    assert_false(wb_all_hidden.valid?)
    assert_include(wb_all_hidden.errors.map(&:to_s), "workbook must have at least one visible sheet")
    assert_true(wb_all_hidden.errors.frozen?)

    # Case-insensitive duplicate sheet names
    ws_upper = Xlsxrb::Elements::Worksheet.new(name: "Data")
    ws_lower = Xlsxrb::Elements::Worksheet.new(name: "data")
    wb_dup_ci = Xlsxrb::Elements::Workbook.new(sheets: [ws_upper, ws_lower])
    assert_false(wb_dup_ci.valid?)
    assert_true(wb_dup_ci.errors.map(&:to_s).any? { |e| e.include?("duplicate sheet name") && e.include?("Data") && e.include?("data") })

    # Active sheet and first sheet bounds and visibility
    vis_ws = Xlsxrb::Elements::Worksheet.new(name: "Visible")
    wb_neg_active = Xlsxrb::Elements::Workbook.new(sheets: [vis_ws], workbook_view: { active_sheet_index: -1 })
    assert_false(wb_neg_active.valid?)
    assert_true(wb_neg_active.errors.map(&:to_s).any? { |e| e.include?("active_sheet_index") && e.include?("out of bounds") })

    wb_oob_active = Xlsxrb::Elements::Workbook.new(sheets: [vis_ws], workbook_view: { active_sheet_index: 1 })
    assert_false(wb_oob_active.valid?)
    assert_true(wb_oob_active.errors.map(&:to_s).any? { |e| e.include?("active_sheet_index") && e.include?("out of bounds") })

    wb_hidden_active = Xlsxrb::Elements::Workbook.new(sheets: [vis_ws, hidden_ws], workbook_view: { active_sheet_index: 1 })
    assert_false(wb_hidden_active.valid?)
    assert_true(wb_hidden_active.errors.map(&:to_s).any? { |e| e.include?("must be visible") && e.include?("HiddenOnly") })

    wb_neg_first = Xlsxrb::Elements::Workbook.new(sheets: [vis_ws], workbook_view: { first_sheet_index: -1 })
    assert_false(wb_neg_first.valid?)
    assert_true(wb_neg_first.errors.map(&:to_s).any? { |e| e.include?("first_sheet_index") && e.include?("out of bounds") })

    wb_oob_first = Xlsxrb::Elements::Workbook.new(sheets: [vis_ws], workbook_view: { first_sheet_index: 2 })
    assert_false(wb_oob_first.valid?)
    assert_true(wb_oob_first.errors.map(&:to_s).any? { |e| e.include?("first_sheet_index") && e.include?("out of bounds") })

    unless defined?(RBS::Test)
      wb_nonint_active = Xlsxrb::Elements::Workbook.new(sheets: [vis_ws], workbook_view: { active_sheet_index: "Visible" })
      assert_false(wb_nonint_active.valid?)
      assert_true(wb_nonint_active.errors.map(&:to_s).any? { |e| e.include?("active_sheet_index") && e.include?("out of bounds") })

      wb_nonint_first = Xlsxrb::Elements::Workbook.new(sheets: [vis_ws], workbook_view: { first_sheet_index: "Visible" })
      assert_false(wb_nonint_first.valid?)
      assert_true(wb_nonint_first.errors.map(&:to_s).any? { |e| e.include?("first_sheet_index") && e.include?("out of bounds") })
    end

    wb_valid_props = Xlsxrb::Elements::Workbook.new(sheets: [vis_ws, hidden_ws], workbook_view: { active_sheet_index: 0, first_sheet_index: 0 })
    assert_true(wb_valid_props.valid?)
    assert_equal([], wb_valid_props.errors)

    # Direct Workbook.validate with workbook_view: nil and valid workbook_view
    assert_equal([], Xlsxrb::Elements::Workbook.validate([vis_ws], workbook_view: nil))
    assert_equal([], Xlsxrb::Elements::Workbook.validate([vis_ws, hidden_ws], workbook_view: Xlsxrb::Elements::WorkbookView.new(active_sheet_index: 0, first_sheet_index: 1)))

    # Workbook sheet-reference accessors, unmapped_data / facade fallbacks, and with() stale stripping
    wb_default_view = Xlsxrb::Elements::Workbook.new(sheets: [vis_ws, hidden_ws])
    assert_nil(wb_default_view.active_sheet_index)
    assert_equal(vis_ws, wb_default_view.active_sheet)
    assert_nil(wb_default_view.first_sheet_index)
    assert_equal(vis_ws, wb_default_view.first_sheet)
    assert_true(wb_default_view.show_sheet_tabs?)
    assert_nil(wb_default_view.tab_ratio)
    assert_false(wb_default_view.full_calculation_on_load?)

    wb_explicit_view = Xlsxrb::Elements::Workbook.new(
      sheets: [vis_ws, hidden_ws],
      workbook_view: Xlsxrb::Elements::WorkbookView.new(active_sheet_index: 0, first_sheet_index: 1, show_sheet_tabs: false, tab_ratio: 400),
      calculation_properties: Xlsxrb::Elements::CalculationProperties.new(full_calculation_on_load: true)
    )
    assert_equal(0, wb_explicit_view.active_sheet_index)
    assert_equal(vis_ws, wb_explicit_view.active_sheet)
    assert_equal(1, wb_explicit_view.first_sheet_index)
    assert_equal(hidden_ws, wb_explicit_view.first_sheet)
    assert_false(wb_explicit_view.show_sheet_tabs?)
    assert_equal(400, wb_explicit_view.tab_ratio)
    assert_true(wb_explicit_view.full_calculation_on_load?)

    wb_from_unmapped = Xlsxrb::Elements::Workbook.new(
      sheets: [vis_ws, hidden_ws],
      unmapped_data: {
        workbook_view: { active_sheet_index: 0, first_sheet_index: 1, show_sheet_tabs: false, tab_ratio: 300 },
        calculation_properties: { full_calculation_on_load: true }
      }
    )
    assert_equal(1, wb_from_unmapped.first_sheet_index)
    assert_equal(hidden_ws, wb_from_unmapped.first_sheet)
    assert_equal(300, wb_from_unmapped.tab_ratio)
    assert_true(wb_from_unmapped.full_calculation_on_load?)

    wb_from_unmapped = Xlsxrb::Elements::Workbook.new(
      sheets: [vis_ws, hidden_ws],
      unmapped_data: {
        workbook_view: { active_sheet_index: 0, first_sheet_index: 1 },
        calculation_properties: { full_calculation_on_load: true }
      }
    )
    assert_equal(1, wb_from_unmapped.first_sheet_index)
    assert_true(wb_from_unmapped.full_calculation_on_load?)

    updated_wb = wb_from_unmapped.with(
      workbook_view: { first_sheet_index: 0 },
      calculation_properties: { full_calculation_on_load: false }
    )
    assert_equal(0, updated_wb.first_sheet_index)
    assert_false(updated_wb.full_calculation_on_load?)
    assert_nil(updated_wb.unmapped_data[:workbook_view])
    assert_nil(updated_wb.unmapped_data[:calculation_properties])

    # Sheet state, merge range format, column errors/width bounds, row errors/height bounds, and child cells
    bad_col_neg = Xlsxrb::Elements::Column.new(index: 0, width: -0.1)
    bad_col_over = Xlsxrb::Elements::Column.new(index: 20_000, width: 257)
    ok_cols = [
      Xlsxrb::Elements::Column.new(index: 1, width: 0),
      Xlsxrb::Elements::Column.new(index: 2, width: 255)
    ]

    over_cell_constructed = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "x" * 32_768)
    over_cell_fast = Xlsxrb::Elements::Cell.fast_create(1, 0, "y" * 32_768)
    valid_cell_fast = Xlsxrb::Elements::Cell.fast_create(2, 0, "ok")

    bad_row_neg_height = Xlsxrb::Elements::Row.new(index: 0, height: -1, cells: [over_cell_constructed])
    bad_row_over_height = Xlsxrb::Elements::Row.new(index: 1, height: 410, cells: [over_cell_fast])
    bad_row_idx = Xlsxrb::Elements::Row.new(index: -1, height: 0, cells: [valid_cell_fast])
    ok_row = Xlsxrb::Elements::Row.new(index: 2, height: 409, cells: [valid_cell_fast])

    bad_sheet = loaded_object(
      Xlsxrb::Elements::Worksheet,
      name: "Bad",
      state: :bogus,
      merged_cells: ["A1:B2", "not-a-range"],
      columns: [bad_col_neg, bad_col_over, *ok_cols],
      rows: [bad_row_neg_height, bad_row_over_height, bad_row_idx, ok_row]
    )
    wb_bad_sheet = Xlsxrb::Elements::Workbook.new(sheets: [vis_ws, bad_sheet])
    errs = wb_bad_sheet.errors.map(&:to_s)
    assert_false(wb_bad_sheet.valid?)
    assert_true(errs.any? { |e| e.include?("invalid sheet state :bogus") })
    assert_true(errs.any? { |e| e.include?("invalid merge range format: \"not-a-range\"") })
    assert_true(errs.any? { |e| e.include?("column 0: width -0.1") })
    assert_true(errs.any? { |e| e.include?("column 20000: index must be < 16384") })
    assert_true(errs.any? { |e| e.include?("column 20000: width 257") })
    assert_true(errs.any? { |e| e.include?("row 0: height -1") })
    assert_true(errs.any? { |e| e.include?("row 1: height 410") })
    assert_true(errs.any? { |e| e.include?("row -1: index must be a non-negative Integer") })
    assert_true(errs.any? { |e| e.include?("row 0, column 0:") && e.include?("32,767") })
    assert_true(errs.any? { |e| e.include?("row 1, column 0:") && e.include?("32,767") })

    # Check Ractor shareability and on-demand validation on a shared Workbook
    unless defined?(RBS::Test)
      shared_wb = Ractor.make_shareable(wb_bad_sheet)
      assert_true(Ractor.shareable?(shared_wb))
      assert_false(shared_wb.valid?)
      assert_equal(errs, shared_wb.errors.map(&:to_s))
    end

    # to_h omits :errors, :shared_strings, and :unmapped_data; deconstruct_keys still computes :errors on demand
    hash_repr = wb_bad_sheet.to_h
    assert_false(hash_repr.key?(:errors))
    assert_false(hash_repr.key?(:shared_strings))
    assert_false(hash_repr.key?(:unmapped_data))
    assert_equal({ errors: wb_bad_sheet.errors }, wb_bad_sheet.deconstruct_keys([:errors]))
    assert_equal(errs, wb_bad_sheet.deconstruct_keys(nil)[:errors].map(&:to_s))
    assert_equal({ sheets: [vis_ws, bad_sheet] }, wb_bad_sheet.deconstruct_keys([:sheets]))

    # Workbook#with recomputes errors when sheets or workbook_view change
    wb_from_vis = Xlsxrb::Elements::Workbook.new(sheets: [vis_ws])
    assert_true(wb_from_vis.valid?)
    assert_false(wb_from_vis.with(sheets: [hidden_ws]).valid?)
    assert_false(wb_from_vis.with(workbook_view: { active_sheet_index: 5 }).valid?)

    # Explicit errors: passed to constructor remain fixed
    wb_explicit = Xlsxrb::Elements::Workbook.new(sheets: [], errors: ["custom error"])
    assert_false(wb_explicit.valid?)
    assert_equal(["custom error"], wb_explicit.errors.map(&:to_s))
    assert_equal({ errors: [Xlsxrb::Elements::ValidationError.new(message: "custom error")] }, wb_explicit.deconstruct_keys([:errors]))
  end

  test "Workbook.validate reports every invalid sheet reference with the sheet prefix and its context" do
    refs = {
      sheet_protection: { legacy_password_hash: "CC1D" },
      protected_ranges: [{ name: "Edit", sqref: "A1:B2", legacy_password_hash: "83AF" }, { name: "Open", sqref: "C1" }],
      hyperlinks: { "A1:B1" => "https://example.com" },
      tables: [
        { name: "Sales", ref: "A1:B3", columns: %w[a b], header_row_count: 0 }, { name: "Costs", ref: "D1:E3", columns: %w[c d], header_row_count: 0 },
        { name: "Rates", ref: "K1:L2", columns: %w[e f], header_row_count: 0 }
      ],
      merged_cells: ["G1:H1"],
      auto_filter: "A11:B13",
      print_area: "A1:H9",
      freeze_pane: { top_left_cell: "A2", row: 1 },
      split_pane: { top_left_cell: "B2", x_split: 100 },
      selection: { active_cell: "C3", sqref: "C3:D4" },
      comments: [{ ref: "E5", text: "note" }],
      sort_state: { ref: "A11:B13", conditions: [{ ref: "A12:A13" }] },
      data_validations: [{ sqref: "F1:F9", type: :whole }],
      conditional_formats: [{ sqref: "G2:G9", type: :expression, formulas: ["TRUE"] }],
      ignored_errors: [{ sqref: "H2:H9", number_stored_as_text: true }],
      cell_watches: ["I1"],
      sparkline_groups: [{ sparklines: [{ sqref: "J1", formula: "Data!A1:A2" }] }]
    }
    valid = Xlsxrb::Elements::Worksheet.new(name: "Data", **refs)
    assert_equal([], Xlsxrb::Elements::Workbook.validate([valid]))

    invalid = Xlsxrb::Elements::Worksheet.new(
      name: "Bad",
      sheet_protection: { legacy_password_hash: "XYZ1" },
      protected_ranges: [{ name: "Open", sqref: "C1" }, { name: "Edit", sqref: "A0", legacy_password_hash: "12345" }],
      hyperlinks: { "ZZZZ1" => "https://example.com" },
      tables: [{ name: "Sales", ref: "A1:B2", columns: %w[a b c], header_row_count: 0 }, { name: "Costs", ref: "B2:C3", columns: %w[a a], header_row_count: 0 }],
      merged_cells: ["B1:C1"],
      auto_filter: "A1:",
      print_area: "1A",
      freeze_pane: { top_left_cell: "A0", row: 1 },
      split_pane: { top_left_cell: "B0", x_split: 100 },
      selection: [{ active_cell: "C3", sqref: "C3" }, { active_cell: "C0", sqref: "D0" }],
      comments: [{ ref: "E0", text: "note" }],
      sort_state: { ref: "A0", conditions: [{ ref: "K0" }] },
      data_validations: [{ sqref: "F0", type: :whole }],
      conditional_formats: [{ sqref: "G0", type: :expression, formulas: ["TRUE"] }],
      ignored_errors: [{ sqref: "H0", number_stored_as_text: true }],
      cell_watches: ["I0"],
      sparkline_groups: [{ sparklines: [{ sqref: "J0", formula: "Bad!A1:A2" }] }]
    )
    prefix = 'Sheet "Bad" (index 0): '
    assert_equal(
      [
        "sheet_protection legacy_password_hash must be a 4-character hexadecimal string (got \"XYZ1\")",
        "protected_range legacy_password_hash must be a 4-character hexadecimal string (got \"12345\")",
        'Invalid hyperlink range: "ZZZZ1"',
        'table columns count (3) does not match range "A1:B2" width (2)',
        'table range "A1:B2" overlaps merged cell range "B1:C1"',
        'overlapping table ranges: "A1:B2" and "B2:C3"',
        'duplicate table column name: "a"',
        'Invalid auto_filter range: "A1:"',
        'Invalid print_area range: "1A"',
        'Invalid freeze_pane top_left_cell cell reference: "A0"',
        'Invalid split_pane top_left_cell cell reference: "B0"',
        'Invalid selection active_cell cell reference: "C0"',
        'Invalid selection sqref range: "D0"',
        'Invalid comment cell reference: "E0"',
        'Invalid sort_state range: "A0"',
        'Invalid data_validation range: "F0"',
        'Invalid conditional_format range: "G0"',
        'Invalid protected_range range: "A0"',
        'Invalid ignored_error range: "H0"',
        'Invalid cell_watch cell reference: "I0"',
        'Invalid sparkline_group range: "J0"'
      ].map { |msg| "#{prefix}#{msg}" },
      Xlsxrb::Elements::Workbook.validate([invalid]).map(&:to_s)
    )

    bad_table = Xlsxrb::Elements::Worksheet.new(name: "Table", tables: [{ name: "Sales", ref: "A0", columns: [] }])
    assert_equal(['Sheet "Table" (index 0): table "Sales" has no columns', 'Sheet "Table" (index 0): Invalid table range: "A0"'], Xlsxrb::Elements::Workbook.validate([bad_table]).map(&:to_s))
    taken = Xlsxrb::Elements::Worksheet.new(name: "Table", tables: [{ name: "Sales", ref: "A1:A2", columns: ["a"], header_row_count: 0 }])
    names = [Xlsxrb::Elements::DefinedName.new(name: "SALES", value: "1")]
    assert_equal(Xlsxrb::DslHelpers.table_defined_name_collisions(taken.tables, names), Xlsxrb::Elements::Workbook.validate([taken], defined_names: names).map(&:to_s))
    assert_equal(1, Xlsxrb::Elements::Workbook.validate([taken], defined_names: names).map(&:to_s).size)

    sort_conditions = Xlsxrb::Elements::Worksheet.new(name: "Sort", sort_state: { ref: "A1:B3", conditions: [{ ref: "K0" }] })
    assert_equal(['Sheet "Sort" (index 0): Invalid sort_state condition range: "K0"'], Xlsxrb::Elements::Workbook.validate([sort_conditions]).map(&:to_s))
  end

  test "Workbook.validate reports invalid and case-insensitively duplicated table names and display names across sheets" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    first = Xlsxrb::Elements::Worksheet.new(
      name: "One",
      tables: [
        { ref: "E1:E2", columns: %w[e], header_row_count: 0 },
        { name: "Sales", display_name: "SalesView", ref: "A1:A2", columns: %w[a], header_row_count: 0 },
        { name: "B1", display_name: "C1", ref: "C1:C2", columns: %w[c], header_row_count: 0 }
      ]
    )
    second = Xlsxrb::Elements::Worksheet.new(
      name: "Two",
      tables: [
        { name: "SALES", display_name: "salesview", ref: "A1:A2", columns: %w[a], header_row_count: 0 },
        { name: "Costs", display_name: "CostsView", ref: "C1:C2", columns: %w[c], header_row_count: 0 },
        { name: Class.new(String).new("sales"), display_name: Class.new(String).new("SALESVIEW"), ref: "E1:E2", columns: %w[e], header_row_count: 0 },
        { name: :Sales, display_name: :SalesView, ref: "G1:G2", columns: %w[g], header_row_count: 0 }
      ]
    )
    assert_equal(
      [
        'table name "B1" must not resemble a cell reference',
        'table display_name "C1" must not resemble a cell reference',
        'duplicate table name: "SALES" — table names must be unique',
        'duplicate table display name: "salesview" — table display names must be unique',
        'duplicate table name: "sales" — table names must be unique',
        'duplicate table display name: "SALESVIEW" — table display names must be unique'
      ],
      Xlsxrb::Elements::Workbook.validate([first, second]).map(&:message)
    )
  end

  test "Workbook.validate reports invalid, out-of-scope, and case-insensitively duplicated defined names per scope" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    sheets = [Xlsxrb::Elements::Worksheet.new(name: "One"), Xlsxrb::Elements::Worksheet.new(name: "Two")]
    defined = ->(name, **scope) { Xlsxrb::Elements::DefinedName.new(name: name, value: "1", **scope) }
    names = [
      defined.call(:Sym), defined.call(:Sym), defined.call("Total"), defined.call("TOTAL"), defined.call(Class.new(String).new("total")), defined.call("Total", local_sheet_id: 1),
      defined.call("Local", local_sheet_id: 0), defined.call("local", local_sheet_name: "ONE"), defined.call("LOCAL", local_sheet_name: "Two"),
      defined.call("Far", local_sheet_id: 2), defined.call("far", local_sheet_id: 2), defined.call("Neg", local_sheet_id: -1),
      defined.call("Ghost", local_sheet_name: "Three"), defined.call("ghost", local_sheet_name: "three"),
      defined.call("has space"), defined.call("Both", local_sheet_id: 0, local_sheet_name: "Nowhere")
    ]
    assert_equal(
      [
        'duplicate defined name: "TOTAL"',
        'duplicate defined name: "total"',
        'duplicate defined name: "local" in scope "ONE"',
        'defined name "Far" references out-of-bounds local_sheet_id 2',
        'defined name "far" references out-of-bounds local_sheet_id 2',
        'duplicate defined name: "far" in scope 2',
        'defined name "Neg" references out-of-bounds local_sheet_id -1',
        'defined name "Ghost" references unknown scope sheet "Three"',
        'defined name "ghost" references unknown scope sheet "three"',
        'duplicate defined name: "ghost" in scope "three"',
        'defined name "has space" must not contain whitespace'
      ],
      Xlsxrb::Elements::Workbook.validate(sheets, defined_names: names).map(&:message)
    )
  end

  test "Workbook.validate scopes a defined name with an invalid local_sheet_id by the id itself instead of a sheet" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    sheets = [Xlsxrb::Elements::Worksheet.new(name: "One"), Xlsxrb::Elements::Worksheet.new(name: "Two")]
    defined = ->(name, id) { loaded_object(Xlsxrb::Elements::DefinedName, name: name, value: "1", local_sheet_id: id) }
    names = [
      defined.call("Str", "0"), defined.call("str", "0"), defined.call("Sym", :a),
      defined.call("Last", 1), defined.call("Last", -1), defined.call("Half", 0), defined.call("Half", 0.5)
    ]
    assert_equal(
      [
        'defined name "Str" references out-of-bounds local_sheet_id "0"',
        'defined name "str" references out-of-bounds local_sheet_id "0"',
        'duplicate defined name: "str" in scope "0"',
        'defined name "Sym" references out-of-bounds local_sheet_id :a',
        'defined name "Last" references out-of-bounds local_sheet_id -1',
        'defined name "Half" references out-of-bounds local_sheet_id 0.5'
      ],
      Xlsxrb::Elements::Workbook.validate(sheets, defined_names: names).map(&:message)
    )
  end

  test "Workbook.validate reports table and defined names that Excel treats as the same name" do
    table = ->(name, display_name, ref) { Xlsxrb::Elements::Table.new(name: name, display_name: display_name, ref: ref, header_row_count: 0, columns: [Xlsxrb::Elements::TableColumn.new(name: "h")]) }
    sheet = Xlsxrb::Elements::Worksheet.new(name: "S", tables: [table.call("Sales\u30A2", "Stra\u00DFe", "A1:A2"), table.call("sales\u3042", "\uFF33TRASSE", "C1:C2"), table.call("Sales\u30AC", "Stra\u00DF\u00E9", "E1:E2")])
    names = %W[Tax\u30A2 TAX\u3042 Tax\u30AC].map { |n| Xlsxrb::Elements::DefinedName.new(name: n, value: "1") }
    assert_equal(
      [
        "duplicate table name: #{"sales\u3042".inspect} — table names must be unique",
        "duplicate table display name: #{"\uFF33TRASSE".inspect} — table display names must be unique",
        "duplicate defined name: #{"TAX\u3042".inspect}"
      ],
      Xlsxrb::Elements::Workbook.validate([sheet], defined_names: names).map(&:message)
    )
  end

  test "Workbook.validate compares sheet names and defined name scopes as Excel does" do
    sheets = %W[Data \uFF24ATA \u30B7\u30FC\u30C8 \u3057\u30FC\u3068 \u30B8\u30FC\u30C8].map { |n| Xlsxrb::Elements::Worksheet.new(name: n) }
    names = [
      Xlsxrb::Elements::DefinedName.new(name: "Rate", value: "1", local_sheet_id: 0),
      Xlsxrb::Elements::DefinedName.new(name: "rate", value: "1", local_sheet_name: "\uFF44ata"),
      Xlsxrb::Elements::DefinedName.new(name: "Kana", value: "1", local_sheet_name: "\u3057\u30FC\u3068"),
      Xlsxrb::Elements::DefinedName.new(name: "Kana", value: "1", local_sheet_name: "\u30B7\u30FC\u30C8"),
      Xlsxrb::Elements::DefinedName.new(name: "Kana", value: "1", local_sheet_name: "\u30B8\u30FC\u30C8")
    ]
    assert_equal(
      [
        "duplicate sheet name: #{%W[Data \uFF24ATA \u30B7\u30FC\u30C8 \u3057\u30FC\u3068].map(&:inspect).join(", ")} — sheet names must be unique",
        "duplicate defined name: \"rate\" in scope #{"\uFF44ata".inspect}",
        "duplicate defined name: \"Kana\" in scope #{"\u30B7\u30FC\u30C8".inspect}"
      ],
      Xlsxrb::Elements::Workbook.validate(sheets, defined_names: names).map(&:message)
    )
  end

  test "Styles#colors is an Elements::ColorPalette, and Elements::Colors is not defined" do
    assert_false(Xlsxrb::Elements.const_defined?(:Colors, false))
    assert_equal("Xlsxrb::Elements::ColorPalette", Xlsxrb::Elements::ColorPalette.name)
    palette = Xlsxrb::Elements::ColorPalette.new(indexed: ["FF000000"], recent: [{ rgb: "FFFF0000" }])
    assert_equal(["FF000000"], palette.indexed)
    red = Xlsxrb::Elements::Color.new(rgb: "FFFF0000")
    assert_equal([red], palette.recent)
    assert_same(red, Xlsxrb::Elements::ColorPalette.new(recent: [red]).recent.first)
    assert_equal({ indexed: ["FF000000"], recent: [{ rgb: "FFFF0000" }] }, palette.to_h)
    assert_equal([[], []], [Xlsxrb::Elements::ColorPalette.new.indexed, Xlsxrb::Elements::ColorPalette.new.recent])
    assert_raise(ArgumentError.new("recent must be an Array or nil (got 5)")) { Xlsxrb::Elements::ColorPalette.new(recent: 5) } unless defined?(RBS::Test)
    given = Xlsxrb::Elements::Styles.new({ colors: palette })
    assert_equal([palette, { indexed_colors: palette.indexed, recent_colors: [{ rgb: "FFFF0000" }] }], [given.colors, given.to_h])
    from_hash = Xlsxrb::Elements::Styles.new({ colors: { indexed: ["FF000000"], recent: [{ rgb: "FFFF0000" }] } })
    assert_equal(palette, from_hash.colors)
    assert_same(from_hash.colors, from_hash.colors)
    assert_equal(Xlsxrb::Elements::ColorPalette.new, Xlsxrb::Elements::Styles.new.colors)
    assert_equal([%w[FF111111], palette.recent], given.with(indexed_colors: %w[FF111111]).colors.then { |colors| [colors.indexed, colors.recent] })
    assert_match(/\Aunknown keyword: :bogus for Xlsxrb::Elements::ColorPalette/, assert_raise(ArgumentError) { Xlsxrb::Elements::Styles.new({ colors: { bogus: 1 } }) }.message)
  end

  test "Styles is made from a copy of a Hash and compares by its data" do
    data = { fonts: [{ name: "Arial" }] }
    styles = Xlsxrb::Elements::Styles.new(data)
    data[:fills] = []
    assert_equal({ fonts: [{ name: "Arial" }] }, styles.to_h)
    assert_false(styles.empty?)

    assert_false(data.frozen?)
    assert_false(data[:fonts].frozen?)
    assert_true(Ractor.shareable?(styles.to_h))
    assert_same(styles.to_h, styles.to_h)
    shareable = Ractor.make_shareable({ fonts: [{ name: "Arial" }] })
    assert_equal(shareable, Xlsxrb::Elements::Styles.new(shareable).to_h)

    assert_true(Xlsxrb::Elements::Styles.new.empty?)
    assert_equal({}, Xlsxrb::Elements::Styles.new(nil).to_h)
    # Not a Hash: outside the signature, which RBS runtime checks reject first.
    assert_equal({}, Xlsxrb::Elements::Styles.new([[:fonts, []]]).to_h) unless defined?(RBS::Test)
    assert_equal({ fonts: [] }, Xlsxrb::Elements::Styles.new(Class.new(Hash)[fonts: []]).to_h)

    same = Xlsxrb::Elements::Styles.new(fonts: [{ name: "Arial" }])
    other = Xlsxrb::Elements::Styles.new(fonts: [{ name: "Courier" }])
    subclassed = Class.new(Xlsxrb::Elements::Styles).new(fonts: [{ name: "Arial" }])
    assert_true(styles == same)
    assert_true(styles.eql?(same))
    assert_true(styles == subclassed)
    assert_false(styles == other)
    assert_false(styles.eql?(other))
    assert_false(styles == { fonts: [{ name: "Arial" }] })
    assert_false(styles.eql?(nil))
    assert_equal(styles.hash, same.hash)
    assert_equal({ fonts: [{ name: "Arial" }] }.hash, styles.hash)
    assert_equal(1, { styles => 1 }[same])
  end

  test "Styles#with returns styles with entries replaced or added, as the other value objects do" do
    styles = Xlsxrb::Elements::Styles.new(fonts: [{ name: "Arial" }], fills: [{ pattern_type: :none }])
    assert_same(styles, styles.with)
    assert_equal(styles, Xlsxrb::Elements::Styles.new(**styles.to_h))
    assert_equal(styles, styles.with(**styles.to_h))
    assert_not_same(styles, styles.with(**styles.to_h))

    replaced = styles.with(fonts: [{ name: "Courier" }])
    assert_equal({ fonts: [{ name: "Courier" }], fills: [{ pattern_type: :none }] }, replaced.to_h)
    assert_equal({ fonts: [{ name: "Arial" }], fills: [{ pattern_type: :none }] }, styles.to_h)
    assert_true(Ractor.shareable?(replaced))

    added = styles.with(number_formats: { 164 => "0.00" }, cell_formats: [{ number_format_id: 164 }])
    assert_equal(%i[fonts fills number_formats cell_formats], added.to_h.keys)
    assert_equal("0.00", added.number_format(0))

    # An entry is given as to_h holds it or as its reader returns it.
    courier = Xlsxrb::Elements::Font.new(name: "Courier")
    assert_equal([courier], styles.with(fonts: [courier]).fonts)
    assert_equal([courier], replaced.fonts)
    assert_equal({ fonts: nil, fills: [{ pattern_type: :none }] }, styles.with(fonts: nil).to_h)

    subclass = Class.new(Xlsxrb::Elements::Styles)
    assert_instance_of(subclass, subclass.new(fonts: []).with(fills: []))
    assert_instance_of(Xlsxrb::Elements::Styles, styles.with(fills: []))
  end

  # Entries of styles with the tokens of a file, and the same entries as to_h gives them.
  STYLE_TOKENS = {
    fonts: [{ size: 11.0, underline: "doubleAccounting", scheme: "minor", vertical_align: "superscript", color: "FF0000" }, { underline: true }, { underline: "future" }],
    fills: [{ pattern_type: "darkGrid", foreground_color: { theme: 4 } }, { gradient: { type: "path", stops: [{ position: 0, color: "FF0000" }] } }],
    borders: [{ bottom: { style: "mediumDashed", color: "FF0000" }, start: { style: "future" }, outline: false }],
    cell_formats: [{ font_id: 1, alignment: { horizontal: "centerContinuous", vertical: "distributed", text_rotation: 135 }, apply_font: false }],
    cell_style_formats: [{ alignment: { horizontal: "fill" }, protection: { locked: false } }],
    cell_styles: [{ name: "center", builtin_id: 0 }],
    differential_formats: [{
      font: { underline: "single" }, fill: { pattern_type: "gray125" }, border: { vertical: { style: "slantDashDot" } },
      alignment: { vertical: "center" }, number_format: { number_format_id: 164, format_code: "0.0" }
    }],
    table_styles: { default_table_style: "T", styles: [{ name: "none", elements: [{ type: "wholeTable", differential_format_id: 0 }] }] },
    recent_colors: [{ rgb: "FF0000" }], number_formats: { 164 => "0.0" }, indexed_colors: ["FF000000"]
  }.freeze
  STYLE_SYMBOLS = {
    fonts: [{ size: 11.0, underline: :double_accounting, scheme: :minor, vertical_align: :superscript, color: { rgb: "FFFF0000" } }, { underline: :single }, { underline: "future" }],
    fills: [{ pattern_type: :dark_grid, foreground_color: { theme: 4 } }, { gradient: { type: :path, stops: [{ position: 0.0, color: { rgb: "FFFF0000" } }] } }],
    borders: [{ bottom: { style: :medium_dashed, color: { rgb: "FFFF0000" } }, start: { style: "future" }, outline: false }],
    cell_formats: [{ font_id: 1, alignment: { horizontal: :center_continuous, vertical: :distributed, text_rotation: -45 }, apply_font: false }],
    cell_style_formats: [{ alignment: { horizontal: :fill }, protection: { locked: false } }],
    cell_styles: [{ name: "center", builtin_id: 0 }],
    differential_formats: [{
      font: { underline: :single }, fill: { pattern_type: :gray125 }, border: { vertical: { style: :slant_dash_dot } },
      alignment: { vertical: :center }, number_format: { number_format_id: 164, format_code: "0.0" }
    }],
    table_styles: { default_table_style: "T", styles: [{ name: "none", elements: [{ type: :whole_table, differential_format_id: 0 }] }] },
    recent_colors: [{ rgb: "FFFF0000" }], number_formats: { 164 => "0.0" }, indexed_colors: ["FF000000"]
  }.freeze

  test "TableStyles holds the styles that a workbook defines, and the parts that they format" do
    types = Xlsxrb::Elements
    element = loaded_object(types::TableStyleElement, type: "firstRowStripe", size: 2, differential_format_id: 1)
    assert_equal([:first_row_stripe, 2, 1], [element.type, element.size, element.differential_format_id])
    assert_equal({ type: :first_row_stripe, size: 2, differential_format_id: 1 }, element.to_h)
    assert_equal([nil, nil, nil], types::TableStyleElement.new.then { |plain| [plain.type, plain.size, plain.differential_format_id] })
    assert_equal("newPart", types::TableStyleElement.new(type: "newPart").type)

    style = types::TableStyle.new(name: "Mine", pivot: false, elements: [element, { type: :blank_row }])
    assert_equal(["Mine", false, true], [style.name, style.pivot?, style.table?])
    assert_equal([element, types::TableStyleElement.new(type: :blank_row)], style.elements)
    assert_equal({ name: "Mine", pivot: false, elements: [element.to_h, { type: :blank_row }] }, style.to_h)
    assert_equal([true, true, []], types::TableStyle.new.then { |plain| [plain.pivot?, plain.table?, plain.elements] })
    assert_equal([true, false], [types::TableStyle.new(pivot: true).pivot?, types::TableStyle.new(table: false).table?])
    assert_raise(ArgumentError.new("unknown keyword: :dxf for Xlsxrb::Elements::TableStyleElement")) { types::TableStyle.new(elements: [{ dxf: 1 }]) }

    styles = types::TableStyles.new(default_table_style: "Mine", default_pivot_style: "P", styles: [style, { name: "None" }])
    assert_equal(["Mine", "P", [style, types::TableStyle.new(name: "None")]], [styles.default_table_style, styles.default_pivot_style, styles.styles])
    assert_equal(styles, types::TableStyles.new(**styles.to_h))
    assert_true(Ractor.shareable?(styles))
    assert_equal([], types::TableStyles.new.styles)

    schema = File.read(File.expand_path("../fixtures/xsd/sml.xsd", __dir__))
    tokens = schema[%r{<xsd:simpleType name="ST_TableStyleType">.*?</xsd:simpleType>}m].scan(/enumeration value="([^"]*)"/).flatten
    assert_equal(tokens, types::Enums.xml_values_for(:table_style_type))
    assert_equal(tokens.map { |token| token.gsub(/[A-Z]/) { |letter| "_#{letter.downcase}" }.to_sym }, types::Enums.symbols_for(:table_style_type))
  end

  test "Styles#to_h gives each entry as to_h of its element does, with the Symbols of the enumerations" do
    types = Xlsxrb::Elements
    styles = types::Styles.new(STYLE_TOKENS)
    assert_equal(STYLE_SYMBOLS, styles.to_h)
    assert_equal(STYLE_TOKENS.keys, styles.to_h.keys)
    assert_true(Ractor.shareable?(styles))
    %i[fonts fills borders cell_formats cell_style_formats cell_styles differential_formats recent_colors].each do |name|
      assert_equal(styles.public_send(name).map(&:to_h), styles.to_h.fetch(name), name.to_s)
      assert_equal({ name => STYLE_SYMBOLS.fetch(name) }, styles.deconstruct_keys([name]), name.to_s)
    end
    assert_equal(styles.table_styles.to_h, styles.to_h.fetch(:table_styles))
    found = case styles
            in { fills: [{ pattern_type: :dark_grid => pattern }, *], borders: [{ bottom: { style: } }] } then [pattern, style]
            end
    assert_equal(%i[dark_grid medium_dashed], found)
  end

  test "Styles made from tokens, from the entries of to_h, and from elements are equal" do
    types = Xlsxrb::Elements
    styles = types::Styles.new(STYLE_TOKENS)
    read = STYLE_TOKENS.keys.to_h { |name| [name, styles.public_send(name)] }
    assert_instance_of(types::Fill, read[:fills][0])
    [types::Styles.new(**styles.to_h), types::Styles.new(read), types::Styles.new.with(**STYLE_TOKENS), types::Styles.new.with(**STYLE_SYMBOLS), types::Styles.new.with(**read), styles.with(**read)].each_with_index do |made, index|
      assert_equal([styles, true, styles.hash, STYLE_SYMBOLS], [made, styles.eql?(made), made.hash, made.to_h], index.to_s)
    end
    STYLE_TOKENS.each do |name, tokens|
      given = [tokens, STYLE_SYMBOLS.fetch(name), read.fetch(name)].map { |entry| styles.with(name => entry) }
      assert_equal([styles] * 3, given, name.to_s)
      assert_not_equal(styles, styles.with(name => tokens.class.new), name.to_s)
    end
    xml = [styles, types::Styles.new(**styles.to_h), types::Styles.new(read)].map { |made| Xlsxrb::Ooxml::WorkbookWriter.styles_xml(made) }
    assert_equal([xml[0]] * 3, xml)
    ['patternType="darkGrid"', '<bottom style="mediumDashed">', '<start style="future"', 'horizontal="centerContinuous"', 'textRotation="135"', '<u val="future"/>'].each { |part| assert_include(xml[0], part) }
  end

  test "Styles names an entry that it does not have" do
    message = "keyword :font for Elements::Styles is not written to the file"
    assert_raise(ArgumentError.new(message)) { Xlsxrb::Elements::Styles.new(fonts: [], font: []) }
    assert_raise(ArgumentError.new(message)) { Xlsxrb::Elements::Styles.new.with(font: []) }
  end

  test "Styles#to_h keeps a collection that cannot be built as it was given, and gives the others" do
    styles = Xlsxrb::Elements::Styles.new(fonts: [{ underline: "double" }, { bogus: 1 }], fills: [{ pattern_type: "solid" }], borders: nil)
    assert_equal({ fonts: [{ underline: "double" }, { bogus: 1 }], fills: [{ pattern_type: :solid }], borders: nil }, styles.to_h)
    assert_true(Ractor.shareable?(styles.to_h))
    assert_equal([styles, "Arial"], [Xlsxrb::Elements::Styles.new(**styles.to_h), styles.with(fonts: [{ name: "Arial" }]).fonts[0].name])
  end

  test "Styles#deconstruct_keys returns the entries of to_h that a pattern names" do
    styles = Xlsxrb::Elements::Styles.new(fonts: [{ name: "Arial" }], fills: [{ pattern_type: :none }])
    assert_same(styles.to_h, styles.deconstruct_keys(nil))
    assert_equal({ fonts: [{ name: "Arial" }] }, styles.deconstruct_keys([:fonts]))
    assert_equal({ fills: [{ pattern_type: :none }], fonts: [{ name: "Arial" }] }, styles.deconstruct_keys(%i[fills fonts]))
    assert_equal({ fonts: [{ name: "Arial" }] }, styles.deconstruct_keys(%i[fonts borders]))
    assert_equal({}, styles.deconstruct_keys([]))
    [[:fonts], %i[fonts borders], []].each { |keys| assert_true(Ractor.shareable?(styles.deconstruct_keys(keys)), keys.inspect) }

    name = case styles
           in { fonts: [{ name: }, *], fills: [_] } then name
           end
    assert_equal("Arial", name)
    matched = case styles
              in { borders: } then borders
              else :none
              end
    assert_equal(:none, matched)
    assert_equal({}, Xlsxrb::Elements::Styles.new.deconstruct_keys(nil))
  end

  test "Styles has no methods that change it" do
    styles = Xlsxrb::Elements::Styles.new
    %i[add_font add_fill add_border add_number_format add_cell_xf add_dxf add_cell_style_xf add_cell_style add_style precompute!].each do |name|
      assert_false(styles.respond_to?(name, true), name.to_s)
    end
  end

  test "Styles resolves the number format of each cell format from its own id or from its parent" do
    styles = Xlsxrb::Elements::Styles.new(
      number_formats: { 164 => "yyyy-mm-dd hh:mm", 165 => "0.000", 2 => "0.0000" },
      cell_style_formats: [{ number_format_id: 14 }, {}, { number_format_id: 165 }],
      cell_formats: [
        {}, # no id and no parent
        { number_format_id: 0, cell_style_format_id: 0 },       # General takes the format of the parent
        { number_format_id: 164, cell_style_format_id: 2 },     # its own custom format wins over the parent
        { number_format_id: 20 }, # a built-in format
        { cell_style_format_id: 2 }, # no id takes the format of the parent
        { number_format_id: 0, cell_style_format_id: 7 },       # a parent that does not exist
        { number_format_id: 0, cell_style_format_id: -1 },      # a negative parent is not counted from the end
        { cell_style_format_id: 1 }, # a parent without a format
        { number_format_id: 0, cell_style_format_id: 2**70 },   # a parent index that is no machine word
        { number_format_id: 2, cell_style_format_id: 0 }        # a custom format given a built-in id
      ]
    )
    expected = [
      [nil, nil, false, false, false, false],
      ["mm-dd-yy", :date, true, false, false, true],
      ["yyyy-mm-dd hh:mm", :datetime, true, true, false, false],
      ["h:mm", :time, true, false, true, false],
      ["0.000", :number, false, false, false, false],
      ["General", :general, false, false, false, false],
      ["General", :general, false, false, false, false],
      [nil, nil, false, false, false, false],
      ["General", :general, false, false, false, false],
      ["0.0000", :number, false, false, false, false]
    ]
    actual = expected.each_index.map do |i|
      [styles.number_format(i), styles.format_type(i), styles.date_format?(i), styles.datetime_format?(i), styles.time_format?(i), styles.date_only_format?(i)]
    end
    assert_equal(expected, actual)

    # A String and a Float are outside the signatures, which RBS runtime checks reject first.
    indexes = defined?(RBS::Test) ? [nil, -1, 10, 2**70] : [nil, -1, 10, 2**70, "1", 1.0]
    indexes.each do |index|
      assert_nil(styles.number_format(index), index.inspect)
      assert_nil(styles.format_type(index), index.inspect)
      assert_false(styles.date_format?(index), index.inspect)
      assert_false(styles.datetime_format?(index), index.inspect)
      assert_false(styles.time_format?(index), index.inspect)
      assert_false(styles.date_only_format?(index), index.inspect)
    end

    assert_same(styles.__send__(:format_codes), styles.__send__(:format_codes))
    assert_same(styles.__send__(:format_types), styles.__send__(:format_types))
    assert_equal([true, true, false, false, false, false, false], [0, 0x7FFFFFFF, 0x80000000, -1, nil, "1", 1.0].map { |value| styles.__send__(:style_index?, value) })

    array_form = Xlsxrb::Elements::Styles.new(number_formats: [{ number_format_id: 170, format_code: "hh:mm:ss" }], cell_formats: [{ number_format_id: 170 }])
    assert_equal(["hh:mm:ss", :time], [array_form.number_format(0), array_form.format_type(0)])
    assert_equal([nil, nil, false], [Xlsxrb::Elements::Styles.new.number_format(0), Xlsxrb::Elements::Styles.new.format_type(0), Xlsxrb::Elements::Styles.new.date_format?(0)])
  end

  test "Styles#fonts takes the keywords of a font without changing the given hashes and keeps Font objects" do
    font = Xlsxrb::Elements::Font.new(name: "Calibri")
    inputs = [{ name: "Arial", size: 11, vertical_align: :superscript }, { size: 12 }, { vertical_align: :superscript }, { bold: true }, font]
    snapshot = inputs.map { |f| f.is_a?(Hash) ? f.dup : f }
    fonts = Xlsxrb::Elements::Styles.new(fonts: inputs).fonts
    assert_equal(
      [{ name: "Arial", size: 11, vertical_align: :superscript }, { size: 12 }, { vertical_align: :superscript }, { bold: true }, { name: "Calibri" }],
      fonts.map(&:to_h)
    )
    assert_same(font, fonts.last)
    assert_true(fonts.frozen?)
    assert_equal(snapshot, inputs)
  end

  test "Table gives each column without an id the one of its place" do
    column = Xlsxrb::Elements::TableColumn
    table = Xlsxrb::Elements::Table.new(columns: ["a", { name: "b", totals_row_function: :sum }, column.new(name: "c"), { name: "d", id: 9 }, column.new(name: "e", id: 7)])
    assert_equal([["a", 1], ["b", 2], ["c", 3], ["d", 9], ["e", 7]], table.columns.map { |one| [one.name, one.id] })
    assert_equal(:sum, table.columns[1].totals_row_function)
  end

  test "Table#totals_row_shown? prefers the explicit flag and otherwise reports whether totals_row_count is positive" do
    assert_true(Xlsxrb::Elements::Table.new(ref: "A1:B2", totals_row_shown: true, totals_row_count: 0).totals_row_shown?)
    assert_false(Xlsxrb::Elements::Table.new(ref: "A1:B2", totals_row_shown: false, totals_row_count: 1).totals_row_shown?)
    assert_true(Xlsxrb::Elements::Table.new(ref: "A1:B2", totals_row_count: 2).totals_row_shown?)
    assert_false(Xlsxrb::Elements::Table.new(ref: "A1:B2", totals_row_count: 0).totals_row_shown?)
    assert_false(Xlsxrb::Elements::Table.new(ref: "A1:B2").totals_row_shown?)
  end

  test "SortState holds its conditions as SortConditions and whether it sorts columns" do
    condition = Xlsxrb::Elements::SortCondition.new(ref: "B1:B2", descending: true)
    state = Xlsxrb::Elements::SortState.new(ref: "A1:B2", column_sort: true, conditions: [{ ref: "A1:A2", icon_set: :three_arrows }, condition])
    assert_equal(Xlsxrb::Elements::SortCondition.new(ref: "A1:A2", icon_set: :three_arrows), state.conditions[0])
    assert_same(condition, state.conditions[1])
    assert_true(state.conditions.frozen?)
    assert_true(state.column_sort?)
    assert_equal({ ref: "A1:B2", column_sort: true, conditions: [{ ref: "A1:A2", icon_set: :three_arrows }, { ref: "B1:B2", descending: true }] }, state.to_h)
    assert_equal(state, Xlsxrb::Elements::SortState.new(**state.to_h))
    assert_not_equal(state, state.with(column_sort: false))
    assert_equal(true, state.deconstruct_keys([:column_sort])[:column_sort])

    plain = Xlsxrb::Elements::SortState.new(ref: "A1:B2")
    assert_equal([], plain.conditions)
    assert_false(plain.column_sort?)
    assert_false(Xlsxrb::Elements::SortState.new(column_sort: false).column_sort?)
    assert_true(loaded_object(Xlsxrb::Elements::SortState, column_sort: 1).column_sort?) unless defined?(RBS::Test)
    assert_equal([], Xlsxrb::Elements::SortState.new(conditions: []).conditions)

    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    error = assert_raise(ArgumentError) { Xlsxrb::Elements::SortState.new(conditions: [{ col_id: 0 }]) }
    assert_equal("unknown keyword: :col_id for Xlsxrb::Elements::SortCondition; did you mean :icon_id?", error.message)
    error = assert_raise(ArgumentError) { Xlsxrb::Elements::SortState.new(conditions: { ref: "A1" }) }
    assert_equal("conditions must be an Array or nil (got #{{ ref: "A1" }.inspect})", error.message)
    error = assert_raise(ArgumentError) { Xlsxrb::Elements::SortState.new(conditions: ["A1"]) }
    assert_equal('conditions must hold Elements::SortCondition or Hash values (got "A1")', error.message)
  end

  test "SortCondition is a value with a range and an order, and to_h gives the keywords it was made from" do
    condition = loaded_object(Xlsxrb::Elements::SortCondition, ref: "A1:A9", descending: true, sort_by: "icon", custom_list: "a,b", differential_format_id: 2, icon_set: "3Arrows", icon_id: 1)
    assert_equal(["A1:A9", :icon, "a,b", 2, :three_arrows, 1], [condition.ref, condition.sort_by, condition.custom_list, condition.differential_format_id, condition.icon_set, condition.icon_id])
    assert_true(condition.descending?)
    assert_equal({ ref: "A1:A9", descending: true, sort_by: :icon, custom_list: "a,b", differential_format_id: 2, icon_set: :three_arrows, icon_id: 1 }, condition.to_h)
    assert_equal(condition, Xlsxrb::Elements::SortCondition.new(**condition.to_h))
    assert_equal(condition, condition.with(icon_set: :three_arrows))
    %i[ref descending sort_by custom_list differential_format_id icon_set icon_id].each { |name| assert_not_equal(condition, condition.with(name => nil), name.to_s) }
    assert_true(condition.frozen?)

    plain = Xlsxrb::Elements::SortCondition.new
    assert_true(plain.empty?)
    assert_false(plain.descending?)
    assert_false(Xlsxrb::Elements::SortCondition.new(descending: false).descending?)
    assert_true(loaded_object(Xlsxrb::Elements::SortCondition, descending: 1).descending?) unless defined?(RBS::Test)
    assert_equal([nil] * 6, [plain.ref, plain.sort_by, plain.custom_list, plain.differential_format_id, plain.icon_set, plain.icon_id])
    assert_equal({ descending: false }, Xlsxrb::Elements::SortCondition.new(descending: false).to_h)
    # An icon set that is not one of the schema's names is kept, so that a file that has it still loads.
    assert_equal("9Stars", Xlsxrb::Elements::SortCondition.new(icon_set: "9Stars").icon_set)
    assert_raise(ArgumentError) { Xlsxrb::Elements::SortCondition.new(col_id: 0) }
  end

  test "MetadataRecord.parts gives the parts of an element as its class, made from Hashes of its keywords, and rejects anything else" do
    parts = ->(values) { Xlsxrb::Elements::MetadataRecord.parts(Xlsxrb::Elements::SortCondition, :conditions, values) }
    condition = Xlsxrb::Elements::SortCondition.new(ref: "A1")
    subclassed = Class.new(Xlsxrb::Elements::SortCondition).new
    made = parts.call(Class.new(Array).new([condition, { ref: "B1" }, subclassed, Class.new(Hash)[ref: "C1"], {}]))
    assert_same(condition, made[0])
    assert_same(subclassed, made[2])
    assert_equal([{ ref: "A1" }, { ref: "B1" }, {}, { ref: "C1" }, {}], made.map(&:to_h))
    assert_true(made.frozen?)
    assert_instance_of(Array, made)
    assert_nil(parts.call(nil))
    assert_equal([], parts.call([]))
    assert_true(parts.call([]).frozen?)
    assert_equal([Xlsxrb::Elements::NumberFormat.new(number_format_id: 1)], Xlsxrb::Elements::MetadataRecord.parts(Xlsxrb::Elements::NumberFormat, :formats, [{ number_format_id: 1 }]))

    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    {
      "A1" => 'conditions must be an Array or nil (got "A1")',
      false => "conditions must be an Array or nil (got false)",
      [nil] => "conditions must hold Elements::SortCondition or Hash values (got nil)",
      [condition, "A1"] => 'conditions must hold Elements::SortCondition or Hash values (got "A1")',
      [{ col: 1 }] => "unknown keyword: :col for Xlsxrb::Elements::SortCondition"
    }.each do |values, message|
      assert_equal(message, assert_raise(ArgumentError) { parts.call(values) }.message)
    end
    error = assert_raise(ArgumentError) { Xlsxrb::Elements::MetadataRecord.parts(Xlsxrb::Elements::NumberFormat, :formats, [1]) }
    assert_equal("formats must hold Elements::NumberFormat or Hash values (got 1)", error.message)
  end

  test "Elements::Chart reads the names of the file format as their Symbols and keeps the ones that it does not know" do
    # The parser of a file makes the Symbols itself, so this is the constructor as the library calls it.
    names = {
      type: "barChart", grouping: "clustered", bar_direction: "col", display_blanks_as: "zero", scatter_style: "smoothMarker", split_type: "cust", size_represents: "w",
      legend: { position: "tr", layout: { target: "inner", x_mode: "edge" } }, data_labels: { position: "outEnd", labels: [{ index: 0, position: "inBase", layout: { x_mode: "factor" } }] },
      category_axis: { position: "b", orientation: "minMax", tick_label_position: "nextTo", crosses: "autoZero", label_alignment: "ctr", base_time_unit: "days" },
      value_axis: { position: "l", cross_between: "midCat", display_units: { built_in_unit: "thousands" } }, print_settings: { page_setup: { orientation: "landscape" } },
      series: [{ type: "lineChart", shape: "coneToMax", marker: { symbol: "diamond" }, trendlines: [{ type: "movingAvg" }], error_bars: [{ direction: "y", bar_type: "both", value_type: "fixedVal" }] }]
    }
    chart = LIBRARY_CALL.new_object(Xlsxrb::Elements::Chart, names)
    assert_equal({ type: :bar, grouping: :clustered, bar_direction: :column, display_blanks_as: :zero, scatter_style: :smooth_marker, split_type: :custom, size_represents: :width,
                   legend: { position: :top_right, layout: { target: :inner, x_mode: :edge } }, data_labels: { position: :out_end, labels: [{ index: 0, position: :in_base, layout: { x_mode: :factor } }] },
                   category_axis: { position: :bottom, orientation: :min_max, tick_label_position: :next_to, crosses: :auto_zero, label_alignment: :center, base_time_unit: :days },
                   value_axis: { position: :left, cross_between: :mid_category, display_units: { built_in_unit: :thousands } }, print_settings: { page_setup: { orientation: :landscape } },
                   series: [{ type: :line, shape: :cone_to_max, marker: { symbol: :diamond }, trendlines: [{ type: :moving_average }], error_bars: [{ direction: :y, bar_type: :both, value_type: :fixed_value }] }] }, chart.to_h)

    unknown = Xlsxrb::Elements::Chart.new(type: :bar, legend: { position: "extPos" }, bar_direction: "extDir")
    assert_equal(%w[extPos extDir], [unknown.legend.position, unknown.bar_direction])
  end

  test "ConditionalFormat holds its color scale, data bar, and icon set as value objects made from Hashes of their keywords" do
    color_scale = { thresholds: [{ type: "min" }, { type: "percentile", value: 50 }, { type: "max", value: nil }], colors: ["FF0000", :blue, "00FF00"] }
    data_bar = { thresholds: [{ type: "num", value: 1.5, greater_than_or_equal: false }, { type: :max }], color: "0000FF", min_length: 10, max_length: 80, show_value: false }
    icon_set = { icon_style: "3Arrows", thresholds: [{ type: "percent", value: 33 }, { type: "percent", value: 50 }, { type: "percent", value: 67 }], reverse: true, percent: false, show_value: true }
    given = Marshal.load(Marshal.dump([color_scale, data_bar, icon_set]))
    cf = loaded_object(
      Xlsxrb::Elements::ConditionalFormat,
      sqref: "A1:A9", type: "colorScale", operator: "greaterThan", formulas: 5, time_period: "today",
      color_scale: color_scale, data_bar: data_bar, icon_set: icon_set, bold: true, font_size: 9
    )
    scale = cf.color_scale
    assert_instance_of(Xlsxrb::Elements::ColorScale, scale)
    assert_equal([[:min, nil], [:percentile, "50"], [:max, nil]], scale.thresholds.map { |threshold| [threshold.type, threshold.value] })
    assert_equal(%w[FFFF0000 FF0000FF FF00FF00], scale.colors.map(&:rgb))
    bar = cf.data_bar
    assert_instance_of(Xlsxrb::Elements::DataBar, bar)
    assert_equal([[:number, "1.5", false], "FF0000FF", 10, 80, false],
                 [[bar.thresholds[0].type, bar.thresholds[0].value, bar.thresholds[0].greater_than_or_equal?], bar.color.rgb, bar.min_length, bar.max_length, bar.show_value?])
    icons = cf.icon_set
    assert_instance_of(Xlsxrb::Elements::IconSet, icons)
    assert_equal([:three_arrows, "33", true, false, true], [icons.icon_style, icons.thresholds[0].value, icons.reverse?, icons.percent?, icons.show_value?])
    assert_equal(["5"], cf.formulas)
    assert_equal({ bold: true, font_size: 9 }, options_of(cf))
    assert_equal(given, [color_scale, data_bar, icon_set])
    [scale, bar, icons].each { |part| assert_true(Ractor.shareable?(part), part.class.name) }

    # The value objects themselves are taken, and to_h nests them as the Hashes that make them again.
    again = Xlsxrb::Elements::ConditionalFormat.new(color_scale: scale, data_bar: bar, icon_set: icons)
    assert_equal([scale, bar, icons], [again.color_scale, again.data_bar, again.icon_set])
    assert_equal({ thresholds: [{ type: :number, value: "1.5", greater_than_or_equal: false }, { type: :max }], color: { rgb: "FF0000FF" }, min_length: 10, max_length: 80, show_value: false }, again.to_h[:data_bar])
    [scale, bar, icons].each { |part| assert_equal(part, part.class.new(**part.to_h)) }

    none = Xlsxrb::Elements::ConditionalFormat.new(type: :cell_is)
    assert_equal([nil, nil, nil], [none.color_scale, none.data_bar, none.icon_set])
  end

  test "the parts of a conditional format have the defaults of the schema" do
    elements = Xlsxrb::Elements
    empty = [elements::ColorScale, elements::DataBar, elements::IconSet, elements::ConditionalFormatThreshold].map(&:new)
    empty.each { |part| assert_equal({}, part.to_h) }
    scale, bar, icons, threshold = empty
    assert_equal([[], [], [], []], [scale.thresholds, scale.colors, bar.thresholds, icons.thresholds])
    assert_equal([true, true, true, false, true], [bar.show_value?, icons.percent?, icons.show_value?, icons.reverse?, threshold.greater_than_or_equal?])
    assert_equal([true, false, false, true, true], [bar.with(show_value: true).show_value?, icons.with(percent: false).percent?, icons.with(show_value: false).show_value?, icons.with(reverse: true).reverse?, threshold.with(greater_than_or_equal: true).greater_than_or_equal?])
  end

  test "the parts of a conditional format reject what the builder rejects, and take what a file holds" do
    elements = Xlsxrb::Elements
    scale = elements::ColorScale
    bar = elements::DataBar
    icons = elements::IconSet
    threshold = elements::ConditionalFormatThreshold
    # A name that the schema does not have is kept when a file gives it, and with leaves it alone.
    unknown = loaded_object(icons, icon_style: "9Hats", thresholds: [{ type: "odd", value: "1" }])
    assert_equal(%w[9Hats odd], [unknown.icon_style, unknown.thresholds[0].type])
    assert_equal(["9Hats", true], [unknown.with(reverse: true).icon_style, unknown.with(icon_style: "9Hats", reverse: true).reverse?])
    assert_equal("odd", unknown.thresholds[0].with(value: "2", type: "odd").type)

    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    {
      -> { icons.new(icon_style: "9Hats") } => /\AElements::IconSet icon_style: takes one of :three_arrows, .*, got "9Hats"\z/,
      -> { unknown.with(icon_style: :hats) } => /\AElements::IconSet icon_style: takes one of :three_arrows, .*, got :hats\z/,
      -> { icons.new(reverse: "yes") } => 'Elements::IconSet reverse: takes true or false, got "yes"',
      -> { threshold.new(type: :odd) } => /\AElements::ConditionalFormatThreshold type: takes one of .*, got :odd\z/,
      -> { icons.new(thresholds: [{ type: :odd }]) } => /\AElements::ConditionalFormatThreshold type: takes one of .*, got :odd\z/,
      -> { threshold.new(greater_than_or_equal: 0) } => "Elements::ConditionalFormatThreshold greater_than_or_equal: takes true or false, got 0",
      -> { bar.new(min_length: -1) } => /\AElements::DataBar min_length: takes .*, got -1\z/,
      -> { bar.new.with(show_value: "no") } => 'Elements::DataBar show_value: takes true or false, got "no"',
      -> { bar.new(colour: "FF0000") } => "unknown keyword: :colour for Xlsxrb::Elements::DataBar; did you mean :color?",
      -> { scale.new(colors: "FF0000") } => 'colors must be an Array or nil (got "FF0000")',
      -> { scale.new(thresholds: ["min"]) } => 'thresholds must hold Elements::ConditionalFormatThreshold or Hash values (got "min")',
      -> { loaded_object(elements::ConditionalFormat, color_scale: bar.new) } => /\Acolor_scale must be an Elements::ColorScale, a Hash, or nil \(got /
    }.each do |call, message|
      error = assert_raise(ArgumentError, message.inspect) { call.call }
      message.is_a?(Regexp) ? assert_match(message, error.message) : assert_equal(message, error.message)
    end
  end

  test "the parts of a filter read their flags and enumerations, reject what filter_column rejects, and take what a file holds" do
    elements = Xlsxrb::Elements
    top = elements::Top10Filter
    color = elements::ColorFilter
    condition = elements::CustomFilter
    assert_equal([true, true, false], [top.new, top.new(top: true), top.new(top: false)].map(&:top?))
    assert_equal([false, true, false], [top.new, top.new(percent: true), top.new(percent: false)].map(&:percent?))
    assert_equal([true, true, false], [color.new, color.new(cell_color: true), color.new(cell_color: false)].map(&:cell_color?))
    assert_equal(["false", "1.5", "x", nil], [false, 1.5, "x", nil].map { |value| condition.new(value: value).value })
    assert_equal(%i[greater_than above_average three_arrows month], [loaded_object(condition, operator: "greaterThan").operator, loaded_object(elements::DynamicFilter, type: "aboveAverage").type,
                                                                     loaded_object(elements::IconFilter, icon_set: "3Arrows").icon_set, loaded_object(elements::DateGroupItem, date_time_grouping: "month").date_time_grouping])
    column = loaded_object(elements::FilterColumn, filters: [1, true, "x"], show_button: nil, hidden_button: nil, dynamic_filter: { dynamic_type: :today, value: 1 })
    assert_equal([%w[1 true x], true, false, elements::DynamicFilter.new(type: :today, value: 1)], [column.filters, column.show_button?, column.hidden_button?, column.dynamic_filter])
    # A name that the schema does not have is kept when a file gives it.
    unknown = loaded_object(condition, operator: "near", value: "1")
    assert_equal(%w[near 2], [unknown.operator, unknown.with(value: 2).value])

    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    {
      -> { condition.new(operator: :near) } => /\AElements::CustomFilter operator: takes one of .*, got :near\z/,
      -> { condition.new(operator: "greaterThan") } => 'Elements::CustomFilter operator: takes :greater_than, got "greaterThan"',
      -> { condition.new(val: 1) } => "unknown keyword: :val for Xlsxrb::Elements::CustomFilter; use :value",
      -> { top.new(top: 1) } => "Elements::Top10Filter top: takes true or false, got 1",
      -> { top.new.with(value: "5") } => 'Elements::Top10Filter value: takes a finite number, got "5"',
      -> { color.new(dxf_id: 1) } => "unknown keyword: :dxf_id for Xlsxrb::Elements::ColorFilter; use :differential_format_id",
      -> { elements::DynamicFilter.new(type: :someday) } => /\AElements::DynamicFilter type: takes one of .*, got :someday\z/,
      -> { elements::IconFilter.new(icon_id: -1) } => /\AElements::IconFilter icon_id: takes .*, got -1\z/,
      -> { elements::DateGroupItem.new(year: "2026") } => /\AElements::DateGroupItem year: takes .*, got "2026"\z/,
      -> { elements::FilterColumn.new(filters: "x") } => 'filters must be an Array or nil (got "x")',
      -> { elements::FilterColumn.new(top10: color.new) } => /\Atop10 must be an Elements::Top10Filter, a Hash, or nil \(got /,
      -> { elements::AutoFilter.new(filter_columns: ["x"]) } => 'filter_columns must be a Hash by column index or nil (got ["x"])',
      -> { elements::Worksheet.new(name: "S", auto_filter: 1) } => "auto_filter must be an Elements::AutoFilter, a Hash, or nil (got 1)"
    }.each do |call, message|
      error = assert_raise(ArgumentError, message.inspect) { call.call }
      message.is_a?(Regexp) ? assert_match(message, error.message) : assert_equal(message, error.message)
    end
  end

  test "with moves the filter of a sheet and of a table by its range, and replaces its criteria by those of another filter" do
    elements = Xlsxrb::Elements
    held = { filter_columns: { 0 => ["a"] }, sort_state: { ref: "A2:B9" } }
    other = elements::AutoFilter.new(ref: "A1:B5", filter_columns: { 1 => ["b"] })
    [elements::Worksheet.new(name: "S", auto_filter: "A1:B9", **held), elements::Table.new(name: "T", ref: "A1:B9", auto_filter: { ref: "A1:B9", **held })].each do |owner|
      read = ->(changed) { [changed.auto_filter&.ref, changed.filter_columns.to_h.transform_values(&:filters), changed.sort_state&.ref] }
      assert_equal(["A1:B9", { 0 => ["a"] }, "A2:B9"], read.call(owner))
      assert_equal([owner.filter_columns, owner.sort_state], [owner.auto_filter.filter_columns, owner.auto_filter.sort_state])
      [{ ref: "A1:B7" }, "A1:B7"].each { |range| assert_equal(["A1:B7", { 0 => ["a"] }, "A2:B9"], read.call(owner.with(auto_filter: range))) }
      assert_equal(["A1:B5", { 1 => ["b"] }, nil], read.call(owner.with(auto_filter: other)))
      assert_equal(["A1:B5", { 1 => ["b"] }, nil], read.call(owner.with(auto_filter: other.to_h)))
      assert_equal(["A1:B5", { 0 => ["c"] }, nil], read.call(owner.with(auto_filter: other, filter_columns: { 0 => ["c"] })))
      assert_equal(["A1:B9", {}, "A2:B9"], read.call(owner.with(filter_columns: nil)))
      assert_equal(["A1:B9", { 0 => ["a"] }, nil], read.call(owner.with(sort_state: nil)))
      assert_equal(["A1:B9", { 0 => ["a"] }, "A3:B9"], read.call(owner.with(sort_state: { ref: "A3:B9" })))
      # A table has a filter unless it is told not to.
      assert_nil(owner.with(auto_filter: owner.is_a?(elements::Table) ? false : nil).auto_filter)
    end
  end

  test "RichTextRun holds its font as an Elements::Font, made from a Hash of its keywords, and rejects anything else" do
    font = Xlsxrb::Elements::Font.new(bold: true, underline: :single, vertical_align: :superscript, scheme: :minor, color: Xlsxrb::Elements::Color.new(rgb: "FFFF0000"))
    run_font = ->(given) { Xlsxrb::Elements::RichTextRun.new(text: "a", font: given).font }
    assert_nil(run_font.call(nil))
    assert_same(font, run_font.call(font))
    given = { bold: true, underline: true, vertical_align: :superscript, scheme: :minor, color: "FF0000" }
    assert_equal(font, run_font.call(given))
    assert_equal({ bold: true, underline: true, vertical_align: :superscript, scheme: :minor, color: "FF0000" }, given)
    assert_true(run_font.call(given).frozen?)
    # A font that sets a property to false is kept, because a file can hold it.
    assert_equal({ bold: false }, run_font.call({ bold: false }).to_h)

    # A font with no attribute set is no font, as a run read from a file has none.
    assert_nil(run_font.call({}))
    assert_nil(run_font.call({ bold: nil, underline: false }))
    assert_nil(run_font.call(Xlsxrb::Elements::Font.new))
    assert_equal({ name: "" }, run_font.call({ name: "" }).to_h)

    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    error = assert_raise(ArgumentError) { run_font.call("bold") }
    assert_equal('font must be an Elements::Font, a Hash, or nil (got "bold")', error.message)
    error = assert_raise(ArgumentError) { run_font.call({ sz: 12 }) }
    assert_equal("unknown keyword: :sz for Xlsxrb::Elements::Font; use :size", error.message)
    assert_raise(ArgumentError) { run_font.call({ rgb: "FF0000" }) }
    assert_raise(ArgumentError) { run_font.call([[:bold, true]]) }
  end

  test "RichText#to_h gives the runs as Hashes, and rich text made from it is equal" do
    rich_text = Xlsxrb::Elements::RichText.new(runs: [{ text: "Bold ", font: { bold: true } }, { text: "plain" }])
    hash = rich_text.to_h

    assert_equal({ runs: [{ text: "Bold ", font: { bold: true } }, { text: "plain", font: nil }] }, hash)
    assert_equal([true, true], [hash.frozen?, hash.fetch(:runs).frozen?])
    assert_equal(rich_text, Xlsxrb::Elements::RichText.new(**hash))
    assert_equal({ runs: [] }, Xlsxrb::Elements::RichText.new(runs: []).to_h)
    assert_equal({ "Bold " => true, "plain" => nil }, rich_text.to_h { |run| [run.text, run.font&.bold?] })
  end

  test "RichTextRun#to_h gives the font as a Hash, and a run made from it is equal" do
    run = Xlsxrb::Elements::RichTextRun.new(text: "a", font: { bold: true, size: 12, color: { theme: 1, tint: 0.5 } })
    assert_equal({ text: "a", font: { size: 12, bold: true, color: { theme: 1, tint: 0.5 } } }, run.to_h)
    assert_equal(run, Xlsxrb::Elements::RichTextRun.new(**run.to_h))
    assert_equal({ text: "b", font: nil }, Xlsxrb::Elements::RichTextRun.new(text: "b").to_h)
    assert_equal(run, run.with(text: "a"))
    assert_not_equal(run, run.with(font: { bold: true }))
    assert_equal(12, run.font_size)
    assert_nil(Xlsxrb::Elements::RichTextRun.new(text: "b").font_size)
    assert_nil(Xlsxrb::Elements::RichTextRun.new(text: "b", font: { bold: true }).font_size)
    assert_nil(run.with(font: { size: "12" }).font_size)
  end

  test "Cell.new converts hyperlink, comment, and threaded comment inputs and takes an Integer style_index" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    cell = ->(**kwargs) { Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, **kwargs) }
    assert_equal([5, nil], [cell.call(style_index: 5), cell.call].map(&:style_index))
    assert_equal([{}, true], cell.call(unmapped_data: nil).unmapped_data.then { |u| [u, u.frozen?] })
    assert_equal({ source: 1 }, cell.call(unmapped_data: { source: 1 }).unmapped_data)
    errors = [Xlsxrb::Elements::ValidationError.new(message: "e")]
    assert_same(errors, cell.call(errors: errors).errors)
    assert_true(errors.frozen?)
    strings = ["e"]
    assert_equal([errors, false], [cell.call(errors: strings).errors, strings.frozen?])

    assert_nil(cell.call(hyperlink: "").hyperlink)
    assert_equal(Xlsxrb::Elements::Hyperlink.new(url: "http://a"), cell.call(hyperlink: "http://a").hyperlink)
    assert_equal(Xlsxrb::Elements::Hyperlink.new(url: "u", display: "d"), cell.call(hyperlink: { url: "u", display: "d" }).hyperlink)
    link = Xlsxrb::Elements::Hyperlink.new(url: "x")
    assert_same(link, cell.call(hyperlink: link).hyperlink)

    note = Xlsxrb::Elements::Comment.new(text: "n")
    assert_same(note, cell.call(comment: note).comment)
    assert_nil(cell.call(comment: "").comment)
    assert_equal({ text: "c", visible: false }, cell.call(comment: "c").comment.to_h)
    assert_equal({ text: "h", author: "a", visible: false }, cell.call(comment: { text: "h", author: "a" }).comment.to_h)
    assert_equal({ text: "5", visible: false }, cell.call(comment: 5).comment.to_h)

    reply = Xlsxrb::Elements::ThreadedComment.new(ref: "A1", text: "r")
    threaded = cell.call(threaded_comments: [{ ref: "A1", text: "t" }, reply]).threaded_comments
    assert_equal([Xlsxrb::Elements::ThreadedComment.new(ref: "A1", text: "t"), reply], threaded)
    assert_same(reply, threaded.last)
    assert_true(threaded.frozen?)
    assert_equal([[], true], cell.call.threaded_comments.then { |t| [t, t.frozen?] })
  end

  test "Cell#with keeps every attribute it is not given and replaces the ones it is given" do
    full = Xlsxrb::Elements::Cell.new(
      row_index: 1, column_index: 2, value: 3, formula: "A1", style_index: 4, unmapped_data: { u: 1 }, errors: ["e"],
      hyperlink: "http://a", comment: "c", raw_value: "3", number_format: "0.0", date1904: true, threaded_comments: [{ ref: "C2", text: "t" }]
    )
    kept = full.with
    assert_equal(full.to_h, kept.to_h)
    assert_equal([{ u: 1 }, ["e"]], [kept.unmapped_data, kept.errors.map(&:to_s)])
    changes = {
      row_index: 5, column_index: 6, value: 7, formula: Xlsxrb::Elements::Formula.new(expression: "B1"), style_index: 8,
      raw_value: "7"
    }
    changes.each do |key, value|
      # The text of a value goes with it.
      expected = key == :value ? full.to_h.merge(raw_value: nil) : full.to_h
      assert_equal(expected.merge(key => value), full.with(key => value).to_h, key.inspect)
    end
    # What a cell shows of its worksheet and of the styles is given to those.
    { hyperlink: Xlsxrb::Elements::Hyperlink.new(url: "http://b"), comment: Xlsxrb::Elements::Comment.new(text: "d"), threaded_comments: [], number_format: "0" }.each do |key, value|
      assert_match(/\AThe #{key} given to Elements::Cell#with is not written; give /, rejection { full.with(key => value) })
      assert_equal(full, full.with(key => full.public_send(key)))
    end
    assert_equal({ v: 2 }, full.with(unmapped_data: { v: 2 }).unmapped_data)
    assert_equal(["f"], full.with(errors: ["f"]).errors.map(&:to_s))
    assert_nil(Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0).with(value: 1).to_h[:date1904])
    assert_raise(ArgumentError.new("unknown keyword: :format_code for Xlsxrb::Elements::Cell#with; use :number_format")) { full.with(format_code: "0") }
  end

  test "a cell takes a formula with its result as its value, and a new value is the result of its formula" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    formula = Xlsxrb::Elements::Formula
    sum = formula.new(expression: "SUM(A1)", cached_value: 3)
    cell = ->(**held) { Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, **held) }
    held = ->(made) { [made.value, made.formula_expression, made.formula&.cached_value, made.raw_value] }
    [
      [cell.call(value: sum), [3, "SUM(A1)", 3, nil]], [cell.call(value: sum, formula: "B9"), [3, "B9", nil, nil]],
      [cell.call(value: 1).with(value: sum), [3, "SUM(A1)", 3, nil]], [cell.call(value: 1).with(value: sum, formula: "B9"), [3, "B9", nil, nil]],
      [cell.call(value: sum).with(value: formula.new(expression: "B1", cached_value: 4)), [4, "B1", 4, nil]],
      [cell.call(value: sum).with(value: 9), [9, "SUM(A1)", 9, nil]], [cell.call(value: sum).with(value: 9, formula: nil), [9, nil, nil, nil]],
      # A formula without a result stays without one.
      [cell.call(formula: "A2", value: 2).with(value: 9), [9, "A2", nil, nil]],
      # The text that a file has for a value goes with the value.
      [cell.call(value: 1, raw_value: "1.0").with(value: 1), [1, nil, nil, "1.0"]], [cell.call(value: 1, raw_value: "1.0").with(value: 1.0), [1.0, nil, nil, nil]],
      [cell.call(value: 1, raw_value: "1.0").with(value: 2), [2, nil, nil, nil]], [cell.call(value: 1, raw_value: "1.0").with(value: 2, raw_value: "2.0"), [2, nil, nil, "2.0"]]
    ].each { |made, expected| assert_equal(expected, held.call(made)) }
    shared = cell.call(value: 1, formula: { type: :shared, shared_index: 0 })
    assert_equal(:shared, shared.formula.type)
    without = [cell.call(value: 1), cell.call(formula: ""), shared, cell.call(formula: formula.new(expression: nil, type: :shared, shared_index: 0))]
    assert_equal([[nil, false]] * 4, without.map { |made| [made.formula_expression, made.formula?] })
    assert_equal(["A1", true], cell.call(formula: "=A1").then { |made| [made.formula_expression, made.formula?] })
  end

  test "Cell#with takes a number format next to the index of a style, and names the keyword of a style" do
    cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 1, number_format: "0")
    assert_equal(["0.0", 1], cell.with(number_format: "0.0", style_index: 1).then { |changed| [changed.number_format, changed.style_index] })
    assert_equal("0", cell.with(number_format: "0").number_format)
    assert_equal("The number_format given to Elements::Cell#with is not written; give style_index: the index of a style of the workbook that has the number format", rejection { cell.with(number_format: "0.0") })
    assert_equal("The comment given to Elements::Cell#with is not written; give it to the worksheet with Elements::Worksheet#with(comments:)", rejection { cell.with(comment: "a") })
    assert_equal("unknown keyword: :style for Xlsxrb::Elements::Cell; give the Integer index of a style in the styles of the workbook as :style_index", rejection { cell.with(style: 1) })
  end

  test "a chart keeps the look of its title when a text is given for it" do
    chart = Xlsxrb::Elements::Chart.new(type: :bar, title: { text: "a", font: { size: 20 }, overlay: true })
    changed = chart.with(title: "b", type: :line)
    assert_equal([:line, "b", 20, true], [changed.type, changed.title.text, changed.title.font.size, changed.title.overlay?])
    assert_equal(["c", nil, nil], [chart.with(title: { text: "c" }).title.text, chart.with(title: { text: "c" }).title.font, chart.with(title: nil).title])
    assert_equal("b", Xlsxrb::Elements::Chart.new(type: :bar).with(title: "b").title.text)
    assert_same(chart, chart.with)
  end

  test "each part of a chart names the keyword that replaces a removed one, in new and in with" do
    chart = Xlsxrb::Elements::Chart
    message = "unknown keyword: :bar_dir for Xlsxrb::Elements::Chart; use :bar_direction"
    assert_equal([message, message], [rejection { chart.new(type: :bar, bar_dir: :col) }, rejection { chart.new(type: :bar).with(bar_dir: :col) }])
    klass = Class.new do
      include Xlsxrb::Elements::ChartRecord

      const_set(:PART, :legend)
      const_set(:ALLOWED_KEYWORDS, %i[position].freeze)
      const_set(:VALUE_IVARS, { position: :@position }.freeze)
      const_set(:VALUE_LISTS, [].freeze)
      attr_reader :position
    end
    assert_match(/unknown keyword: :pos for .*; use :position/, rejection { klass.new(pos: :left) })
    # What a file has is held as it is, and does not change afterwards.
    held = klass.holding({ position: [+"future"] })
    assert_equal([["future"], true, true, true], [held.position, held.frozen?, held.position.frozen?, held.position[0].frozen?])
    assert_predicate(klass.holding({ position: +"future" }).position, :frozen?)
  end

  test "a chart takes markers for the series of a type that has them" do
    marked = [{ values: "S!$A$1", marker: { symbol: :dot } }]
    chart = ->(type) { Xlsxrb::Elements::Chart.new(type: type) }
    refused = ->(type) { "keyword :marker for a series of type #{type.inspect} is not written to the file" }
    assert_equal(%i[dot dot], [chart.call(:line).with(series: marked), Xlsxrb::Elements::Chart.new(type: :line, series: marked)].map { |made| made.series[0].marker.symbol })
    assert_equal([refused.call(:bar), refused.call(:area)], [rejection { chart.call(:bar).with(series: marked) }, rejection { Xlsxrb::Elements::Chart.new(type: :area, series: marked) }])
    assert_equal([refused.call(:bar), refused.call(:area)], [rejection { chart.call(:line).with(series: marked, type: :bar) }, rejection { chart.call(:line).with(series: [{ type: :area, **marked[0] }]) }])
    # The markers that the chart has are not written either with a new type of the chart.
    lines = Xlsxrb::Elements::Chart.new(type: :line, series: marked)
    assert_equal([refused.call(:bar)] * 2, [rejection { lines.with(type: :bar) }, rejection { lines.with(type: nil) }])
    assert_equal(%i[scatter dot], lines.with(type: :scatter).then { |made| [made.type, made.series[0].marker.symbol] })
    plain = lines.with(type: :bar, series: lines.series.map { |series| series.with(marker: nil) })
    assert_equal([:bar, nil, "T"], [plain.type, plain.series[0].marker, lines.with(name: "T").name])
    # A series with a type of its own keeps it.
    mixed = Xlsxrb::Elements::Chart.new(type: :combo, series: [{ type: :line, **marked[0] }])
    assert_equal(:bar, mixed.with(type: :bar).type)
  end

  test "AutoFilter.changes_apart gives the criteria that a filter holds as changes of the sheet" do
    apart = ->(changes, held = nil) { Xlsxrb::Elements::AutoFilter.changes_apart(changes, held) }
    filter = Xlsxrb::Elements::AutoFilter.new(ref: "A1:B2", filter_columns: { 0 => ["a"] })
    columns = filter.to_h[:filter_columns]
    assert_equal({ auto_filter: { ref: "A1:B2" }, filter_columns: columns, sort_state: nil }, apart.call({ auto_filter: filter }))
    assert_equal({ auto_filter: { ref: "A1:B2" }, filter_columns: 1, sort_state: nil }, apart.call({ auto_filter: filter, filter_columns: 1 }))
    # What the sheet has already is not a change.
    assert_equal({ name: "S", auto_filter: { ref: "A1:B2" } }, apart.call({ name: "S" }, filter))
    assert_equal({ auto_filter: { ref: "A1:B2" } }, apart.call({ auto_filter: { ref: "A1:B2" } }))
    [{}, { auto_filter: nil }, { auto_filter: "A1:B2" }].each { |changes| assert_equal(changes, apart.call(changes)) }
  end

  test "Image picks a content type from the file extension, defaults from_column to zero, and freezes hash options" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    [1, nil, ["a"]].each do |name|
      message = "Elements::Image filename: takes a String, got #{name.inspect}"
      assert_equal([message] * 3, [{}, { content_type: "image/png" }].map { |more| rejection { Xlsxrb::Elements::Image.new(filename: name, **more) } } +
        [rejection { Xlsxrb::Elements::Image.new(filename: "a.png").with(filename: name) }])
    end

    color = { rgb: "FF0000" }
    image = Xlsxrb::Elements::Image.new(filename: "a.PNG", line: { color: color })
    assert_equal(["image/png", 0], [image.content_type, image.from_column])
    assert_equal([color, false], [image.line.color.to_h.except(:transforms), color.frozen?])
    assert_equal("application/octet-stream", Xlsxrb::Elements::Image.new(filename: "a.xyz").content_type)
    assert_equal("application/octet-stream", Xlsxrb::Elements::Image.new(filename: "noext").content_type)
    assert_equal("x/y", Xlsxrb::Elements::Image.new(filename: "a.png", content_type: "x/y").content_type)
    assert_equal(4, Xlsxrb::Elements::Image.new(filename: "a.png", from_column: 4).from_column)

    %i[hidden no_change_aspect no_crop published].each do |flag|
      assert_equal([true, false, false], [1, false, nil].map { |value| loaded_object(Xlsxrb::Elements::Image, filename: "a.png", flag => value).public_send(:"#{flag}?") }, flag.inspect)
    end
    %i[locks_with_sheet prints_with_sheet].each do |flag|
      assert_equal([true, false, true], [1, false, nil].map { |value| loaded_object(Xlsxrb::Elements::Image, filename: "a.png", flag => value).public_send(:"#{flag}?") }, flag.inspect)
    end
    %i[always_calculate_array assign_to_name data_table_2d data_table_row].each do |flag|
      assert_equal([true, false, false], [1, false, nil].map { |value| loaded_object(Xlsxrb::Elements::Formula, expression: "A1", flag => value).public_send(:"#{flag}?") }, flag.inspect)
    end
  end

  test "CellFormat builds Alignment and CellProtection from hashes and keeps other values as given" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    xf = Xlsxrb::Elements::CellFormat.new(alignment: { horizontal: :center }, protection: { locked: false })
    assert_equal([Xlsxrb::Elements::Alignment.new(horizontal: :center), Xlsxrb::Elements::CellProtection.new(locked: false)], [xf.alignment, xf.protection])
    alignment = Xlsxrb::Elements::Alignment.new(wrap_text: true)
    kept = Xlsxrb::Elements::CellFormat.new(alignment: alignment, protection: "p")
    assert_same(alignment, kept.alignment)
    assert_equal("p", kept.protection)
    assert_equal([nil, nil], Xlsxrb::Elements::CellFormat.new.then { |x| [x.alignment, x.protection] })
  end

  test "DataValidation#with carries hide_drop_down over unless the change sets the drop-down flag itself" do
    hidden = Xlsxrb::Elements::DataValidation.new(sqref: "A1", hide_drop_down: true)
    assert_same(hidden, hidden.with)
    assert_true(hidden.with(prompt: "p").hide_drop_down?)
    assert_false(hidden.with(hide_drop_down: false).hide_drop_down?)
    assert_raise(ArgumentError) { hidden.with(show_drop_down: false) }
    assert_equal({ sqref: "A1", prompt: "x" }, Xlsxrb::Elements::DataValidation.new(sqref: "A1").with(prompt: "x").to_h)
  end

  test "Row#[] with a Range gives one entry for each column it covers, nil where the row has no cell, and counts negative ends from the end" do
    row = Xlsxrb::Elements::Row.new(index: 0, cells: [3, 0, 2].map { |c| Xlsxrb::Elements::Cell.new(row_index: 0, column_index: c, value: c) })
    warnings = capture_warnings do
      {
        (0..3) => [0, nil, 2, 3], (0...3) => [0, nil, 2], (1..1) => [nil], (2..2) => [2], (2...2) => [], (3..1) => [], (2..3) => [2, 3], (2...4) => [2, 3],
        # A column past the last cell is covered as any other column is.
        (2..5) => [2, 3, nil, nil], (5..6) => [nil, nil],
        # A range without a beginning starts at the first column, and one without an end stops at the last cell.
        (..2) => [0, nil, 2], (...2) => [0, nil], (2..) => [2, 3], (1...) => [nil, 2, 3], (4..) => [], (nil..nil) => [0, nil, 2, 3],
        ("A".."C") => [0, nil, 2], ("a"..."c") => [0, nil], (:B..:D) => [nil, 2, 3], ("C"..) => [2, 3], (.."B") => [0, nil],
        # A negative end counts from one past the last cell, which is column 3 here.
        (-2..) => [2, 3], (-1..) => [3], (0..-1) => [0, nil, 2, 3], (0...-1) => [0, nil, 2], (..-2) => [0, nil, 2], (1..-2) => [nil, 2], (-3..-2) => [nil, 2],
        (-2...-1) => [2], (-2..5) => [2, 3, nil, nil], (-1..2) => [], (-1..-2) => [],
        # What lies before the first column is left out.
        (-4..) => [0, nil, 2, 3], (-6..) => [0, nil, 2, 3], (-6..1) => [0, nil], (-1_000_000_000_000..-3) => [0, nil], (0..-5) => [], (-9..-5) => [], (0...-4) => []
      }.each do |range, values|
        selected = row[range]
        assert_equal(values, selected.map { |cell| cell&.value }, range.inspect)
        assert_equal(values.map { |value| value && row.cell_at(value) }, selected, range.inspect)
        assert_true(selected.frozen?, range.inspect)
      end

      empty = Xlsxrb::Elements::Row.new(index: 0, cells: [])
      assert_equal([[], [], [nil, nil], [], [], [nil]], [empty[0..], empty[nil..], empty[0..1], empty[-2..], empty[0..-2], empty[-1..0]])
      # Where a row holds two cells for a column, the first one is the cell of that column, as for cell_at.
      first, second = [1, 2].map { |value| Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 1, value: value) }
      doubled = Xlsxrb::Elements::Row.new(index: 0, cells: [first, second])
      assert_same(first, doubled.cell_at(1))
      assert_same(first, doubled[0..1].last)
    end
    assert_equal("", warnings)
  end

  test "Border holds each side as a BorderSide, made from a Hash of its keywords, and rejects anything else" do
    side = Xlsxrb::Elements::BorderSide.new(style: :double)
    border = Xlsxrb::Elements::Border.new(left: { style: :thin, color: "FF0000" }, right: { color: nil }, top: side, bottom: {})
    assert_equal(Xlsxrb::Elements::BorderSide.new(style: :thin, color: Xlsxrb::Elements::Color.new(rgb: "FFFF0000")), border.left)
    assert_equal([nil, nil], [border.right.style, border.right.color])
    assert_same(side, border.top)
    assert_equal(Xlsxrb::Elements::BorderSide.new, border.bottom)
    assert_nil(border.diagonal)
    assert_true(border.left.frozen?)

    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    sides = %i[left right top bottom diagonal start end vertical horizontal]
    sides.each do |name|
      error = assert_raise(ArgumentError) { Xlsxrb::Elements::Border.new(name => "thin") }
      assert_equal(%(#{name} must be an Elements::BorderSide, a Hash, or nil (got "thin")), error.message)
      error = assert_raise(ArgumentError) { Xlsxrb::Elements::Border.new(name => { width: 1 }) }
      assert_equal("unknown keyword: :width for Xlsxrb::Elements::BorderSide", error.message)
    end
    assert_raise(ArgumentError) { Xlsxrb::Elements::BorderSide.new(color: "not a color") }
  end

  test "MetadataRecord.part gives a part of an element as its class, made from a Hash of its keywords, and rejects anything else" do
    part = ->(value) { Xlsxrb::Elements::MetadataRecord.part(Xlsxrb::Elements::NumberFormat, :number_format, value) }
    format = Xlsxrb::Elements::NumberFormat.new(number_format_id: 164, format_code: "0.00")
    assert_same(format, part.call(format))
    subclassed = Class.new(Xlsxrb::Elements::NumberFormat).new
    assert_same(subclassed, part.call(subclassed))
    assert_nil(part.call(nil))
    assert_equal(format, part.call({ number_format_id: 164, format_code: "0.00" }))
    assert_equal(format, part.call(Class.new(Hash)[number_format_id: 164, format_code: "0.00"]))
    assert_equal(Xlsxrb::Elements::NumberFormat.new, part.call({}))
    assert_equal(Xlsxrb::Elements::BorderSide.new(style: :thin), Xlsxrb::Elements::MetadataRecord.part(Xlsxrb::Elements::BorderSide, :left, { style: :thin }))

    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    error = assert_raise(ArgumentError) { part.call("0.00") }
    assert_equal('number_format must be an Elements::NumberFormat, a Hash, or nil (got "0.00")', error.message)
    error = assert_raise(ArgumentError) { Xlsxrb::Elements::MetadataRecord.part(Xlsxrb::Elements::BorderSide, :left, [1]) }
    assert_equal("left must be an Elements::BorderSide, a Hash, or nil (got [1])", error.message)
    error = assert_raise(ArgumentError) { part.call({ code: "0.00" }) }
    assert_equal("unknown keyword: :code for Xlsxrb::Elements::NumberFormat", error.message)
  end

  test "DifferentialFormat holds its number format as a NumberFormat, and to_h gives the keywords it was made from" do
    format = Xlsxrb::Elements::NumberFormat.new(number_format_id: 164, format_code: "0.00")
    assert_equal([164, "0.00"], [format.number_format_id, format.format_code])
    assert_equal({ number_format_id: 164, format_code: "0.00" }, format.to_h)
    assert_equal(format, Xlsxrb::Elements::NumberFormat.new(**format.to_h))
    assert_not_equal(format, format.with(number_format_id: 165))
    assert_not_equal(format, format.with(format_code: "0.0"))
    assert_equal({ number_format_id: 164, format_code: "0.00" }, format.deconstruct_keys(nil))
    assert_true(format.frozen?)
    assert_true(Xlsxrb::Elements::NumberFormat.new.empty?)
    assert_equal([nil, nil], [Xlsxrb::Elements::NumberFormat.new.number_format_id, Xlsxrb::Elements::NumberFormat.new.format_code])

    dxf = Xlsxrb::Elements::DifferentialFormat.new(number_format: { number_format_id: 164, format_code: "0.00" })
    assert_equal(format, dxf.number_format)
    assert_same(format, Xlsxrb::Elements::DifferentialFormat.new(number_format: format).number_format)
    assert_nil(Xlsxrb::Elements::DifferentialFormat.new.number_format)
    assert_equal({ number_format: { number_format_id: 164, format_code: "0.00" } }, dxf.to_h)
    assert_equal(dxf, Xlsxrb::Elements::DifferentialFormat.new(**dxf.to_h))

    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    error = assert_raise(ArgumentError) { Xlsxrb::Elements::DifferentialFormat.new(number_format: "0.00") }
    assert_equal('number_format must be an Elements::NumberFormat, a Hash, or nil (got "0.00")', error.message)
    assert_raise(ArgumentError) { Xlsxrb::Elements::DifferentialFormat.new(number_format: { code: "0.00" }) }
  end

  test "BorderSide is a value with a style and a color, and to_h gives the keywords it was made from" do
    side = loaded_object(Xlsxrb::Elements::BorderSide, style: "mediumDashed", color: { theme: 1, tint: 0.5 })
    assert_equal([:medium_dashed, Xlsxrb::Elements::Color.new(theme: 1, tint: 0.5)], [side.style, side.color])
    assert_equal({ style: :medium_dashed, color: { theme: 1, tint: 0.5 } }, side.to_h)
    assert_equal(side, Xlsxrb::Elements::BorderSide.new(**side.to_h))
    assert_equal(side, side.with(style: :medium_dashed))
    assert_not_equal(side, side.with(style: :thin))
    assert_not_equal(side, side.with(color: nil))
    assert_equal({ style: :medium_dashed, color: side.color }, side.deconstruct_keys(nil))
    assert_true(side.frozen?)
    assert_true(Xlsxrb::Elements::BorderSide.new.empty?)
    # A style that is not one of the schema's names is kept, so that a file that has it still loads.
    assert_equal("wavy", Xlsxrb::Elements::BorderSide.new(style: "wavy").style)
    # A Border gives its sides as Hashes from to_h, as it gives every nested record.
    assert_equal({ left: side.to_h, outline: false }, Xlsxrb::Elements::Border.new(left: side, outline: false).to_h)
  end

  test "MetadataRecord#to_h converts nested records and structs to hashes, keeps rich text, and has each option under its own key" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    point = Struct.new(:a)
    assert_equal({ sqref: "A1", bold: true, font_size: 9 }, loaded_object(Xlsxrb::Elements::ConditionalFormat, sqref: "A1", bold: true, font_size: 9).to_h.slice(:sqref, :bold, :font_size))
    assert_equal(
      { heading_pairs: [["Worksheets", 2], { a: 1 }], titles_of_parts: ["Sheet1"] },
      Xlsxrb::Elements::AppProperties.new(heading_pairs: [["Worksheets", 2], point.new(1)], titles_of_parts: ["Sheet1"]).to_h
    )
    pairs = Class.new(Array)
    assert_equal(
      { heading_pairs: [["Worksheets", 2], { a: 1 }] },
      Xlsxrb::Elements::AppProperties.new(heading_pairs: pairs[pairs["Worksheets", 2].freeze, point.new(1)]).to_h
    )
    rich = Xlsxrb::Elements::RichText.new(runs: [Xlsxrb::Elements::RichTextRun.new(text: "x")])
    assert_same(rich, Xlsxrb::Elements::Comment.new(ref: "A1", text: rich).to_h[:text])
  end

  test "Cell.normalize_formula strips a leading equals sign, maps hash keys to Formula attributes, and drops empty formulas" do
    formula = ->(expression, **attrs) { Xlsxrb::Elements::Formula.new(expression: expression, **attrs) }
    given = formula.call("A1")
    assert_same(given, Xlsxrb::Elements::Cell.normalize_formula(given))
    full = {
      expression: "E1", type: :array, ref: "E1:E2", shared_index: 1, calculate_always: true, always_calculate_array: true, assign_to_name: true,
      data_table_2d: true, data_table_row: true, data_table_ref1: "A1", data_table_ref2: "B1"
    }
    {
      "=SUM(A1)" => formula.call("SUM(A1)"), "B1" => formula.call("B1"), 42 => formula.call("42"), :"=G1" => formula.call("G1"),
      { expression: "=C1", cached_value: 3 } => formula.call("C1", cached_value: 3), { formula: "D1", value: 4 } => formula.call("D1", cached_value: 4),
      { formula: "D1", cached_value: 5, value: 4 } => formula.call("D1", cached_value: 5), { expression: "X1", formula: "D1" } => formula.call("X1"),
      { expression: :F1 } => formula.call("F1"), { shared: true } => formula.call(""), { shared_index: "2" } => formula.call("", shared_index: 2),
      full => formula.call("E1", **full.except(:expression))
    }.each do |given_formula, expected|
      assert_equal(expected, Xlsxrb::Elements::Cell.normalize_formula(given_formula), given_formula.inspect)
    end
    [nil, "=", "", {}, { expression: "=" }, :"="].each do |empty|
      assert_nil(Xlsxrb::Elements::Cell.normalize_formula(empty), empty.inspect)
    end
  end

  test "Fill normalizes the pattern and colors and holds its gradient as a GradientFill" do
    gradient = { type: :path, degree: 90, stops: [{ position: 0, color: "FF0000" }, { position: 1 }] }
    fill = Xlsxrb::Elements::Fill.new(pattern_type: :solid, foreground_color: "00FF00", background_color: :red, gradient: gradient)
    assert_equal(:solid, fill.pattern_type)
    assert_equal([Xlsxrb::Elements::Color.new(rgb: "FF00FF00"), Xlsxrb::Elements::Color.new(rgb: "FFFF0000")], [fill.foreground_color, fill.background_color])
    stop = Xlsxrb::Elements::GradientStop
    expected = Xlsxrb::Elements::GradientFill.new(type: :path, degree: 90.0, stops: [stop.new(position: 0.0, color: "FFFF0000"), stop.new(position: 1.0)])
    assert_equal(expected, fill.gradient)
    assert_true(fill.gradient.eql?(expected))
    assert_equal({ type: :path, degree: 90, stops: [{ position: 0, color: "FF0000" }, { position: 1 }] }, gradient)
    assert_same(expected, Xlsxrb::Elements::Fill.new(gradient: expected).gradient)
    assert_nil(Xlsxrb::Elements::Fill.new.gradient)
    # to_h gives the gradient and its stops as the Hashes the constructors take.
    as_hash = { type: :path, degree: 90.0, stops: [{ position: 0.0, color: { rgb: "FFFF0000" } }, { position: 1.0 }] }
    assert_equal(as_hash, fill.to_h[:gradient])
    assert_equal(fill, Xlsxrb::Elements::Fill.new(**fill.to_h))
    assert_not_equal(fill, fill.with(gradient: { type: :path, degree: 91 }))

    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    {
      "x" => 'gradient must be an Elements::GradientFill, a Hash, or nil (got "x")',
      { angle: 5 } => "unknown keyword: :angle for Xlsxrb::Elements::GradientFill",
      { stops: "raw" } => 'stops must be an Array or nil (got "raw")',
      { stops: ["raw"] } => 'stops must hold Elements::GradientStop or Hash values (got "raw")',
      { stops: [{ pos: 0 }] } => "unknown keyword: :pos for Xlsxrb::Elements::GradientStop"
    }.each do |bad, message|
      assert_equal(message, assert_raise(ArgumentError) { Xlsxrb::Elements::Fill.new(gradient: bad) }.message)
    end
  end

  test "GradientFill is a value with a kind, numbers kept as Floats, and stops" do
    stop = Xlsxrb::Elements::GradientStop.new(position: 1, color: :red)
    gradient = Xlsxrb::Elements::GradientFill.new(type: :path, degree: 45, left: 0, right: 1, top: Rational(1, 4), bottom: Rational(3, 4), stops: [{ position: 0, color: "FFFFFF" }, stop])
    assert_equal(:path, gradient.type)
    numbers = [gradient.degree, gradient.left, gradient.right, gradient.top, gradient.bottom]
    assert_equal([[Float, 45.0], [Float, 0.0], [Float, 1.0], [Float, 0.25], [Float, 0.75]], numbers.map { |value| [value.class, value] })
    assert_equal([Xlsxrb::Elements::GradientStop.new(position: 0.0, color: "FFFFFFFF"), stop], gradient.stops)
    assert_same(stop, gradient.stops[1])
    assert_true(gradient.stops.frozen?)
    as_hash = { type: :path, degree: 45.0, left: 0.0, right: 1.0, top: 0.25, bottom: 0.75, stops: [{ position: 0.0, color: { rgb: "FFFFFFFF" } }, { position: 1.0, color: { rgb: "FFFF0000" } }] }
    assert_equal(as_hash, gradient.to_h)
    copy = Xlsxrb::Elements::GradientFill.new(**gradient.to_h)
    assert_equal([true, true, true], [gradient == copy, gradient.eql?(copy), gradient.hash == copy.hash])
    %i[type degree left right top bottom stops].each { |name| assert_not_equal(gradient, gradient.with(name => nil), name.to_s) }
    assert_true(gradient.frozen?)

    plain = Xlsxrb::Elements::GradientFill.new
    assert_equal([nil] * 6, [plain.type, plain.degree, plain.left, plain.right, plain.top, plain.bottom])
    assert_equal([], plain.stops)
    assert_true(plain.stops.frozen?)
    assert_equal(plain, Xlsxrb::Elements::GradientFill.new(stops: []))
    assert_equal({ stops: [] }, plain.to_h)
    assert_true(plain.empty?)
    # A kind that is not one of the schema's names is kept, so that a file that has it still loads.
    assert_equal("radial", Xlsxrb::Elements::GradientFill.new(type: "radial").type)
    assert_raise(ArgumentError) { Xlsxrb::Elements::GradientFill.new(angle: 5) }
  end

  test "GradientStop is a value with a position kept as a Float and a color" do
    color = Xlsxrb::Elements::Color.new(theme: 4, tint: -0.5)
    stop = Xlsxrb::Elements::GradientStop.new(position: 1, color: color)
    assert_equal([Float, 1.0], [stop.position.class, stop.position])
    assert_same(color, stop.color)
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), Xlsxrb::Elements::GradientStop.new(color: "FF0000").color)
    assert_equal({ position: 1.0, color: { theme: 4, tint: -0.5 } }, stop.to_h)
    copy = Xlsxrb::Elements::GradientStop.new(**stop.to_h)
    assert_equal([true, true, true], [stop == copy, stop.eql?(copy), stop.hash == copy.hash])
    %i[position color].each { |name| assert_not_equal(stop, stop.with(name => nil), name.to_s) }
    assert_true(stop.frozen?)
    plain = Xlsxrb::Elements::GradientStop.new
    assert_equal([nil, nil], [plain.position, plain.color])
    assert_true(plain.empty?)
    assert_raise(ArgumentError) { Xlsxrb::Elements::GradientStop.new(pos: 0) }
    assert_raise(ArgumentError) { Xlsxrb::Elements::GradientStop.new(color: "nope") }
  end

  test "FilterColumn rejects the names that its criteria had before 0.4.0" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    column = Xlsxrb::Elements::FilterColumn
    {
      { custom_filters: [{ operator: :equal, val: 1 }] } => "custom_filters; use :value", { dynamic_filter: { "val" => 1 } } => "dynamic_filter; use :value",
      { top10: { val: 1 } } => "top10; use :value", { color_filter: { val: 1 } } => "color_filter; use :value"
    }.each do |given, message|
      [-> { column.new(**given) }, -> { column.new(column_id: 0).with(**given) }, -> { column.from_spec(0, given) }].each do |call|
        assert_raise(ArgumentError.new("unknown keyword: :val for filter_column #{message}"), &call)
      end
    end
    %i[custom dynamic top10 color_filter].each do |type|
      assert_raise(ArgumentError.new("unknown keyword: :val for filter_column type: #{type.inspect}; use :value")) { column.from_spec(0, { type: type, val: 1 }) }
    end
  end

  test "FilterColumn.from_spec builds each filter type and to_spec turns it back into the same spec" do
    filter_column = Xlsxrb::Elements::FilterColumn
    two = [{ operator: :less_than, value: "1" }, { operator: :greater_than, value: "9" }]
    [
      [{ type: :filters, values: "x", blank: true, hidden_button: true, show_button: false },
       { column_id: 3, filters: ["x"], hidden_button: true, show_button: false, blank: true },
       { type: :filters, values: ["x"], blank: true, hidden_button: true, show_button: false }],
      [{ type: "custom", operator: :greater_than, value: 5 }, { column_id: 3, custom_filters: [{ operator: :greater_than, value: "5" }], hidden_button: false, show_button: true },
       { type: :custom, operator: :greater_than, value: "5" }],
      # Both of one condition match, and a flag that is off is not written.
      [{ type: :custom, filters: two.first(1), and: true }, { column_id: 3, custom_filters: two.first(1), hidden_button: false, show_button: true }, { type: :custom, **two.first }],
      [{ type: :custom, filters: two, and: false }, { column_id: 3, custom_filters: two, hidden_button: false, show_button: true }, { type: :custom, filters: two }],
      [{ type: :filters, values: [1, true], blank: false, calendar_type: "gregorian", date_group_items: [{ date_time_grouping: "year", year: 2026 }] },
       { column_id: 3, filters: %w[1 true], calendar_type: :gregorian, date_group_items: [{ date_time_grouping: :year, year: 2026 }], hidden_button: false, show_button: true },
       { type: :filters, values: %w[1 true], calendar_type: :gregorian, date_group_items: [{ date_time_grouping: :year, year: 2026 }] }],
      [{ type: :custom, filters: two, and: true }, { column_id: 3, custom_filters: two, hidden_button: false, show_button: true, custom_filters_and: true },
       { type: :custom, filters: two, and: true }],
      [{ type: :dynamic, dynamic_type: "today", value: 5, hidden_button: nil, show_button: nil }, { column_id: 3, dynamic_filter: { type: :today, value: 5 }, hidden_button: false, show_button: true },
       { type: :dynamic, dynamic_type: :today, value: 5 }],
      [{ type: :top10, top: true, value: 3 }, { column_id: 3, top10: { top: true, value: 3 }, hidden_button: false, show_button: true }, { type: :top10, top: true, value: 3 }],
      [{ type: :color_filter, differential_format_id: 1 }, { column_id: 3, color_filter: { differential_format_id: 1 }, hidden_button: false, show_button: true }, { type: :color_filter, differential_format_id: 1 }],
      [{ type: :color_filter, cell_color: true }, { column_id: 3, color_filter: {}, hidden_button: false, show_button: true }, { type: :color_filter }],
      [{ type: :color_filter, cell_color: false }, { column_id: 3, color_filter: { cell_color: false }, hidden_button: false, show_button: true }, { type: :color_filter, cell_color: false }],
      [{ type: :icon_filter, icon_set: :three_arrows, icon_id: 0 }, { column_id: 3, icon_filter: { icon_set: :three_arrows, icon_id: 0 }, hidden_button: false, show_button: true },
       { type: :icon_filter, icon_set: :three_arrows, icon_id: 0 }],
      [{ filters: ["a"], column_id: 99 }, { column_id: 3, filters: ["a"], hidden_button: false, show_button: true }, { type: :filters, values: ["a"] }]
    ].each do |spec, attributes, round_trip|
      column = filter_column.from_spec(3, spec)
      assert_equal(attributes, column.to_h, spec.inspect)
      assert_equal(round_trip, column.to_spec, spec.inspect)
    end
    { :bogus => "unknown filter type: :bogus", "bogus" => 'unknown filter type: "bogus"' }.each do |type, message|
      assert_raise(ArgumentError.new(message)) { filter_column.from_spec(1, { type: type }) }
    end

    {
      filter_column.new(filters: [], blank: true) => { type: :filters, values: [], blank: true },
      filter_column.new(blank: true) => { type: :filters, values: [], blank: true },
      filter_column.new(filters: []) => {},
      filter_column.new(custom_filters: []) => {},
      filter_column.new(custom_filters: two, custom_filters_and: false) => { type: :custom, filters: two, and: false },
      filter_column.new(custom_filters: two) => { type: :custom, filters: two },
      filter_column.new(hidden_button: nil, show_button: nil) => {}
    }.each do |column, spec|
      assert_equal(spec, column.to_spec, column.inspect)
    end
    assert_false(filter_column.new(hidden_button: nil).hidden_button?)
    assert_true(filter_column.new(show_button: nil).show_button?)
  end

  test "CoreProperties and CustomProperty store a given Time as UTC without changing the given Time" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    given = Array.new(3) { Time.new(2026, 1, 2, 3, 4, 5, "+09:00") }
    core = Xlsxrb::Elements::CoreProperties.new(created: given[0], modified: given[1])
    custom = Xlsxrb::Elements::CustomProperty.new(name: "Due", value: given[2])
    utc = Time.utc(2026, 1, 1, 18, 4, 5)
    [core.created, core.modified, custom.value].each do |stored|
      assert_equal([utc, true], [stored, stored.utc?])
    end
    given.each do |time|
      assert_equal([false, 32_400], [time.utc?, time.utc_offset])
    end

    date_time = DateTime.new(2026, 3, 4, 5, 6, 7, "+09:00")
    from_dates = Xlsxrb::Elements::CoreProperties.new(created: date_time, modified: Date.new(2026, 3, 4))
    from_date_time = Xlsxrb::Elements::CustomProperty.new(name: "Due", value: date_time).value
    from_date = Xlsxrb::Elements::CustomProperty.new(name: "Due", value: Date.new(2026, 3, 4)).value
    [[from_dates.created, Time.utc(2026, 3, 3, 20, 6, 7)], [from_date_time, Time.utc(2026, 3, 3, 20, 6, 7)],
     [from_dates.modified, Time.utc(2026, 3, 4)], [from_date, Time.utc(2026, 3, 4)]].each do |stored, expected|
      assert_equal([expected, true], [stored, stored.utc?])
    end

    assert_raise(ArgumentError.new("Invalid created timestamp: :x (expected Time, Date, or ISO-8601 String)")) { Xlsxrb::Elements::CoreProperties.new(created: :x) }
    assert_raise(ArgumentError.new('Invalid modified timestamp: "x" (expected Time, Date, or ISO-8601 String)')) { Xlsxrb::Elements::CoreProperties.new(modified: "x") }
    {
      float: "Invalid float custom property value: :x (expected finite Numeric)",
      boolean: "Invalid boolean custom property value: :x (expected true or false)",
      date: "Invalid date custom property value: :x (expected Time, Date, or ISO-8601 String)"
    }.each do |type, message|
      assert_raise(ArgumentError.new(message)) { Xlsxrb::Elements::CustomProperty.new(name: "Due", value: :x, type: type) }
    end
  end

  test "CustomProperty infers or validates its type and converts the value to that type" do
    prop = Xlsxrb::Elements::CustomProperty
    { 1 => :integer, 1.5 => :float, true => :boolean, false => :boolean, Time.at(0) => :date, Date.new(2024, 1, 2) => :date,
      DateTime.new(2024, 1, 2) => :date, "s" => :string, :sym => :string, nil => :string }.each do |value, type|
      assert_equal(type, prop.normalize_type!(nil, value), value.inspect)
    end
    assert_equal(:float, prop.normalize_type!(:float, nil))
    types = ":string, :integer, :float, :boolean, :date"
    {
      :int => "Invalid custom property type: :int (expected one of #{types}); use :integer",
      :i4 => "Invalid custom property type: :i4 (expected one of #{types}); use :integer",
      "string" => "Invalid custom property type: \"string\" (expected one of #{types})",
      :bogus => "Invalid custom property type: :bogus (expected one of #{types})"
    }.each do |type, message|
      assert_raise(ArgumentError.new(message)) { prop.normalize_type!(type, 1) }
    end

    utc = Time.utc(2024, 1, 1, 18, 4, 5)
    [
      [2_147_483_647, :integer, 2_147_483_647], [-2_147_483_648, :integer, -2_147_483_648], [3, :float, 3.0], [true, :boolean, true], [false, :boolean, false],
      [nil, :boolean, nil], [5, :string, "5"], [Time.new(2024, 1, 2, 3, 4, 5, "+09:00"), :date, utc], [DateTime.new(2024, 1, 2, 3, 4, 5, "+09:00"), :date, utc],
      [Date.new(2024, 1, 2), :date, Time.utc(2024, 1, 2)], ["2024-01-02", :date, Time.utc(2024, 1, 2)], ["2024-01-02T03:04:05+09:00", :date, utc]
    ].each do |value, type, expected|
      result = prop.normalize_value(value, type)
      assert_equal(expected, result, value.inspect)
      assert_equal(expected.class, result.class, value.inspect)
      assert_true(result.utc?, value.inspect) if type == :date
    end
    range = "-2147483648..2147483647"
    [
      [2_147_483_648, :integer, "Invalid integer custom property value: 2147483648 (outside signed 32-bit vt:i4 range #{range})"],
      [-2_147_483_649, :integer, "Invalid integer custom property value: -2147483649 (outside signed 32-bit vt:i4 range #{range})"],
      ["1", :integer, 'Invalid integer custom property value: "1" (expected Integer)'],
      [1.0, :integer, "Invalid integer custom property value: 1.0 (expected Integer)"],
      [Float::NAN, :float, "Invalid float custom property value: NaN (expected finite Numeric)"],
      [Float::INFINITY, :float, "Invalid float custom property value: Infinity (expected finite Numeric)"],
      ["1.5", :float, 'Invalid float custom property value: "1.5" (expected finite Numeric)'],
      [Rational(10**400, 3), :float, "Invalid float custom property value: (#{10**400}/3) (expected finite Numeric)"],
      [1, :boolean, "Invalid boolean custom property value: 1 (expected true or false)"],
      ["2024-13-45", :date, 'Invalid date timestamp: "2024-13-45" (expected Time, Date, or ISO-8601 String)'],
      ["x2024-01-02", :date, 'Invalid date timestamp: "x2024-01-02" (expected Time, Date, or ISO-8601 String)'],
      ["2024-01-02x", :date, 'Invalid date timestamp: "2024-01-02x" (expected Time, Date, or ISO-8601 String)'],
      [5, :date, "Invalid date custom property value: 5 (expected Time, Date, or ISO-8601 String)"]
    ].each do |value, type, message|
      assert_raise(ArgumentError.new(message)) { prop.normalize_value(value, type) }
    end

    five = prop.new(name: "n", value: 5)
    assert_equal("5", five.to_s)
    assert_equal("", prop.new(name: "n").to_s)
    assert_true(five == 5)
    assert_false(five == 6)
    assert_true(five == prop.new(name: "n", value: 5))
    assert_false(five == prop.new(name: "m", value: 5))
  end

  test "Enums.normalize_input! names the option, lists up to 12 canonical Symbols, and suggests the closest one" do
    enums = Xlsxrb::Elements::Enums
    assert_equal(:greater_than, enums.normalize_input!(:cf_operator, :greater_than))
    assert_nil(enums.normalize_input!(:cf_operator, nil))
    operators = ":less_than, :less_than_or_equal, :equal, :not_equal, :greater_than_or_equal, :greater_than, :between, :not_between, :contains_text, :not_contains, :begins_with, :ends_with"
    {
      [:cf_operator, "greaterThan", {}] => "Invalid cf_operator: \"greaterThan\" (expected a canonical Symbol such as #{operators}); did you mean :greater_than?",
      [:cf_operator, "greater_than", { name: :operator }] => "Invalid operator: \"greater_than\" (expected a canonical Symbol such as #{operators}); did you mean :greater_than?",
      [:cf_operator, :greaterThan, {}] => "Invalid cf_operator: :greaterThan (expected a canonical Symbol such as #{operators}); did you mean :greater_than?",
      [:cf_operator, "greter_than", {}] => "Invalid cf_operator: \"greter_than\" (expected a canonical Symbol such as #{operators}); did you mean :greater_than?",
      [:cf_operator, "zzzz", {}] => "Invalid cf_operator: \"zzzz\" (expected a canonical Symbol such as #{operators})",
      [:cf_operator, 5, {}] => "Invalid cf_operator: 5 (expected a canonical Symbol such as #{operators})",
      [:header_footer_position, "LH", {}] => "Invalid header_footer_position: \"LH\" (expected a canonical Symbol such as :left_header, :center_header, :right_header, :left_footer, :center_footer, :right_footer, :left_header_even, :center_header_even, ... (18 values)); did you mean :left_header?",
      [:header_footer_position, :LH, {}] => "Invalid header_footer_position: :LH (expected a canonical Symbol such as :left_header, :center_header, :right_header, :left_footer, :center_footer, :right_footer, :left_header_even, :center_header_even, ... (18 values)); did you mean :left_header?",
      [:border_style, "zzzz", {}] => 'Invalid border_style: "zzzz" (expected a canonical Symbol such as :none, :thin, :medium, :dashed, :dotted, :thick, :double, :hair, ... (14 values))',
      [:sheet_state, "veryHidden", { name: "state" }] => 'Invalid state: "veryHidden" (expected a canonical Symbol such as :visible, :hidden, :very_hidden); did you mean :very_hidden?'
    }.each do |(category, value, kwargs), message|
      assert_raise(ArgumentError.new(message)) { enums.normalize_input!(category, value, **kwargs) }
    end
  end

  test "Enums.from_xml and Enums.to_xml map known values and pass unknown values through" do
    enums = Xlsxrb::Elements::Enums
    { :greater_than => :greater_than, :greaterThan => :greater_than, :nope => :nope, "greaterThan" => :greater_than, "nope" => "nope", 5 => 5, nil => nil }.each do |given, expected|
      assert_equal(expected, enums.from_xml(:cf_operator, given), given.inspect)
    end
    { :greater_than => "greaterThan", :unknown_sym => "unknown_sym", "raw" => "raw", 5 => "5", nil => nil }.each do |given, expected|
      assert_equal(expected, enums.to_xml(:cf_operator, given), given.inspect)
    end
    assert_true(enums.symbols_for(:cf_operator).frozen?)
  end

  # The values that contained a word that OOXML shortens: the Symbol of the 0.3 series and the Symbol of 0.4.0, by category.
  RENAMED_ENUM_VALUES = {
    cfvo_type: { num: :number },
    totals_row_function: { count_nums: :count_numbers, std_dev: :standard_deviation, var: :variance },
    data_consolidate_function: {
      count_nums: :count_numbers, std_dev: :standard_deviation, std_devp: :standard_deviation_p, var: :variance, varp: :variance_p
    },
    chart_axis_cross_between: { mid_cat: :mid_category },
    chart_split_type: { cust: :custom, pos: :position, val: :value },
    chart_trendline_type: { exp: :exponential, log: :logarithmic, moving_avg: :moving_average, poly: :polynomial },
    chart_error_value_type: { cust: :custom, fixed_val: :fixed_value, std_dev: :standard_deviation, std_err: :standard_error }
  }.freeze

  test "Enums holds the Symbol that spells the word out, and names it for the Symbol of the 0.3 series" do
    enums = Xlsxrb::Elements::Enums
    RENAMED_ENUM_VALUES.each do |category, values|
      values.each do |old, new|
        token = enums.to_xml(category, new)
        assert_equal(new, enums.normalize_input!(category, new))
        [old, old.name, token].each do |given|
          error = assert_raise(ArgumentError) { enums.normalize_input!(category, given, name: :value) }
          assert_true(error.message.start_with?("Invalid value: #{given.inspect} ") && error.message.end_with?("; did you mean #{new.inspect}?"), error.message)
        end
        assert_equal([new, new, new], [new, token, token.to_sym].map { |given| enums.from_xml(category, given) }, new.inspect)
        assert_equal([token, token], [enums.to_xml(category, new), enums.to_xml(category, token)], new.inspect)
        # The text of a Symbol is not taken where a file is read: a String that is no token stays as it is.
        assert_equal(new.name == token ? new : new.name, enums.from_xml(category, new.name), new.inspect)
        assert_equal([true, false], [new, old].map { |value| enums.symbols_for(category).include?(value) }, new.inspect)
        assert_true(enums.xml_values_for(category).include?(token), new.inspect)
      end
    end
    # The Symbol of another category is not taken.
    assert_equal(%w[number variance_p], [enums.to_xml(:totals_row_function, :number), enums.to_xml(:totals_row_function, :variance_p)])
    assert_raise(ArgumentError) { enums.normalize_input!(:totals_row_function, :number) }
    assert_raise(ArgumentError) { enums.normalize_input!(:totals_row_function, :variance_p) }
  end

  test "Enums.normalize_input! lists and suggests the Symbols that spell the words out" do
    enums = Xlsxrb::Elements::Enums
    expected = "(expected a canonical Symbol such as :custom, :fixed_value, :percentage, :standard_deviation, :standard_error)"
    {
      "stdDev" => ":standard_deviation", :stdDev => ":standard_deviation", "std_dev" => ":standard_deviation", "standard_deviation" => ":standard_deviation",
      "percentage" => ":percentage", :standard_eror => ":standard_error", "fixed_vale" => ":fixed_value", "zzzz" => nil, :std_er => nil
    }.each do |given, suggestion|
      message = "Invalid value_type: #{given.inspect} #{expected}#{"; did you mean #{suggestion}?" if suggestion}"
      assert_raise(ArgumentError.new(message)) { enums.normalize_input!(:chart_error_value_type, given, name: :value_type) }
    end
    functions = "(expected a canonical Symbol such as :average, :count, :count_numbers, :max, :min, :product, :standard_deviation, :standard_deviation_p, :sum, :variance, :variance_p)"
    assert_raise(ArgumentError.new("Invalid data_consolidate_function: \"varp\" #{functions}; did you mean :variance_p?")) { enums.normalize_input!(:data_consolidate_function, "varp") }
  end

  test "Enums spells out the words that the OOXML tokens of the line options shorten" do
    enums = Xlsxrb::Elements::Enums
    {
      line_cap: { round: "rnd", square: "sq", flat: "flat" },
      line_compound: { single: "sng", double: "dbl", thick_thin: "thickThin", thin_thick: "thinThick", triple: "tri" },
      line_alignment: { center: "ctr", inset: "in" },
      line_dash: {
        solid: "solid", dot: "dot", dash: "dash", large_dash: "lgDash", dash_dot: "dashDot", large_dash_dot: "lgDashDot",
        large_dash_dot_dot: "lgDashDotDot", system_dash: "sysDash", system_dot: "sysDot", system_dash_dot: "sysDashDot",
        system_dash_dot_dot: "sysDashDotDot"
      },
      line_join: { round: "round", bevel: "bevel", miter: "miter" },
      line_end_type: { none: "none", triangle: "triangle", stealth: "stealth", diamond: "diamond", oval: "oval", arrow: "arrow" },
      line_end_size: { small: "sm", medium: "med", large: "lg" }
    }.each do |category, tokens|
      assert_equal(tokens.keys, enums.symbols_for(category), category.inspect)
      assert_equal(tokens.values, enums.xml_values_for(category), category.inspect)
      tokens.each do |symbol, token|
        assert_equal(token, enums.to_xml(category, symbol))
        assert_equal(symbol, enums.from_xml(category, token))
      end
    end
  end

  test "Enums spells out the words that the OOXML tokens of colors and fills shorten" do
    enums = Xlsxrb::Elements::Enums
    {
      scheme_color: {
        background1: "bg1", text1: "tx1", background2: "bg2", text2: "tx2", accent1: "accent1", accent2: "accent2", accent3: "accent3",
        accent4: "accent4", accent5: "accent5", accent6: "accent6", hyperlink: "hlink", followed_hyperlink: "folHlink",
        placeholder_color: "phClr", dark1: "dk1", light1: "lt1", dark2: "dk2", light2: "lt2"
      },
      gradient_path: { shape: "shape", circle: "circle", rectangle: "rect" },
      tile_flip: { none: "none", x: "x", y: "y", xy: "xy" }
    }.each do |category, tokens|
      assert_equal(tokens.keys, enums.symbols_for(category), category.inspect)
      assert_equal(tokens.values, enums.xml_values_for(category), category.inspect)
      tokens.each { |symbol, token| assert_equal(symbol, enums.from_xml(category, token)) }
    end
    {
      color_transform: {
        28 => nil, complement: "comp", inverse: "inv", inverse_gamma: "invGamma", alpha_offset: "alphaOff", alpha_modulation: "alphaMod",
        hue_offset: "hueOff", saturation: "sat", saturation_modulation: "satMod", luminance: "lum", luminance_offset: "lumOff",
        luminance_modulation: "lumMod", red_offset: "redOff", green_modulation: "greenMod", blue_offset: "blueOff", tint: "tint", gray: "gray"
      },
      pattern_preset: {
        54 => nil, percent5: "pct5", percent90: "pct90", horizontal: "horz", vertical: "vert", light_horizontal: "ltHorz", dark_vertical: "dkVert",
        narrow_horizontal: "narHorz", dash_vertical: "dashVert", down_diagonal: "dnDiag", light_up_diagonal: "ltUpDiag", wide_down_diagonal: "wdDnDiag",
        dash_up_diagonal: "dashUpDiag", diagonal_cross: "diagCross", small_check: "smCheck", large_grid: "lgGrid", dot_grid: "dotGrid",
        small_confetti: "smConfetti", horizontal_brick: "horzBrick", diagonal_brick: "diagBrick", solid_diamond: "solidDmnd",
        open_diamond: "openDmnd", dot_diamond: "dotDmnd", zig_zag: "zigZag", cross: "cross", trellis: "trellis"
      }
    }.each do |category, tokens|
      assert_equal(tokens.keys.first, enums.symbols_for(category).size, category.inspect)
      tokens.drop(1).each do |symbol, token|
        assert_equal(token, enums.to_xml(category, symbol))
        assert_equal(symbol, enums.from_xml(category, token))
      end
    end
    assert_equal(Xlsxrb::Ooxml::Writer::COLOR_TRANSFORMS.sort, enums.xml_values_for(:color_transform).sort)
  end

  test "Enums spells out the words that the OOXML tokens of shape text and effects shorten" do
    enums = Xlsxrb::Elements::Enums
    schema = File.read(File.expand_path("../fixtures/xsd/dml-main.xsd", __dir__))
    tokens_of = ->(type) { schema[%r{<xsd:simpleType name="#{type}">.*?</xsd:simpleType>}m].scan(/enumeration value="([^"]*)"/).flatten }
    words = {
      "Lc" => "_lowercase", "Uc" => "_uppercase", "Paren" => "_parenthesis", "R" => "_right", "Both" => "_both", "Db" => "_double_byte",
      "Wd" => "_wingdings", "Chs" => "_chinese_simplified", "Cht" => "_chinese_traditional", "Jpn" => "_japanese", "Kor" => "_korean",
      "Num" => "_number", "ea" => "east_asian", "Period" => "_period", "Plain" => "_plain", "Minus" => "_minus", "Alpha" => "_alpha",
      "Black" => "_black", "White" => "_white"
    }
    spelled = ->(token) { token.gsub(/ea(?=1)|[A-Z][a-z]*/) { |word| words.fetch(word) }.to_sym }
    snake = ->(token) { token.gsub(/(?<=[a-z0-9])(?=[A-Z])/, "_").downcase.to_sym }
    {
      rect_alignment: ["ST_RectAlignment", %i[top_left top top_right left center right bottom_left bottom bottom_right]],
      text_wrap: ["ST_TextWrappingType", %i[none square]],
      text_anchor: ["ST_TextAnchoringType", %i[top center bottom justify distributed]],
      text_vertical_overflow: ["ST_TextVertOverflowType", %i[overflow ellipsis clip]],
      text_horizontal_overflow: ["ST_TextHorzOverflowType", %i[overflow clip]],
      text_direction: ["ST_TextVerticalType", %i[horizontal vertical vertical270 word_art_vertical east_asian_vertical mongolian_vertical word_art_vertical_rtl]],
      text_alignment: ["ST_TextAlignType", %i[left center right justify justify_low distributed thai_distributed]],
      text_font_alignment: ["ST_TextFontAlignType", %i[auto top center baseline bottom]],
      text_tab_alignment: ["ST_TextTabAlignType", %i[left center right decimal]],
      text_underline: [
        "ST_TextUnderlineType",
        %i[none words single double heavy dotted dotted_heavy dash dash_heavy dash_long dash_long_heavy dot_dash dot_dash_heavy dot_dot_dash
           dot_dot_dash_heavy wavy wavy_heavy wavy_double]
      ],
      text_strike: ["ST_TextStrikeType", %i[no_strike single_strike double_strike]],
      text_capitals: ["ST_TextCapsType", %i[none small all]],
      text_autonumber_scheme: ["ST_TextAutonumberScheme", tokens_of.call("ST_TextAutonumberScheme").map(&spelled)],
      text_warp_preset: ["ST_TextShapeType", tokens_of.call("ST_TextShapeType").map(&snake)]
    }.each do |category, (type, symbols)|
      tokens = tokens_of.call(type)
      assert_equal(symbols, enums.symbols_for(category), category.inspect)
      assert_equal(tokens, enums.xml_values_for(category), category.inspect)
      symbols.zip(tokens) do |symbol, token|
        assert_equal(token, enums.to_xml(category, symbol))
        assert_equal(symbol, enums.from_xml(category, token))
      end
    end
    assert_equal(41, enums.symbols_for(:text_autonumber_scheme).size)
    assert_equal(41, enums.symbols_for(:text_warp_preset).size)
    {
      alphaLcParenR: :alpha_lowercase_parenthesis_right, circleNumWdBlackPlain: :circle_number_wingdings_black_plain,
      ea1JpnChsDbPeriod: :east_asian1_japanese_chinese_simplified_double_byte_period, hindiAlpha1Period: :hindi_alpha1_period,
      thaiNumParenBoth: :thai_number_parenthesis_both
    }.each { |token, symbol| assert_equal(symbol, enums.from_xml(:text_autonumber_scheme, token.name)) }
    assert_equal(:text_double_wave1, enums.from_xml(:text_warp_preset, "textDoubleWave1"))
    # The kinds of autofit and of bullet are elements, and a shape holds a String for each.
    assert_equal({ none: "none", normal: "normal", shape: "shape" }, enums.symbols_for(:text_autofit_type).to_h { |kind| [kind, enums.to_xml(:text_autofit_type, kind)] })
    assert_equal({ none: "none", character: "char", auto_number: "auto" }, enums.symbols_for(:text_bullet_type).to_h { |kind| [kind, enums.to_xml(:text_bullet_type, kind)] })
    assert_equal(:character, enums.from_xml(:text_bullet_type, "char"))
  end

  test "DrawingUnits converts points, percent, and degrees to the units of DrawingML and back" do
    units = Xlsxrb::Elements::DrawingUnits
    assert_equal(12_700, units.to_ooxml(1, :points))
    assert_equal(19_050, units.to_ooxml(1.5, :points))
    assert_equal(6, units.to_ooxml(0.0005, :points))
    assert_equal(-6, units.to_ooxml(-0.0005, :points))
    assert_equal(50_000, units.to_ooxml(50, :percent))
    assert_equal(33_333, units.to_ooxml(33.3333, :percent))
    assert_equal(5_400_000, units.to_ooxml(90, :degrees))
    assert_equal(-2_700_000, units.to_ooxml(-45.0, :degrees))
    assert_instance_of(Integer, units.to_ooxml(1.0, :points))
    assert_equal(16_200_000, units.to_ooxml(-90, :degrees, 21_600_000))
    assert_equal(0, units.to_ooxml(360, :degrees, 21_600_000))
    assert_equal(2_700_000, units.to_ooxml(45, :degrees, 21_600_000))
    assert_equal(-5_400_000, units.to_ooxml(-90, :degrees, nil))
    assert_raise(KeyError) { units.to_ooxml(1, :emu) }

    assert_equal(1.0, units.from_ooxml(12_700, :points))
    assert_instance_of(Float, units.from_ooxml(12_700, :points))
    assert_equal(0.75, units.from_ooxml(9525, :points))
    assert_equal(50.0, units.from_ooxml(50_000, :percent))
    assert_equal(12.5, units.from_ooxml(12_500.0, :percent))
    assert_equal(-90.0, units.from_ooxml(-5_400_000, :degrees))
    assert_nil(units.from_ooxml(nil, :points))
    assert_equal("12700", units.from_ooxml("12700", :points))
    assert_raise(KeyError) { units.from_ooxml(1, :emu) }
    assert_true(Ractor.shareable?(units::PER_UNIT))
  end

  test "DrawingParts.record returns a frozen Hash of the keys given and raises for another value or key" do
    parts = Xlsxrb::Elements::DrawingParts
    given = { type: 1, value: nil }
    record = parts.record(:transforms, given, %i[type value]) { |key, item| [key, item] }
    assert_equal({ type: [:type, 1], value: [:value, nil] }, record)
    assert_true(record.frozen?)
    assert_false(given.frozen?)
    assert_equal({ type: 2 }, parts.record(:transforms, { type: 1, value: 5 }, %i[type value]) { |key, item| item + 1 if key == :type })
    assert_equal({}, parts.record(:head_end, {}, %i[type]) { |_key, item| item })
    assert_equal({ type: 1 }, parts.record(:head_end, Class.new(Hash)[type: 1], %i[type]) { |_key, item| item })

    [nil, [[:type, 1]], "type", { type: 1, bogus: 2 }, { "type" => 1 }].each do |value|
      error = assert_raise(ArgumentError, value.inspect) { parts.record(:head_end, value, %i[type width]) { |_key, item| item } }
      assert_equal("head_end must be a Hash of type:, width: (got #{value.inspect})", error.message)
    end
  end

  test "DrawingParts.records returns a frozen Array of records and raises for another value" do
    parts = Xlsxrb::Elements::DrawingParts
    records = parts.records(:custom_dash, [{ dash: 1 }, { dash: 2, space: 3 }], %i[dash space]) { |key, item| key == :dash ? item.to_f : item }
    assert_equal([{ dash: 1.0 }, { dash: 2.0, space: 3 }], records)
    assert_true(records.frozen?)
    assert_true(records.all?(&:frozen?))
    assert_equal([], parts.records(:custom_dash, [], %i[dash]) { |_key, item| item })
    assert_equal([{ dash: 1 }], parts.records(:custom_dash, Class.new(Array).new([{ dash: 1 }]), %i[dash]) { |_key, item| item })

    [nil, { dash: 1 }, "x"].each do |value|
      error = assert_raise(ArgumentError, value.inspect) { parts.records(:custom_dash, value, %i[dash]) { |_key, item| item } }
      assert_equal("custom_dash must be an Array (got #{value.inspect})", error.message)
    end
    error = assert_raise(ArgumentError) { parts.records(:custom_dash, [{ dash: 1 }, 5], %i[dash space]) { |_key, item| item } }
    assert_equal("custom_dash must be a Hash of dash:, space: (got 5)", error.message)
  end

  test "DrawingColor holds an RGB or a scheme color with its opacity and transforms" do
    color_class = Xlsxrb::Elements::DrawingColor
    color = loaded_object(color_class, rgb: "FF0000", alpha: 50, transforms: [{ type: "lumMod", value: 75 }, { type: :gray }, { type: :hue, value: nil }, { type: "unknownOne", value: "x" }])
    assert_equal("FF0000", color.rgb)
    assert_nil(color.scheme)
    assert_equal(50.0, color.alpha)
    assert_instance_of(Float, color.alpha)
    assert_equal([{ type: :luminance_modulation, value: 75.0 }, { type: :gray }, { type: :hue }, { type: "unknownOne", value: "x" }], color.transforms)
    assert_instance_of(Float, color.transforms.first[:value])
    assert_true(Ractor.shareable?(color))
    assert_equal({ rgb: "FF0000", alpha: 50.0, transforms: color.transforms }, color.to_h)

    scheme = loaded_object(color_class, scheme: "bg1")
    assert_equal(:background1, scheme.scheme)
    assert_equal(:accent1, color_class.new(scheme: :accent1).scheme)
    assert_equal("phClr2", color_class.new(scheme: "phClr2").scheme)
    assert_equal([], scheme.transforms)
    assert_true(scheme.transforms.frozen?)
    assert_nil(scheme.alpha)
    assert_equal({ scheme: :background1, transforms: [] }, scheme.to_h)
    assert_equal(scheme, color_class.new(**scheme.to_h))
    assert_equal(color_class.new(scheme: :background1, transforms: []), scheme)
    assert_equal(:tint, loaded_object(color_class, transforms: [{ type: "tint" }]).transforms.first[:type])

    assert_raise(ArgumentError.new("transforms must be an Array (got {type: :gray})")) { color_class.new(transforms: { type: :gray }) } unless defined?(RBS::Test)
    assert_raise(ArgumentError.new("transforms must be a Hash of type:, value: (got {type: :gray, val: 1})")) { color_class.new(transforms: [{ type: :gray, val: 1 }]) }
    assert_raise(ArgumentError.new("unknown keyword: :theme for Xlsxrb::Elements::DrawingColor")) { color_class.new(theme: 1) }
  end

  test "DrawingColor.normalize takes a color, a Hash of its keywords, 6 hex digits, or nil" do
    color_class = Xlsxrb::Elements::DrawingColor
    color = color_class.new(rgb: "FF0000")
    assert_nil(color_class.normalize(nil))
    assert_same(color, color_class.normalize(color))
    assert_equal(color, color_class.normalize("FF0000"))
    assert_equal(color_class.new(scheme: :accent1, alpha: 10), color_class.normalize({ scheme: "accent1", alpha: 10 }))
    [:red, 5, ["FF0000"], Xlsxrb::Elements::Color.new(rgb: "FF0000")].each do |value|
      error = assert_raise(ArgumentError) { color_class.normalize(value) }
      assert_equal("invalid drawing color: #{value.inspect}", error.message)
    end
    assert_raise(ArgumentError.new("unknown keyword: :tint for Xlsxrb::Elements::DrawingColor")) { color_class.normalize({ rgb: "FF0000", tint: 1 }) }
  end

  test "DrawingColor.from_ooxml reads a color as a part holds it" do
    color_class = Xlsxrb::Elements::DrawingColor
    assert_nil(color_class.from_ooxml(nil))
    assert_nil(color_class.from_ooxml(nil, alpha: 50_000, transforms: [{ type: "gray" }]))
    assert_equal(color_class.new(rgb: "FF0000"), color_class.from_ooxml("FF0000"))
    assert_equal(color_class.new(rgb: "FF0000"), color_class.from_ooxml({ rgb: "FF0000" }))
    assert_equal(color_class.new(scheme: :accent1), color_class.from_ooxml({ scheme: "accent1" }))
    assert_equal(color_class.new(scheme: :accent1), color_class.from_ooxml({ scheme: :accent1, transforms: [] }))
    assert_equal(color_class.new(scheme: :accent1), color_class.from_ooxml(Class.new(Hash)[scheme: "accent1"]))

    beside = color_class.from_ooxml("FF0000", alpha: 25_000, transforms: [{ type: "lumMod", val: 75_000 }, { type: :hueOff, val: 5_400_000 }, { type: "hue", val: -2_700_000 }, { type: "gray" }])
    assert_equal(25.0, beside.alpha)
    assert_equal([{ type: :luminance_modulation, value: 75.0 }, { type: :hue_offset, value: 90.0 }, { type: :hue, value: -45.0 }, { type: :gray }], beside.transforms)
    assert_equal(color_class.new(rgb: "FF0000", alpha: 0), color_class.from_ooxml("FF0000", alpha: 0))

    inside = color_class.from_ooxml({ scheme: "accent1", transforms: [{ type: "alpha", val: 50_000 }, { type: "satMod", val: 120_000 }] }, transforms: [{ type: "gray" }])
    assert_equal(color_class.new(scheme: :accent1, alpha: 50, transforms: [{ type: :saturation_modulation, value: 120 }]), inside)
    assert_equal(color_class.new(scheme: :accent1, alpha: 50), color_class.from_ooxml({ scheme: "accent1", transforms: [{ type: :alpha, val: 50_000 }] }))
    assert_equal(color_class.new(scheme: :accent1, alpha: 50), color_class.from_ooxml({ scheme: "accent1" }, transforms: [{ type: "alpha", val: 50_000 }]))

    # An alpha that is not the first transform, and one beside an opacity, stay transforms.
    later = color_class.from_ooxml({ scheme: "accent1", transforms: [{ type: "gray" }, { type: "alpha", val: 50_000 }] })
    assert_nil(later.alpha)
    assert_equal([{ type: :gray }, { type: :alpha, value: 50.0 }], later.transforms)
    both = color_class.from_ooxml("FF0000", alpha: 10_000, transforms: [{ type: "alpha", val: 50_000 }])
    assert_equal(10.0, both.alpha)
    assert_equal([{ type: :alpha, value: 50.0 }], both.transforms)
    assert_equal({ type: "newOne", value: 1.0 }, color_class.transform_from_ooxml({ type: "newOne", val: 1000 }))
    assert_equal(color_class.new(rgb: "FF0000", transforms: [{ value: 1 }]), color_class.from_ooxml("FF0000", transforms: [{ val: 1000 }]))
    assert_equal(color_class.new(scheme: :accent1), color_class.from_ooxml({ scheme: "accent1", transforms: [{ type: "alpha" }] }))
    assert_equal({ type: :hue, value: nil }, color_class.transform_from_ooxml({ type: "hue" }))
    assert_equal({ type: nil, value: 1.0 }, color_class.transform_from_ooxml({ val: 1000 }))
  end

  test "DrawingPattern holds a preset and two colors" do
    pattern_class = Xlsxrb::Elements::DrawingPattern
    color = Xlsxrb::Elements::DrawingColor.new(rgb: "FF0000")
    pattern = loaded_object(pattern_class, preset: "ltHorz", foreground_color: "FF0000", background_color: { scheme: :background1 })
    assert_equal(:light_horizontal, pattern.preset)
    assert_equal(color, pattern.foreground_color)
    assert_equal(Xlsxrb::Elements::DrawingColor.new(scheme: :background1), pattern.background_color)
    assert_equal({ preset: :light_horizontal, foreground_color: { rgb: "FF0000", transforms: [] }, background_color: { scheme: :background1, transforms: [] } }, pattern.to_h)
    assert_equal(pattern, pattern_class.new(**pattern.to_h))
    assert_equal("newPreset", pattern_class.new(preset: "newPreset").preset)
    assert_same(color, pattern_class.new(background_color: color).background_color)
    assert_true(Ractor.shareable?(pattern))
    assert_raise(ArgumentError.new("invalid drawing color: 5")) { pattern_class.new(foreground_color: 5) }
    assert_raise(ArgumentError.new("invalid drawing color: 6")) { pattern_class.new(background_color: 6) }

    held = { preset: "pct5", foreground_color: { scheme: "tx1", transforms: [{ type: "alpha", val: 25_000 }] }, background_color: { scheme: "bg1", transforms: [{ type: "alpha", val: 50_000 }] } }
    expected = pattern_class.new(preset: :percent5, foreground_color: { scheme: :text1, alpha: 25 }, background_color: { scheme: :background1, alpha: 50 })
    assert_equal(expected, pattern_class.from_ooxml(held))
    assert_equal(pattern_class.new(preset: :wave), pattern_class.from_ooxml({ preset: "wave" }))
    assert_equal(pattern_class.new, pattern_class.from_ooxml({}))
  end

  test "DrawingGradient holds its stops, its direction or path, and its tile rectangle" do
    gradient_class = Xlsxrb::Elements::DrawingGradient
    color_class = Xlsxrb::Elements::DrawingColor
    red = color_class.new(rgb: "FF0000")
    gradient = loaded_object(
      gradient_class,
      stops: [{ position: 0, color: "FF0000" }, { position: 100, color: { scheme: :accent2, alpha: 50 } }, { position: 50 }],
      angle: 90, scaled: true, path: "rect", flip: "xy", rotate_with_shape: false, tile_rect: { left: 10, bottom: -5 }
    )
    stop_class = Xlsxrb::Elements::DrawingGradientStop
    assert_equal([stop_class.new(position: 0, color: red), stop_class.new(position: 100, color: color_class.new(scheme: :accent2, alpha: 50)), stop_class.new(position: 50)], gradient.stops)
    assert_equal([red, nil], [gradient.stops.first.color, gradient.stops.last.color])
    assert_instance_of(Float, gradient.stops.first.position)
    assert_same(gradient.stops.first, gradient_class.new(stops: gradient.stops).stops.first)
    assert_true(gradient.stops.frozen?)
    assert_equal(90.0, gradient.angle)
    assert_instance_of(Float, gradient.angle)
    assert_true(gradient.scaled?)
    assert_true(gradient.scaled?)
    assert_equal(:rectangle, gradient.path)
    assert_equal(:xy, gradient.flip)
    assert_false(gradient.to_h[:rotate_with_shape])
    assert_false(gradient.rotate_with_shape?)
    assert_equal(Xlsxrb::Elements::DrawingTileRect.new(left: 10, bottom: -5), gradient.tile_rect)
    assert_instance_of(Float, gradient.tile_rect.left)
    assert_same(gradient.tile_rect, gradient_class.new(tile_rect: gradient.tile_rect).tile_rect)
    assert_true(gradient.tile_rect.frozen?)
    assert_true(Ractor.shareable?(gradient))

    as_hash = gradient.to_h
    expected = {
      stops: [{ position: 0.0, color: { rgb: "FF0000", transforms: [] } }, { position: 100.0, color: { scheme: :accent2, alpha: 50.0, transforms: [] } }, { position: 50.0 }],
      angle: 90.0, scaled: true, path: :rectangle, flip: :xy, rotate_with_shape: false, tile_rect: { left: 10.0, bottom: -5.0 }
    }
    assert_equal(expected, as_hash)
    assert_true(as_hash.frozen?)
    assert_true(as_hash[:stops].frozen?)
    assert_true(as_hash[:stops].all?(&:frozen?))
    assert_equal(gradient, gradient_class.new(**as_hash))

    plain = gradient_class.new
    assert_equal([], plain.stops)
    assert_equal({ stops: [] }, plain.to_h)
    assert_true(plain.empty?)
    assert_false(gradient.empty?)
    assert_nil(plain.tile_rect)
    assert_nil(plain.to_h[:scaled])
    assert_false(plain.scaled?)
    assert_false(plain.rotate_with_shape?)
    assert_true(gradient_class.new(rotate_with_shape: true).rotate_with_shape?)
    assert_true(loaded_object(gradient_class, rotate_with_shape: 1).rotate_with_shape?) unless defined?(RBS::Test)
    assert_true(loaded_object(gradient_class, scaled: 1).scaled?) unless defined?(RBS::Test)
    assert_false(gradient_class.new(scaled: false).scaled?)
    assert_equal("newPath", gradient_class.new(path: "newPath").path)
    assert_equal("newFlip", gradient_class.new(flip: "newFlip").flip)
    assert_same(red, gradient_class.new(stops: [{ color: red }]).stops.first.color)

    assert_raise(ArgumentError.new("stops must be an Array or nil (got 5)")) { gradient_class.new(stops: 5) } unless defined?(RBS::Test)
    assert_raise(ArgumentError.new("unknown keyword: :pos for Xlsxrb::Elements::DrawingGradientStop")) { gradient_class.new(stops: [{ pos: 1 }]) }
    assert_raise(ArgumentError.new("invalid drawing color: 5")) { gradient_class.new(stops: [{ color: 5 }]) }
    assert_raise(ArgumentError.new("unknown keyword: :l for Xlsxrb::Elements::DrawingTileRect")) { gradient_class.new(tile_rect: { l: 1 }) }
    assert_raise(ArgumentError.new("tile_rect must be an Elements::DrawingTileRect, a Hash, or nil (got [1])")) { gradient_class.new(tile_rect: [1]) } unless defined?(RBS::Test)
  end

  test "DrawingGradient#to_h converts the color of a stop without a warning" do
    gradient = Xlsxrb::Elements::DrawingGradient.new(stops: [{ position: 0, color: "FF0000" }, { position: 100, color: "00FF00" }], angle: 90)
    assert_equal("", capture_warnings { assert_equal([Hash, Hash], gradient.to_h[:stops].map { |stop| stop[:color].class }) })
  end

  test "DrawingGradient.from_ooxml reads a gradient as a part holds it" do
    gradient_class = Xlsxrb::Elements::DrawingGradient
    held = {
      stops: [{ pos: 0, color: "FF0000" }, { pos: 100_000, color: { scheme: "accent2", transforms: [{ type: "alpha", val: 50_000 }] } }],
      angle: 5_400_000, scaled: true, flip: "xy", rot_with_shape: false, tile_rect: { l: 10_000, t: 0, r: 2500, b: "50%" }
    }
    expected = gradient_class.new(
      stops: [{ position: 0, color: "FF0000" }, { position: 100, color: { scheme: :accent2, alpha: 50 } }],
      angle: 90, scaled: true, flip: :xy, rotate_with_shape: false, tile_rect: { left: 10, top: 0, right: 2.5, bottom: "50%" }
    )
    assert_equal(expected, gradient_class.from_ooxml(held))

    # The writer writes scaled with every angle, and a path in place of an angle.
    assert_equal(gradient_class.new(angle: 0, scaled: false), gradient_class.from_ooxml({ angle: 0 }))
    assert_equal(gradient_class.new(angle: 45, scaled: false), gradient_class.from_ooxml({ angle: 2_700_000, scaled: nil }))
    assert_equal(gradient_class.new(angle: 45, scaled: true), gradient_class.from_ooxml({ angle: 2_700_000, scaled: 1 }))
    assert_equal(gradient_class.new(path: :circle), gradient_class.from_ooxml({ angle: 2_700_000, scaled: true, path: "circle" }))
    assert_equal(gradient_class.new(path: :shape, rotate_with_shape: true), gradient_class.from_ooxml({ path: "shape", rot_with_shape: true }))
    assert_equal(gradient_class.new, gradient_class.from_ooxml({}))
    assert_equal(gradient_class.new, gradient_class.from_ooxml({ scaled: true }))
    assert_equal(gradient_class.new, gradient_class.from_ooxml({ angle: nil, path: nil, stops: nil, tile_rect: nil }))
    assert_equal(gradient_class.new(angle: 45, scaled: false), gradient_class.from_ooxml({ angle: 2_700_000, path: nil }))
    assert_equal(gradient_class.new(stops: [{ color: "FF0000" }]), gradient_class.from_ooxml({ stops: [{ color: "FF0000" }] }))
    assert_equal(gradient_class.new(stops: [{ position: 50 }]), gradient_class.from_ooxml({ stops: [{ pos: 50_000 }] }))
    error = assert_raise(ArgumentError) { gradient_class.from_ooxml({ tile_rect: { x: 1 } }) }
    assert_equal("unknown keyword: :x for Xlsxrb::Elements::DrawingTileRect", error.message)
  end

  test "DrawingFill holds one kind of fill" do
    fill_class = Xlsxrb::Elements::DrawingFill
    color = Xlsxrb::Elements::DrawingColor.new(scheme: :accent1, alpha: 50)
    gradient = Xlsxrb::Elements::DrawingGradient.new(angle: 90)
    pattern = Xlsxrb::Elements::DrawingPattern.new(preset: :wave)

    solid = fill_class.new(color: { scheme: :accent1, alpha: 50 })
    assert_equal(color, solid.color)
    assert_nil(solid.to_h[:none])
    assert_false(solid.none?)
    assert_nil(solid.gradient)
    assert_nil(solid.pattern)
    assert_equal({ color: { scheme: :accent1, alpha: 50.0, transforms: [] } }, solid.to_h)
    assert_equal(solid, fill_class.new(**solid.to_h))
    assert_true(Ractor.shareable?(solid))

    assert_true(fill_class.new(none: true).none?)
    assert_true(fill_class.new(none: true).to_h[:none])
    assert_true(loaded_object(fill_class, none: 1).none?) unless defined?(RBS::Test)
    assert_false(fill_class.new(none: false).none?)
    assert_false(fill_class.new(none: false).to_h[:none])
    assert_same(gradient, fill_class.new(gradient: gradient).gradient)
    assert_equal(gradient, fill_class.new(gradient: { angle: 90 }).gradient)
    assert_same(pattern, fill_class.new(pattern: pattern).pattern)
    assert_equal(pattern, fill_class.new(pattern: { preset: :wave }).pattern)
    assert_equal({ gradient: { stops: [], angle: 90.0 } }, fill_class.new(gradient: gradient).to_h)
    assert_same(color, fill_class.new(color: color).color)

    assert_raise(ArgumentError.new("invalid drawing color: 5")) { fill_class.new(color: 5) }
    assert_raise(ArgumentError.new("gradient must be an Elements::DrawingGradient, a Hash, or nil (got 5)")) { fill_class.new(gradient: 5) }
    assert_raise(ArgumentError.new("pattern must be an Elements::DrawingPattern, a Hash, or nil (got 5)")) { fill_class.new(pattern: 5) }
    assert_raise(ArgumentError.new("unknown keyword: :fill_color for Xlsxrb::Elements::DrawingFill")) { fill_class.new(fill_color: "FF0000") }
  end

  test "DrawingFill.from_ooxml reads the fill the writer writes for what a part holds" do
    fill_class = Xlsxrb::Elements::DrawingFill
    held_gradient = { stops: [{ pos: 0, color: "FF0000" }], angle: 5_400_000 }
    held_pattern = { preset: "pct5", foreground_color: "FF0000" }
    assert_nil(fill_class.from_ooxml)
    assert_nil(fill_class.from_ooxml(none: false, alpha: 50_000, transforms: [{ type: "gray" }]))
    assert_equal(fill_class.new(none: true), fill_class.from_ooxml(none: true))
    assert_equal(fill_class.new(none: true), fill_class.from_ooxml(none: true, color: "FF0000", gradient: held_gradient, pattern: held_pattern))
    assert_equal(fill_class.new(color: "FF0000"), fill_class.from_ooxml(color: "FF0000", gradient: held_gradient, pattern: held_pattern))
    solid = fill_class.from_ooxml(none: false, color: { scheme: "accent1" }, alpha: 50_000, transforms: [{ type: "lumMod", val: 75_000 }])
    assert_equal(fill_class.new(color: { scheme: :accent1, alpha: 50, transforms: [{ type: :luminance_modulation, value: 75 }] }), solid)
    assert_equal(fill_class.new(gradient: { stops: [{ position: 0, color: "FF0000" }], angle: 90, scaled: false }), fill_class.from_ooxml(gradient: held_gradient, pattern: held_pattern))
    assert_equal(fill_class.new(pattern: { preset: :percent5, foreground_color: "FF0000" }), fill_class.from_ooxml(pattern: held_pattern))
  end

  # The members of each value object of the effects and the text of a shape: for each, a value
  # as a caller gives it and the value the object holds for it.
  def drawing_part_members
    elements = Xlsxrb::Elements
    number = [3, 3.0]
    color = ["FF0000", elements::DrawingColor.new(rgb: "FF0000")]
    corner = ["tl", :top_left]
    font = [{ size: 9 }, elements::DrawingFont.new(size: 9)]
    effects = [{ glow: { radius: 1 } }, elements::DrawingEffects.new(glow: { radius: 1 })]
    flag = [true, true]
    {
      elements::DrawingOuterShadow => { blur_radius: number, distance: number, direction: number, alignment: corner, rotate_with_shape: flag, color: color },
      elements::DrawingInnerShadow => { blur_radius: number, distance: number, direction: number, color: color },
      elements::DrawingGlow => { radius: number, color: color },
      elements::DrawingGradientStop => { position: number, color: color },
      elements::DrawingTileRect => { left: number, top: number, right: number, bottom: number },
      elements::DrawingDashStop => { dash: number, space: number },
      elements::DrawingLineEnd => { type: ["stealth", :stealth], width: ["med", :medium], length: ["lg", :large] },
      elements::DrawingAdjustValue => { name: %w[adj adj], formula: ["val 1", "val 1"] },
      elements::DrawingSoftEdge => { radius: number },
      elements::DrawingReflection => {
        blur_radius: number, start_alpha: number, end_alpha: number, distance: number, direction: number, fade_direction: number,
        scale_x: number, scale_y: number, skew_x: number, skew_y: number, alignment: corner, rotate_with_shape: flag
      },
      elements::DrawingBlur => { radius: number, grow: flag },
      elements::DrawingEffects => {
        blur: [{ radius: 1 }, elements::DrawingBlur.new(radius: 1)], glow: [{ radius: 1 }, elements::DrawingGlow.new(radius: 1)],
        inner_shadow: [{ distance: 1 }, elements::DrawingInnerShadow.new(distance: 1)], outer_shadow: [{ distance: 1 }, elements::DrawingOuterShadow.new(distance: 1)],
        reflection: [{ distance: 1 }, elements::DrawingReflection.new(distance: 1)], soft_edge: [{ radius: 1 }, elements::DrawingSoftEdge.new(radius: 1)]
      },
      elements::DrawingFont => {
        bold: flag, italic: flag, size: number, underline: ["wavyDbl", :wavy_double], strike: ["dblStrike", :double_strike], baseline: number,
        spacing: number, kerning: number, capitals: ["all", :all], language: %w[en-US en-US], alternative_language: %w[ja-JP ja-JP], no_proof: flag,
        normalize_height: flag, kumimoji: flag, dirty: flag, smart_tag_clean: flag, error: flag, bookmark: %w[mark mark], color: color, highlight: color,
        name: %w[Arial Arial], east_asian_font: %w[Meiryo Meiryo], complex_script_font: %w[Tahoma Tahoma], symbol_font: %w[Wingdings Wingdings],
        underline_line_follows_text: flag, underline_fill_follows_text: flag, line: [{ width: 1 }, elements::DrawingLine.new(width: 1)], effects: effects
      },
      elements::DrawingInsets => { left: number, top: number, right: number, bottom: number },
      elements::DrawingAutofit => { type: ["normal", :normal], font_scale: number, line_spacing_reduction: number },
      elements::DrawingTextWarp => { preset: ["textArchUp", :text_arch_up] },
      elements::DrawingTextBody => {
        rotation: number, wrap: ["square", :square], anchor: ["ctr", :center], anchor_center: flag, vertical_overflow: ["ellipsis", :ellipsis],
        horizontal_overflow: ["clip", :clip], spacing_first_last_paragraph: flag, column_count: [2, 2], column_spacing: number, rtl_columns: flag,
        from_word_art: flag, upright: flag, compatible_line_spacing: flag, force_anti_alias: flag, vertical: ["eaVert", :east_asian_vertical],
        insets: [{ left: 1 }, elements::DrawingInsets.new(left: 1)], warp: [{ preset: "textPlain" }, elements::DrawingTextWarp.new(preset: :text_plain)],
        autofit: [{ type: "none" }, elements::DrawingAutofit.new(type: :none)]
      },
      elements::DrawingSpacing => { line: number, line_percent: number, before: number, before_percent: number, after: number, after_percent: number },
      elements::DrawingTabStop => { position: number, alignment: ["dec", :decimal] },
      elements::DrawingBullet => {
        type: ["auto", :auto_number], character: %w[* *], auto_type: ["arabicPeriod", :arabic_period], start_at: [3, 3], color: color, size: number,
        size_percent: number, font_name: %w[Arial Arial]
      },
      elements::DrawingParagraph => {
        alignment: ["ctr", :center], font_alignment: ["base", :baseline], default_tab_size: number, margin_left: number, margin_right: number, indent: number,
        spacing: [{ line: 1 }, elements::DrawingSpacing.new(line: 1)], rtl: flag, east_asian_line_break: flag, latin_line_break: flag, hanging_punctuation: flag,
        tab_stops: [[{ position: 1 }], [elements::DrawingTabStop.new(position: 1)]], bullet: [{ character: "*" }, elements::DrawingBullet.new(character: "*")],
        level: [2, 2], default_font: font
      },
      elements::DrawingTextRun => { text: %w[run run], font: font },
      elements::DrawingTextParagraph => {
        text: %w[text text], runs: [[{ text: "run" }], [elements::DrawingTextRun.new(text: "run")]], font: font,
        paragraph_properties: [{ level: 1 }, elements::DrawingParagraph.new(level: 1)], end_paragraph_font: font
      }
    }
  end

  test "the value objects of the effects and the text of a shape hold points, percent, degrees, and canonical Symbols" do
    drawing_part_members.each do |klass, members|
      assert_equal(members.keys, klass.new.deconstruct_keys(nil).keys - %i[paragraph], klass.name)
      members.each do |name, (given, held)|
        part = loaded_object(klass, name => given)
        read = part.public_send(held.equal?(true) ? :"#{name}?" : name)
        assert_equal(held, read, "#{klass}##{name}")
        assert_instance_of(held.class, read, "#{klass}##{name}")
        assert_equal([name == :paragraph_properties ? :paragraph : name], part.to_h.keys)
        assert_equal(part, klass.new(**part.to_h))
        assert_equal([(klass.const_get(:VALUE_LISTS).include?(name) ? [] : nil)], [klass.new.deconstruct_keys(nil)[name]])
      end
      part = loaded_object(klass, **members.transform_values(&:first))
      assert_equal(members.transform_values(&:last), part.deconstruct_keys(nil).except(:paragraph))
      assert_equal(part, klass.new(**part.to_h))
      assert_true(Ractor.shareable?(part), klass.name)
      assert_raise(ArgumentError.new("unknown keyword: :zz for #{klass}")) { klass.new(zz: 1) }
    end
  end

  test "a flag is read with a question mark only" do
    drawing_classes = [Xlsxrb::Elements::DrawingLine, Xlsxrb::Elements::DrawingFill, Xlsxrb::Elements::DrawingGradient]
    flags = drawing_part_members.transform_values { |members| members.select { |_name, (_given, held)| held.equal?(true) }.keys }
    flags.merge!(drawing_classes.zip([%i[none], %i[none], %i[scaled rotate_with_shape]]).to_h)
    flags[Xlsxrb::Elements::FilterColumn] = %i[custom_filters_and]
    flags[Xlsxrb::Elements::Shape] = %i[locks_text no_group no_rotation]
    assert_equal(32, flags.values.sum(&:size))
    flags.each do |klass, names|
      names.each do |name|
        [true, false, nil].each do |value|
          object = klass.new(name => value)
          assert_equal(value, object.to_h[name], "#{klass} #{name}") unless klass == Xlsxrb::Elements::Shape
          assert_equal(value ? true : false, object.public_send(:"#{name}?"), "#{klass}##{name}?") unless value.nil?
        end
      end
    end
    # No value object has a reader of a flag under both names.
    both = Xlsxrb::Elements.constants.filter_map { |name| Xlsxrb::Elements.const_get(name) if name != :Cell }.grep(Class).flat_map do |klass|
      klass.public_instance_methods(false).select { |name| name.match?(/\w\z/) && klass.method_defined?(:"#{name}?") }.map { |name| [klass, name] }
    end
    assert_equal([], both.uniq) unless defined?(RBS::Test)
  end

  test "a value object of the effects or the text of a shape names the part that is not one" do
    drawing_part_members.each do |klass, members|
      members.each do |name, (_given, held)|
        case held
        when Xlsxrb::Elements::DrawingColor
          assert_raise(ArgumentError.new("invalid drawing color: 5")) { klass.new(name => 5) }
        when Array
          part = held.first.class.name.delete_prefix("Xlsxrb::")
          assert_raise(ArgumentError.new("#{name} must hold #{part} or Hash values (got 5)")) { klass.new(name => [5]) }
          assert_same(held.first, klass.new(name => held).public_send(name).first)
        when Xlsxrb::Elements::MetadataRecord
          part = held.class.name.delete_prefix("Xlsxrb::")
          assert_raise(ArgumentError.new("#{name} must be an #{part}, a Hash, or nil (got 5)")) { klass.new(name => 5) }
          assert_same(held, klass.new(name => held).public_send(name))
        end
      end
    end
  end

  test "a flag of the effects or the text of a shape that is not given has the default of the schema" do
    default_true = {
      Xlsxrb::Elements::DrawingOuterShadow => %i[rotate_with_shape], Xlsxrb::Elements::DrawingReflection => %i[rotate_with_shape],
      Xlsxrb::Elements::DrawingBlur => %i[grow], Xlsxrb::Elements::DrawingFont => %i[dirty smart_tag_clean],
      Xlsxrb::Elements::DrawingParagraph => %i[east_asian_line_break latin_line_break]
    }
    drawing_part_members.each do |klass, members|
      members.each do |name, (_given, held)|
        assert_equal(held.equal?(true), klass.method_defined?(:"#{name}?"), "#{klass}##{name}?")
        next unless held.equal?(true)

        assert_equal(default_true.fetch(klass, []).include?(name), klass.new.public_send(:"#{name}?"), "#{klass}##{name}?")
        assert_equal(false, klass.new(name => false).public_send(:"#{name}?"))
        assert_equal(false, klass.new(name => false).to_h[name])
        assert_equal(true, klass.new(name => true).public_send(:"#{name}?"))
        assert_equal(true, loaded_object(klass, name => 1).public_send(:"#{name}?")) unless defined?(RBS::Test)
      end
    end
  end

  test "DrawingLine holds the parts of a line in points, percent, and canonical Symbols" do
    line_class = Xlsxrb::Elements::DrawingLine
    unless defined?(RBS::Test)
      %i[head_end tail_end].each do |name|
        assert_raise(ArgumentError.new("#{name} must be an Elements::DrawingLineEnd, a Hash, or nil (got 5)")) { line_class.new(name => 5) }
      end
      assert_raise(ArgumentError.new("custom_dash must be an Array or nil (got 5)")) { line_class.new(custom_dash: 5) }
    end
    color = Xlsxrb::Elements::DrawingColor.new(rgb: "FF0000")
    line = loaded_object(
      line_class,
      color: "FF0000", width: 1, dash: "sysDash", custom_dash: [{ dash: 300, space: 100 }], cap: "rnd", compound: "dbl", alignment: "ctr",
      join: "miter", miter_limit: 800, head_end: { type: "triangle", width: "sm", length: "lg" }, tail_end: { type: :arrow, width: nil }
    )
    assert_equal(color, line.color)
    assert_nil(line.to_h[:none])
    assert_false(line.none?)
    assert_equal(1.0, line.width)
    assert_instance_of(Float, line.width)
    assert_equal(:system_dash, line.dash)
    assert_equal([Xlsxrb::Elements::DrawingDashStop.new(dash: 300, space: 100)], line.custom_dash)
    assert_equal([300.0, 100.0], [line.custom_dash.first.dash, line.custom_dash.first.space])
    assert_instance_of(Float, line.custom_dash.first.dash)
    assert_true(line.custom_dash.frozen?)
    assert_equal(:round, line.cap)
    assert_equal(:double, line.compound)
    assert_equal(:center, line.alignment)
    assert_equal(:miter, line.join)
    assert_equal(800.0, line.miter_limit)
    assert_instance_of(Float, line.miter_limit)
    end_class = Xlsxrb::Elements::DrawingLineEnd
    assert_equal(end_class.new(type: :triangle, width: :small, length: :large), line.head_end)
    assert_equal(%i[triangle small large], [line.head_end.type, line.head_end.width, line.head_end.length])
    assert_true(line.head_end.frozen?)
    assert_equal(end_class.new(type: :arrow), line.tail_end)
    assert_true(Ractor.shareable?(line))
    expected = {
      color: { rgb: "FF0000", transforms: [] }, width: 1.0, dash: :system_dash, custom_dash: [{ dash: 300.0, space: 100.0 }], cap: :round, compound: :double,
      alignment: :center, join: :miter, miter_limit: 800.0, head_end: { type: :triangle, width: :small, length: :large }, tail_end: { type: :arrow }
    }
    assert_equal(expected, line.to_h)
    assert_equal(line, line_class.new(**line.to_h))
    assert_equal(2.0, line.with(width: 2).width)

    plain = line_class.new
    assert_nil(plain.custom_dash)
    assert_nil(plain.head_end)
    assert_nil(plain.tail_end)
    assert_true(plain.empty?)
    assert_equal({}, plain.to_h)
    assert_true(line_class.new(none: true).none?)
    assert_true(line_class.new(none: true).to_h[:none])
    assert_true(loaded_object(line_class, none: 1).none?) unless defined?(RBS::Test)
    assert_false(line_class.new(none: false).none?)
    assert_equal([], line_class.new(custom_dash: []).custom_dash)
    assert_same(color, line_class.new(color: color).color)
    assert_equal(%w[a b c d e], line_class.new(dash: "a", cap: "b", compound: "c", alignment: "d", join: "e").then { |l| [l.dash, l.cap, l.compound, l.alignment, l.join] })
    assert_equal({ type: "newType", width: "xl", length: :medium }, loaded_object(line_class, head_end: { type: "newType", width: "xl", length: "med" }).head_end.to_h)
    assert_equal({ width: :large }, loaded_object(line_class, tail_end: { width: "lg" }).tail_end.to_h)

    assert_raise(ArgumentError.new("invalid drawing color: 5")) { line_class.new(color: 5) }
    assert_raise(ArgumentError.new("custom_dash must be an Array or nil (got {dash: 1})")) { line_class.new(custom_dash: { dash: 1 }) } unless defined?(RBS::Test)
    assert_raise(ArgumentError.new("unknown keyword: :d for Xlsxrb::Elements::DrawingDashStop")) { line_class.new(custom_dash: [{ d: 1 }]) }
    assert_raise(ArgumentError.new("unknown keyword: :w for Xlsxrb::Elements::DrawingLineEnd")) { line_class.new(head_end: { w: :small }) }
    assert_raise(ArgumentError.new("tail_end must be an Elements::DrawingLineEnd, a Hash, or nil (got :arrow)")) { line_class.new(tail_end: :arrow) } unless defined?(RBS::Test)
    assert_raise(ArgumentError.new("unknown keyword: :line_width for Xlsxrb::Elements::DrawingLine")) { line_class.new(line_width: 1) }
  end

  test "DrawingLine.from_ooxml reads the line the writer writes for what a part holds" do
    line_class = Xlsxrb::Elements::DrawingLine
    assert_nil(line_class.from_ooxml)
    assert_nil(line_class.from_ooxml(none: false, alpha: 50_000, transforms: [{ type: "gray" }], miter_limit: 800_000))
    assert_equal(line_class.new(none: true), line_class.from_ooxml(none: true))
    assert_equal(line_class.new(none: true, width: 1), line_class.from_ooxml(none: true, color: "FF0000", width: 12_700))

    held = {
      color: { scheme: "accent1" }, alpha: 50_000, transforms: [{ type: "lumMod", val: 75_000 }], width: 19_050, dash: "sysDash", cap: :round,
      compound: "dbl", alignment: "ctr", join: "miter", miter_limit: 800_000, head_end: { type: "triangle", w: "sm", len: "lg" }, tail_end: { type: "arrow" }
    }
    expected = line_class.new(
      color: { scheme: :accent1, alpha: 50, transforms: [{ type: :luminance_modulation, value: 75 }] }, width: 1.5, dash: :system_dash, cap: :round,
      compound: :double, alignment: :center, join: :miter, miter_limit: 800, head_end: { type: :triangle, width: :small, length: :large }, tail_end: { type: :arrow }
    )
    assert_equal(expected, line_class.from_ooxml(**held))

    assert_equal(line_class.new(width: 0.75), line_class.from_ooxml(width_points: 0.75))
    assert_equal(line_class.new(width: 2), line_class.from_ooxml(width_points: 2, width: 12_700))
    assert_equal(line_class.new(width: 1), line_class.from_ooxml(width: 12_700))
    assert_equal(line_class.new(color: "FF0000"), line_class.from_ooxml(color: "FF0000"))
    # A custom dash is written in place of a preset dash, and a limit with a miter join only.
    assert_equal(line_class.new(custom_dash: [{ dash: 300, space: 100 }, { dash: 1.5 }]), line_class.from_ooxml(dash: "dash", custom_dash: [{ d: 300_000, sp: 100_000 }, { d: 1500 }]))
    assert_equal(line_class.new(custom_dash: []), line_class.from_ooxml(custom_dash: []))
    assert_equal(line_class.new(dash: :dash), line_class.from_ooxml(dash: :dash))
    assert_equal(line_class.new(join: :round), line_class.from_ooxml(join: "round", miter_limit: 800_000))
    assert_equal(line_class.new(join: :miter, miter_limit: 800), line_class.from_ooxml(join: :miter, miter_limit: 800_000))
    assert_equal(line_class.new(join: :miter), line_class.from_ooxml(join: "miter"))
    assert_equal(line_class.new(tail_end: { width: :medium, length: :small }), line_class.from_ooxml(tail_end: { w: "med", len: "sm" }))
    assert_equal(line_class.new(head_end: {}), line_class.from_ooxml(head_end: {}))
  end

  test "Enums.to_xml! gives the token of a canonical Symbol or of a token, and raises for another value" do
    enums = Xlsxrb::Elements::Enums
    { :system_dash => "sysDash", "sysDash" => "sysDash", :sysDash => "sysDash", :dash => "dash", "dash" => "dash", nil => nil }.each do |given, token|
      assert_equal(token, enums.to_xml!(:line_dash, given), given.inspect)
    end
    assert_equal("rnd", enums.to_xml!(:line_cap, :round, name: :cap))

    caps = "(expected a canonical Symbol such as :round, :square, :flat)"
    {
      [:line_cap, "round", {}] => "Invalid line_cap: \"round\" #{caps}; did you mean :round?",
      [:line_cap, :rounded, { name: "series line_cap" }] => "Invalid series line_cap: :rounded #{caps}; did you mean :round?",
      [:line_cap, 5, { name: :cap }] => "Invalid cap: 5 #{caps}",
      [:line_cap, false, {}] => "Invalid line_cap: false #{caps}",
      [:line_end_size, "medium", {}] => 'Invalid line_end_size: "medium" (expected a canonical Symbol such as :small, :medium, :large); did you mean :medium?'
    }.each do |(category, value, kwargs), message|
      assert_raise(ArgumentError.new(message)) { enums.to_xml!(category, value, **kwargs) }
    end
  end

  test "Enums maps XML values to snake_case Symbols and keeps the XML value of each" do
    enums = Xlsxrb::Elements::Enums
    {
      "solid" => :solid, "veryHidden" => :very_hidden, "sysDashDotDot" => :sys_dash_dot_dot, "rect2D" => :rect2d,
      "3Arrows" => :"3_arrows", "aXBc" => :a_xbc, "a1Bc2De" => :a1_bc2_de, "aXBcYB" => :a_xbc_yb, "a1B" => :a1b, "XMLData" => :xmldata
    }.each do |xml, symbol|
      assert_equal(symbol, enums.__send__(:xml_to_symbol, xml), xml)
    end
    token = +"dashDot"
    map = enums.__send__(:enum_map, [token, "solid"])
    assert_equal({ dash_dot: "dashDot", solid: "solid" }, map)
    assert_true(map.frozen?)
    assert_true(map.values.all?(&:frozen?))
    assert_false(token.frozen?)
    assert_equal(%i[visible hidden very_hidden], enums.symbols_for(:sheet_state))
    assert_equal(%w[visible hidden veryHidden], enums.xml_values_for(:sheet_state))
    assert_true(enums.xml_values_for(:sheet_state).frozen?)
  end

  test "Color.normalize_rgb expands short, six-digit, and eight-digit hex forms and rejects anything else" do
    {
      "#abc" => "FFAABBCC", "#a1B2c3" => "FFA1B2C3", "#12345678" => "12345678", "#abcdef12" => "ABCDEF12", "abcdef" => "FFABCDEF", "1234abcd" => "1234ABCD", :red => "FFFF0000", nil => nil
    }.each do |given, rgb|
      assert_equal(rgb, Xlsxrb::Elements::Color.normalize_rgb(given), given.inspect)
    end
    {
      "#abcd" => 'invalid color rgb: "#abcd"', "#12" => 'invalid color rgb: "#12"', "abc" => 'invalid color rgb: "abc"', "ABCDEFG" => 'invalid color rgb: "ABCDEFG"',
      "zzzzzz" => 'invalid color rgb: "zzzzzz"', "#zzz" => 'invalid color rgb: "#zzz"', "#zzzzzz" => 'invalid color rgb: "#zzzzzz"', "#zzzzzzzz" => 'invalid color rgb: "#zzzzzzzz"',
      "zzzzzzzz" => 'invalid color rgb: "zzzzzzzz"', "x#abcdef" => 'invalid color rgb: "x#abcdef"', :nope => "invalid color: :nope", 5 => "invalid color rgb: 5"
    }.each do |given, message|
      assert_raise(ArgumentError.new(message)) { Xlsxrb::Elements::Color.normalize_rgb(given) }
    end
  end

  test "Color.normalize and Color.new accept only the documented forms and ranges" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    color = Xlsxrb::Elements::Color.new(rgb: "FF000000")
    assert_same(color, Xlsxrb::Elements::Color.normalize(color))
    assert_nil(Xlsxrb::Elements::Color.normalize(nil))
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), Xlsxrb::Elements::Color.normalize(:red))
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFAABBCC"), Xlsxrb::Elements::Color.normalize("#abc"))
    assert_equal(Xlsxrb::Elements::Color.new(theme: 1, tint: 0.5), Xlsxrb::Elements::Color.normalize({ theme: 1, tint: 0.5 }))
    {
      :nope => "invalid color: :nope", {} => "invalid color: {} (empty color hash)", { rgb: "abc123", bogus: 1 } => "unknown keyword: :bogus for Xlsxrb::Elements::Color",
      5 => "invalid color: 5", [1] => "invalid color: [1]"
    }.each do |given, message|
      assert_raise(ArgumentError.new(message)) { Xlsxrb::Elements::Color.normalize(given) }
    end

    assert_equal({ indexed: 0 }, Xlsxrb::Elements::Color.new(indexed: 0).to_h)
    assert_equal({ theme: 0 }, Xlsxrb::Elements::Color.new(theme: 0).to_h)
    [[1, 1.0], [-1.0, -1.0], [0.25, 0.25]].each do |given, tint|
      assert_equal(tint, Xlsxrb::Elements::Color.new(tint: given).tint)
      assert_instance_of(Float, Xlsxrb::Elements::Color.new(tint: given).tint)
    end
    assert_true(Xlsxrb::Elements::Color.new(auto: true).auto?)
    assert_false(Xlsxrb::Elements::Color.new(auto: false).auto?)
    assert_false(Xlsxrb::Elements::Color.new.auto?)
    {
      { indexed: -1 } => "invalid color indexed value: -1 (expected non-negative Integer)",
      { indexed: 1.0 } => "invalid color indexed value: 1.0 (expected non-negative Integer)",
      { indexed: "1" } => 'invalid color indexed value: "1" (expected non-negative Integer)',
      { theme: -1 } => "invalid color theme value: -1 (expected non-negative Integer)",
      { theme: "1" } => 'invalid color theme value: "1" (expected non-negative Integer)',
      { tint: 1.0001 } => "invalid color tint value: 1.0001 (expected Numeric in -1.0..1.0)",
      { tint: -1.0001 } => "invalid color tint value: -1.0001 (expected Numeric in -1.0..1.0)",
      { tint: Float::NAN } => "invalid color tint value: NaN (expected Numeric in -1.0..1.0)",
      { tint: Float::INFINITY } => "invalid color tint value: Infinity (expected Numeric in -1.0..1.0)",
      { tint: "0.5" } => 'invalid color tint value: "0.5" (expected Numeric in -1.0..1.0)',
      { auto: "1" } => 'invalid color auto value: "1" (expected true, false, or nil)'
    }.each do |kwargs, message|
      assert_raise(ArgumentError.new(message)) { Xlsxrb::Elements::Color.new(**kwargs) }
    end
  end

  test "a color that is given another way takes away the old one with its tint" do
    color = ->(**held) { Xlsxrb::Elements::Color.new(**held) }
    tinted = color.call(theme: 1, tint: 0.5)
    {
      { theme: 2 } => { theme: 2, tint: 0.5 }, { tint: 0.1 } => { theme: 1, tint: 0.1 }, { rgb: "00FF00" } => { rgb: "00FF00" }, { rgb: "00FF00", tint: 0.2 } => { rgb: "00FF00", tint: 0.2 },
      { theme: nil, indexed: 4 } => { indexed: 4 }, { theme: 2, rgb: "00FF00" } => { theme: 2, rgb: "00FF00" }, { theme: nil } => { tint: 0.5 }, { auto: false } => { theme: 1, tint: 0.5, auto: false }
    }.each { |changes, held| assert_equal(color.call(**held), tinted.with(**changes), changes.inspect) }
    assert_equal(color.call(theme: 1, tint: 0.3), color.call(rgb: "FF0000", tint: 0.5).with(theme: 1, tint: 0.3))
  end

  test "a new width of a column counts as set, unless the call says otherwise" do
    column = ->(**held) { Xlsxrb::Elements::Column.new(index: 0, **held) }
    assert_equal([true, false, false, true], [{ width: 5 }, {}, { width: 5, custom_width: false }, { custom_width: true }].map { |held| column.call(**held).custom_width? })
    unset = column.call(width: 5, custom_width: false)
    { { width: 6 } => true, { width: 6, custom_width: false } => false, { width: nil } => false, { hidden: true } => false }.each { |changes, set| assert_equal(set, unset.with(**changes).custom_width?, changes.inspect) }
  end

  test "the place of a comment is beside its cell, and inside the sheet" do
    last_column = Xlsxrb::MAX_COLUMN - 1
    last_row = Xlsxrb::MAX_ROW - 1
    {
      [0, 0] => [1, 15, 0, 10, 3, 15, 4, 4], [last_column - 3, last_row - 4] => [last_column - 2, 15, last_row - 4, 10, last_column, 15, last_row, 4],
      [last_column, last_row] => [last_column - 2, 15, last_row - 4, 10, last_column, 15, last_row, 4]
    }.each { |cell, place| assert_equal(place, Xlsxrb::Elements::Comment.default_anchor(*cell), cell.inspect) }
  end

  test "the type of a custom property is that of its value" do
    values = { integer: [1], float: [1.5, 1r, BigDecimal("1.5")], boolean: [true, false], date: [Date.new(2024, 1, 1), Time.utc(2024)], string: ["a", :a] }
    values.each { |type, given| given.each { |value| assert_equal(type, Xlsxrb::Elements::CustomProperty.infer_type(value), value.inspect) } }
  end

  test "Color.fold_tab_color folds the flat tab color keys into one Color without changing the given hash" do
    plain = { a: 1 }
    assert_same(plain, Xlsxrb::Elements::Color.fold_tab_color(plain))
    given = { a: 1, tab_color_theme: 2, tab_color_tint: -0.25, tab_color_indexed: 5, tab_color_auto: true }
    assert_equal({ a: 1, tab_color: Xlsxrb::Elements::Color.new(theme: 2, tint: -0.25) }, Xlsxrb::Elements::Color.fold_tab_color(given))
    assert_equal({ a: 1, tab_color_theme: 2, tab_color_tint: -0.25, tab_color_indexed: 5, tab_color_auto: true }, given)
    assert_equal({ tab_color: Xlsxrb::Elements::Color.new(theme: 3) }, Xlsxrb::Elements::Color.fold_tab_color({ tab_color_theme: 3 }))
    assert_equal({ tab_color: Xlsxrb::Elements::Color.new(indexed: 5) }, Xlsxrb::Elements::Color.fold_tab_color({ tab_color_indexed: 5, tab_color_auto: true }))
    assert_equal({ tab_color: Xlsxrb::Elements::Color.new(indexed: 6) }, Xlsxrb::Elements::Color.fold_tab_color({ tab_color_indexed: 6 }))
    assert_equal({ tab_color: Xlsxrb::Elements::Color.new(auto: true) }, Xlsxrb::Elements::Color.fold_tab_color({ tab_color_auto: true }))
    assert_equal({ tab_color: nil }, Xlsxrb::Elements::Color.fold_tab_color({ tab_color_auto: false }))
    assert_equal({ tab_color: Xlsxrb::Elements::Color.new(indexed: 5) }, Xlsxrb::Elements::Color.fold_tab_color({ tab_color_indexed: 5, tab_color_auto: true }))
    assert_equal({ tab_color: Xlsxrb::Elements::Color.new(theme: 1) }, Xlsxrb::Elements::Color.fold_tab_color({ tab_color_theme: 1, tab_color_auto: true }))
    assert_equal({ tab_color: Xlsxrb::Elements::Color.new(rgb: "FF0000", tint: 0.5) }, Xlsxrb::Elements::Color.fold_tab_color({ tab_color: "FF0000", tab_color_tint: 0.5 }))
    assert_equal({ tab_color: "FF0000" }, Xlsxrb::Elements::Color.fold_tab_color({ tab_color: "FF0000", tab_color_theme: 1 }))
    assert_equal({ tab_color: Xlsxrb::Elements::Color.new(theme: 1) }, Xlsxrb::Elements::Color.fold_tab_color({ tab_color: Xlsxrb::Elements::Color.new(theme: 1), tab_color_tint: 0.5 }))
    assert_equal({ tab_color: nil }, Xlsxrb::Elements::Color.fold_tab_color({ tab_color_tint: 0.5 }))
    existing = Xlsxrb::Elements::Color.new(rgb: "FF000000")
    assert_equal({ tab_color: existing }, Xlsxrb::Elements::Color.fold_tab_color({ tab_color: existing, tab_color_theme: 1 }))
  end

  test "a value object that holds the hash of a password says where a password is taken" do
    elements = Xlsxrb::Elements
    password = ->(klass, key, member) { "unknown keyword: :#{key} for #{klass}; give the password in a Hash to with or to a builder, which hash it, or use :#{member} for a hash" }
    {
      [elements::SheetProtection, :password] => password.call(elements::SheetProtection, :password, :legacy_password_hash),
      [elements::WorkbookProtection, :revisions_password] => password.call(elements::WorkbookProtection, :revisions_password, :legacy_revisions_password_hash),
      [elements::Font, :password] => "unknown keyword: :password for Xlsxrb::Elements::Font"
    }.each { |(klass, key), message| assert_equal(message, rejection { klass.new(key => "a") }) }
  end

  test "the colors of a palette are those of the styles that hold it, unless the styles are given their own" do
    palette = { indexed: ["FF0000"], recent: [{ rgb: "0000FF" }] }
    held = ->(entries) { Xlsxrb::Elements::Styles.new(entries).then { |styles| [styles.indexed_colors, styles.recent_colors] } }
    alone = held.call({ colors: palette })
    assert_equal([1, 1], alone.map(&:size))
    assert_equal(alone, held.call({ colors: Xlsxrb::Elements::ColorPalette.new(**palette) }))
    assert_equal([held.call({ indexed_colors: ["00FF00"] })[0], alone[1]], held.call({ colors: palette, indexed_colors: ["00FF00"] }))
  end

  test "a font with a new name leaves out what the old name came with" do
    font = Xlsxrb::Elements::Font.new(name: "a", family: 2, charset: 128, scheme: :minor, size: 10)
    held = ->(**changes) { font.with(**changes).then { |changed| [changed.name, changed.family, changed.charset, changed.scheme, changed.size] } }
    {
      { name: "b" } => ["b", nil, nil, nil, 10], { name: nil } => [nil, nil, nil, nil, 10], { name: "a" } => ["a", 2, 128, :minor, 10], { size: 12 } => ["a", 2, 128, :minor, 12],
      { name: "b", family: 3, size: 12 } => ["b", 3, nil, nil, 12]
    }.each { |changes, expected| assert_equal(expected, held.call(**changes), changes.inspect) }
  end

  test "a fill has a pattern or a gradient, the one that is given last" do
    gradient = { stops: [{ position: 0, color: "FF0000" }] }
    red = Xlsxrb::Elements::Color.new(rgb: "FF0000")
    solid = Xlsxrb::Elements::Fill.new(pattern_type: :solid, foreground_color: "FF0000", background_color: "FF0000")
    blend = Xlsxrb::Elements::Fill.new(gradient: gradient)
    held = ->(fill) { [fill.pattern_type, fill.foreground_color, fill.background_color, !fill.gradient.nil?] }
    assert_equal([nil, nil, nil, true], held.call(solid.with(gradient: gradient)))
    { pattern_type: [:solid, nil, nil, false], foreground_color: [nil, red, nil, false], background_color: [nil, nil, red, false] }.each do |key, expected|
      assert_equal(expected, held.call(blend.with(key => key == :pattern_type ? :solid : "FF0000")), key)
    end
    # What is cleared takes nothing away, and a call that gives both keeps both.
    assert_equal([[:solid, red, red, false], [nil, nil, nil, true]], [held.call(solid.with(gradient: nil)), held.call(blend.with(pattern_type: nil))])
    assert_equal([[:solid, nil, nil, true], [:solid, red, red, true]], [held.call(blend.with(pattern_type: :solid, gradient: gradient)), held.call(solid.with(pattern_type: :solid, gradient: gradient))])
    assert_equal([:solid, nil, nil, false], held.call(blend.with(pattern_type: :solid, gradient: nil)))
  end

  test "to_ooxml of a drawing color gives what the writer writes" do
    {
      {} => "", { rgb: "FF0000" } => "FF0000", { scheme: :accent1 } => { scheme: "accent1" }, { rgb: "FF0000", alpha: 50 } => { rgb: "FF0000", transforms: [{ type: "alpha", val: 50_000 }] },
      { scheme: :accent1, alpha: 50, transforms: [{ type: :tint, value: 10 }, { type: :hue_offset, value: 10 }, { type: :gray }] } =>
        { scheme: "accent1", transforms: [{ type: "alpha", val: 50_000 }, { type: "tint", val: 10_000 }, { type: "hueOff", val: 600_000 }, { type: "gray" }] },
      { rgb: "FF0000", transforms: [{ type: :hue, value: 1 }] } => { rgb: "FF0000", transforms: [{ type: "hue", val: 60_000 }] }
    }.each { |given, written| assert_equal(written, Xlsxrb::Elements::DrawingColor.new(**given).to_ooxml, given.inspect) }
  end

  test "a formula of a value object is held as a file holds it, in new and in with" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    noon = Time.utc(2024, 1, 1, 12)
    rule = ->(**given) { Xlsxrb::Elements::DataValidation.new(sqref: "A1", **given) }
    {
      { formula1: "=A1", formula2: "a=b" } => ["A1", "a=b"], { formula1: 1, formula2: true } => %w[1 TRUE], { formula1: 1.5, formula2: false } => ["1.5", "FALSE"], { formula1: nil, formula2: "=B1" } => [nil, "B1"],
      { type: :date, formula1: noon } => ["DATE(2024,1,1)+TIME(12,0,0)", nil], { type: :time, formula1: noon } => ["TIME(12,0,0)", nil], { formula1: Date.new(2024, 1, 1) } => ["DATE(2024,1,1)", nil]
    }.each do |given, held|
      [rule.call(**given), rule.call.with(**given)].each { |made| assert_equal(held, [made.formula1, made.formula2], given.inspect) }
    end
    # The type is that of the object, unless with gives another.
    assert_equal(["TIME(12,0,0)", "DATE(2024,1,1)+TIME(12,0,0)"], [rule.call(type: :time).with(formula1: noon), rule.call(type: :time).with(type: :date, formula1: noon)].map(&:formula1))
    assert_equal("=a", rule.call(formula1: 1, prompt: "=a").prompt)
    formats = Xlsxrb::Elements::ConditionalFormat.new(sqref: "A1", type: :expression, formulas: ["=A1", 2, "B1"])
    assert_equal([%w[A1 2 B1], ["B1", "DATE(2024,1,1)"]], [formats.formulas, formats.with(formulas: ["=B1", Date.new(2024, 1, 1)]).formulas])
  end

  test "Chart#with puts a size in the place of the end, and stacked bars on each other" do
    chart = Xlsxrb::Elements::Chart.new(type: :bar, from_column: 1, from_row: 1, to_column: 4, to_row: 9)
    assert_equal([nil, nil, 5, 6], chart.with(width_emu: 5, height_emu: 6).then { |changed| [changed.to_column, changed.to_row, changed.width_emu, changed.height_emu] })
    assert_equal([4, 9, nil], chart.with(from_column: 2).then { |changed| [changed.to_column, changed.to_row, changed.width_emu] })
    assert_equal([:stacked, 100], chart.with(grouping: :stacked).then { |changed| [changed.grouping, changed.overlap] })
  end

  test "Font carries its charset as a keyword, a reader and a part of its value" do
    font = Xlsxrb::Elements::Font.new(name: "MS PGothic", charset: 128)
    assert_equal(128, font.charset)
    assert_nil(Xlsxrb::Elements::Font.new(name: "MS PGothic").charset)
    assert_equal({ name: "MS PGothic", charset: 128 }, font.to_h)
    assert_equal(Xlsxrb::Elements::Font.new(name: "MS PGothic", charset: 134), font.with(charset: 134))
    assert_not_equal(Xlsxrb::Elements::Font.new(name: "MS PGothic"), font)
    assert_not_equal(Xlsxrb::Elements::Font.new(name: "MS PGothic").hash, font.hash)
    matched = case font
              in { name: String => name, charset: Integer => charset } then [name, charset]
              end
    assert_equal(["MS PGothic", 128], matched)
    assert_equal({ charset: 128 }, font.deconstruct_keys([:charset]))
  end

  test "Font reads underline: true as single and false as none, and normalizes its color" do
    { true => :single, false => nil, nil => nil, "double" => :double, :singleAccounting => :single_accounting }.each do |given, underline|
      font = loaded_object(Xlsxrb::Elements::Font, underline: given)
      underline.nil? ? assert_nil(font.underline, given.inspect) : assert_equal(underline, font.underline, given.inspect)
    end
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), Xlsxrb::Elements::Font.new(color: :red).color)
  end

  test "FreezePane is frozen unless another state is given" do
    assert_equal(:frozen, Xlsxrb::Elements::FreezePane.new(row: 1).state)
    assert_equal(:frozen, Xlsxrb::Elements::FreezePane.new(row: 1, state: nil).state)
    assert_equal(:frozen_split, loaded_object(Xlsxrb::Elements::FreezePane, row: 1, state: "frozenSplit").state)
  end

  test "Comment and DefinedName convert to the text and value they hold" do
    comment = Xlsxrb::Elements::Comment.new(ref: "A1", text: Xlsxrb.rich_text("a", "b"))
    assert_equal("ab", comment.to_s)
    assert_instance_of(String, comment.to_s)
    assert_equal("", Xlsxrb::Elements::Comment.new(ref: "A1").to_s)
    assert_false(comment.empty?)
    assert_true(Xlsxrb::Elements::Comment.new(ref: "A1", text: "").empty?)
    assert_true(Xlsxrb::Elements::Comment.new(ref: "A1").empty?)
    assert_equal("Data!$A$1", Xlsxrb::Elements::DefinedName.new(name: "n", value: "Data!$A$1").to_s)
    assert_equal("", Xlsxrb::Elements::DefinedName.new(name: "n").to_s)
  end

  test "CellError lists the valid codes when the given one is not valid" do
    codes = "#NULL!, #DIV/0!, #VALUE!, #REF!, #NAME?, #NUM!, #N/A, #GETTING_DATA"
    assert_raise(ArgumentError.new("invalid error code: \"#NOPE\" (must be one of #{codes})")) { Xlsxrb::Elements::CellError.new(code: "#NOPE") }
  end

  test "Formula knows its kind and converts to its expression" do
    formula = Xlsxrb::Elements::Formula
    { :array => true, "array" => true, :shared => false, nil => false }.each do |type, expected|
      assert_equal(expected, loaded_object(formula, expression: "A1", type: type).array?, type.inspect)
    end
    assert_equal("SUM(A1:A2)", formula.new(expression: "SUM(A1:A2)").to_s)
  end

  test "Color and DefinedName handle values the signatures do not allow" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    assert_raise(ArgumentError.new("invalid color: (1/2)")) { Xlsxrb::Elements::Color.normalize(Rational(1, 2)) }
    assert_equal("5", Xlsxrb::Elements::DefinedName.new(name: "n", value: 5).to_s)
  end

  test "CustomProperty reads a plain date as midnight UTC" do
    assert_equal(Time.utc(2026, 3, 4), Xlsxrb::Elements::CustomProperty.new(name: "d", value: "2026-03-04", type: :date).value)
  end

  test "DifferentialFormat takes nil for an attribute of a font and a fill" do
    dxf = Xlsxrb::Elements::DifferentialFormat.new(font: { vertical_align: nil, bold: true }, fill: { pattern_type: nil, foreground_color: :red })
    assert_equal([nil, true], [dxf.font.vertical_align, dxf.font.bold?])
    assert_equal([nil, "FFFF0000"], [dxf.fill.pattern_type, dxf.fill.foreground_color.rgb])
  end

  test "Cell converts its value to a date and a time" do
    elements = Xlsxrb::Elements
    cell = ->(value, **opts) { elements::Cell.new(row_index: 0, column_index: 0, value: value, **opts) }
    cached = ->(value) { elements::Formula.new(expression: "A1", cached_value: value) }
    rich = elements::RichText.new(runs: [{ text: "4 May " }, { text: "2026" }])
    day = Date.new(2026, 5, 4)
    noon = Time.utc(2026, 5, 4, 12, 30)
    {
      day => [day, Time.utc(2026, 5, 4)], noon => [day, noon], DateTime.new(2026, 5, 4, 12, 30) => [day, noon],
      46_146 => [day, Time.utc(2026, 5, 4)], "4 May 2026" => [day, Time.utc(2026, 5, 4)], rich => [day, Time.utc(2026, 5, 4)],
      "no date" => [nil, nil], nil => [nil, nil], true => [nil, nil], -1.0e12 => [nil, nil], Float::NAN => [nil, nil]
    }.each do |value, (date, time)|
      # A formula does not take rich text as its cached value.
      (value.equal?(rich) ? [value] : [value, cached.call(value)]).each do |given|
        converted = [cell.call(given).to_date, cell.call(given).to_time]
        assert_equal([date, time], converted, given.inspect)
      end
    end
    assert_equal([day, Time.utc(2026, 5, 4)], [cell.call(46_146 - 1462, date1904: true).to_date, cell.call(46_146 - 1462, date1904: true).to_time])
  end

  test "Cell.coerce_typed_value converts only the numbers that a date format describes" do
    coerce = ->(value, format, date1904: false) { Xlsxrb::Elements::Cell.coerce_typed_value(value, format, date1904: date1904) }
    assert_equal(Date.new(2026, 5, 4), coerce.call(46_146, "yyyy-mm-dd"))
    assert_equal(Date.new(2030, 5, 5), coerce.call(46_146, "yyyy-mm-dd", date1904: true))
    assert_equal(Time.utc(2026, 5, 4, 12), coerce.call(46_146.5, "yyyy-mm-dd hh:mm"))
    assert_equal(Time.utc(2030, 5, 5, 12), coerce.call(46_146.5, "yyyy-mm-dd hh:mm", date1904: true))
    ["text", nil, true].each { |value| assert_equal(value, coerce.call(value, "yyyy-mm-dd")) }
    assert_equal(5, coerce.call(5, "0.00"))
    assert_equal(5, coerce.call(5, nil))
    assert_equal(-1.0e12, coerce.call(-1.0e12, "yyyy-mm-dd"))
    assert_equal(-1.0e12, coerce.call(-1.0e12, "hh:mm"))
  end

  test "Cell reads links and comments from every kind of value" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    elements = Xlsxrb::Elements
    link = lambda do |value|
      cell = elements::Cell.new(row_index: 0, column_index: 0, hyperlink: value)
      [cell.hyperlink?, cell.url, cell.tooltip]
    end
    assert_equal([false, nil, nil], link.call(nil))
    assert_equal([true, "u", nil], link.call("u"))
    assert_equal([true, "u", "t"], link.call({ url: "u", location: "l", tooltip: "t" }))
    assert_equal([true, "l", nil], link.call({ location: "l" }))
    assert_equal([true, nil, nil], link.call(:other))

    comment = lambda do |value|
      cell = elements::Cell.new(row_index: 0, column_index: 0, comment: value)
      [cell.comment?, cell.comment_text]
    end
    assert_equal([false, nil], comment.call(nil))
    assert_equal([true, "c"], comment.call("c"))
    assert_equal([true, "c"], comment.call({ text: "c", author: "a" }))
    assert_equal([true, "c"], comment.call(:c))
    assert_equal([true, "ab"], comment.call({ text: elements::RichText.new(runs: [{ text: "a" }, { text: "b" }]) }))

    threaded = elements::ThreadedComment.new(id: "1", text: "t", author_id: "p")
    cell = elements::Cell.new(row_index: 0, column_index: 0, threaded_comments: [threaded, { id: "2", text: "u", author_id: "p" }])
    assert_true(cell.threaded_comment?)
    assert_same(threaded, cell.threaded_comment)
    assert_equal(%w[t u], cell.threaded_comments.map(&:text))
    assert_true(cell.threaded_comments.frozen?)
    empty = elements::Cell.new(row_index: 0, column_index: 0)
    assert_equal([false, nil, []], [empty.threaded_comment?, empty.threaded_comment, empty.threaded_comments])
  end

  test "Cell.normalize_formula keeps a shared formula without text" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    normalize = ->(formula) { Xlsxrb::Elements::Cell.normalize_formula(formula) }
    [{ shared: true }, { shared_index: 0 }, { expression: "=", shared_index: "0" }].each { |given| assert_equal("", normalize.call(given).expression, given.inspect) }
    [{}, { shared: false }, { shared_index: nil }, { formula: "=" }, "=", "", nil].each { |given| assert_nil(normalize.call(given), given.inspect) }
    assert_equal(3, normalize.call({ formula: "A1", shared_index: "3" }).shared_index)
    assert_equal("A1", normalize.call(:"=A1").expression)
    assert_equal([1, 2], [normalize.call({ formula: "A1", value: 1 }), normalize.call({ formula: "A1", value: 1, cached_value: 2 })].map(&:cached_value))
  end

  test "Cell date predicates follow the number format" do
    predicates = %i[date_format? datetime_format? date_only_format? time_format? date1904?]
    { "yyyy-mm-dd" => [true, false, true, false, false], "yyyy-mm-dd hh:mm" => [true, true, false, false, false], "hh:mm" => [true, false, false, true, false], "0" => [false] * 5, nil => [false] * 5 }
      .each do |format, expected|
        cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, number_format: format)
        assert_equal(expected, predicates.map { |name| cell.public_send(name) }, format.inspect)
        assert_equal(format && Xlsxrb::NumberFormatter.format_type(format), cell.format_type)
      end
    assert_equal([true, true], [Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, date1904: true).date1904?, Xlsxrb::Elements::Cell.fast_create(0, 0, 1, nil, nil, nil, nil, true).date1904?])
  end

  test "Cell._parse_ref reads column letters in either case and a row without a leading zero" do
    parse = Xlsxrb::Elements::Cell.method(:_parse_ref)
    # No text of more than 32 characters is a reference.
    assert_equal([[0, 0], nil], [parse.call("A1"), parse.call("A1#{"0" * 31}")])
    assert_equal([(10**30) - 1, 0], parse.call("A1#{"0" * 30}"))
    assert_equal([[0, 0], [0, 25], [0, 25], [9, 26], [11, 27], [1_048_575, 16_383]], %w[A1 Z1 z1 aA10 Ab12 XFD1048576].map(&parse))
    # The bytes just outside A-Z and a-z are not letters.
    ["", "A", "1", "A0", "A01", "A1B", "A-1", "A 1", "@1", "[1", "`1", "{1", "\u00C01", "A\uFF11"].each do |ref|
      assert_nil(parse.call(ref), ref.inspect)
    end
    assert_nil(parse.call(nil))
    # Text is read as bytes, whatever its encoding says.
    assert_nil(parse.call("A1".encode(Encoding::UTF_16LE)))
    assert_nil(parse.call((+"A1\xFF").force_encoding(Encoding::UTF_8)))
  end

  test "Cell.validate explains each coordinate and value it rejects" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    validate = ->(row, column, value = nil) { Xlsxrb::Elements::Cell.validate(row, column, value).map(&:to_s) }
    assert_equal([], validate.call(0, 0))
    assert_equal([], validate.call(1_048_575, 16_383, "a" * 32_767))
    [-1, "1", nil, 1.0].each do |bad|
      assert_equal(["row_index must be a non-negative Integer (got #{bad.inspect})"], validate.call(bad, 0))
      assert_equal(["column_index must be a non-negative Integer (got #{bad.inspect})"], validate.call(0, bad))
    end
    assert_equal(["row_index must be < 1048576 (got 1048576, max row is 1048575)"], validate.call(1_048_576, 0))
    assert_equal(["column_index must be < 16384 (got 16384, max column is XFD=16383)"], validate.call(0, 16_384))
    assert_equal(["unsupported value type: Symbol (:a) \u2014 supported types: String, Integer, finite Float or BigDecimal, true/false, Date, Time, Formula, RichText, CellError, or nil"], validate.call(0, 0, :a))
    message = "cell text exceeds Excel limit of 32,767 characters (counted in UTF-16 code units, got 32768)"
    assert_equal([message], validate.call(0, 0, "a" * 32_768))
    assert_equal([message], validate.call(0, 0, Class.new(String).new("a" * 32_768)))

    # A coordinate at its limit is reported only when it is past the limit.
    assert_equal(["row_index must be < 1048576 (got 1048577, max row is 1048575)"], validate.call(1_048_577, 0))
    assert_equal(["column_index must be < 16384 (got 16385, max column is XFD=16383)"], validate.call(0, 16_385))
    assert_equal(["column_index must be a non-negative Integer (got -1)"], validate.call(1_048_575, -1))
    assert_equal(["row_index must be a non-negative Integer (got -1)"], validate.call(-1, 16_383))
  end

  test "Cell.validate returns the shared empty list for a valid cell and counts text in UTF-16 code units" do
    cell = Xlsxrb::Elements::Cell
    empty = Xlsxrb::Elements::EMPTY_ERRORS
    assert_same(empty, cell.validate(0, 0, "text"))
    assert_same(empty, cell.validate(1_048_575, 16_383, nil))
    # 32,767 two-byte characters are 65,534 bytes and 32,767 code units.
    assert_same(empty, cell.validate(0, 0, "\u00E9" * 32_767))
    assert_equal(["cell text exceeds Excel limit of 32,767 characters (counted in UTF-16 code units, got 32768)"], cell.validate(0, 0, "\u00E9" * 32_768).map(&:message))

    # Text is measured only when its size in bytes is over the limit, so text that reports a smaller size is not.
    sized = Class.new(String) do
      attr_accessor :reported

      def bytesize = reported
    end
    text = sized.new("a" * 32_768)
    [0, 2, 32_767].each do |size|
      text.reported = size
      assert_same(empty, cell.validate(0, 0, text), size.to_s)
    end
    text.reported = 32_768
    assert_equal(1, cell.validate(0, 0, text).size)
  end

  test "Workbook.validate reports sheet lists, views, and protection it cannot use" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    elements = Xlsxrb::Elements
    validate = ->(sheets, **opts) { elements::Workbook.validate(sheets, **opts).map(&:message) }
    sheets = Class.new(Array).new([elements::Worksheet.new(name: "One"), elements::Worksheet.new(name: "Two", state: :hidden)])
    assert_equal(["sheets must be an Array (got String)"], validate.call("x"))
    assert_equal(["workbook must have at least one sheet"], validate.call([]))
    assert_equal(["workbook must have at least one visible sheet"], validate.call([sheets.last]))
    assert_equal([], validate.call(sheets))
    assert_equal([], validate.call(sheets, defined_names: []))

    view = ->(**opts) { validate.call(sheets, workbook_view: elements::WorkbookView.new(**opts)) }
    assert_equal([], view.call)
    assert_equal([], view.call(active_sheet_index: 0, first_sheet_index: 1))
    assert_equal(['active_sheet "Two" (index 1) must be visible (got :hidden)'], view.call(active_sheet_index: 1))
    %i[active_sheet_index first_sheet_index].each do |key|
      [-1, 2, "a", 0.5].each { |index| assert_equal(["#{key} #{index.inspect} is out of bounds (0..1)"], view.call(key => index)) }
    end

    %i[legacy_password_hash legacy_revisions_password_hash].each do |key|
      check = ->(value) { validate.call(sheets, workbook_protection: elements::WorkbookProtection.new(key => value)) }
      [nil, "aB09"].each { |value| assert_equal([], check.call(value)) }
      %w[ABC ABCDE ABCG].each do |value|
        assert_equal(["workbook_protection #{key} must be a 4-character hexadecimal string (got #{value.inspect})"], check.call(value))
      end
    end
    three = [*sheets, elements::Worksheet.new(name: "Three")]
    assert_equal(["first_sheet_index 3 is out of bounds (0..2)"], validate.call(three, workbook_view: elements::WorkbookView.new(first_sheet_index: 3)))
    both = elements::WorkbookProtection.new(legacy_password_hash: "ABCD", legacy_revisions_password_hash: "zz")
    assert_equal(1, elements::Workbook.new(sheets: sheets, workbook_protection: both).errors.size)
    assert_equal(['workbook_protection legacy_revisions_password_hash must be a 4-character hexadecimal string (got "zz")'], validate.call(sheets, workbook_protection: both))
  end

  test "Workbook.validate reports columns, rows, and cells with their position" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    elements = Xlsxrb::Elements
    errors = lambda do |**spec|
      elements::Workbook.validate([elements::Worksheet.new(name: "S", errors: [], **spec)]).map(&:to_s).map do |error|
        assert_true(error.start_with?('Sheet "S" (index 0): '), error)
        error.delete_prefix('Sheet "S" (index 0): ')
      end
    end
    column = ->(width) { errors.call(columns: [loaded_object(elements::Column, index: 2, width: width, errors: [])]) }
    row = ->(height) { errors.call(rows: [loaded_object(elements::Row, index: 3, height: height, errors: [])]) }
    [nil, 0, 0.5, 255.7109375, 256].each { |width| assert_equal([], column.call(width)) }
    [-1, 256.5, "9"].each { |width| assert_equal(["column 2: width #{width.inspect} must be between 0 and 256 characters"], column.call(width)) }
    [nil, 0, 0.5, 409.5].each { |height| assert_equal([], row.call(height)) }
    [-1, 409.6, "9"].each { |height| assert_equal(["row 3: height #{height.inspect} must be between 0 and 409.5 points"], row.call(height)) }
    column_level = ->(level) { errors.call(columns: [loaded_object(elements::Column, index: 2, outline_level: level, errors: [])]) }
    row_level = ->(level) { errors.call(rows: [loaded_object(elements::Row, index: 3, outline_level: level, errors: [])]) }
    [nil, 0, 7].each { |level| assert_equal([[], []], [column_level.call(level), row_level.call(level)]) }
    [-1, 8, 1.0, "1"].each do |level|
      assert_equal(["column 2: outline_level #{level.inspect} must be an Integer between 0 and 7"], column_level.call(level))
      assert_equal(["row 3: outline_level #{level.inspect} must be an Integer between 0 and 7"], row_level.call(level))
    end
    assert_equal(["column 2: a", "column 2: b"], errors.call(columns: [elements::Column.new(index: 2, errors: %w[a b])]))
    assert_equal(["row 3: a", "row 3: b"], errors.call(rows: [elements::Row.new(index: 3, errors: %w[a b])]))
    assert_equal([], errors.call(rows: nil))
    assert_equal(["row 3: a"], errors.call(rows: Class.new(Array).new([elements::Row.new(index: 3, cells: nil, errors: ["a"])])))
    # An index that is nil cannot be printed as a place, so the text leaves it out.
    assert_equal(%w[a b], errors.call(rows: [elements::Row.new(index: nil, errors: ["a"])], columns: [elements::Column.new(index: nil, errors: ["b"])]).sort)

    cells = [
      elements::Cell.fast_create(3, 1, :bad), elements::Cell.new(row_index: 3, column_index: 2, errors: %w[a b]), elements::Cell.fast_create(3, 3, 1),
      elements::Cell.fast_create(3, 4, elements::Formula.new(expression: "A1", ref: "zz", data_table_ref1: "yy", data_table_ref2: "xx")),
      elements::Cell.fast_create(3, 5, elements::Formula.new(expression: "A1", ref: "vv"), nil, elements::Formula.new(expression: "A1", ref: "ww"))
    ]
    assert_equal(
      [
        "row 3, column 1: unsupported value type: Symbol (:bad) \u2014 supported types: String, Integer, finite Float or BigDecimal, true/false, Date, Time, Formula, RichText, CellError, or nil",
        "row 3, column 2: a", "row 3, column 2: b",
        'row 3, column 4: Invalid formula ref range: "zz"', 'row 3, column 4: Invalid formula data_table_ref1 cell reference: "yy"',
        'row 3, column 4: Invalid formula data_table_ref2 cell reference: "xx"', 'row 3, column 5: Invalid formula ref range: "ww"'
      ],
      errors.call(rows: [elements::Row.new(index: 3, cells: Class.new(Array).new(cells), errors: [])])
    )
  end

  test "Workbook.validate gives each error the sheet, row, and column it was found in" do
    elements = Xlsxrb::Elements
    cell = elements::Cell.fast_create(5, 2, 1r)
    formula = elements::Cell.fast_create(5, 3, elements::Formula.new(expression: "A1", ref: "zz"))
    sheet = elements::Worksheet.new(
      name: "Bad/Name", merged_cells: ["bad"], page_setup: elements::PageSetup.new(scale: 1),
      columns: [elements::Column.new(index: 4, width: 300, outline_level: 9), elements::Column.new(index: 16_384)],
      rows: [elements::Row.new(index: 5, height: 500, outline_level: 9, cells: [cell, formula]), elements::Row.new(index: 1_048_576)]
    )
    workbook = elements::Workbook.new(sheets: [elements::Worksheet.new(name: "First"), sheet, elements::Worksheet.new(name: "first")])
    found = workbook.errors.map { |error| [error.message.split(/[:(]| must| cannot/).first.strip, error.sheet_index, error.sheet_name, error.row_index, error.column_index] }
    assert_equal(
      [
        ["duplicate sheet name", nil, nil, nil, nil],
        ["worksheet name", 1, "Bad/Name", nil, nil],
        ["invalid merge range format", 1, "Bad/Name", nil, nil],
        ["page_setup", 1, "Bad/Name", nil, nil],
        ["width 300", 1, "Bad/Name", nil, 4],
        ["outline_level 9", 1, "Bad/Name", nil, 4],
        ["index", 1, "Bad/Name", nil, 16_384],
        ["height 500", 1, "Bad/Name", 5, nil],
        ["outline_level 9", 1, "Bad/Name", 5, nil],
        ["unsupported value type", 1, "Bad/Name", 5, 2],
        ["Invalid formula ref range", 1, "Bad/Name", 5, 3],
        ["index", 1, "Bad/Name", 1_048_576, nil]
      ],
      found
    )
    assert_true(workbook.errors[9].to_s.start_with?('Sheet "Bad/Name" (index 1): row 5, column 2: unsupported value type: Rational ((1/1))'))
    assert_true(workbook.errors.all?(elements::ValidationError))
    assert_true(workbook.errors.frozen?)

    # A problem of the workbook as a whole has no place.
    table = { name: "Rate", display_name: "Rate", ref: "A1:A2", columns: %w[a], header_row_count: 0 }
    whole = elements::Workbook.validate(
      [elements::Worksheet.new(name: "S", tables: [table])],
      defined_names: [elements::DefinedName.new(name: "Rate", value: "1")], workbook_view: elements::WorkbookView.new(tab_ratio: 1001)
    )
    assert_equal(
      [
        'table name "Rate" collides with defined name "Rate"', 'table display_name "Rate" collides with defined name "Rate"',
        "workbook_view: Invalid tab_ratio: 1001 (expected an Integer in 0..1000)"
      ],
      whole.map(&:message)
    )
    assert_equal(whole.map(&:message), whole.map(&:to_s))

    # Custom property names that differ only by letter case are one name to Excel.
    property = ->(name) { elements::CustomProperty.new(name: name, value: 1) }
    properties = %w[Owner Team OWNER team Unit].to_h { |name| [name, property.call(name)] }
    assert_equal(
      ['custom property names differ only by letter case: "Owner", "OWNER"', 'custom property names differ only by letter case: "Team", "team"'],
      elements::Workbook.validate([elements::Worksheet.new(name: "S")], custom_properties: properties).map(&:to_s)
    )
    assert_equal([], elements::Workbook.validate([elements::Worksheet.new(name: "S")], custom_properties: {}))

    # An element that is asked directly does not locate itself.
    asked = [cell.with(row_index: 5), sheet.rows[1], sheet.columns[1], sheet].flat_map(&:errors)
    assert_equal(4, asked.size)
    assert_equal([{ sheet_index: nil, sheet_name: nil, row_index: nil, column_index: nil }], asked.map { |error| error.to_h.except(:message) }.uniq)
  end

  test "ValidationError holds a message and the place it was found" do
    error = Xlsxrb::Elements::ValidationError
    plain = error.new(message: "m")
    assert_equal({ message: "m", sheet_index: nil, sheet_name: nil, row_index: nil, column_index: nil }, plain.to_h)
    assert_equal("m", plain.to_s)
    assert_equal("row 3: m", error.new(message: "m", row_index: 3).to_s)
    assert_equal("column 0: m", error.new(message: "m", column_index: 0).to_s)
    assert_equal("row 0, column 2: m", error.new(message: "m", row_index: 0, column_index: 2).to_s)
    assert_equal('Sheet "S" (index 0): m', error.new(message: "m", sheet_index: 0, sheet_name: "S").to_s)
    assert_equal("Sheet nil (index 1): row 3, column 2: m", error.new(message: "m", sheet_index: 1, row_index: 3, column_index: 2).to_s)
    assert_equal("m", error.new(message: "m", sheet_name: "S").to_s)
    assert_equal(["<m>", "Sheet \"S\" (index 0): m\nm"], ["<#{plain}>", [plain.with(sheet_index: 0, sheet_name: "S"), plain].join("\n")])

    text = +"m"
    built = error.new(message: text)
    assert_equal([true, true, false], [built.frozen?, built.message.frozen?, text.frozen?])
    assert_equal([false, false, false], [plain == "m", "m" == plain, plain.respond_to?(:to_str)]) # rubocop:disable Style/YodaCondition
    assert_equal([true, false, 1], [plain == error.new(message: "m"), plain == error.new(message: "m", row_index: 0), [plain, error.new(message: "m")].uniq.size])
    assert_equal(error.new(message: "m", sheet_index: 2), plain.with(sheet_index: 2))
    place = case error.new(message: "m", row_index: 4, column_index: 1)
            in { row_index: Integer => row, column_index: Integer => column } then [row, column]
            end
    assert_equal([4, 1], place)
  end

  test "ValidationError.new raises for a message that is not a String" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    [nil, ["m"], 1].each do |message|
      assert_raise(ArgumentError.new("message must be a String (got #{message.inspect})")) { Xlsxrb::Elements::ValidationError.new(message: message) }
    end
    assert_raise(ArgumentError) { Xlsxrb::Elements::ValidationError.new(message: "m", cell: "A1") }
  end

  test "ValidationError.list keeps errors and makes an error of each String" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    error = Xlsxrb::Elements::ValidationError
    given = [error.new(message: "a", row_index: 1)]
    empty = []
    assert_same(given, error.list(given))
    assert_same(empty, error.list(empty))
    assert_equal([error.new(message: "a"), given.first, error.new(message: "b")], error.list(["a", given.first, Class.new(String).new("b")]))
    assert_raise(ArgumentError.new("errors must hold Xlsxrb::Elements::ValidationError or String values (got :a)")) { error.list([given.first, :a]) }
  end

  test "a workbook that gets the other date system raises for the dates in its cells" do
    load = ->(*values) { Xlsxrb.load(StringIO.new(Xlsxrb.write { |w| w.sheet("S") { |s| s.row(values) } })) }
    dated = load.call(1, Date.new(2026, 1, 2))
    change = ->(workbook) { workbook.with(workbook_properties: workbook.workbook_properties.with(date1904: true)) }
    assert_equal('date1904: true given to Elements::Workbook#with moves the dates in the cells of "S" by 1,462 days; build the workbook from the values of its rows', rejection { change.call(dated) })
    assert_equal(true, change.call(load.call(1)).date1904?)
    assert_nil(rejection { dated.with(workbook_properties: dated.workbook_properties.with(code_name: "W")) })
  end

  test "a sheet of another workbook raises when its styles or dates mean something else" do
    load_book = ->(book) { Xlsxrb.load(StringIO.new(Xlsxrb.write(book))) }
    date = Date.new(2024, 1, 2)
    one = load_book.call(Xlsxrb.build { |b| b.sheet("One") { |s| s.row([date, 5], cell_styles: { 1 => { bold: true } }) } })
    two = load_book.call(Xlsxrb.build { |b| b.sheet("Two") { |s| s.row([0.25, date], cell_styles: { 0 => { number_format: "0%" } }) } })
    plain = load_book.call(Xlsxrb.build { |b| b.sheet("Plain") { |s| s.row([1]) } })
    old = load_book.call(Xlsxrb.build do |b|
      b.workbook_properties(date1904: true)
      b.sheet("Old") { |s| s.row([date, 5], cell_styles: { 1 => { bold: true } }) }
    end)

    message = 'The sheet "Two" given to Elements::Workbook#with has the style indexes of another workbook, which are other styles in this one; give it those of this workbook, and then its styles, with Elements::Worksheet#with'
    assert_equal(message, rejection { one.with(sheets: [one.sheet(0), two.sheet(0)]) })
    message = 'The sheet "Old" given to Elements::Workbook#with has dates of the 1904 date system, which are other dates in this workbook; build it from the values of its rows'
    assert_equal(message, rejection { one.with(sheets: [one.sheet(0), old.sheet(0)]) })
    raised = rejection do
      one.with(sheets: [one.sheet(0), plain.sheet(0)])
      one.with(sheets: [two.sheet(0).with(styles: one.styles)])
      one.with(sheets: [one.sheet(0).with(name: "New", rows: [])])
      restyled = one.with(styles: one.styles.with(number_formats: { 164 => "yyyy" }))
      restyled.with(sheets: [restyled.sheet(0).with(name: "Other")])
    end
    assert_nil(raised)
  end

  test "a workbook takes no dates of the other date system, in either direction, and any sheet without them" do
    elements = Xlsxrb::Elements
    sheet = lambda do |name, date1904, *rows|
      made = rows.each_with_index.map do |values, row|
        cells = values.each_with_index.map { |value, column| elements::Cell.new(row_index: row, column_index: column, value: value, date1904: date1904, number_format: ("yyyy" if value > 40_000)) }
        elements::Row.new(index: row, cells: cells)
      end
      elements::Worksheet.new(name: name, date1904: date1904, rows: made)
    end
    book = ->(date1904, *sheets) { elements::Workbook.new(sheets: sheets, date1904: date1904) }
    late = [[1], [2, 45_293]]
    { false => 1904, true => 1900 }.each do |own, year|
      held = sheet["A", own, *late]
      other = sheet["C", !own, *late]
      message = "The sheet \"C\" given to Elements::Workbook#with has dates of the #{year} date system, which are other dates in this workbook; build it from the values of its rows"
      assert_equal(message, rejection { book[own, held].with(sheets: [held, other]) })
      assert_equal([held, sheet["P", !own, [1]]], book[own, held].with(sheets: [held, sheet["P", !own, [1]]]).sheets)
      # A date that a cell was given is written in the date system of the workbook.
      given = sheet["G", !own, [Date.new(2024, 1, 2)]]
      taken = Xlsxrb.load(StringIO.new(Xlsxrb.write(book[own, held].with(sheets: [held, given]))))
      assert_equal([Date.new(2024, 1, 2), own], taken.sheet("G")["A1"].then { |cell| [cell.typed_value, cell.date1904?] })
      # A sheet that the workbook has stays, and so does one like all the sheets it has.
      assert_equal([other], book[own, held, other].with(sheets: [other]).sheets)
      assert_equal([other], book[own, sheet["A", !own, [1]]].with(sheets: [other]).sheets)

      moved = "date1904: #{!own} given to Elements::Workbook#with moves the dates in the cells of \"A\", \"B\" by 1,462 days; build the workbook from the values of its rows"
      assert_equal(moved, rejection { book[own, held, sheet["B", own, *late], other, sheet["N", own, [1]]].with(workbook_properties: { date1904: !own }) })
      assert_equal(!own, book[own, other].with(workbook_properties: { date1904: !own }).date1904?)
      # The sheets that count are those of the result.
      plain = book[own, sheet["N", own, [1]]]
      assert_equal(moved.sub('"A", "B"', '"A"'), rejection { plain.with(workbook_properties: { date1904: !own }, sheets: [held]) })
      assert_equal(!own, book[own, held].with(workbook_properties: { date1904: !own }, sheets: plain.sheets).date1904?)
    end
  end

  test "Workbook#with holds what is no sheet for errors to report" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    book = Xlsxrb::Elements::Workbook.new(sheets: [Xlsxrb::Elements::Worksheet.new(name: "A")])
    assert_equal([1], book.with(sheets: [1], workbook_properties: { date1904: true }).sheets)
    { [1] => "sheets must hold Worksheet objects only (got Integer)", [*book.sheets, 1] => "sheets must hold Worksheet objects only (got Integer)", "x" => "sheets must be an Array (got String)" }.each do |sheets, message|
      changed = book.with(sheets: sheets)
      assert_equal([message], changed.errors.map(&:message))
      assert_equal([], changed.with(sheets: book.sheets).errors)
    end
  end

  test "Workbook.validate names what is in the place of a sheet or of a part of one, and checks nothing else then" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    elements = Xlsxrb::Elements
    found = ->(*sheets) { elements::Workbook.validate(sheets).map { |error| [error.message, error.sheet_index, error.sheet_name, error.row_index].compact } }
    sheet = ->(name, **parts) { elements::Worksheet.new(name: name, **parts) }
    row = elements::Row.new(index: 3, cells: [elements::Cell.new(row_index: 3, column_index: 0, value: 1), 1])
    same = [sheet["A"], sheet["a"]]
    assert_equal([["sheets must hold Worksheet objects only (got Integer, String)"]], found.call(*same, 1, 2, "x"))
    assert_equal([["tables must hold Xlsxrb::Elements::Table objects only (got Integer, String)", 2, "B"]], found.call(*same, sheet["B", tables: [1, "x", 2]]))
    empty = elements::Row.new(index: 0, cells: [])
    assert_equal([["cells must hold Xlsxrb::Elements::Cell objects only (got Integer)", 2, "B", 3]], found.call(*same, sheet["B", rows: [empty, row]]))
    assert_equal([["tables must hold Xlsxrb::Elements::Table objects only (got Integer)", 0, "B"]], found.call(sheet["B", tables: [1], rows: [row]]))
    assert_equal([["worksheet name has bytes that are no characters in UTF-8 (got \"\\xFF\")", 1]], found.call(sheet["A"], sheet["\xFF"]))
    assert_equal([['duplicate sheet name: "A", "a" — sheet names must be unique']], found.call(*same))
  end

  test "Workbook.validate checks a workbook with the styles and the date system it is given" do
    elements = Xlsxrb::Elements
    sheet = ->(**cell) { elements::Worksheet.new(name: "A", rows: [elements::Row.new(index: 0, cells: [elements::Cell.new(row_index: 0, column_index: 0, **cell)])]) }
    found = ->(cell, **parts) { elements::Workbook.validate([sheet.call(**cell)], **parts).map(&:message) }
    two = elements::Styles.new({ cell_formats: [{}, {}] })
    assert_equal([[], ["style_index 1 is not in the styles of the workbook (0..0)"]], [0, 1].map { |index| found.call({ value: 1, style_index: index }) })
    assert_equal([[], ["style_index 2 is not in the styles of the workbook (0..1)"]], [1, 2].map { |index| found.call({ value: 1, style_index: index }, styles: two) })
    dated = { value: Date.new(1902, 1, 1) }
    systems = [nil, elements::WorkbookProperties.new, elements::WorkbookProperties.new(date1904: true)]
    assert_equal([[], [], ["Date is before the 1904 date system epoch (1904-01-01)"]], systems.map { |properties| found.call(dated, workbook_properties: properties) })
    {
      { defined_names: [elements::DefinedName.new(name: "x", value: "")] } => ['The formula "" of the defined name x is empty'],
      { app_properties: elements::AppProperties.new(app_version: "x") } => ['The app_version "x" is no version such as "16.0300"'],
      { workbook_properties: elements::WorkbookProperties.new(code_name: "a" * 40) } => ["The code_name of a workbook has 40 characters, more than 31"],
      { custom_properties: { "" => elements::CustomProperty.new(name: "", value: "a") } } => ["A custom property has an empty name"]
    }.each { |parts, expected| assert_equal(expected, found.call({ value: 1 }, **parts), parts.keys.inspect) }
  end

  test "Workbook#defined_name finds a name of Excel without its prefix, in the scope it is asked for" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    elements = Xlsxrb::Elements
    names = [["_xlnm.Print_Area", "a", 0], ["_xlnm.Print_Area", "b", 1], ["Rate", "c", nil], ["rate", "d", 1]].map { |name, value, sheet| elements::DefinedName.new(name: name, value: value, local_sheet_id: sheet) }
    workbook = elements::Workbook.new(sheets: %w[One Two].map { |name| elements::Worksheet.new(name: name) }, defined_names: names)
    {
      ["Print_Area", nil] => "a", [:Print_Area, "Two"] => "b", ["_xlnm.print_area", 1] => "b", ["Print_Area", :workbook] => nil, ["Print_Area", 2] => nil,
      ["Rate", nil] => "c", ["RATE", :workbook] => "c", [:rate, 1] => "d", %w[Rate One] => nil, ["Print_Titles", nil] => nil
    }.each { |(name, scope), value| assert_equal(value, workbook.defined_name(name, scope: scope)&.value, [name, scope].inspect) }
    assert_equal("Elements::Workbook#sheet takes no block: it returns a sheet that was read, and Xlsxrb.build makes one", rejection { workbook.sheet("One") { nil } })
  end

  test "Row#with moves the cells of the row to a new index, and checks them again" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    cell = Xlsxrb::Elements::Cell.new(row_index: 1, column_index: 0, value: 1)
    shown = lambda { |cells|
      if cells.is_a?(Array)
        cells.map { |entry| entry.is_a?(Integer) ? entry : entry.row_index }
      else
        cells
      end
    }
    held = ->(row) { [row.index, shown.call(row.cells), row.errors.map(&:message)] }
    row = Xlsxrb::Elements::Row.new(index: 1, cells: [cell, 2], errors: ["old"])
    negative = "index must be a non-negative Integer (got -1)"
    {
      { index: 4 } => [4, [4, 2], []], { index: 4, cells: [cell] } => [4, [1], []], { index: nil } => [nil, [1, 2], ["index must be a non-negative Integer (got nil)"]], { index: -1 } => [-1, [-1, 2], [negative]],
      { cells: [] } => [1, [], []], { cells: "x" } => [1, "x", ["cells must be an Array (got String)"]], { hidden: true } => [1, [1, 2], ["old"]], { index: 3, errors: ["e"] } => [3, [3, 2], ["e"]]
    }.each { |changes, expected| assert_equal(expected, held.call(row.with(**changes)), changes.inspect) }
    assert_equal([2, "x", ["cells must be an Array (got String)"]], held.call(row.with(cells: "x").with(index: 2)))
  end

  test "a new height of a row counts as set, unless the call says otherwise" do
    set = Xlsxrb::Elements::Row.new(index: 0, height: 10)
    unset = set.with(custom_height: false)
    assert_equal([true, false, true], [set, unset, Xlsxrb::Elements::Row.new(index: 0, custom_height: true)].map(&:custom_height?))
    { { height: nil } => false, { height: 12 } => true, { height: 12, custom_height: false } => false, { hidden: true } => false }.each do |changes, expected|
      assert_equal(expected, unset.with(**changes).custom_height?, changes.inspect)
    end
    assert_false(set.with(height: nil).custom_height?)
  end

  test "a worksheet and its styles take a list of value objects or Hashes" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    elements = Xlsxrb::Elements
    sheet = ->(**parts) { elements::Worksheet.new(name: "A", **parts) }
    comment = elements::Comment.new(ref: "A1", text: "a")
    assert_equal([[comment, comment], []], [sheet.call(comments: [comment, comment.to_h]), sheet.call(comments: nil)].map(&:comments))
    assert_equal('expected an Array of Xlsxrb::Elements::Comment objects or Hashes (got "a")', rejection { sheet.call(comments: "a") })
    assert_equal('expected a Xlsxrb::Elements::Comment or a Hash of its attributes (got "a")', rejection { sheet.call(comments: ["a"]) })
    assert_equal("expected an Array of Xlsxrb::Elements::Border objects or Hashes (got {left: nil})", rejection { elements::Styles.new({ borders: { left: nil } }).borders })
  end

  test "a worksheet takes its parts as the methods of a builder do" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    sheet = ->(**parts) { Xlsxrb::Elements::Worksheet.new(name: "A", **parts) }
    assert_equal(%w[A2 B3], sheet.call(comments: [{ ref: "$a$2", text: "a" }, { ref: "b3", text: "b" }]).comments.map(&:ref))
    titles = [{ rows: 0..1, columns: 0 }, { rows: "$1:$2", columns: "a" }].map { |given| sheet.call(print_titles: given).print_titles.then { |held| [held.rows, held.columns] } }
    assert_equal([["1:2", "A:A"]] * 2, titles)
    groups = ->(*sparklines) { sheet.call(sparkline_groups: [{ sparklines: sparklines }]).sparkline_groups[0].sparklines.map { |line| [line.sqref, line.formula] } }
    assert_equal([%w[A1 B1], ["C1", nil]], groups.call({ sqref: :A1, formula: :B1 }, "C1"))
    assert_equal("unknown keyword: :x for Xlsxrb::Elements::Sparkline", rejection { groups.call({ sqref: "A1", x: 1 }) })
    assert_equal(%w[a b 3], sheet.call(tables: [{ name: "T", columns: ["a", { name: "b" }, 3] }]).tables[0].columns.map(&:name))
    [{ a: 1 }, "A1"].each { |given| assert_equal("merged_cells must be an Array (got #{given.inspect})", rejection { sheet.call(merged_cells: given) }) }
  end

  test "a sort condition holds what it sorts by as its Symbol, and a text that is none of them as it is" do
    held = { "cellColor" => :cell_color, "fontColor" => :font_color, "icon" => :icon, "value" => :value, "later" => "later" }
    held.each do |name, by|
      assert_equal([by, by], [name, by].map { |given| loaded_object(Xlsxrb::Elements::SortCondition, ref: "A1", sort_by: given).sort_by })
    end
    assert_equal({ ref: "A1", sort_by: :cell_color }, loaded_object(Xlsxrb::Elements::SortCondition, ref: "A1", sort_by: "cellColor").to_h)
  end

  test "a protected range holds its security descriptors as texts" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    held = ->(**given) { Xlsxrb::Elements::ProtectedRange.new(name: "a", sqref: "A1", **given).security_descriptors }
    assert_equal([%w[x y], []], [held.call(security_descriptors: ["x", :y]), held.call])
    assert_true(held.call(security_descriptors: ["x"]).frozen?)
  end

  test "Workbook#defined_name prefers the scope it is asked for" do
    elements = Xlsxrb::Elements
    first = elements::DefinedName.new(name: "Rate", value: "1", local_sheet_id: 1)
    global = elements::DefinedName.new(name: "Rate", value: "2")
    local = elements::DefinedName.new(name: "Total", value: "3", local_sheet_id: 0)
    workbook = elements::Workbook.new(sheets: %w[One Two].map { |name| elements::Worksheet.new(name: name) }, defined_names: [local, first, global])
    lookup = ->(*args, **opts) { workbook.defined_name(*args, **opts)&.value }
    assert_equal(%w[2 3], [lookup.call("Rate"), lookup.call("Total")])
    [1, "Two", :Two].each { |sheet| assert_equal(["1", nil], [lookup.call("Rate", scope: sheet), lookup.call("Total", scope: sheet)], sheet.inspect) }
    assert_equal(["3", nil], [lookup.call("Total", scope: 0), lookup.call("Rate", scope: 0)])
    assert_equal([nil, nil], %w[Rate Total].map { |name| lookup.call(name, scope: "Other") })
    assert_nil(lookup.call("Missing"))
  end

  test "Worksheet#each_row and #each_cell trim and pad according to the call options and default to false" do
    elements = Xlsxrb::Elements
    row = lambda do |index, *cells|
      elements::Row.new(index: index, cells: cells.map { |column, value| elements::Cell.new(row_index: index, column_index: column, value: value) })
    end
    rows = [row.call(1, [0, "a"]), row.call(2, [0, nil]), row.call(4, [1, "b"]), row.call(5, [0, ""]), row.call(7)]
    options = %i[trim_empty_rows pad_empty_rows pad_empty_cells]
    sheet = elements::Worksheet.new(name: "S", rows: rows)

    default_expected = [[1, [[0, "a"]]], [2, [[0, nil]]], [4, [[1, "b"]]], [5, [[0, ""]]], [7, []]]
    assert_equal(default_expected, sheet.each_row.map { |r| [r.index, r.cells.map { |c| [c.column_index, c.value] }] })
    assert_equal(default_expected, sheet.each.map { |r| [r.index, r.cells.map { |c| [c.column_index, c.value] }] })

    [false, true].repeated_permutation(3) do |trim, pad_rows, pad_cells|
      expected = [[1, [[0, "a"]]], [2, [[0, nil]]], [4, pad_cells ? [[0, nil], [1, "b"]] : [[1, "b"]]]]
      expected.push([5, [[0, ""]]], [7, []]) unless trim
      expected.push([0, []], [3, []], *([[6, []]] unless trim)).sort_by!(&:first) if pad_rows
      cells = expected.flat_map { |index, pairs| pairs.map { |column, value| [index, column, value] } }
      values = expected.map { |_index, pairs| pairs.each_with_object([]) { |(column, value), acc| acc[column] = value } }

      call_options = options.zip([trim, pad_rows, pad_cells]).to_h
      listed = []
      sheet.each_row(**call_options) { |r| listed << r }
      [listed, sheet.each_row(**call_options).to_a, sheet.each(**call_options).to_a].each do |result|
        assert_equal(expected, result.map { |r| [r.index, r.cells.map { |c| [c.column_index, c.value] }] }, call_options.inspect)
      end
      assert_equal(values, sheet.each_row_values(**call_options).to_a, call_options.inspect)
      listed = []
      sheet.each_cell(**call_options) { |c| listed << c }
      [listed, sheet.each_cell(**call_options).to_a].each do |result|
        assert_equal(cells, result.map { |c| [c.row_index, c.column_index, c.value] }, call_options.inspect)
      end
    end

    blank = elements::Worksheet.new(name: "S", rows: [row.call(0), row.call(1, [0, nil])])
    assert_equal([], blank.each_row(trim_empty_rows: true).to_a)
  end

  test "Worksheet#each_cell passes its options to #each_row with and without a block" do
    recorder = Class.new(Xlsxrb::Elements::Worksheet) do
      def each_row(**options)
        yield Xlsxrb::Elements::Row.new(index: 0, cells: [Xlsxrb::Elements::Cell.fast_create(0, 0, options)])
        self
      end
    end
    sheet = recorder.new(name: "S")
    %i[trim_empty_rows pad_empty_rows pad_empty_cells].each do |name|
      options = { trim_empty_rows: false, pad_empty_rows: false, pad_empty_cells: false, name => true }
      assert_equal([options], sheet.each_cell(name => true).map(&:value))
    end
  end

  test "Worksheet equality compares every attribute that its hash covers" do
    worksheet = Xlsxrb::Elements::Worksheet
    elements = Xlsxrb::Elements
    base = { name: "S", rows: [elements::Row.new(index: 0)] }
    sheet = worksheet.new(**base)
    assert_true(sheet == worksheet.new(**base))
    assert_true(sheet.eql?(Class.new(worksheet).new(**base)))
    assert_equal(sheet.hash, Class.new(worksheet).new(**base).hash)
    [nil, "S", :S, Object.new].each { |other| assert_equal(false, sheet == other) }

    {
      name: "T", rows: [elements::Row.new(index: 1)], columns: [elements::Column.new(index: 1)], charts: [{ type: :bar }],
      conditional_formats: [{ sqref: "A1", type: :expression }], data_validations: [{ sqref: "A1" }], state: :hidden,
      hyperlinks: { "A1" => "https://example.com" }, comments: [{ ref: "A1", text: "c" }],
      threaded_comments: [elements::ThreadedComment.new(ref: "A1", text: "t")], merged_cells: ["A1:B1"], auto_filter: "A1:B2",
      tables: [{ ref: "A1:B2", columns: %w[a b] }], shapes: [{ preset: :rect }], freeze_pane: { row: 1 },
      page_setup: { orientation: :landscape }, page_margins: { left: 1.0 }, header_footer: { odd_header: "h" }, print_options: { grid_lines: true },
      sheet_protection: { sheet: true }, sheet_view: { zoom_scale: 50 }, sheet_properties: { tab_color: "FFFF0000" }, sheet_format: { default_row_height: 20 },
      row_breaks: [{ id: 1 }], column_breaks: [{ id: 1 }], protected_ranges: [{ name: "E", sqref: "A1" }], cell_watches: ["A1"],
      ignored_errors: [{ sqref: "A1" }], phonetic_properties: { font_id: 1 }, selection: { active_cell: "B2" },
      sheet_calculation_properties: { full_calculation_on_load: true }, background_image: { data: "x" },
      images: [elements::Image.new(filename: "a.png", data: "x")], print_area: "A1:B2", print_titles: { rows: "1:1" },
      sparkline_groups: [{ sparklines: [{ sqref: "C1", formula: "A1:B1" }] }], pivot_tables: [{ name: "P" }], split_pane: { x_split: 100 },
      filter_columns: { 0 => { blank: true } }, sort_state: { ref: "A1:B2" }, header_footer_images: [{ data: "x", position: :left_header }],
      unmapped_data: { scenarios: "<scenarios/>" }
    }.each do |name, value|
      other = worksheet.new(**base, name => value)
      assert_equal(false, sheet == other, name.inspect)
      assert_not_equal(sheet.hash, other.hash, name.inspect)
    end
  end

  test "Worksheet spans its dimension over every row that has cells" do
    dimension = lambda do |*cells_by_row, value: 1, **options|
      rows = cells_by_row.map { |index, *columns| Xlsxrb::Elements::Row.new(index: index, cells: columns.map { |column| Xlsxrb::Elements::Cell.fast_create(index, column, value) }) }
      Xlsxrb::Elements::Worksheet.new(name: "S", rows: rows, **options).dimension
    end
    assert_nil(dimension.call)
    assert_nil(dimension.call([0], [3]))
    assert_equal("C3", dimension.call([2, 2]))
    assert_equal("B3:E8", dimension.call([0], [4, 3, 4], [2, 2], [7, 1, 2], [9]))
    # Cells without a value count, also in rows that iterating with trim_empty_rows: true leaves out.
    assert_equal("B3:C4", dimension.call([2, 2], [3, 1], value: nil))
  end

  test "Worksheet finds images and threaded comments by reference or by row and column" do
    elements = Xlsxrb::Elements
    comments = %w[B9 B9 C1].map { |ref| elements::ThreadedComment.new(ref: ref, text: "t") }
    images = [[8, 1], [8, 1], [0, 2]].map { |row, column| elements::Image.new(filename: "a.png", from_row: row, from_column: column) }
    sheet = elements::Worksheet.new(name: "S", threaded_comments: comments, images: images)
    [["B9"], [:b9], ["b9"], [8, 1], [8, "B"], [8, :b]].each do |position|
      assert_same(comments.first, sheet.threaded_comment(*position), position.inspect)
      assert_equal(comments.first(2), sheet.threaded_comments_at(*position), position.inspect)
      assert_equal(images.first(2), sheet.images_at(*position), position.inspect)
    end
    assert_same(comments.last, sheet.threaded_comment(0, 2))
    assert_nil(sheet.threaded_comment("A1"))
    assert_equal([[], []], [sheet.threaded_comments_at("A1"), sheet.images_at("A1")])
  end

  test "Worksheet#deconstruct_keys adds the derived attributes to those of to_h" do
    row = Xlsxrb::Elements::Row.new(index: 0, cells: [Xlsxrb::Elements::Cell.fast_create(0, 0, 1)])
    sheet = Xlsxrb::Elements::Worksheet.new(name: "S", rows: [row], unmapped_data: { a: 1 }, errors: ["e"], sheet_properties: { code_name: "Code" })
    assert_nil(sheet.to_h[:dimension])
    keys = sheet.deconstruct_keys(nil)
    assert_equal({ dimension: "A1", unmapped_data: { a: 1 }, errors: [Xlsxrb::Elements::ValidationError.new(message: "e")], code_name: "Code" }, keys.slice(:dimension, :unmapped_data, :errors, :code_name))
    # The dimension of to_h is the one the worksheet was made with; reading it does not change to_h.
    assert_equal(sheet.to_h, keys.except(:unmapped_data, :errors, :code_name).merge(dimension: nil))
    assert_nil(sheet.to_h[:dimension])
    assert_true(keys.frozen?)
    assert_true(keys[:dimension].frozen?)
  end

  test "Worksheet counts a very hidden sheet as hidden" do
    { visible: [true, false, false], hidden: [false, true, false], very_hidden: [false, true, true] }.each do |state, answers|
      sheet = Xlsxrb::Elements::Worksheet.new(name: "S", state: state)
      assert_equal(answers, [sheet.visible?, sheet.hidden?, sheet.very_hidden?], state.inspect)
    end
  end

  test "Cell._column_index reads letters and indexes given as Integers, Strings, or Symbols" do
    read = ->(column) { Xlsxrb::Elements::Cell._column_index(column) }
    assert_equal([0, 26**32], [read.call("A"), read.call("A" * 32).then { |index| (index * 25) + 26 }])
    assert_raise(ArgumentError) { read.call("A" * 33) }
    { 0 => 0, 5 => 5, "A" => 0, "aB" => 27, xfd: 16_383 }.each { |column, index| assert_equal(index, read.call(column), column.inspect) }
    ["010", :"5", "-2"].each { |column| assert_raise(ArgumentError.new("Invalid column letter: #{column.inspect}; pass an Integer for a column index")) { read.call(column) } }
    assert_raise(ArgumentError.new("Column index must be >= 0, got -1")) { read.call(-1) }
    ["", "A1", "1A", "A\n", "5\n", :-, nil, 1.0].each { |column| assert_raise(ArgumentError.new("Invalid column letter: #{column.inspect}")) { read.call(column) } }
  end

  test "Cell#formatted_value counts dates from the date system of the cell" do
    text = ->(date1904) { Xlsxrb::Elements::Cell.fast_create(0, 0, 1, nil, nil, nil, "yyyy-mm-dd", date1904).formatted_value }
    assert_equal(%w[1904-01-02 1900-01-01], [text.call(true), text.call(false)])
  end

  test "Cell date and time questions are false without a number format" do
    cell = ->(format) { Xlsxrb::Elements::Cell.fast_create(0, 0, 1, nil, nil, nil, format) }
    questions = %i[datetime_format? date_only_format? time_format?]
    assert_equal([[nil, false], [:date, true], [:text, false]], [nil, "yyyy-mm-dd", "@"].map { |format| [cell.call(format).format_type, cell.call(format).date_format?] })
    { nil => [false, false, false], "yyyy-mm-dd" => [false, true, false], "h:mm" => [false, false, true], "yyyy-mm-dd h:mm" => [true, false, false] }.each do |format, answers|
      assert_equal(answers, questions.map { |question| cell.call(format).public_send(question) }, format.inspect)
    end
  end

  test "Cell converts the cached value of a formula and of its subclasses" do
    [Xlsxrb::Elements::Formula, Class.new(Xlsxrb::Elements::Formula)].each do |klass|
      cell = ->(cached) { Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: klass.new(expression: "A1", cached_value: cached)) }
      assert_equal([Date.new(2026, 1, 1), Time.utc(2026, 1, 1)], [cell.call(46_023).to_date, cell.call(46_023).to_time])
    end
  end

  test "Formula names its kind for every spelling of the type" do
    kinds = ->(type) { %i[shared? array? data_table?].map { |question| loaded_object(Xlsxrb::Elements::Formula, expression: "A1", type: type).public_send(question) } }
    [:shared, "shared"].each { |type| assert_equal([true, false, false], kinds.call(type)) }
    [:array, "array"].each { |type| assert_equal([false, true, false], kinds.call(type)) }
    [:data_table, "data_table", :dataTable, "dataTable"].each { |type| assert_equal([false, false, true], kinds.call(type)) }
    [nil, :normal].each { |type| assert_equal([false, false, false], kinds.call(type)) }
  end

  test "Workbook builds custom properties from hashes with Symbol or String keys" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    elements = Xlsxrb::Elements
    build = ->(properties) { elements::Workbook.new(custom_properties: properties).custom_properties.values.map { |property| [property.name, property.value, property.type, property.link_target] } }
    assert_equal([["n", "1", :string, nil]], build.call({ n: { "value" => "1", "type" => "string" } }))
    assert_equal([["n", 1.0, :float, nil]], build.call({ n: { value: 1, type: "float" } }))
    assert_equal([["n", 1, :integer, nil]], build.call({ n: { value: 1, type: :integer } }))
    assert_equal([["n", 1, :integer, nil]], build.call({ n: { value: 1 } }))
    assert_equal([["n", nil, elements::CustomProperty.new(name: "n", value: nil, link_target: "Cell").type, "Cell"]], build.call({ n: { link_target: "Cell" } }))
    assert_equal([["m", 1, :integer, nil]], build.call([{ name: :m, value: 1 }]))
    message = "Invalid custom property type: 5 (expected one of :string, :integer, :float, :boolean, :date)"
    assert_raise(ArgumentError.new(message)) { build.call({ n: { value: 1, type: 5 } }) }
    assert_equal({}, elements::Workbook.new.custom_properties)
    assert_equal(elements::Styles.new({}), elements::Workbook.new.styles)
    assert_equal([[], []], [elements::Workbook.new.sheets, elements::Workbook.new.shared_strings])
  end

  test "Workbook#with keeps the print names in step with the sheets unless names are given" do
    elements = Xlsxrb::Elements
    sheets = [elements::Worksheet.new(name: "One")]
    workbook = elements::Workbook.new(sheets: sheets)
    printed = Class.new(Array).new([elements::Worksheet.new(name: "One", print_area: "A1:B2")])
    assert_equal([["_xlnm.Print_Area", "'One'!$A$1:$B$2", 0]], workbook.with(sheets: printed).defined_names.map { |name| [name.name, name.value, name.local_sheet_id] })
    assert_equal([], workbook.with(sheets: printed, defined_names: []).defined_names)
    assert_same(workbook, workbook.with)
    assert_equal([], workbook.with(sheets: sheets).defined_names)
    named = workbook.with(defined_names: [{ name: "Rate", value: "1" }])
    assert_equal(named.defined_names, named.with(sheets: sheets).defined_names)
  end

  test "Workbook#with replaces the print name of a sheet under each form that a file has for it" do
    elements = Xlsxrb::Elements
    area = ->(value, **scope) { elements::DefinedName.new(name: "_xlnm.Print_Area", value: value, **scope) }
    before = [elements::Worksheet.new(name: "It's"), elements::Worksheet.new(name: "B")]
    # The names left when the first sheet, which is renamed, gets a print area.
    left = lambda do |*names|
      after = elements::Workbook.new(sheets: before, defined_names: names).with(sheets: [elements::Worksheet.new(name: "New", print_area: "A1"), before[1]]).defined_names
      assert_equal(["'New'!$A$1", 0], [after.last.value, after.last.local_sheet_id])
      after[...-1]
    end
    of_the_sheet = [area["X!$B$2", local_sheet_id: 0], area["X!$B$2", local_sheet_name: "It's"], area["X!$B$2", local_sheet_name: "New"], area["'It''s'!$B$2"], area["It's!$B$2"], area["New!$B$2"], area["'New'!$B$2"]]
    of_the_sheet.each { |name| assert_equal([], left[name], name.inspect) }
    others = [
      area["New!$B$2", local_sheet_id: 1, local_sheet_name: "B"], area["X!$B$2", local_sheet_id: 1, local_sheet_name: "B"], area["B!$B$2"], area["Newer!$B$2"], area[nil],
      elements::DefinedName.new(name: "Rate", value: "New!$B$2"), elements::DefinedName.new(name: "_xlnm.Print_Titles", value: "New!$1:$1")
    ]
    assert_equal(others, left[*others])
  end

  test "Styles#cell_style finds a cell style by its index only" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    styles = Xlsxrb::Elements::Styles.new(cell_styles: [{ name: "Normal" }, { name: "Bad" }])
    assert_equal(["Normal", "Bad", nil, nil, nil, nil], [0, 1, 2, -1, nil, 1.0].map { |index| styles.cell_style(index)&.name })
  end

  test "Cell.fast_create stores what it is given" do
    create = ->(*args) { Xlsxrb::Elements::Cell.fast_create(*args) }
    formula = Xlsxrb::Elements::Formula.new(expression: "A1")
    cell = create.call(1, 2, "v", 5, formula, "raw", "0.00", true)
    assert_equal([1, 2, "v", 5, formula, "raw", "0.00", true], [cell.row_index, cell.column_index, cell.value, cell.style_index, cell.formula, cell.raw_value, cell.number_format, cell.date1904?])
    assert_equal([{}, [], nil, nil, []], [cell.unmapped_data, cell.errors.map(&:to_s), cell.hyperlink, cell.comment, cell.threaded_comments])
    assert_true(cell.frozen?)
    plain = create.call(0, 0, nil)
    assert_equal([nil, nil, nil, nil, false], [plain.style_index, plain.formula, plain.raw_value, plain.number_format, plain.date1904?])
    # Cells of both constructors share an object shape.
    assert_equal(Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: nil).instance_variables, plain.instance_variables)
    assert_equal(plain.instance_variables, cell.instance_variables)
  end

  test "Chart takes its series as an Array only" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    assert_equal([], Xlsxrb::Elements::Chart.new(series: nil).series)
    [5, "S!$A$1", [5, { values: "S!$A$1" }]].each do |series|
      assert_equal("chart series: takes a Hash, or an Array of them for more than one series, got #{series.inspect}", rejection { Xlsxrb::Elements::Chart.new(series: series) })
    end
  end

  test "Formula accepts only cached values that a cell can hold" do
    time_like = Class.new do
      def is_a?(klass) = klass == Time || super
    end.new
    accepted = [
      nil, "s", 1, 1.5, 2r, BigDecimal("1.5"), true, false, Date.new(2026, 1, 2), DateTime.new(2026, 1, 2), Time.utc(2026, 1, 2),
      time_like, Xlsxrb::Elements::CellError.new(code: "#N/A")
    ]
    accepted.each do |value|
      held = nil
      warning = capture_warnings { held = Xlsxrb::Elements::Formula.new(expression: "A1", cached_value: value).cached_value }
      assert_equal("", warning, value.inspect)
      # A value that is frozen is kept; one that is not is kept as a frozen copy.
      assert_equal([value, value.frozen? || value.equal?(time_like)], [held, held.equal?(value)], value.inspect)
      assert_true(held.frozen?, value.inspect) unless value.equal?(time_like)
    end

    { /a/ => "Regexp", [1] => "Array", { value: 1 } => "Hash", Xlsxrb::Elements::Formula.new(expression: "B1") => "Xlsxrb::Elements::Formula" }.each do |value, name|
      error = assert_raise(ArgumentError) { Xlsxrb::Elements::Formula.new(expression: "A1", cached_value: value) }
      assert_equal(
        "unsupported cached_value type #{name} for Xlsxrb::Elements::Formula; " \
        "pass a String, a number, true, false, a Date, a Time, an Xlsxrb::Elements::CellError, or nil",
        error.message
      )
    end
    formula = Xlsxrb::Elements::Formula.new(expression: "A1", cached_value: 1)
    assert_raise(ArgumentError) { formula.with(cached_value: /a/) }
    # The signature of Xlsxrb.formula names the kinds of cached value, so RBS runtime checks reject a Symbol first.
    assert_raise(ArgumentError) { Xlsxrb.formula("A1", cached_value: /a/) } unless defined?(RBS::Test)
  end

  test "DataValidation holds the drop-down flag as hide_drop_down and rejects show_drop_down" do
    validation = Xlsxrb::Elements::DataValidation
    assert_equal("", capture_warnings { assert_false(validation.new(sqref: "A1").hide_drop_down?) })
    assert_equal({ sqref: "A1", hide_drop_down: true }, validation.new(sqref: "A1", hide_drop_down: true).to_h)
    assert_raise(ArgumentError) { validation.new(sqref: "A1", show_drop_down: true, hide_drop_down: false) }
  end

  test "Column keeps given flags and freezes the given errors" do
    column = Xlsxrb::Elements::Column.new(index: 0)
    assert_equal([false, false, false, false], [column.hidden?, column.custom_width?, column.best_fit?, column.collapsed?])
    errors = [Xlsxrb::Elements::ValidationError.new(message: "e")]
    assert_same(errors, Xlsxrb::Elements::Column.new(index: 0, errors: errors).errors)
    assert_true(errors.frozen?)
    assert_equal(errors, Xlsxrb::Elements::Column.new(index: 0, errors: ["e"]).errors)
  end

  test "Comment requires all four cell positions and offsets in points once one coordinate is given" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    comment = Xlsxrb::Elements::Comment
    position = { from_column: 1, from_row: 2, to_column: 3, to_row: 4 }
    offsets = { from_column_offset: 3.75, from_row_offset: 4.5, to_column_offset: 5.25, to_row_offset: 6 }
    position.each_key do |key|
      missing = position.keys.find { |other| other != key }
      assert_raise(ArgumentError.new("comment #{missing} must be an Integer when positioning a comment, got nil")) { comment.new(key => 1) }
      assert_raise(ArgumentError.new("comment #{key} must be an Integer when positioning a comment, got \"1\"")) { comment.new(**position, key => "1") }
    end
    offsets.each_key do |key|
      assert_raise(ArgumentError.new("comment from_column must be an Integer when positioning a comment, got nil")) { comment.new(key => 1) }
      ["1", Float::NAN, :a].each { |value| assert_raise(ArgumentError.new("comment #{key} must be a number of points, got #{value.inspect}")) { comment.new(**position, key => value) } }
    end
    assert_equal([1, 0, 2, 0, 3, 0, 4, 0], comment.new(**position).vml_anchor)
    assert_equal([1, 5, 2, 6, 3, 7, 4, 8], comment.new(**position, **offsets).vml_anchor)
    assert_nil(comment.new(ref: "A1").vml_anchor)
    assert_equal([6, 15, 7, 10, 8, 15, 11, 4], comment.default_anchor(5, 7))
    assert_equal([6, 11.25, 7, 7.5, 8, 11.25, 11, 3.0], comment.anchor_in_points(comment.default_anchor(5, 7)))
    assert_equal([0.0, 0.0, 0.75, 9.75, 12.0], [0, 0.3, 0.4, 10, 12].map { |points| comment.whole_pixels(points) })
  end

  test "ConditionalFormat takes and holds its thresholds under spelled-out names" do
    format = Xlsxrb::Elements::ConditionalFormat
    given = [{ type: :number, value: 5, greater_than_or_equal: false }, { type: :max }]
    held = [{ type: :number, value: "5", greater_than_or_equal: false }, { type: :max }]
    { color_scale: { colors: %w[FF0000 00FF00] }, data_bar: {}, icon_set: { icon_style: :three_arrows } }.each do |part, options|
      thresholds = part == :icon_set ? [[given.first, *given], [held.first, *held]] : [given, held]
      assert_equal(thresholds.last, format.new(part => { **options, thresholds: thresholds.first }).public_send(part).thresholds.map(&:to_h))
      assert_raise(ArgumentError.new("unknown keyword: :cfvo for #{part}; use :thresholds")) { format.new(part => { cfvo: held }) }
      assert_raise(ArgumentError.new("unknown keyword: :val for #{part} thresholds; use :value")) { format.new(part => { thresholds: [{ val: 1 }] }) }
    end
  end

  test "ConditionalFormat keeps the unnamed cfvo entries and reads an above average rule" do
    format = Xlsxrb::Elements::ConditionalFormat
    cfvo = [{ type: "num", value: 5, greater_than_or_equal: false }, { type: :max, value: nil }]
    assert_equal([{ type: :number, value: "5", greater_than_or_equal: false }, { type: :max }], loaded_object(format, type: "iconSet", icon_set: { thresholds: cfvo }).icon_set.thresholds.map(&:to_h))
    { nil => true, true => true, false => false }.each do |given, expected|
      assert_equal(expected, format.new(type: :above_average, above_average: given).above_average?, given.inspect)
      assert_equal(given ? true : false, format.new(type: :top10, rank: 1, above_average: given).above_average?, given.inspect)
    end
  end

  test "Border normalizes the style and color of every side" do
    sides = %i[left right top bottom diagonal start end vertical horizontal]
    border = loaded_object(Xlsxrb::Elements::Border, **sides.to_h { |side| [side, { style: "mediumDashed", color: "#ff0000" }] })
    expected = Xlsxrb::Elements::BorderSide.new(style: :medium_dashed, color: Xlsxrb::Elements::Color.new(rgb: "FFFF0000"))
    sides.each { |side| assert_equal(expected, border.public_send(side), side) }
  end

  test "protection objects reject an empty or non-String legacy password hash" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    {
      Xlsxrb::Elements::SheetProtection => %i[legacy_password_hash],
      Xlsxrb::Elements::ProtectedRange => %i[legacy_password_hash],
      Xlsxrb::Elements::WorkbookProtection => %i[legacy_password_hash legacy_revisions_password_hash]
    }.each do |klass, names|
      names.each do |name|
        ["", 5, false].each do |value|
          assert_raise(ArgumentError.new("#{name} must be a non-empty String")) { klass.new(name => value) }
        end
        assert_equal("CC1A", klass.new(name => "CC1A").public_send(name))
        assert_nil(klass.new(name => nil).public_send(name))
      end
    end
  end

  test "Shape holds its line, fill, effects, and text body as value objects made from what new takes" do
    elements = Xlsxrb::Elements
    shape_class = elements::Shape
    given = {
      line: { color: { scheme: :accent1, alpha: 50 }, width: 1.5, dash: :system_dash, cap: :round, compound: :double, alignment: :inset, join: :miter, miter_limit: 800,
              head_end: { type: :triangle, width: :small }, tail_end: { length: :large } },
      fill: { color: "ff0000" },
      effects: { glow: { radius: 5, color: { rgb: "ffc000", alpha: 40 } }, soft_edge: { radius: 2 }, blur: { grow: false } },
      text_body: { anchor: :center, upright: false, insets: { left: 7.2 }, autofit: :shape }
    }
    parts = {
      line: elements::DrawingLine.new(**given[:line]), fill: elements::DrawingFill.new(color: "FF0000"), effects: elements::DrawingEffects.new(**given[:effects], glow: { radius: 5, color: { rgb: "FFC000", alpha: 40 } }),
      text_body: elements::DrawingTextBody.new(**given[:text_body], autofit: { type: :shape })
    }
    shape = nil
    assert_equal("", capture_warnings { shape = shape_class.new(name: "n", text: "x", **given) })
    parts.each { |name, part| assert_equal(part, shape.public_send(name), name) }
    assert_true(shape.frozen?)
    assert_true(Ractor.shareable?(shape))
    assert_equal({ name: "n", text: "x", **parts.transform_values(&:to_h) }, shape.to_h.slice(:name, :text, *parts.keys))
    assert_equal([shape, shape], [shape_class.new(**shape.to_h), shape_class.new(name: "n", text: "x", **parts)])
    assert_equal(shape, shape.with(**parts))

    # A part that says nothing is one that is not there.
    [{}, given.transform_values { {} }, given.transform_values { nil }].each do |empty|
      plain = shape_class.new(name: "n", text: "x", **empty)
      parts.each_key { |name| assert_nil(plain.public_send(name), name) }
      assert_equal({ name: "n", text: "x" }, plain.to_h)
    end

    # with replaces the whole part, and nil removes it.
    changed = shape.with(line: { width: 2 }, fill: { none: true })
    assert_equal([elements::DrawingLine.new(width: 2), elements::DrawingFill.new(none: true), shape.effects], [changed.line, changed.fill, changed.effects])
    assert_equal([nil, shape.fill, nil], shape.with(line: nil, effects: nil).then { |other| [other.line, other.fill, other.effects] })
    assert_equal(["m", shape.line], shape.with(name: "m").then { |other| [other.name, other.line] })
    assert_equal({ fill: { color: { rgb: "FF0000", transforms: [] } } }, shape_class.new.with(fill: { color: :red }).to_h)
    assert_same(shape, shape.with)
  end

  test "Shape raises for a value of a part that its keyword does not take, in new and with" do
    shape_class = Xlsxrb::Elements::Shape
    {
      { line: { width: 12_700 } } => "Invalid Elements::Shape line: { width: }: 12700 (expected a number from 0 to 1584, in points)",
      { fill: { fill_color: "FF0000" } } => "unknown keyword: :fill_color for Elements::Shape fill:; use :color",
      { effects: { glow: {} } } => "Missing Elements::Shape effects: { glow: { color: } }",
      { font: { size: 1400 } } => "Invalid Elements::Shape font: { size: }: 1400 (expected a number from 1 to 409, in points)",
      { paragraph_properties: { level: 9 } } => "Invalid Elements::Shape paragraph_properties: { level: }: 9 (expected an Integer from 0 to 8)",
      { text_body: { column_count: 17 } } => "Invalid Elements::Shape text_body: { column_count: }: 17 (expected an Integer from 1 to 16)",
      { adjust_values: [{ formula: "val 1" }] } => "Missing Elements::Shape adjust_values: [{ name: }]",
      { paragraphs: [{}], paragraph_properties: {} } => "Elements::Shape takes :paragraphs or :paragraph_properties, not both",
      { line_width: 1 } => "unknown keyword: :line_width for Xlsxrb::Elements::Shape; use line: { width: } in points",
      { head_end: { type: :arrow } } => "unknown keyword: :head_end for Xlsxrb::Elements::Shape; use line: { head_end: }",
      { head_end: 1 } => "unknown keyword: :head_end for Xlsxrb::Elements::Shape; use line: { head_end: }",
      { anchor: nil } => "unknown keyword: :anchor for Xlsxrb::Elements::Shape; use :from_column, :from_row, :to_column, :to_row"
    }.each do |given, message|
      [-> { shape_class.new(**given) }, -> { shape_class.new(name: "n").with(**given) }].each do |call|
        assert_true(assert_raise(ArgumentError, given.inspect, &call).message.start_with?(message), message)
      end
    end
  end

  test "Shape holds a text of one paragraph as that paragraph, its font, and its settings" do
    elements = Xlsxrb::Elements
    shape_class = elements::Shape
    settings = { font: { size: 10.5, bold: false }, paragraph_properties: { alignment: :center, level: 1, rtl: false }, end_paragraph_font: { size: 9 } }
    # to_h keeps the old name of paragraph_properties in 0.5.
    kept = settings.transform_keys(paragraph_properties: :paragraph)
    entry = elements::DrawingTextParagraph.new(text: "x", **settings)
    [shape_class.new(text: "x", **settings), shape_class.new(paragraphs: [entry]), shape_class.new(paragraphs: [{ runs: [{ text: "x", font: settings[:font] }], **settings.except(:font) }])].each do |shape|
      assert_equal(["x", entry.font, entry.paragraph_properties, entry.end_paragraph_font, [entry]], [shape.text, shape.font, shape.paragraph_properties, shape.end_paragraph_font, shape.paragraphs])
      assert_equal({ text: "x", **kept }, shape.to_h)
      assert_true(shape.paragraphs.frozen?)
      assert_equal(shape_class.new(text: "x", **settings), shape)
    end
    shape = shape_class.new(text: "x", **settings)
    assert_equal({ text: "x", font: { italic: true }, paragraph: settings[:paragraph_properties] }, shape.with(font: { italic: true }, end_paragraph_font: nil).to_h)
    assert_equal({ text: "y", **kept }, shape.with(text: "y").to_h)
    assert_equal({}, shape.with(text: nil).to_h)
    assert_equal({ paragraphs: [{ text: "a" }, { text: "b" }] }, shape.with(paragraphs: [{ text: "a" }, { text: "b" }]).to_h)
    # A new text has the last font that the old one names.
    [[{ text: "b" }], [{ runs: [{ text: "b" }] }], [{ runs: [{ text: "b", font: { bold: true } }, { text: "c" }] }]].each do |rest|
      assert_equal({ text: "c", font: { bold: true } }, shape.with(paragraphs: [{ text: "a", font: { bold: true } }, *rest]).with(text: "c").to_h, rest.inspect)
    end
    assert_equal("5", shape_class.new(text: 5).text)

    # A shape that takes a setting of a text and no text holds an empty text, which the writer needs to write it.
    { font: { italic: true }, paragraph_properties: { level: 1 }, end_paragraph_font: { size: 9 }, text_body: { wrap: :none } }.each do |name, value|
      [shape_class.new(name => value), shape_class.new.with(name => value)].each do |empty|
        assert_equal({ text: "", (name == :paragraph_properties ? :paragraph : name) => value }, empty.to_h)
        assert_equal(empty, shape_class.new(**empty.to_h))
      end
      assert_nil(shape_class.new(name => nil).text)
    end
    plain = shape_class.new(title: "t")
    %i[text text_body font paragraph_properties end_paragraph_font text_link].each { |name| assert_nil(plain.public_send(name), name) }
    assert_equal([], plain.paragraphs)
  end

  test "Shape holds a text of several paragraphs, or of several runs, as its paragraphs" do
    elements = Xlsxrb::Elements
    shape_class = elements::Shape
    bold = { bold: true }
    several = shape_class.new(name: "n", paragraphs: [{ text: "a", font: { size: 9 }, paragraph_properties: { level: 1 } }, {}, { runs: [{ text: "b " }, { text: "c", font: bold }], paragraph_properties: { alignment: :right } }])
    assert_equal("a\n\nb c", several.text)
    assert_equal([nil, nil, nil], [several.font, several.paragraph_properties, several.end_paragraph_font])
    assert_equal(["a", "", nil], several.paragraphs.map(&:text))
    held = { name: "n", paragraphs: [{ text: "a", font: { size: 9.0 }, paragraph: { level: 1 } }, { text: "" }, { runs: [{ text: "b " }, { text: "c", font: bold }], paragraph: { alignment: :right } }] }
    assert_equal(held, several.to_h)
    assert_equal([several, several], [shape_class.new(**several.to_h), several.with(paragraphs: several.paragraphs)])
    assert_equal([several.text, several.paragraphs], several.deconstruct_keys(%i[text paragraphs]).values)
    assert_equal("m", several.with(name: "m").name)
    assert_equal({ name: "n" }, several.with(paragraphs: nil).to_h)

    # A new text has the settings that the paragraphs had.
    assert_equal({ name: "n", text: "d", font: bold, paragraph: { alignment: :right, level: 1 } }, several.with(text: "d").to_h)
    assert_equal({ name: "n", text: "d", font: { size: 8.0 }, paragraph: { alignment: :right, level: 1 } }, several.with(text: "d", font: { size: 8 }).to_h)
    %i[font paragraph_properties end_paragraph_font].each do |name|
      assert_raise(ArgumentError.new("Elements::Shape takes :paragraphs or #{name.inspect}, not both")) { several.with(name => {}) }
    end

    # The settings of one paragraph with several runs change alone, and a font replaces those of the runs.
    runs = shape_class.new(paragraphs: [{ runs: [{ text: "b " }, { text: "c", font: bold }], paragraph_properties: { alignment: :right } }])
    assert_equal({ paragraphs: [{ runs: [{ text: "b " }, { text: "c", font: bold }], paragraph: { level: 2 }, end_paragraph_font: bold }] }, runs.with(paragraph_properties: { level: 2 }, end_paragraph_font: bold).to_h)
    assert_equal({ text: "b c", font: { size: 8.0 }, paragraph: { alignment: :right } }, runs.with(font: { size: 8 }).to_h)
  end

  test "a shape of a file that has settings of a text and no text gives them to the text it gets" do
    shape = Xlsxrb::Elements::Shape.from_ooxml({ name: "n", text_font: { bold: true }, text_wrap: "none" })
    assert_equal({ name: "n" }, shape.to_h)
    assert_equal([nil, nil, nil], [shape.text, shape.font, shape.text_body])
    assert_equal({ name: "n", text: "x", font: { bold: true }, text_body: { wrap: :none } }, shape.with(text: "x").to_h)
    assert_equal({ name: "n", text: "", font: { bold: true }, text_body: { wrap: :square } }, shape.with(text_body: { wrap: :square }).to_h)
    assert_equal({ name: "m" }, shape.with(name: "m").to_h)
  end

  test "Shape reads its flags with the defaults of the schema" do
    shape_class = Xlsxrb::Elements::Shape
    flags = %i[hidden? published? locks_with_sheet? prints_with_sheet? locks_text? no_group? no_rotation?]
    plain = shape_class.new(title: "t")
    assert_equal([false, false, true, true, true, false, false], flags.map { |name| plain.public_send(name) })
    { true => [true] * 7, false => [false] * 7 }.each do |value, read|
      shape = shape_class.new(**flags.to_h { |name| [name.name.delete_suffix("?").to_sym, value] })
      assert_equal(read, flags.map { |name| shape.public_send(name) })
    end
    others = { description: "d", title: "t", macro: "M", rotation: 45, edit_as: :one_cell, text_link: "$A$1", adjust_values: [{ name: "adj", formula: "val 1" }], id: 7 }
    shape = shape_class.new(**others)
    others.except(:adjust_values).each { |name, value| assert_equal(value, shape.public_send(name), name) }
    assert_equal([Xlsxrb::Elements::DrawingAdjustValue.new(name: "adj", formula: "val 1")], shape.adjust_values)
    assert_equal(%w[adj] + ["val 1"], [shape.adjust_values.first.name, shape.adjust_values.first.formula])
    assert_equal(others.sort, shape.to_h.sort)
    assert_equal([], shape_class.new(adjust_values: []).adjust_values)
  end

  test "Chart, Shape, PivotTable, and ConditionalFormat raise for a keyword they do not have, given to new or with" do
    unknown = ->(key, klass, hint = "") { "unknown keyword: #{key.inspect} for #{klass}#{hint}" }
    types = Xlsxrb::Elements
    {
      types::Chart => [:titel, "; did you mean :title?"], types::Shape => [:rotaton, "; did you mean :rotation?"],
      types::PivotTable => [:row_feilds, "; did you mean :row_fields?"], types::ConditionalFormat => [:operater, "; did you mean :operator?"]
    }.each do |klass, (misspelled, hint)|
      [-> { klass.new(misspelled => 1) }, -> { klass.new.with(misspelled => 1) }].each { |call| assert_equal(unknown.call(misspelled, klass, hint), rejection(&call)) }
      assert_equal(unknown.call(:zzzzzz, klass), rejection { klass.new.with(zzzzzz: 1) })
      assert_equal(unknown.call(:zzzzzz, klass), rejection { klass.new(zzzzzz: nil) })
    end
  end

  test "a flag of a table that is not one of its attributes is a keyword of it" do
    assert_equal(0, Xlsxrb::Elements::Table.new(header_row_shown: false).header_row_count)
    assert_raise(ArgumentError.new("unknown keyword: :header_row_shwn for Xlsxrb::Elements::Table; did you mean :header_row_shown?")) { Xlsxrb::Elements::Table.new(header_row_shwn: 1) }
  end

  test "a workbook with a sort state, a sparkline group, and a table is built, written, and read without a warning" do
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.row(%w[a b])
        s.row([1, 2])
        s.table("A1:B2", name: "T", columns: %w[a b], style_info: "TableStyleMedium2")
        s.sparkline_group(sparklines: [{ formula: "S!A1:B1", sqref: "C1" }], manual_max: 5, manual_min: 1, display_empty_cells_as: :zero)
        s.sort_state("A1:B2", conditions: [{ ref: "A1:A2" }])
      end
    end
    warnings = capture_warnings do
      [Xlsxrb.write(Xlsxrb.build(&definition)), Xlsxrb.write(&definition)].each do |bytes|
        sheet = Xlsxrb.load(StringIO.new(bytes)).sheets[0]
        parts = [sheet.sort_state, *sheet.sparkline_groups, *sheet.tables]
        assert_equal([Xlsxrb::Elements::SortState, Xlsxrb::Elements::SparklineGroup, Xlsxrb::Elements::Table], parts.map(&:class))
        Xlsxrb.read(StringIO.new(bytes)) { |streamed| assert_equal(parts, [streamed.sort_state, *streamed.sparkline_groups, *streamed.tables]) }
      end
    end
    assert_equal("", warnings)
  end

  test "a workbook built with a conditional format reads its options without a warning" do
    warnings = capture_warnings do
      Xlsxrb.build do |b|
        b.sheet("S") do |s|
          s.row([1])
          s.conditional_format("A1:A2", type: :cell_is, operator: :greater_than, formulas: "0", fill_color: "FFEEAA")
        end
      end
    end
    assert_equal("", warnings)
  end

  test "Cell#== and #hash compare every attribute but the raw value, and == takes a cell of a subclass and no other object" do
    given = {
      row_index: 1, column_index: 2, value: 3, formula: "A1", style_index: 4, unmapped_data: { u: 1 }, errors: ["e"],
      hyperlink: "http://a", comment: "c", raw_value: "3", number_format: "0.0", threaded_comments: [{ ref: "C2", text: "t" }]
    }
    make = ->(klass, **changes) { klass.new(**given, **changes) }
    cell = make.call(Xlsxrb::Elements::Cell)
    same = make.call(Xlsxrb::Elements::Cell)
    assert_equal([true, true, true], [cell == same, cell.eql?(same), cell.hash == same.hash])
    changes = {
      row_index: 2, column_index: 3, value: 4, formula: "B1", style_index: 5, unmapped_data: { u: 2 }, errors: ["f"],
      hyperlink: "http://b", comment: "d", number_format: "0.00", threaded_comments: []
    }
    changes.each do |key, value|
      other = make.call(Xlsxrb::Elements::Cell, key => value)
      assert_equal([false, false, false], [cell == other, cell.eql?(other), cell.hash == other.hash], key.inspect)
    end
    respelled = make.call(Xlsxrb::Elements::Cell, raw_value: "3.0")
    assert_equal([true, true, true], [cell == respelled, cell.eql?(respelled), cell.hash == respelled.hash])
    assert_true(cell == make.call(Class.new(Xlsxrb::Elements::Cell)))
    assert_equal([false, false, false], [cell == nil, cell == cell.to_h, cell == Object.new]) # rubocop:disable Style/NilComparison
  end

  test "Cell, Row, and Column reject a style index that is not an Integer" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    [[Xlsxrb::Elements::Cell, { row_index: 0, column_index: 0 }], [Xlsxrb::Elements::Row, { index: 0 }], [Xlsxrb::Elements::Column, { index: 0 }]].each do |klass, given|
      record = klass.new(**given, style_index: 3)
      ["title", :title, { bold: true }, 1.0].each do |value|
        message = "Invalid style_index: for #{klass.name.delete_prefix("Xlsxrb::")}: #{value.inspect} (expected the Integer index of a style in the styles of the workbook, or nil)"
        assert_raise(ArgumentError.new(message)) { klass.new(**given, style_index: value) }
        assert_raise(ArgumentError.new(message)) { record.with(style_index: value) }
      end
      assert_equal([3, 4, nil], [record, record.with(style_index: 4), record.with(style_index: nil)].map(&:style_index))
    end
  end

  test "a workbook built with style names and inline styles for cells, rows, and columns warns for none of them" do
    warnings = capture_warnings do
      built = Xlsxrb.build do |b|
        b.style(:head, bold: true)
        b.sheet("S") do |s|
          s.column(0, column_style: :head)
          s.column(1, column_style: { italic: true })
          s.row([1, 2], cell_styles: [:head, { italic: true }], row_style: :head)
          assert_equal([nil, nil], s.columns.map(&:style_index))
          s.column(2, column_style: 1)
          assert_equal([nil, nil, 1], s.columns.map(&:style_index))
        end
      end
      sheet = built.sheets.first
      assert_true([sheet.columns, sheet.rows, sheet.rows.first.cells].flatten.all? { |part| part.style_index.is_a?(Integer) })
      Xlsxrb.write(StringIO.new, built)
    end
    assert_equal("", warnings)
  end

  test "PivotTableStyleInfo holds the name and the flags of the style of a pivot table" do
    info = Xlsxrb::Elements::PivotTableStyleInfo
    flags = %i[show_row_headers show_column_headers show_row_stripes show_column_stripes show_last_column]
    read = ->(style) { flags.map { |flag| style.public_send(:"#{flag}?") } }
    assert_equal([nil, [false] * 5, {}], info.new.then { |style| [style.name, read.call(style), style.to_h] })
    flags.each do |flag|
      style = info.new(name: "S", flag => true)
      assert_equal(["S", flags.map { |other| other == flag }, { name: "S", flag => true }, true], [style.name, read.call(style), style.to_h, style.frozen?])
      assert_equal([false] * 5, read.call(info.new(flag => false)))
    end
  end

  test "Workbook#sheet compares names as Excel does" do
    workbook = Xlsxrb::Elements::Workbook.new(sheets: %w[Sales Ä 売上ア].map { |name| Xlsxrb::Elements::Worksheet.new(name: name) })
    assert_equal("", capture_warnings do
      { "sales" => "Sales", SALES: "Sales", "ä" => "Ä", "売上ｱ" => "売上ア", "Sales" => "Sales", Ä: "Ä" }.each do |given, name|
        assert_equal([name, name], [workbook.sheet(given).name, workbook[given].name], given.inspect)
      end
      ["Sale", "", "Sales ", "A", 5].each { |given| assert_nil(workbook[given], given.inspect) }
      assert_nil(Xlsxrb::Elements::Workbook.new(sheets: [])["Sales"])
    end)
    unnamed = capture_warnings { @unnamed = Xlsxrb::Elements::Workbook.new(sheets: [Xlsxrb::Elements::Worksheet.new(name: nil)]) } && @unnamed
    ["Sales", ""].each { |given| assert_nil(unnamed[given]) }
    # Two sheets of a file may have names that differ by case only, and each is found by its own.
    names = [Xlsxrb::Elements::DefinedName.new(name: "N", value: "1", local_sheet_id: 0), Xlsxrb::Elements::DefinedName.new(name: "N", value: "2", local_sheet_id: 1)]
    both = Xlsxrb::Elements::Workbook.new(sheets: %w[a A].map { |name| Xlsxrb::Elements::Worksheet.new(name: name) }, defined_names: names)
    assert_equal(%w[A a], [both["A"].name, both["a"].name])
    assert_equal(%w[2 1 1], %w[A a ａ].map { |scope| both.defined_name("N", scope: scope).value })
  end

  test "PivotTable#destination is the place of a pivot table" do
    pivot = Xlsxrb::Elements::PivotTable
    [pivot.new(destination: "E1"), pivot.new(destination: "A1").with(destination: "E1")].each { |table| assert_equal(["E1", { destination: "E1" }], [table.destination, table.deconstruct_keys([:destination])]) }
    assert_nil(pivot.new.destination)
  end

  test "PivotTable#style_info is the style and its flags" do
    pivot = Xlsxrb::Elements::PivotTable
    info = Xlsxrb::Elements::PivotTableStyleInfo
    assert_nil(pivot.new.style_info)
    [{ style_info: "S" }, { style_info: { name: "S" } }, { style_info: { name: :S } }, { style_info: info.new(name: "S") }].each { |given| assert_equal(info.new(name: "S"), pivot.new(**given).style_info) }
    full = { name: "S", show_row_headers: true, show_column_headers: false, show_row_stripes: true, show_column_stripes: false, show_last_column: true }
    table = pivot.new(style_info: full)
    assert_equal([info.new(**full), full], [table.style_info, table.to_h[:style_info]])
    assert_equal([table, table], [table.with(style_info: table.style_info), pivot.new(**table.to_h)])
    assert_equal([{ style_info: table.style_info }, {}, true], [table.deconstruct_keys([:style_info]), table.deconstruct_keys([]), table.deconstruct_keys(nil).key?(:name)])
    return if defined?(RBS::Test)

    {
      { style_info: 5 } => "Invalid style_info: 5 (expected a style name String or a Hash)",
      { style_info: { name: 5 } } => "pivot_table style_info name: takes a String or a Symbol, got 5",
      { style_info: { show_row_stripes: 1 } } => "pivot_table style_info show_row_stripes: takes true or false, got 1",
      { style_info: { show_first_column: true } } => "unknown keyword: :show_first_column for pivot_table style_info; did you mean :show_last_column?",
      { style_info: { show_col_headers: true } } => "unknown keyword: :show_col_headers for pivot_table style_info; use :show_column_headers"
    }.each { |given, message| [-> { pivot.new(**given) }, -> { table.with(**given) }].each { |call| assert_raise(ArgumentError.new(message), &call) } }
  end

  test "PivotTable#column_grand_totals? is true unless it is given as false" do
    assert_equal([true, true, true, false], [{}, { column_grand_totals: nil }, { column_grand_totals: true }, { column_grand_totals: false }].map { |given| Xlsxrb::Elements::PivotTable.new(**given).column_grand_totals? })
  end

  test "PivotTable holds its data fields as PivotDataFields" do
    types = Xlsxrb::Elements
    field = types::PivotDataField.new(field: 1)
    fields = [{ field: 0, subtotal: :count_numbers }, field]
    pivot = types::PivotTable.new(data_fields: fields)
    assert_equal([types::PivotDataField.new(field: 0, subtotal: :count_numbers), field], pivot.data_fields)
    assert_same(field, pivot.data_fields[1])
    assert_true(pivot.data_fields.frozen?)
    assert_equal([{ field: 0, subtotal: :count_numbers }, field], fields)
    # to_h gives the data fields as the Hashes the constructor takes.
    assert_equal([{ field: 0, subtotal: :count_numbers }, { field: 1 }], pivot.to_h[:data_fields])
    assert_equal(pivot, types::PivotTable.new(**pivot.to_h))
    assert_not_equal(pivot, pivot.with(data_fields: [{ field: 0 }, field]))
    assert_equal([[types::PivotDataField.new(field: 2)]] * 2, [types::PivotTable.new(data_fields: [2]), types::PivotTable.new(field_names: %w[a b c], data_fields: ["c"])].map(&:data_fields))
    assert_equal('pivot table field "c" is a name; pass field_names: to resolve it', rejection { types::PivotTable.new(data_fields: ["c"]) })
    unless defined?(RBS::Test)
      assert_equal("data_fields must hold Elements::PivotDataField or Hash values (got [1])", rejection { types::PivotTable.new(data_fields: [[1]]) })
      assert_equal("data_fields must be an Array or nil (got #{{ field: 0 }.inspect})", rejection { types::PivotTable.new(data_fields: { field: 0 }) })
    end
    assert_match(/\Aunknown keyword: :fld for Xlsxrb::Elements::PivotDataField/, rejection { types::PivotTable.new(data_fields: [{ fld: 0 }]) })
  end

  test "SparklineGroup normalizes its colors and builds sparklines from hashes" do
    colors = %i[color_series color_negative color_axis color_markers color_first color_last color_high color_low]
    sparkline = Xlsxrb::Elements::Sparkline.new(formula: "A1:C1", sqref: "D1")
    group = Xlsxrb::Elements::SparklineGroup.new(**colors.to_h { |name| [name, :red] }, sparklines: [sparkline, { formula: "A2:C2", sqref: "D2" }], line_weight: 1.5)
    colors.each { |name| assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), group.public_send(name), name) }
    assert_same(sparkline, group.sparklines.first)
    assert_equal(Xlsxrb::Elements::Sparkline.new(formula: "A2:C2", sqref: "D2"), group.sparklines.last)
    assert_equal(1.5, group.line_weight)
    assert_equal([], Xlsxrb::Elements::SparklineGroup.new.sparklines)
  end

  test "Table takes its row counts from the shown flags unless a count is given" do
    table = Xlsxrb::Elements::Table
    { totals_row_shown: :totals_row_count, header_row_shown: :header_row_count }.each do |flag, count|
      { nil => nil, true => 1, false => 0 }.each do |shown, expected|
        actual = table.new(flag => shown).public_send(count)
        expected.nil? ? assert_nil(actual) : assert_equal(expected, actual)
        assert_equal(3, table.new(flag => shown, count => 3).public_send(count))
      end
    end
    assert_equal([true, false, false, true], [{ totals_row_shown: true }, { totals_row_shown: false, totals_row_count: 1 }, {}, { totals_row_count: 1 }].map { |given| table.new(**given).totals_row_shown? })
  end

  test "Table builds its columns and style info from hashes" do
    column = Xlsxrb::Elements::TableColumn.new(id: 1, name: "A")
    style = Xlsxrb::Elements::TableStyleInfo.new(name: "TableStyleLight1", show_row_stripes: true)
    table = Xlsxrb::Elements::Table.new(columns: [column, { name: "B" }], style_info: { name: "TableStyleLight1", show_row_stripes: true })
    assert_same(column, table.columns.first)
    assert_equal(Xlsxrb::Elements::TableColumn.new(id: 2, name: "B"), table.columns.last)
    assert_equal(style, table.style_info)
    assert_same(style, Xlsxrb::Elements::Table.new(style_info: style).style_info)
    assert_equal(Xlsxrb::Elements::TableStyleInfo.new(name: "TableStyleMedium2", show_row_stripes: true), Xlsxrb::Elements::Table.new.style_info)
    assert_nil(Xlsxrb::Elements::Table.new(style_info: false).style_info)
    assert_equal([], Xlsxrb::Elements::Table.new.columns)
  end

  test "ThreadedComment converts to its text" do
    assert_equal("hi", Xlsxrb::Elements::ThreadedComment.new(text: "hi").to_s)
    assert_equal("", Xlsxrb::Elements::ThreadedComment.new.to_s)
  end

  test "PageBreak is manual when the flag is 1 or true" do
    { 1 => true, true => true, 0 => false, false => false, nil => false }.each do |given, expected|
      assert_equal(expected, loaded_object(Xlsxrb::Elements::PageBreak, manual: given).manual?, given.inspect)
    end
  end

  test "Row freezes its cells and errors and keeps the given metadata" do
    cells = [Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 1)]
    errors = [Xlsxrb::Elements::ValidationError.new(message: "e")]
    row = Xlsxrb::Elements::Row.new(index: 0, cells: cells, outline_level: 2, style_index: 3, unmapped_data: { a: 1 }, errors: errors)
    assert_same(cells, row.cells)
    assert_same(errors, row.errors)
    assert_equal(errors, Xlsxrb::Elements::Row.new(index: 0, errors: ["e"]).errors)
    assert_equal([true, true], [cells.frozen?, errors.frozen?])
    assert_equal({ a: 1 }, row.unmapped_data)
    assert_equal([2, 3], row.to_h.values_at(:outline_level, :style_index))
    plain = Xlsxrb::Elements::Row.new(index: 0)
    assert_equal([{}, [], true], [plain.unmapped_data, plain.errors.map(&:to_s), plain.errors.frozen?])
  end

  test "Image copies its option hashes and starts at the first row and column" do
    line = { color: "FF0000" }
    image = Xlsxrb::Elements::Image.new(filename: "a.png", line: line)
    assert_equal([Xlsxrb::Elements::DrawingLine.new(**line), false], [image.line, line.frozen?])
    assert_equal([0, 0], [image.from_row, image.from_column])
    assert_nil(image.source_rect)
  end

  test "Image reads its line, its source rectangle, and its opacity in points and percent" do
    elements = Xlsxrb::Elements
    held = { line_color: { scheme: "accent1", transforms: [{ type: "alpha", val: 50_000 }] }, line_width: 19_050, src_rect: { top: 10_000, left: 2_500 }, alpha_mod_fix: 75_000 }
    image = elements::Image.from_ooxml(held, filename: "a.png")
    assert_equal(held, image.ooxml_parts)
    assert_equal(elements::DrawingLine.new(color: { scheme: :accent1, alpha: 50 }, width: 1.5), image.line)
    assert_equal(elements::SourceRect.new(top: 10.0, left: 2.5), image.source_rect)
    assert_true(image.source_rect.eql?(elements::SourceRect.new(top: 10.0, left: 2.5)))
    assert_equal([75.0, Float], [image.alpha_modulation, image.alpha_modulation.class])
    assert_equal([true, true], [image.line, image.source_rect].map { |part| Ractor.shareable?(part) })
    assert_equal(elements::DrawingLine.new(width: 1), elements::Image.from_ooxml({ line_width: 12_700 }, filename: "a.png").line)
    assert_equal(elements::DrawingLine.new(color: "FF0000"), elements::Image.from_ooxml({ line_color: "FF0000" }, filename: "a.png").line)
    plain = elements::Image.new(filename: "a.png")
    assert_equal([nil, nil, nil, {}], [plain.line, plain.source_rect, plain.alpha_modulation, plain.ooxml_parts])
    # A number of a file outside the range of its keyword is kept, also by with, and one that is given is not taken.
    odd = elements::Image.from_ooxml({ src_rect: { left: -150_000 }, alpha_mod_fix: 120_000, line_color: { scheme: "other" } }, filename: "a.png").with(title: "t")
    assert_equal(["t", -150.0, 120.0, "other"], [odd.title, odd.source_rect.left, odd.alpha_modulation, odd.line.color.scheme])
    assert_equal({ src_rect: { left: -150_000 }, alpha_mod_fix: 120_000, line_color: { scheme: "other" } }, odd.ooxml_parts)
    assert_raise(ArgumentError) { odd.with(source_rect: { left: -150 }) }
  end

  test "Image takes line:, source_rect:, and alpha_modulation: as image does" do
    elements = Xlsxrb::Elements
    line = elements::DrawingLine.new(color: { scheme: :accent1, alpha: 50 }, width: 1.5)
    image = elements::Image.new(filename: "a.png", line: line, source_rect: { top: 10, left: 2.5 }, alpha_modulation: 75)
    assert_equal({ line: line.to_h, source_rect: { top: 10.0, left: 2.5 }, alpha_modulation: 75.0 }, image.to_h.slice(:line, :source_rect, :alpha_modulation))
    assert_equal({ line: line, source_rect: image.source_rect }, image.deconstruct_keys(%i[line source_rect]))
    assert_equal(image, elements::Image.new(filename: "a.png", line: line.to_h, source_rect: image.source_rect, alpha_modulation: 75.0))
    assert_equal([line, 75.0], [image.line, image.alpha_modulation])
    assert_equal(image, elements::Image.new(**image.to_h))
    # A value is checked as image checks it.
    assert_raise(ArgumentError.new("Invalid image line: { width: }: 12700 (expected a number from 0 to 1584, in points)")) { elements::Image.new(filename: "a.png", line: { width: 12_700 }) }
    assert_raise(ArgumentError.new("Invalid image alpha_modulation: 75000 (expected a number from 0 to 100, in percent)")) { elements::Image.new(filename: "a.png", alpha_modulation: 75_000) }
  end

  test "Image#with replaces line:, source_rect:, and alpha_modulation:, and clears them for nil" do
    elements = Xlsxrb::Elements
    image = elements::Image.new(filename: "a.png", line: { color: "FF0000", width: 1.5 }, source_rect: { top: 10 }, alpha_modulation: 75, title: "t")
    assert_same(image, image.with)
    assert_equal(image.to_h.merge(title: "u"), image.with(title: "u").to_h)
    assert_equal(image.to_h.merge(line: { width: 2.0 }), image.with(line: { width: 2 }).to_h)
    assert_equal(image.to_h.except(:line), image.with(line: nil).to_h)
    assert_equal(image.to_h.merge(source_rect: { left: 5.0 }), image.with(source_rect: { left: 5 }).to_h)
    assert_equal(image.to_h.except(:source_rect), image.with(source_rect: nil).to_h)
    assert_nil(image.with(source_rect: nil).source_rect)
    assert_equal(image.to_h.merge(alpha_modulation: 50.0), image.with(alpha_modulation: 50).to_h)
    assert_nil(image.with(alpha_modulation: nil).alpha_modulation)
  end

  test "Image holds its source rectangle as a SourceRect, made from a Hash of its sides" do
    rect = Xlsxrb::Elements::SourceRect.new(top: 1.0, right: 4.0)
    crop = { top: 1, right: 4 }
    image = Xlsxrb::Elements::Image.new(filename: "a.png", source_rect: crop)
    assert_equal([rect, false], [image.source_rect, crop.frozen?])
    assert_equal(image, image.with(source_rect: rect))
    assert_not_equal(image, image.with(source_rect: { top: 2, right: 4 }))
    # A rectangle without a side is no rectangle.
    plain = Xlsxrb::Elements::Image.new(filename: "a.png", source_rect: {}, unmapped_data: { x: 1 })
    assert_equal({ filename: "a.png", content_type: "image/png", from_column: 0, from_row: 0 }, plain.to_h)
    # A pattern can name each attribute.
    assert_equal({ source_rect: nil, filename: "a.png" }, plain.deconstruct_keys(%i[source_rect filename]))

    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    assert_raise(ArgumentError.new("unknown keyword: :l for image source_rect:; use :left")) { Xlsxrb::Elements::Image.new(filename: "a.png", source_rect: { l: 1 }) }
    assert_raise(ArgumentError.new('Invalid image source_rect: "y" (expected a Hash)')) { Xlsxrb::Elements::Image.new(filename: "a.png", source_rect: "y") }
  end

  test "Chart holds its legend as a ChartLegend, with entries and a layout as value objects" do
    entry = Xlsxrb::Elements::ChartLegendEntry.new(index: 1, font: { bold: true })
    layout = Xlsxrb::Elements::ChartLayout.new(target: :inner, x: 0.5)
    given = { position: :top_right, overlay: false, entries: [{ index: 0, delete: true }, entry], layout: { target: :inner, x: 0.5 }, line: { width: 2 } }
    chart = Xlsxrb::Elements::Chart.new(type: :bar, legend: given)
    legend = chart.legend
    assert_instance_of(Xlsxrb::Elements::ChartLegend, legend)
    assert_equal(:top_right, legend.position)
    assert_equal([Xlsxrb::Elements::ChartLegendEntry.new(index: 0, delete: true), entry], legend.entries)
    assert_same(entry, legend.entries[1])
    assert_true(legend.entries.frozen?)
    assert_equal(layout, legend.layout)
    assert_same(layout, Xlsxrb::Elements::ChartLegend.new(layout: layout).layout)
    assert_same(legend, Xlsxrb::Elements::Chart.new(type: :bar, legend: legend).legend)
    assert_equal(Xlsxrb::Elements::ChartLegend.new(position: :right), Xlsxrb::Elements::Chart.new(type: :bar).legend)
    # to_h gives the legend, its entries, and its layout as the Hashes the constructors take.
    as_hash = { position: :top_right, overlay: false, entries: [{ index: 0, delete: true }, { index: 1, font: { bold: true } }], layout: { target: :inner, x: 0.5 }, line: { width: 2.0 } }
    assert_equal(as_hash, legend.to_h)
    assert_equal(as_hash, chart.to_h[:legend])
    assert_equal(chart, Xlsxrb::Elements::Chart.new(**chart.to_h))
    assert_not_equal(chart, chart.with(legend: { position: :top }))

    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    {
      { legend: "bottom" } => 'legend must be an Elements::ChartLegend, a Hash, false, or nil (got "bottom")',
      { legend: { pos: :top } } => "unknown keyword: :pos for chart legend; use :position",
      { legend: { layout: "keep" } } => 'chart legend layout: takes a Hash, got "keep"',
      { legend: { layout: { left: 1 } } } => "keyword :left for chart legend layout is not written to the file",
      { legend: { entries: { index: 0 } } } => "chart legend entries: takes an Array of Hashes, got #{{ index: 0 }.inspect}",
      { legend: { entries: [{ position: 0 }] } } => "keyword :position for chart legend entries is not written to the file"
    }.each do |options, message|
      assert_equal(message, assert_raise(ArgumentError) { Xlsxrb::Elements::Chart.new(type: :bar, **options) }.message)
    end
  end

  test "ChartLegend is a value with a position, a line, a fill, and a font" do
    line = Xlsxrb::Elements::DrawingLine
    fill = Xlsxrb::Elements::DrawingFill
    font = { bold: true }
    given = { position: :bottom, overlay: true, line: { color: "#ff0000", width: 2, dash: :system_dash }, fill: { color: { scheme: :accent1, alpha: 50 } }, font: font }
    legend = Xlsxrb::Elements::ChartLegend.new(**given)
    assert_equal([:bottom, true], [legend.position, legend.overlay?])
    assert_equal([line.new(color: "FF0000", width: 2, dash: :system_dash), fill.new(color: { scheme: :accent1, alpha: 50 })], [legend.line, legend.fill])
    assert_equal([Float, true], [legend.line.width.class, legend.line.frozen? && legend.fill.frozen?])
    assert_equal([Xlsxrb::Elements::DrawingFont.new(bold: true), true, false], [legend.font, legend.font.frozen?, font.frozen?])
    assert_equal({ position: :bottom, overlay: true, line: legend.line.to_h, fill: legend.fill.to_h, font: { bold: true } }, legend.to_h)
    assert_equal({ line: legend.line }, legend.deconstruct_keys([:line]))
    assert_equal(legend, Xlsxrb::Elements::ChartLegend.new(**legend.to_h))
    assert_equal(legend, Xlsxrb::Elements::ChartLegend.new(**given, line: legend.line, fill: legend.fill))
    assert_equal(legend, legend.with(position: :bottom))
    assert_same(legend, legend.with)
    %i[position overlay line fill font].each do |name|
      without = legend.with(name => nil)
      assert_not_equal(legend, without, name.to_s)
      assert_equal(legend.to_h.except(name), without.to_h)
    end
    assert_equal(legend, legend.with(entries: []))
    assert_not_equal(legend, legend.with(entries: [{ index: 0, delete: true }]))
    assert_not_equal(legend, legend.with(layout: {}))
    assert_equal([line.new(width: 3), legend.fill], legend.with(line: { width: 3 }).then { |other| [other.line, other.fill] })
    assert_equal([legend.line, fill.new(none: true)], legend.with(fill: { none: true }).then { |other| [other.line, other.fill] })
    assert_equal([true, true], [legend.frozen?, legend.with(position: :top).frozen?])

    plain = Xlsxrb::Elements::ChartLegend.new
    assert_true(plain.empty?)
    assert_equal([nil, [], nil, nil, nil, nil], [plain.position, plain.entries, plain.layout, plain.line, plain.fill, plain.font])
    assert_equal([false, false], [plain.overlay?, Xlsxrb::Elements::ChartLegend.new(overlay: false).overlay?])
    assert_equal([nil, nil], Xlsxrb::Elements::ChartLegend.new(line: {}, fill: {}).then { |empty| [empty.line, empty.fill] })
    assert_equal("chart legend overlay: takes true or false, got 1", rejection { Xlsxrb::Elements::ChartLegend.new(overlay: 1) }) unless defined?(RBS::Test)
    # A position that is not one of the schema's names is kept, so that a file that has it still loads.
    assert_equal("extPos", Xlsxrb::Elements::ChartLegend.new(position: "extPos").position)
    assert_raise(ArgumentError) { Xlsxrb::Elements::ChartLegend.new(pos: :top) }
    assert_raise(ArgumentError.new("chart legend: { line: { cap: } } is not available for that part yet; that part takes none:, color:, width:, dash:")) do
      Xlsxrb::Elements::ChartLegend.new(line: { cap: :round })
    end
  end

  test "a loaded chart keeps a line that is wider than a chart can be given" do
    workbook = Xlsxrb.build { |w| w.sheet("S") { |s| s.chart(:line, series: [{ values: "S!$A$1:$A$2" }], legend: { line: { color: "FF0000", width: 2 } }) } }
    entries = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(Xlsxrb.write(workbook)), &:read_all)
    entries["xl/charts/chart1.xml"] = entries.fetch("xl/charts/chart1.xml").sub('<a:ln w="25400">', '<a:ln w="25400000">')
    patched = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(patched) { |zip| entries.each { |name, data| zip.add_binary_entry(name, data) } }
    loaded = Xlsxrb.load(StringIO.new(patched.string))
    chart = loaded.sheets.first.charts.first
    assert_equal(2000.0, chart.legend.line.width)
    assert_equal(chart.legend.line, chart.with(title: "T").legend.line)
    assert_raise(ArgumentError) { chart.legend.with(line: { width: 2000 }) }
    assert_equal(loaded, Xlsxrb.load(StringIO.new(Xlsxrb.write(loaded))))
  end

  test "ChartNumberFormat is a value with a code and whether the cells give the format" do
    format_class = Xlsxrb::Elements::ChartNumberFormat
    linked = format_class.new(format_code: "0.0%", source_linked: true)
    assert_equal(["0.0%", true], [linked.format_code, linked.source_linked?])
    assert_equal({ format_code: "0.0%", source_linked: true }, linked.to_h)
    assert_equal([false, false], [format_class.new.source_linked?, format_class.new(source_linked: false).source_linked?])
    assert_equal({ source_linked: false }, format_class.new(source_linked: false).to_h)
    assert_nil(format_class.new.format_code)
    assert_true(Ractor.shareable?(linked))

    [linked, linked.to_h].each do |given|
      assert_equal(linked, Xlsxrb::Elements::ChartAxis.new(number_format: given).number_format)
      assert_equal(linked, Xlsxrb::Elements::ChartDataLabel.new(index: 0, number_format: given).number_format)
      assert_equal(linked, Xlsxrb::Elements::ChartDataLabels.new(number_format: given).number_format)
      assert_equal(linked, Xlsxrb::Elements::ChartTrendlineLabel.new(number_format: given).number_format)
    end
    assert_equal(format_class.new(format_code: "0"), Xlsxrb::Elements::ChartAxis.new(number_format: "0").number_format)
    assert_equal({ number_format: { format_code: "0.0%", source_linked: true } }, Xlsxrb::Elements::ChartAxis.new(number_format: linked).to_h)
  end

  test "ChartLegendEntry is a value with an index, whether it is removed, and a font" do
    font = { size: 9 }
    entry = Xlsxrb::Elements::ChartLegendEntry.new(index: 2, delete: true, font: font)
    assert_equal(2, entry.index)
    assert_equal([Xlsxrb::Elements::DrawingFont.new(size: 9), true, false], [entry.font, entry.font.frozen?, font.frozen?])
    assert_true(entry.delete?)
    assert_equal({ index: 2, delete: true, font: { size: 9 } }, entry.to_h)
    assert_equal(entry, Xlsxrb::Elements::ChartLegendEntry.new(**entry.to_h))
    %i[index delete font].each { |name| assert_not_equal(entry, entry.with(name => nil), name.to_s) }
    assert_true(entry.frozen?)
    plain = Xlsxrb::Elements::ChartLegendEntry.new
    assert_equal([nil, nil, false], [plain.index, plain.font, plain.delete?])
    assert_false(Xlsxrb::Elements::ChartLegendEntry.new(delete: false).delete?)
    assert_equal("chart entries delete: takes true or false, got 1", rejection { Xlsxrb::Elements::ChartLegendEntry.new(delete: 1) }) unless defined?(RBS::Test)
    assert_equal({ delete: false }, Xlsxrb::Elements::ChartLegendEntry.new(delete: false).to_h)
    assert_raise(ArgumentError) { Xlsxrb::Elements::ChartLegendEntry.new(position: 0) }
  end

  test "ChartLayout is a value with a target, modes, and a position and size kept as Floats" do
    layout = Xlsxrb::Elements::ChartLayout.new(target: :inner, x_mode: :edge, y_mode: :factor, width_mode: :edge, height_mode: :factor, x: 1, y: 2, width: 3, height: 4)
    assert_equal(%i[inner edge factor edge factor], [layout.target, layout.x_mode, layout.y_mode, layout.width_mode, layout.height_mode])
    assert_equal([[Float, 1.0], [Float, 2.0], [Float, 3.0], [Float, 4.0]], [layout.x, layout.y, layout.width, layout.height].map { |value| [value.class, value] })
    assert_equal({ target: :inner, x_mode: :edge, y_mode: :factor, width_mode: :edge, height_mode: :factor, x: 1.0, y: 2.0, width: 3.0, height: 4.0 }, layout.to_h)
    assert_equal(layout, Xlsxrb::Elements::ChartLayout.new(**layout.to_h))
    assert_true(layout.eql?(Xlsxrb::Elements::ChartLayout.new(**layout.to_h)))
    assert_equal(layout.hash, Xlsxrb::Elements::ChartLayout.new(**layout.to_h).hash)
    %i[target x_mode y_mode width_mode height_mode x y width height].each { |name| assert_not_equal(layout, layout.with(name => nil), name.to_s) }
    assert_true(layout.frozen?)
    plain = Xlsxrb::Elements::ChartLayout.new
    assert_true(plain.empty?)
    assert_equal([nil] * 9, [plain.target, plain.x_mode, plain.y_mode, plain.width_mode, plain.height_mode, plain.x, plain.y, plain.width, plain.height])
    # Names that are not the schema's are kept, each read as the enum of its own attribute.
    assert_equal(%w[outer2 edge2], [Xlsxrb::Elements::ChartLayout.new(target: "outer2").target, Xlsxrb::Elements::ChartLayout.new(width_mode: "edge2").width_mode])
    assert_equal(:outer, LIBRARY_CALL.new_object(Xlsxrb::Elements::ChartLayout, { target: "outer" }).target)
    assert_equal("outer", Xlsxrb::Elements::ChartLayout.new(x_mode: "outer").x_mode)
    assert_equal("factor", Xlsxrb::Elements::ChartLayout.new(target: "factor").target)
    assert_raise(ArgumentError) { Xlsxrb::Elements::ChartLayout.new(left: 1) }
  end

  test "ChartLayout changes its size and the modes of it" do
    layout = Xlsxrb::Elements::ChartLayout.new(x: 1, width: 3, height: 4, width_mode: :edge, height_mode: :factor)
    held = { x: 1.0, width: 3.0, height: 4.0, width_mode: :edge, height_mode: :factor }
    assert_equal(held.merge(width: 5.0), layout.with(width: 5).to_h)
    assert_equal(held.merge(height: 6.0), layout.with(height: 6).to_h)
    assert_equal(held.merge(width_mode: :factor), layout.with(width_mode: :factor).to_h)
    assert_equal(held.merge(height_mode: :edge), layout.with(height_mode: :edge).to_h)
    assert_equal(held.except(:width, :height_mode), layout.with(width: nil, height_mode: nil).to_h)
    assert_same(layout, layout.with)
  end

  test "MetadataRecord.float gives a number as a Float and leaves other values alone" do
    float = Xlsxrb::Elements::MetadataRecord.method(:float)
    assert_equal([Float, 2.0], [float.call(2).class, float.call(2)])
    assert_equal([Float, 0.5], [float.call(Rational(1, 2)).class, float.call(Rational(1, 2))])
    assert_equal([Float, 0.25], [float.call(0.25).class, float.call(0.25)])
    assert_nil(float.call(nil))
    assert_equal("1", float.call("1"))
    assert_equal(:auto, float.call(:auto))
  end

  test "PivotDataField is a value with a field, a name, and how the field is summarized" do
    field = loaded_object(Xlsxrb::Elements::PivotDataField, name: "Share", field: 2, subtotal: "countNums", show_data_as: "percentOfTotal", base_field: 0, base_item: 1, number_format_id: 10)
    assert_equal(["Share", 2, :count_numbers, :percent_of_total, 0, 1, 10], [field.name, field.field, field.subtotal, field.show_data_as, field.base_field, field.base_item, field.number_format_id])
    assert_equal({ name: "Share", field: 2, subtotal: :count_numbers, show_data_as: :percent_of_total, base_field: 0, base_item: 1, number_format_id: 10 }, field.to_h)
    assert_equal(field, Xlsxrb::Elements::PivotDataField.new(**field.to_h))
    assert_equal(field, field.with(subtotal: :count_numbers))
    %i[name field subtotal show_data_as base_field base_item number_format_id].each { |name| assert_not_equal(field, field.with(name => nil), name.to_s) }
    assert_true(field.frozen?)
    plain = Xlsxrb::Elements::PivotDataField.new
    assert_true(plain.empty?)
    assert_equal([nil] * 7, [plain.name, plain.field, plain.subtotal, plain.show_data_as, plain.base_field, plain.base_item, plain.number_format_id])
    # A function that is not one of the schema's names is kept, so that a file that has it still loads.
    assert_equal("vendorAgg", Xlsxrb::Elements::PivotDataField.new(subtotal: "vendorAgg").subtotal)
    assert_raise(ArgumentError) { Xlsxrb::Elements::PivotDataField.new(fld: 0) }
  end

  test "SourceRect is a value with four sides, and to_h leaves out the sides it does not have" do
    rect = Xlsxrb::Elements::SourceRect.new(top: 1, bottom: 2, left: 3, right: 4)
    assert_equal([1, 2, 3, 4], [rect.top, rect.bottom, rect.left, rect.right])
    assert_equal({ top: 1, bottom: 2, left: 3, right: 4 }, rect.to_h)
    assert_equal(rect, Xlsxrb::Elements::SourceRect.new(**rect.to_h))
    %i[top bottom left right].each { |side| assert_not_equal(rect, rect.with(side => nil), side.to_s) }
    assert_true(rect.frozen?)
    plain = Xlsxrb::Elements::SourceRect.new
    assert_equal([nil, nil, nil, nil], [plain.top, plain.bottom, plain.left, plain.right])
    assert_true(plain.empty?)
    assert_false(Xlsxrb::Elements::SourceRect.new(left: 0).empty?)
    assert_equal({ left: 0 }, Xlsxrb::Elements::SourceRect.new(left: 0).to_h)
    assert_raise(ArgumentError) { Xlsxrb::Elements::SourceRect.new(l: 1) }
  end

  test "MetadataRecord classes list their attributes, reject other keywords, and know when they are empty" do
    build = lambda do |*names, **options, &body|
      Class.new do
        include Xlsxrb::Elements::MetadataRecord

        value_attributes(*names, **options)
        class_eval(&body) if body
        attr_reader(*names)

        define_method(:initialize) do |**given|
          names.each { |name| instance_variable_set(:"@#{name}", given[name]) }
          super()
          freeze
        end
      end
    end

    names = %i[size color]
    klass = build.call(*names, extra_keywords: %i[old_size])
    assert_equal([%i[size color], { size: :@size, color: :@color }, %i[size color old_size], false], %i[VALUE_ATTRIBUTES VALUE_IVARS ALLOWED_KEYWORDS OPEN_KEYWORDS].map { |name| klass.const_get(name) })
    %i[VALUE_ATTRIBUTES VALUE_IVARS ALLOWED_KEYWORDS OPEN_KEYWORDS].each do |name|
      assert_true(klass.const_get(name).frozen?, name)
      assert_not_include(klass.constants(false), name)
    end
    assert_equal(klass.new(size: 1), klass.new(size: 1, old_size: 2))
    assert_raise(ArgumentError) { klass.new(1, size: 1) }
    assert_raise(ArgumentError) { klass.new(other: 1) }

    open_class = build.call(:size, open_keywords: true)
    assert_equal(true, open_class.const_get(:OPEN_KEYWORDS))
    assert_equal(open_class.new(size: 1), open_class.new(size: 1, other: 2))

    [{}, { size: "" }, { size: [], color: {} }].each { |given| assert_true(klass.new(**given).empty?, given.inspect) }
    [{ size: 0 }, { size: false }, { size: "", color: "a" }, { size: "a", color: "" }].each { |given| assert_false(klass.new(**given).empty?, given.inspect) }
  end

  test "StrictKeywords names the class and the replacement of a keyword it rejects" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    elements = Xlsxrb::Elements
    {
      [elements::ConditionalFormat, { sqref: "A1", format_id: 1 }] => "unknown keyword: :format_id for Xlsxrb::Elements::ConditionalFormat; use :differential_format_id",
      [elements::FreezePane, { row: 1, col: 2 }] => "unknown keyword: :col for Xlsxrb::Elements::FreezePane; use :column",
      [elements::FreezePane, { colunm: 1 }] => "unknown keyword: :colunm for Xlsxrb::Elements::FreezePane; did you mean :column?",
      [elements::FreezePane, { zzzzzz: 1 }] => "unknown keyword: :zzzzzz for Xlsxrb::Elements::FreezePane",
      [elements::Cell, { row_index: 0, column_index: 0, valeu: 1 }] => "unknown keyword: :valeu for Xlsxrb::Elements::Cell; did you mean :value?"
    }.each do |(klass, given), message|
      assert_raise(ArgumentError.new(message)) { klass.new(**given) }
    end
    given = { column: 2, col: 3 }
    assert_equal({ column: 2 }, elements::StrictKeywords.normalize(elements::FreezePane, given))
    assert_raise(ArgumentError.new("unknown keyword: :zzz for Xlsxrb::Elements::FreezePane")) do
      elements::StrictKeywords.normalize(elements::FreezePane, { **given, zzz: 1 })
    end
    assert_equal({ column: 2, col: 3 }, given)
  end

  test "AttributeTypes matches booleans, strings, finite numbers, and Integer and Float ranges" do
    types = Xlsxrb::Elements::AttributeTypes
    string_subclass = Class.new(String)
    {
      boolean: [[true, false], [nil, 0, 1, "true", :true]], # rubocop:disable Lint/BooleanSymbol
      string: [["", "a", string_subclass.new("a")], [nil, :a, 1]],
      text: [["", "a", string_subclass.new("a"), :a], [nil, 1, true, []]],
      base64: [["", "YWJj", "YWI=", "YQ==", "+/09", "YWJjYQ=="], [nil, 1, :YWJj, "a", "YQ", "YWI", "YQ===", "YWJj\n", "\nYWJj", "YW j", "YWJj=", "====", "YWJ-"]],
      formula: [["", "=A1", :a, 1, -1.5, 1r, BigDecimal("1.5"), Date.new(2024, 1, 2), Time.new(2024, 1, 2), true, false], [nil, [], {}, 1..2, Float::NAN]],
      number: [[0, -1, 2**70, 0.5, -0.5], [nil, "1", Float::NAN, Float::INFINITY, -Float::INFINITY, 1r, Complex(1, 0)]],
      (10..400) => [[10, 400], [9, 401, 10.0, "10", nil]],
      (0.5..2.5) => [[1, 0.5, 2.5, 2], [0, 3, 0.4, 2.6, "1", nil, Float::NAN, 1r]],
      (0.0..) => [[0, 0.0, 1e300, 2**70], [-1, -0.1, Float::INFINITY, Float::NAN, "0"]],
      [(0..180), (255..255)] => [[0, 180, 255], [181, 254, 256, -1, 90.0, nil]],
      [(0..9), :string] => [[0, 9, "a"], [10, :a, 1.5, nil]],
      [] => [[], [nil, 0, "a"]]
    }.each do |type, (matching, others)|
      matching.each { |value| assert_true(types.match?(type, value), "#{type.inspect} #{value.inspect}") }
      others.each { |value| assert_false(types.match?(type, value), "#{type.inspect} #{value.inspect}") }
    end
    assert_equal([0..4_294_967_295, 0..7, 0.0..], [types::UNSIGNED_INT, types::OUTLINE_LEVEL, types::NON_NEGATIVE])
  end

  test "to_h of a value object keeps what is Enumerable and is no Hash" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    record = Struct.new(:a)
    held = {
      { a: 1 } => { a: 1 }, record.new(1) => { a: 1 }, (1..2) => (1..2), Xlsxrb::Elements::Font.new(bold: true) => { bold: true },
      Xlsxrb::Elements::AppProperties.new(company: "C") => { company: "C" }, "x" => "x", 1 => 1, [["a", 1]] => [["a", 1]], [1..2, record.new(1)] => [1..2, { a: 1 }]
    }
    held.each { |value, expected| assert_equal({ manager: expected }, loaded_object(Xlsxrb::Elements::AppProperties, manager: value).to_h, value.inspect) }
    text = Xlsxrb.rich_text("a")
    assert_same(text, loaded_object(Xlsxrb::Elements::AppProperties, manager: text).to_h[:manager])
    assert_equal({ a: 1 }, Xlsxrb::Elements::MetadataRecord.plain(Class.new(Hash).new.merge(a: 1)))
  end

  test "AttributeTypes reports each value that does not match the type declared for its name" do
    types = Xlsxrb::Elements::AttributeTypes
    klass = Class.new do
      const_set(:ATTRIBUTE_TYPES, { flag: :boolean, text: :string, size: :number, level: (0..7), width: (0.5..2.5), margin: (0.0..), format: [(0..9), :string] }.freeze)
    end
    valid = { flag: false, text: "", size: 1.5, level: 7, width: 1, margin: 0, format: "0.00", other: Object }
    assert_equal([], types.errors(klass, valid))
    assert_equal([], types.errors(klass, valid.transform_values { nil }))
    assert_same(valid, types.check!(klass, valid))
    assert_equal(
      [
        "Invalid flag: \"no\" (expected true or false)", "Invalid text: :a (expected a String)",
        "Invalid size: \"1\" (expected a finite number)", "Invalid level: 8 (expected an Integer in 0..7)",
        "Invalid width: 3 (expected a number in 0.5..2.5)", "Invalid margin: -1 (expected a number of at least 0.0)",
        "Invalid format: :a (expected an Integer in 0..9 or a String)"
      ],
      types.errors(klass, { flag: "no", text: :a, size: "1", level: 8, width: 3, margin: -1, format: :a, other: 1 })
    )
    assert_raise(ArgumentError.new("Invalid level: 8 (expected an Integer in 0..7)")) { types.check!(klass, { text: "a", level: 8, flag: 1 }) }
    assert_equal([], types.errors(Xlsxrb::Elements::Hyperlink, { url: 1 }))
  end

  test "sheet and workbook settings declare the types of their scalar attributes" do
    elements = Xlsxrb::Elements
    count = ->(klass, **attributes) { elements::AttributeTypes.errors(klass, attributes).size }
    {
      elements::PageSetup => [
        { paper_size: 9, scale: 10, fit_to_width: 0, fit_to_height: 1, first_page_number: 1, use_first_page_number: true, black_and_white: false,
          draft: false, use_printer_defaults: true, copies: 1, id: "rId1", horizontal_dpi: 600, vertical_dpi: 600, orientation: :bogus,
          paper_width: "210mm", paper_height: "11.5in" },
        { paper_size: :a4, scale: 401, fit_to_width: -1, fit_to_height: 1.5, first_page_number: "1", use_first_page_number: 1, black_and_white: "no",
          draft: 0, use_printer_defaults: :yes, copies: "x", id: 1, horizontal_dpi: 0.5, vertical_dpi: -600, paper_width: "210", paper_height: 297 }
      ],
      elements::PageMargins => [
        { left: 0, right: 0.7, top: 0.75, bottom: 1, header: 0.3, footer: 0.0 },
        { left: "2cm", right: -0.1, top: Float::NAN, bottom: Float::INFINITY, header: :a, footer: 1r }
      ],
      elements::HeaderFooter => [
        { odd_header: "&L", odd_footer: "", even_header: "a", even_footer: "b", first_header: "c", first_footer: "d", different_odd_even: true,
          different_first: false, scale_with_document: true, align_with_margins: false },
        { odd_header: { left: "L" }, odd_footer: 1, even_header: :a, even_footer: [], first_header: true, first_footer: 1.5, different_odd_even: 1,
          different_first: "no", scale_with_document: 0, align_with_margins: :a }
      ],
      elements::PrintOptions => [
        { grid_lines: true, grid_lines_set: false, headings: true, horizontal_centered: false, vertical_centered: true },
        { grid_lines: 1, grid_lines_set: "a", headings: 0, horizontal_centered: :a, vertical_centered: [] }
      ],
      elements::SheetProperties => [
        { filter_mode: true, enable_format_conditions_calculation: false, code_name: "Sheet1", fit_to_page: true, auto_page_breaks: false,
          sync_horizontal: true, sync_vertical: false, sync_ref: "A1", transition_evaluation: true, transition_entry: false, published: true,
          apply_styles: false, summary_below: true, summary_right: false, show_outline_symbols: true, tab_color: 1 },
        { filter_mode: 1, enable_format_conditions_calculation: 0, code_name: :a, fit_to_page: "yes", auto_page_breaks: "no", sync_horizontal: 1,
          sync_vertical: 0, sync_ref: 1, transition_evaluation: 1, transition_entry: 0, published: 1, apply_styles: 0, summary_below: 1,
          summary_right: 0, show_outline_symbols: 1 }
      ],
      elements::SheetFormat => [
        { default_row_height: 15, default_column_width: 8.43, custom_height: true, zero_height: false, thick_top: true, thick_bottom: false,
          outline_level_row: 0, outline_level_column: 7, base_column_width: 8 },
        { default_row_height: -1, default_column_width: "8", custom_height: 1, zero_height: 0, thick_top: "a", thick_bottom: :a,
          outline_level_row: -1, outline_level_column: 8, base_column_width: 8.5 }
      ],
      elements::SheetView => [
        { workbook_view_id: 0, show_grid_lines: true, show_row_column_headers: false, show_ruler: true, show_zeros: false, right_to_left: true,
          tab_selected: false, zoom_scale: 400, zoom_scale_normal: 0, zoom_scale_page_layout_view: 400, zoom_scale_sheet_layout_view: 10,
          window_protection: true, show_formulas: false, show_outline_symbols: true, default_grid_color: false, show_white_space: true,
          top_left_cell: "A1", color_id: 64, view: :bogus },
        { workbook_view_id: -1, show_grid_lines: 1, show_row_column_headers: 0, show_ruler: "a", show_zeros: :a, right_to_left: 1,
          tab_selected: 0, zoom_scale: 9, zoom_scale_normal: -1, zoom_scale_page_layout_view: 401, zoom_scale_sheet_layout_view: 1.5,
          window_protection: 1, show_formulas: 0, show_outline_symbols: 1, default_grid_color: 0, show_white_space: 1, top_left_cell: 1, color_id: "a" }
      ],
      elements::WorkbookView => [
        { show_sheet_tabs: true, tab_ratio: 1000, active_sheet_index: -1, first_sheet_index: "a" },
        { show_sheet_tabs: 1, tab_ratio: 1001 }
      ],
      elements::WorkbookProperties => [
        { date1904: true, code_name: "ThisWorkbook", filter_privacy: false, default_theme_version: 166_925, refresh_all_connections: true, update_links: :bogus },
        { date1904: 1, code_name: 1, filter_privacy: 0, default_theme_version: "1", refresh_all_connections: "a" }
      ],
      elements::Row => [
        { height: -1.5, hidden: true, custom_height: false, collapsed: true, outline_level: 7, index: "a" },
        { height: "30", hidden: "no", custom_height: 1, collapsed: 0, outline_level: 8 }
      ],
      elements::Column => [
        { width: 300, hidden: false, custom_width: true, collapsed: false, best_fit: true, outline_level: 0, index: "a" },
        { width: "20", hidden: 0, custom_width: "a", collapsed: :a, best_fit: 1, outline_level: -1 }
      ],
      elements::CalculationProperties => [{ full_calculation_on_load: true }, { full_calculation_on_load: 1 }],
      elements::SheetCalculationProperties => [{ full_calculation_on_load: false }, { full_calculation_on_load: "a" }]
    }.each do |klass, (valid, invalid)|
      assert_equal(0, count.call(klass, **valid), klass.name)
      assert_equal(invalid.size, count.call(klass, **invalid), klass.name)
      assert_equal(klass.const_get(:ATTRIBUTE_TYPES).keys.sort, invalid.keys.sort, klass.name)
      assert_true(klass.const_get(:ATTRIBUTE_TYPES).frozen?, klass.name)
    end
    assert_equal(1, count.call(elements::SheetView, zoom_scale: 0))
  end

  test "Workbook.validate reports sheet and workbook settings that do not match their declared types" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    elements = Xlsxrb::Elements
    errors = ->(**spec) { elements::Workbook.validate([loaded_object(elements::Worksheet, name: "S", **spec)]).map(&:to_s) }
    assert_equal([], errors.call)
    assert_equal([], errors.call(page_margins: nil, page_setup: { scale: 400 }, sheet_view: { zoom_scale_normal: 0 }))
    assert_equal(
      ['Sheet "S" (index 0): sheet_properties: Invalid published: 1 (expected true or false)'],
      errors.call(page_margins: nil, sheet_properties: { published: 1 })
    )
    assert_equal(
      [
        "page_setup: Invalid scale: 401 (expected an Integer in 10..400)", "page_setup: Invalid copies: \"x\" (expected an Integer in 0..4294967295)",
        "page_margins: Invalid left: \"2cm\" (expected a number of at least 0.0)", "header_footer: Invalid odd_header: 1 (expected a String)",
        "print_options: Invalid headings: 1 (expected true or false)", "sheet_view: Invalid zoom_scale: 5000 (expected an Integer in 10..400)",
        "sheet_format: Invalid outline_level_row: 8 (expected an Integer in 0..7)", "sheet_properties: Invalid published: \"no\" (expected true or false)"
      ].map { |message| "Sheet \"S\" (index 0): #{message}" },
      errors.call(
        page_setup: { scale: 401, copies: "x" }, page_margins: { left: "2cm" }, header_footer: { odd_header: 1 }, print_options: { headings: 1 },
        sheet_view: { zoom_scale: 5000 }, sheet_format: { outline_level_row: 8 }, sheet_properties: { published: "no" }
      )
    )
    sheets = [elements::Worksheet.new(name: "S")]
    view = ->(**opts) { elements::Workbook.validate(sheets, workbook_view: loaded_object(elements::WorkbookView, **opts)).map(&:to_s) }
    assert_equal([], view.call(tab_ratio: 1000, show_sheet_tabs: false))
    assert_equal(
      ["workbook_view: Invalid show_sheet_tabs: 1 (expected true or false)", "workbook_view: Invalid tab_ratio: 1001 (expected an Integer in 0..1000)"],
      view.call(tab_ratio: 1001, show_sheet_tabs: 1)
    )
  end

  test "Workbook builds its records from value objects, hashes, or unmapped data" do
    elements = Xlsxrb::Elements
    workbook = elements::Workbook
    defaults = workbook.new
    assert_equal([[], [], {}, [], {}], [defaults.sheets, defaults.shared_strings, defaults.unmapped_data, defaults.defined_names, defaults.custom_properties])
    assert_equal(elements::Styles.new, defaults.styles)
    assert_nil(defaults.workbook_protection)
    assert_false(defaults.date1904?)
    {
      workbook_properties: [elements::WorkbookProperties, { code_name: "Book" }],
      workbook_view: [elements::WorkbookView, { active_sheet_index: 1 }],
      calculation_properties: [elements::CalculationProperties, { full_calculation_on_load: true }],
      core_properties: [elements::CoreProperties, { title: "T" }],
      app_properties: [elements::AppProperties, { company: "C" }],
      workbook_protection: [elements::WorkbookProtection, { lock_structure: true }]
    }.each do |name, (klass, fields)|
      record = klass.new(**fields)
      other = { name => { fields.keys.first => fields.values.first == true ? false : fields.values.first * 2 } }
      assert_equal(klass.new, defaults.public_send(name), name) unless name == :workbook_protection
      assert_equal(record, workbook.new(name => fields).public_send(name), name)
      assert_equal(record, workbook.new(unmapped_data: { name => fields }).public_send(name), name)
      assert_same(record, workbook.new(name => record, unmapped_data: other).public_send(name), name)
    end
    name = elements::DefinedName.new(name: "N", value: "1")
    names = [name, { name: "M", value: "2" }]
    expected = [name, elements::DefinedName.new(name: "M", value: "2")]
    given = workbook.new(defined_names: names, unmapped_data: { defined_names: [] }).defined_names
    assert_equal(expected, given)
    assert_same(name, given.first)
    assert_true(given.frozen?)
    assert_equal(expected, workbook.new(unmapped_data: { defined_names: names }).defined_names)
    styles = elements::Styles.new({ fonts: [{ size: 9 }] })
    assert_same(styles, workbook.new(styles: styles).styles)
    assert_equal([9], workbook.new(styles: { fonts: [{ size: 9 }] }).styles.fonts.map(&:size))
    sheets = []
    strings = ["a"]
    errors = [Xlsxrb::Elements::ValidationError.new(message: "e")]
    built = workbook.new(sheets: sheets, shared_strings: strings, errors: errors)
    assert_equal([true, true, true], [sheets, strings, errors].map(&:frozen?))
    assert_equal(["a"], built.shared_strings)
    assert_same(errors, built.errors)
    assert_equal([errors, true], workbook.new(sheets: sheets, errors: ["e"]).errors.then { |list| [list, list.frozen?] })
  end

  test "Workbook date1904: adds the flag to its properties and leaves the unmapped ones" do
    workbook = Xlsxrb::Elements::Workbook
    unmapped = { workbook_properties: { code_name: "Book" }, other: 1 }
    dated = workbook.new(date1904: true, unmapped_data: unmapped)
    assert_true(dated.date1904?)
    assert_equal("Book", dated.code_name)
    assert_equal({ workbook_properties: { code_name: "Book" }, other: 1 }, dated.unmapped_data)
    assert_equal({ workbook_properties: { code_name: "Book" }, other: 1 }, unmapped)
    assert_equal({}, workbook.new(date1904: true).unmapped_data)

    properties = Xlsxrb::Elements::WorkbookProperties.new(date1904: true)
    given = workbook.new(date1904: true, workbook_properties: properties)
    assert_same(properties, given.workbook_properties)
    assert_equal({}, given.unmapped_data)
    assert_true(workbook.new(workbook_properties: properties).date1904?)
    assert_false(workbook.new(unmapped_data: unmapped).date1904?)
  end

  test "Workbook keys custom properties by name for hashes and arrays" do
    workbook = Xlsxrb::Elements::Workbook
    property = Xlsxrb::Elements::CustomProperty
    given = property.new(name: "Own", value: 1)
    from_hash = workbook.new(custom_properties: {
                               ignored: given, plain: 5, keyed: { value: "x" }, "key" => { "name" => :Named, "value" => "7", "type" => "string", "link_target" => "S!$A$1" }
                             }).custom_properties
    assert_equal(
      {
        "Own" => given, "plain" => property.new(name: "plain", value: 5), "keyed" => property.new(name: "keyed", value: "x"),
        "Named" => property.new(name: "Named", value: "7", type: :string, link_target: "S!$A$1")
      }, from_hash
    )
    assert_same(given, from_hash["Own"])
    assert_true(from_hash.frozen?)
    from_array = workbook.new(custom_properties: [given, { name: "B", value: "2", type: :string }, { value: "3" }]).custom_properties
    assert_equal({ "Own" => given, "B" => property.new(name: "B", value: "2", type: :string), "" => property.new(name: "", value: "3") }, from_array)
    assert_equal({ "a" => property.new(name: "a", value: 1) }, workbook.new(unmapped_data: { custom_properties: { a: 1 } }).custom_properties)
    assert_equal({}, workbook.new(custom_properties: {}, unmapped_data: { custom_properties: { a: 1 } }).custom_properties)
  end

  test "Workbook finds the active and the first visible sheet, falling back to the first one" do
    sheets = %w[A B C].map { |name| Xlsxrb::Elements::Worksheet.new(name: name) }
    build = ->(view) { Xlsxrb::Elements::Workbook.new(sheets: sheets, workbook_view: view) }
    { active_sheet: :active_sheet_index, first_sheet: :first_sheet_index }.each do |reader, index|
      assert_same(sheets[0], build.call({}).public_send(reader))
      assert_same(sheets[2], build.call({ index => 2 }).public_send(reader))
      assert_nil(build.call({ index => 9 }).public_send(reader))
    end
    workbook = build.call({})
    assert_same(sheets[0], workbook.sheet)
    assert_same(sheets[1], workbook.sheet(1))
    assert_same(sheets[1], workbook.sheet(:B))
    assert_nil(workbook.sheet(9))
    assert_nil(workbook.sheet("Z"))
    assert_same(sheets[2], workbook.sheet(-1))
    assert_same(sheets[1], workbook[-2])
    assert_same(sheets[0], workbook.sheet(-3))
    assert_nil(workbook.sheet(-4))
  end

  test "Workbook#with drops the unmapped data of the attributes it replaces" do
    unmapped = { calculation_properties: { full_calculation_on_load: true }, core_properties: { title: "T" }, sheets: 1 }
    workbook = Xlsxrb::Elements::Workbook.new(unmapped_data: unmapped)
    changed = workbook.with(calculation_properties: { full_calculation_on_load: false }, sheets: [])
    assert_equal({ core_properties: { title: "T" }, sheets: 1 }, changed.unmapped_data)
    assert_equal({ calculation_properties: { full_calculation_on_load: true }, core_properties: { title: "T" }, sheets: 1 }, unmapped)
    assert_equal({ a: 1 }, workbook.with(calculation_properties: { full_calculation_on_load: false }, unmapped_data: { a: 1 }).unmapped_data)
    assert_equal(["e"], workbook.with(errors: ["e"]).deconstruct_keys(%i[errors])[:errors].map(&:to_s))
  end

  test "Styles#fonts raises for the names that a font does not have" do
    { sz: :size, vert_align: :vertical_align }.each do |old, new|
      styles = Xlsxrb::Elements::Styles.new({ fonts: [{ old => nil }] })
      assert_raise(ArgumentError.new("unknown keyword: #{old.inspect} for Xlsxrb::Elements::Font; use #{new.inspect}")) { styles.fonts }
    end
  end

  test "FilterColumn reads filter hashes with only the keys their type needs" do
    filter = Xlsxrb::Elements::FilterColumn
    plain = filter.from_spec(2, { type: "filters" })
    assert_equal([2, [], false, true], [plain.column_id, plain.filters, plain.to_h[:hidden_button], plain.show_button?])
    assert_false(plain.blanks?)
    assert_nil(plain.to_h[:blank])
    custom = filter.from_spec(0, { type: :custom, value: 5, hidden_button: true, show_button: false })
    assert_equal([[{ value: "5" }], true, false], [custom.custom_filters.map(&:to_h), custom.hidden_button?, custom.show_button?])
    assert_equal({ type: :custom, operator: nil, value: "5", hidden_button: true, show_button: false }, custom.to_spec)
    assert_equal([{ operator: :equal }], filter.from_spec(0, { type: :custom, operator: :equal }).custom_filters.map(&:to_h))
    assert_equal({ type: :custom, operator: nil, value: nil }, filter.new(custom_filters: [{}]).to_spec)
    assert_raise(ArgumentError.new("unknown filter type: :nope")) { filter.from_spec(0, { type: :nope }) }
  end

  test "DifferentialFormat builds style objects from hashes and keeps other values as given" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    font = { bold: true, vertical_align: :superscript }
    fill = { pattern_type: :solid, foreground_color: "FF0000" }
    dxf = Xlsxrb::Elements::DifferentialFormat.new(font: font, fill: fill, border: { left: { style: :thin } }, number_format: { format_code: "0.0" }, alignment: { horizontal: :center }, protection: { locked: false })
    assert_equal(Xlsxrb::Elements::Font.new(bold: true, vertical_align: :superscript), dxf.font)
    assert_equal(Xlsxrb::Elements::Fill.new(pattern_type: :solid, foreground_color: "FF0000"), dxf.fill)
    assert_equal(Xlsxrb::Elements::Border.new(left: { style: :thin }), dxf.border)
    assert_equal(Xlsxrb::Elements::NumberFormat.new(format_code: "0.0"), dxf.number_format)
    assert_equal(Xlsxrb::Elements::Alignment.new(horizontal: :center), dxf.alignment)
    assert_equal(Xlsxrb::Elements::CellProtection.new(locked: false), dxf.protection)
    assert_equal([{ bold: true, vertical_align: :superscript }, { pattern_type: :solid, foreground_color: "FF0000" }], [font, fill])
    assert_raise(ArgumentError.new("unknown keyword: :vert_align for Xlsxrb::Elements::Font; use :vertical_align")) { Xlsxrb::Elements::DifferentialFormat.new(font: { vert_align: :subscript }) }
    assert_raise(ArgumentError.new("unknown keyword: :pattern for Xlsxrb::Elements::Fill; use :pattern_type")) { Xlsxrb::Elements::DifferentialFormat.new(fill: { pattern: :solid }) }
    plain = Xlsxrb::Elements::DifferentialFormat.new(font: { bold: true }, fill: { pattern_type: :solid })
    assert_equal([Xlsxrb::Elements::Font.new(bold: true), Xlsxrb::Elements::Fill.new(pattern_type: :solid)], [plain.font, plain.fill])
    font_object = Xlsxrb::Elements::Font.new(bold: true)
    kept = Xlsxrb::Elements::DifferentialFormat.new(font: font_object, fill: "x", border: "b", alignment: "a", protection: "p")
    assert_same(font_object, kept.font)
    assert_equal(%w[x b a p], [kept.fill, kept.border, kept.alignment, kept.protection])
  end

  test "Comment requires integer anchor coordinates, defaults missing offsets to zero, and exposes them as a VML anchor" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    anchored = Xlsxrb::Elements::Comment.new(ref: "B2", text: "t", from_column: 1, from_row: 2, to_column: 3, to_row: 4)
    assert_equal(
      { ref: "B2", text: "t", visible: false, from_column: 1, from_column_offset: 0.0, from_row: 2, from_row_offset: 0.0, to_column: 3, to_column_offset: 0.0, to_row: 4, to_row_offset: 0.0 },
      anchored.to_h
    )
    assert_equal([1, 0, 2, 0, 3, 0, 4, 0], anchored.vml_anchor)
    offsets = Xlsxrb::Elements::Comment.new(ref: "B2", from_column: 1, from_column_offset: 3.75, from_row: 2, from_row_offset: 4.5, to_column: 3, to_column_offset: 5, to_row: 4, to_row_offset: 6)
    # The offsets are in points, and a file has whole pixels.
    assert_equal([1, 5, 2, 6, 3, 7, 4, 8], offsets.vml_anchor)
    assert_equal([3.75, 4.5, 5.0, 6.0], [offsets.from_column_offset, offsets.from_row_offset, offsets.to_column_offset, offsets.to_row_offset])
    unanchored = Xlsxrb::Elements::Comment.new(ref: "B2")
    assert_nil(unanchored.vml_anchor)
    assert_equal({ ref: "B2", visible: false }, unanchored.to_h)

    corners = { from_column: 1, from_row: 1, to_column: 2, to_row: 2 }
    corners.each_key do |key|
      assert_raise(ArgumentError.new("comment #{key} must be an Integer when positioning a comment, got \"1\"")) { Xlsxrb::Elements::Comment.new(ref: "A1", **corners, key => "1") }
    end
    %i[from_column_offset from_row_offset to_column_offset to_row_offset].each do |key|
      assert_raise(ArgumentError.new("comment #{key} must be a number of points, got \"1\"")) { Xlsxrb::Elements::Comment.new(ref: "A1", **corners, key => "1") }
      assert_raise(ArgumentError.new("comment from_column must be an Integer when positioning a comment, got nil")) { Xlsxrb::Elements::Comment.new(ref: "A1", key => 3) }
    end
  end

  test "unknown external XML enum string round-trips as String without dynamic Symbol creation" do
    unknown_token = "customVendorExtEnum_#{Process.pid}_#{object_id}"
    refute_includes(Symbol.all_symbols.map(&:to_s), unknown_token)

    base_xlsx = Xlsxrb.write(Xlsxrb.build do |w|
      w.style(:s, fill_color: "FF112233")
      w.sheet("S") { |s| s.row([1], cell_styles: [:s]) }
    end)
    entries = {}
    Xlsxrb::Ooxml::ZipReader.new(StringIO.new(base_xlsx)).each_entry do |name, data|
      entries[name] = data
    end
    styles_xml = entries["xl/styles.xml"].dup
    assert_not_nil(styles_xml.sub!('patternType="solid"', %(patternType="#{unknown_token}")))
    entries["xl/styles.xml"] = styles_xml

    patched_io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(patched_io) do |zw|
      entries.each { |name, data| zw.add_binary_entry(name, data) }
    end

    loaded = Xlsxrb.load(StringIO.new(patched_io.string))
    loaded_pattern = loaded.styles.fills.last.pattern_type
    assert_instance_of(String, loaded_pattern)
    assert_equal(unknown_token, loaded_pattern)
    refute_includes(Symbol.all_symbols.map(&:to_s), unknown_token)

    rewritten = Xlsxrb.write(loaded)
    reloaded = Xlsxrb.load(StringIO.new(rewritten))
    assert_equal(unknown_token, reloaded.styles.fills.last.pattern_type)
    refute_includes(Symbol.all_symbols.map(&:to_s), unknown_token)
  end

  test "Workbook#size, #length, #empty? and RichText#length reflect element counts" do
    empty_wb = Xlsxrb::Elements::Workbook.new(sheets: [])
    assert_equal(0, empty_wb.size)
    assert_equal(0, empty_wb.length)
    assert_true(empty_wb.empty?)

    wb = Xlsxrb::Elements::Workbook.new(
      sheets: [
        Xlsxrb::Elements::Worksheet.new(name: "S1"),
        Xlsxrb::Elements::Worksheet.new(name: "S2")
      ]
    )
    assert_equal(2, wb.size)
    assert_equal(2, wb.length)
    assert_false(wb.empty?)

    empty_rt = Xlsxrb::Elements::RichText.new(runs: [])
    assert_equal(0, empty_rt.length)
    rt = Xlsxrb.rich_text("hello", { text: "world", font: { bold: true } })
    assert_equal(rt.size, rt.length)
    assert_equal(2, rt.length)
  end

  test "page_setup rejects horizontal_centered and vertical_centered while print_options accepts them" do
    wb = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        assert_raises(ArgumentError) { s.page_setup(horizontal_centered: true) }
        assert_raises(ArgumentError) { s.page_setup(vertical_centered: true) }
        s.print_options(horizontal_centered: true, vertical_centered: true)
      end
    end
    po = wb.sheet(0).print_options
    assert_true(po.horizontal_centered?)
    assert_true(po.vertical_centered?)
  end

  test "Workbook#errors reports overlapping/inverted merges, duplicate table names, and duplicate defined names" do
    wb_overlap = Xlsxrb.build(strict_excel_mode: false) do |w|
      w.sheet("S") do |s|
        s.merge("A1:B2")
        s.merge("B2:C3")
        s.row(%w[a b c])
      end
    end
    assert_false(wb_overlap.valid?)
    assert_true(wb_overlap.errors.map(&:to_s).any? { |e| e.include?("overlapping merged cell ranges") })

    wb_inverted = Xlsxrb.build(strict_excel_mode: false) do |w|
      w.sheet("S") do |s|
        s.merge("B2:A1")
        s.row(["a"])
      end
    end
    assert_false(wb_inverted.valid?)
    assert_true(wb_inverted.errors.map(&:to_s).any? { |e| e.include?("invalid merge range bounds") })

    wb_tables = Xlsxrb.build(strict_excel_mode: false) do |w|
      w.sheet("S1") { |s| s.table("A1:B2", columns: %w[A B], name: "DupTbl", display_name: "Disp1") }
      w.sheet("S2") { |s| s.table("A1:B2", columns: %w[A B], name: "duptbl", display_name: "disp1") }
    end
    assert_false(wb_tables.valid?)
    assert_true(wb_tables.errors.map(&:to_s).any? { |e| e.include?("duplicate table name") })
    assert_true(wb_tables.errors.map(&:to_s).any? { |e| e.include?("duplicate table display name") })

    wb_dn = Xlsxrb.build(strict_excel_mode: false) do |w|
      w.defined_name("Rate", "0.1")
      w.defined_name("rate", "0.2")
      w.sheet("S1") do |s|
        s.defined_name("Local", "$A$1", scope: :sheet)
        s.defined_name("local", "$B$1", scope: :sheet)
      end
    end
    assert_false(wb_dn.valid?)
    assert_equal(2, wb_dn.errors.map(&:to_s).count { |e| e.include?("duplicate defined name") })

    wb_dn_ok = Xlsxrb.build do |w|
      w.defined_name("Rate", "0.1")
      w.sheet("S1") { |s| s.defined_name("Rate", "$A$1", scope: :sheet) }
      w.sheet("S2") { |s| s.defined_name("Rate", "$A$1", scope: :sheet) }
    end
    assert_true(wb_dn_ok.valid?)
  end

  test "Elements::Color validates attributes and normalizes supported inputs per ADR 0032" do
    color_cls = Xlsxrb::Elements::Color

    assert_equal(color_cls.new(rgb: "FFFF0000"), color_cls.normalize("#F00"))
    assert_equal(color_cls.new(rgb: "FFFF0000"), color_cls.normalize("#ff0000"))
    assert_equal(color_cls.new(rgb: "80FF0000"), color_cls.normalize("#80ff0000"))
    assert_equal(color_cls.new(rgb: "FFFF0000"), color_cls.normalize("FF0000"))
    assert_equal(color_cls.new(rgb: "80FF0000"), color_cls.normalize("80ff0000"))
    assert_equal(color_cls.new(rgb: "FFFF0000"), color_cls.normalize(:red))
    assert_equal(color_cls.new(rgb: "FF000080"), color_cls.normalize(:navy))
    assert_equal(color_cls.new(theme: 4, tint: 0.5), color_cls.normalize({ theme: 4, tint: 0.5 }))
    assert_equal(color_cls.new(indexed: 12), color_cls.normalize({ indexed: 12 }))
    assert_equal(color_cls.new(auto: true), color_cls.normalize({ auto: true }))
    assert_true(color_cls.new(auto: true).auto?)
    assert_false(color_cls.new.auto?)
    assert_equal(color_cls.new(rgb: "FFFF0000"), color_cls.normalize({ rgb: :red }))
    assert_nil(color_cls.normalize(nil))
    existing = color_cls.new(rgb: "FF112233")
    assert_same(existing, color_cls.normalize(existing))

    ["red", ":red", "GGGGGG", "12345", "#12345", "F00", "", 12, :unknown_color, {}, { unknown: 1 }].each do |bad|
      assert_raises(ArgumentError, "expected #{bad.inspect} to fail") { color_cls.normalize(bad) }
    end

    assert_raises(ArgumentError) { color_cls.new(indexed: -1) }
    assert_raises(ArgumentError) { color_cls.new(theme: -1) }
    assert_raises(ArgumentError) { color_cls.new(tint: 1.5) }
    assert_raises(ArgumentError) { color_cls.new(tint: -1.5) }
    assert_raises(ArgumentError) { color_cls.new(tint: Float::NAN) }
    assert_raises(ArgumentError) { color_cls.new(auto: "yes") } unless defined?(RBS::Test)
  end

  test "S4 open-keyword Elements classes reject removed keywords with hints" do
    err = assert_raises(ArgumentError) { Xlsxrb::Elements::ConditionalFormat.new(sqref: "A1", type: :cell_is, rules: []) }
    assert_include(err.message, ":rules")
    err = assert_raises(ArgumentError) { Xlsxrb::Elements::ConditionalFormat.new(sqref: "A1", type: :cell_is, format_id: 0) }
    assert_include(err.message, ":differential_format_id")
    err = assert_raises(ArgumentError) { Xlsxrb::Elements::ConditionalFormat.new(sqref: "A1", type: :cell_is, formula: ["9"]) }
    assert_include(err.message, ":formulas")

    err = assert_raises(ArgumentError) { Xlsxrb::Elements::Chart.new(type: :bar, anchor: 1) }
    assert_include(err.message, ":from_column")
    err = assert_raises(ArgumentError) { Xlsxrb::Elements::Chart.new(type: :bar, from: 1) }
    assert_include(err.message, ":from_column")
    err = assert_raises(ArgumentError) { Xlsxrb::Elements::Chart.new(type: :bar, to: 1) }
    assert_include(err.message, ":to_column")
    err = assert_raises(ArgumentError) { Xlsxrb::Elements::Chart.new(type: :bar, r_id: "rId1") }
    assert_include(err.message, ":r_id")
    err = assert_raises(ArgumentError) { Xlsxrb::Elements::Chart.new(type: :bar, target: "x") }
    assert_include(err.message, ":target")

    err = assert_raises(ArgumentError) { Xlsxrb::Elements::Shape.new(anchor: 1) }
    assert_include(err.message, ":from_column")
    assert_raises(ArgumentError) { Xlsxrb::Elements::Shape.new(from: 1) }
    assert_raises(ArgumentError) { Xlsxrb::Elements::Shape.new(to: 1) }
  end

  test "S6 rejects defined_name with unresolved scope sheet name or out-of-bounds local_sheet_id" do
    assert_raises(ArgumentError) do
      Xlsxrb.build do |w|
        w.sheet("A") { |s| s.row([1]) }
        w.defined_name("N1", "A!$A$1", scope: "Nope")
      end
    end

    assert_raises(ArgumentError) do
      Xlsxrb.write(StringIO.new) do |w|
        w.defined_name("N1", "A!$A$1", scope: "Nope")
        w.sheet("A") { |s| s.row([1]) }
      end
    end

    # Forward-declared sheet in streaming mode resolves at close.
    io = StringIO.new
    Xlsxrb.write(io) do |w|
      w.defined_name("N1", "Later!$A$1", scope: "Later")
      w.sheet("First") { |s| s.row([1]) }
      w.sheet("Later") { |s| s.row([2]) }
    end
    loaded = Xlsxrb.load(StringIO.new(io.string))
    assert_equal(1, loaded.defined_names.first.local_sheet_id)

    ws = Xlsxrb::Elements::Worksheet.new(name: "A")
    wb_bad_id = Xlsxrb::Elements::Workbook.new(sheets: [ws], defined_names: [{ name: "N1", value: "A!$A$1", local_sheet_id: 5 }])
    assert_false(wb_bad_id.valid?)
    assert_include(wb_bad_id.errors.join("\n"), "out-of-bounds local_sheet_id")

    wb_bad_name = Xlsxrb::Elements::Workbook.new(sheets: [ws], defined_names: [{ name: "N2", value: "A!$A$1", local_sheet_name: "Nope" }])
    assert_false(wb_bad_name.valid?)
    assert_include(wb_bad_name.errors.join("\n"), "unknown scope sheet")
  end

  test "B3 StreamRow#to_h, StreamSheet#to_h, and Image#to_h match Elements#to_h symmetry" do
    minimal_png = "\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x06\x00\x00\x00\x1f\x15c4\x00\x00\x00\x00IEND\xaeB`\x82".b
    wb = Xlsxrb.build do |w|
      w.sheet("Data") do |s|
        s.row(["hello", 42], height: 20)
        s.image(minimal_png, from_column: 0, from_row: 1)
      end
    end
    bytes = Xlsxrb.write(wb)
    loaded = Xlsxrb.load(StringIO.new(bytes))

    assert_not_include(loaded.sheet(0).images.first.to_h.keys, :unmapped_data)
    assert_not_include(wb.sheet(0).images.first.to_h.keys, :unmapped_data)

    stream_row_hash = nil
    stream_sheet_hash = nil
    Xlsxrb.read(StringIO.new(bytes)) do |ss|
      stream_row_hash = ss.each_row.first.to_h
      stream_sheet_hash = ss.to_h
    end

    assert_equal(loaded.sheet(0).rows.first.to_h, stream_row_hash)
    assert_equal(loaded.sheet(0).to_h, stream_sheet_hash)
  end

  test "P1 assigns sequential Shape#id on build matching loaded IDs and fixes double increment" do
    minimal_png = "\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x06\x00\x00\x00\x1f\x15c4\x00\x00\x00\x00IEND\xaeB`\x82".b
    wb = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.image(minimal_png, from_column: 0, from_row: 0)
        s.shape(preset: :rect, text: "First", from_column: 1, from_row: 1, to_column: 3, to_row: 3)
        s.shape(preset: :ellipse, text: "Second", from_column: 4, from_row: 1, to_column: 6, to_row: 3)
      end
    end
    assert_equal([3, 4], wb.sheet(0).shapes.map(&:id))

    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(wb)))
    assert_equal(wb.sheet(0).shapes, loaded.sheet(0).shapes)

    streamed = Xlsxrb.write do |w|
      w.sheet("S") do |s|
        s.image(minimal_png, from_column: 0, from_row: 0)
        s.shape(preset: :rect, text: "First", from_column: 1, from_row: 1, to_column: 3, to_row: 3)
        s.shape(preset: :ellipse, text: "Second", from_column: 4, from_row: 1, to_column: 6, to_row: 3)
      end
    end
    loaded_stream = Xlsxrb.load(StringIO.new(streamed))
    assert_equal([3, 4], loaded_stream.sheet(0).shapes.map(&:id))
  end

  test "P2 normalizes Hash runs to frozen Elements::RichTextRun for build/load parity" do
    existing_run = Xlsxrb::Elements::RichTextRun.new(text: "keep", font: { italic: true })
    hash_sub = Class.new(Hash)
    sub_run = hash_sub.new
    sub_run[:text] = "sub"
    rt = Xlsxrb::Elements::RichText.new(runs: [{ text: "x", font: { bold: true } }, { text: 123 }, { font: { italic: true } }, sub_run, existing_run])
    assert_predicate(rt.runs, :frozen?)
    assert_equal(5, rt.runs.size)
    rt.runs.each { |r| assert_instance_of(Xlsxrb::Elements::RichTextRun, r) }
    assert_equal("x", rt.runs[0].text)
    assert_equal(Xlsxrb::Elements::Font.new(bold: true), rt.runs[0].font)
    assert_equal("123", rt.runs[1].text)
    assert_nil(rt.runs[1].font)
    assert_equal("", rt.runs[2].text)
    assert_equal("sub", rt.runs[3].text)
    assert_same(existing_run, rt.runs[4])
    assert_equal("x123subkeep", rt.to_s)

    rt_simple = Xlsxrb::Elements::RichText.new(runs: [{ text: "x", font: { bold: true } }, { text: "y" }])
    wb = Xlsxrb.build { |w| w.sheet("A") { |s| s.row([rt_simple]) } }
    [true, false].each do |sst|
      loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(wb, shared_strings: sst)))
      assert_equal(wb.sheet("A")["A1"].value, loaded.sheet("A")["A1"].value)
    end
  end

  test "P3 omits empty border sides in StylesParser so single-side borders match build and load" do
    wb = Xlsxrb.build do |w|
      w.style(:left_only, border: { left: { style: :thin, color: "FF0000" } })
      w.sheet("A") { |s| s.row(["x"], cell_styles: [:left_only]) }
    end
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(wb)))
    built_border = wb.styles.borders.last
    loaded_border = loaded.styles.borders.last
    assert_equal(Xlsxrb::Elements::BorderSide.new(style: :thin, color: "FF0000"), loaded_border.left)
    assert_nil(loaded_border.right)
    assert_nil(loaded_border.top)
    assert_nil(loaded_border.bottom)
    assert_nil(loaded_border.diagonal)
    assert_equal(built_border, loaded_border)
  end

  test "Worksheet.new and Worksheet#with accept unmapped_data: nil" do
    ws = Xlsxrb::Elements::Worksheet.new(name: "S", unmapped_data: nil)
    assert_equal({}, ws.unmapped_data)
    assert_true(ws.unmapped_data.frozen?)
    assert_equal({}, ws.with(unmapped_data: nil).unmapped_data)
  end

  WORKSHEET_LIST_ELEMENTS = {
    charts: [Xlsxrb::Elements::Chart, { name: "Chart 1" }],
    data_validations: [Xlsxrb::Elements::DataValidation, { sqref: "A1" }],
    comments: [Xlsxrb::Elements::Comment, { ref: "A1", text: "note" }],
    threaded_comments: [Xlsxrb::Elements::ThreadedComment, { id: "{1}", ref: "A1", text: "thread" }],
    shapes: [Xlsxrb::Elements::Shape, { id: 2, name: "Box" }],
    protected_ranges: [Xlsxrb::Elements::ProtectedRange, { name: "R", sqref: "A1" }],
    selections: [Xlsxrb::Elements::Selection, { active_cell: "B2" }],
    ignored_errors: [Xlsxrb::Elements::IgnoredError, { sqref: "A1", evaluation_error: true }],
    pivot_tables: [Xlsxrb::Elements::PivotTable, { name: "P", destination: "A1:B2" }],
    header_footer_images: [Xlsxrb::Elements::HeaderFooterImage, { position: :left_header, filename: "a.png" }]
  }.freeze
  WORKSHEET_DEFAULTED_ELEMENTS = {
    page_setup: [Xlsxrb::Elements::PageSetup, { scale: 50 }],
    header_footer: [Xlsxrb::Elements::HeaderFooter, { odd_header: "&CTitle" }],
    print_options: [Xlsxrb::Elements::PrintOptions, { headings: true }],
    sheet_view: [Xlsxrb::Elements::SheetView, { show_grid_lines: false }],
    sheet_format: [Xlsxrb::Elements::SheetFormat, { default_row_height: 20.0 }]
  }.freeze
  WORKSHEET_OPTIONAL_ELEMENTS = {
    freeze_pane: [Xlsxrb::Elements::FreezePane, { row: 1 }],
    page_margins: [Xlsxrb::Elements::PageMargins, { left: 1.0 }],
    sheet_protection: [Xlsxrb::Elements::SheetProtection, { sheet: true }],
    phonetic_properties: [Xlsxrb::Elements::PhoneticProperties, { font_id: 1 }],
    sheet_calculation_properties: [Xlsxrb::Elements::SheetCalculationProperties, { full_calculation_on_load: true }],
    background_image: [Xlsxrb::Elements::BackgroundImage, { filename: "bg.png" }],
    split_pane: [Xlsxrb::Elements::SplitPane, { x_split: 100 }],
    sort_state: [Xlsxrb::Elements::SortState, { ref: "A1:A3" }]
  }.freeze
  # Keywords that Worksheet.new also reads from unmapped_data when the keyword is omitted or nil.
  WORKSHEET_UNMAPPED_FALLBACKS = %i[sheet_format protected_ranges ignored_errors phonetic_properties sheet_calculation_properties background_image
                                    pivot_tables split_pane sort_state header_footer_images].freeze

  test "Worksheet.new builds list elements from Hashes, keeps elements as given, and reads nil as none" do
    WORKSHEET_LIST_ELEMENTS.each do |key, (klass, spec)|
      element = klass.new(**spec)
      built = Xlsxrb::Elements::Worksheet.new(name: "S", key => [spec]).public_send(key)
      assert_equal([element], built, key)
      assert_instance_of(klass, built.first, key)
      assert_true(built.frozen?, key)

      kept = Xlsxrb::Elements::Worksheet.new(name: "S", key => [element]).public_send(key)
      assert_same(element, kept.first, key)

      none = Xlsxrb::Elements::Worksheet.new(name: "S", key => nil).public_send(key)
      assert_equal([], none, key)
      assert_true(none.frozen?, key)
    end
  end

  test "Worksheet.new builds single elements from Hashes, keeps elements as given, and reads nil as the default or none" do
    WORKSHEET_DEFAULTED_ELEMENTS.merge(WORKSHEET_OPTIONAL_ELEMENTS).each do |key, (klass, spec)|
      element = klass.new(**spec)
      built = Xlsxrb::Elements::Worksheet.new(name: "S", key => spec).public_send(key)
      assert_equal(element, built, key)
      assert_instance_of(klass, built, key)
      assert_same(element, Xlsxrb::Elements::Worksheet.new(name: "S", key => element).public_send(key), key)

      expected_nil = WORKSHEET_DEFAULTED_ELEMENTS.key?(key) ? klass.new : nil
      assert_equal(expected_nil, Xlsxrb::Elements::Worksheet.new(name: "S", key => nil).public_send(key), key)
    end
  end

  test "Worksheet.new reads elements from unmapped_data when their keyword is omitted" do
    WORKSHEET_UNMAPPED_FALLBACKS.each do |key|
      klass, spec = WORKSHEET_LIST_ELEMENTS[key] || WORKSHEET_DEFAULTED_ELEMENTS[key] || WORKSHEET_OPTIONAL_ELEMENTS.fetch(key)
      value = WORKSHEET_LIST_ELEMENTS.key?(key) ? [spec] : spec
      expected = WORKSHEET_LIST_ELEMENTS.key?(key) ? [klass.new(**spec)] : klass.new(**spec)
      assert_equal(expected, Xlsxrb::Elements::Worksheet.new(name: "S", unmapped_data: { key => value }).public_send(key), key)

      given = WORKSHEET_LIST_ELEMENTS.key?(key) ? [] : klass.new
      assert_equal(given, Xlsxrb::Elements::Worksheet.new(name: "S", key => given, unmapped_data: { key => value }).public_send(key), key)
    end

    calc = Xlsxrb::Elements::Worksheet.new(name: "S", unmapped_data: { sheet_calc_pr: { full_calculation_on_load: true } })
    assert_equal(Xlsxrb::Elements::SheetCalculationProperties.new(full_calculation_on_load: true), calc.sheet_calculation_properties)
    assert_equal(%w[A1], Xlsxrb::Elements::Worksheet.new(name: "S", unmapped_data: { cell_watches: %w[A1] }).cell_watches)
  end

  test "Worksheet.new takes one selection or a list, and selections reads them as an Array" do
    top = Xlsxrb::Elements::Selection.new(active_cell: "B2")
    bottom = Xlsxrb::Elements::Selection.new(pane: :bottom_right, active_cell: "C3")
    sheet = ->(**options) { Xlsxrb::Elements::Worksheet.new(name: "S", **options) }

    [sheet.call(selection: [top.to_h, bottom]), sheet.call(selections: [top.to_h, bottom])].each do |ws|
      assert_equal([top, bottom], ws.selections)
      assert_instance_of(Xlsxrb::Elements::Selection, ws.selections.first)
      assert_same(bottom, ws.selections.last)
      assert_true(ws.selections.frozen?)
      assert_equal([top, bottom], ws.with(name: "T").selections)
      assert_equal([top], ws.with(selections: [top]).selections)
      assert_equal([top], ws.with(selection: top).selections)
      assert_equal([], ws.with(selection: nil).selections)
      assert_equal([], ws.with(selections: nil).selections)
      assert_equal([top, bottom], ws.deconstruct_keys([:selections])[:selections])
      assert_equal([top, bottom], ws.to_h[:selections])
      assert_false(ws.to_h.key?(:selection))
    end
    assert_equal(sheet.call(selection: [top, bottom]), sheet.call(selections: [top, bottom]))
    assert_not_equal(sheet.call(selections: [bottom]), sheet.call(selections: [top, bottom]))
    assert_equal([], sheet.call.selections)
    assert_raise(ArgumentError.new("Xlsxrb::Elements::Worksheet takes :selections or :selection, not both")) { sheet.call(selection: top, selections: [top]) }
  end

  test "Worksheet.new reads page breaks from elements, Hashes, and row numbers or column letters" do
    element = Xlsxrb::Elements::PageBreak.new(id: 7, max: 9, manual: true)
    ws = Xlsxrb::Elements::Worksheet.new(name: "S", row_breaks: [element, { id: 3 }, "5"], column_breaks: [element, { id: 4 }, "C"])
    assert_equal([element, Xlsxrb::Elements::PageBreak.new(id: 3), Xlsxrb::Elements::PageBreak.new(id: 5, max: 16_383, manual: true)], ws.row_breaks)
    assert_equal([element, Xlsxrb::Elements::PageBreak.new(id: 4), Xlsxrb::Elements::PageBreak.new(id: 2, max: 1_048_575, manual: true)], ws.column_breaks)
    assert_same(element, ws.row_breaks.first)
    assert_same(element, ws.column_breaks.first)
    assert_instance_of(Xlsxrb::Elements::PageBreak, ws.row_breaks[1])
    assert_instance_of(Xlsxrb::Elements::PageBreak, ws.column_breaks[1])
    assert_true(ws.row_breaks.frozen? && ws.column_breaks.frozen?)
    assert_equal([[], []], Xlsxrb::Elements::Worksheet.new(name: "S", row_breaks: nil, column_breaks: nil).then { [it.row_breaks, it.column_breaks] })
  end

  test "Worksheet.new defaults, freezes, and normalizes its plain values" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    ws = Xlsxrb::Elements::Worksheet.new(name: "S")
    assert_equal([[], [], [], [], [], [], [], {}, {}, :visible], [ws.rows, ws.columns, ws.images, ws.merged_cells, ws.cell_watches, ws.conditional_formats, ws.hyperlinks, ws.hyperlinks_by_ref, ws.unmapped_data, ws.state])
    assert_true([ws.rows, ws.columns, ws.images, ws.merged_cells, ws.cell_watches, ws.conditional_formats, ws.hyperlinks, ws.hyperlinks_by_ref, ws.errors].all?(&:frozen?))
    assert_equal(false, ws.date1904?)
    %i[trim_empty_rows pad_empty_rows pad_empty_cells].each { |key| assert_not_include(ws.to_h, key) }
    assert_equal([Xlsxrb::Elements::SheetProperties.new, Xlsxrb::Elements::PageSetup.new], [ws.sheet_properties, ws.page_setup])

    flagged = loaded_object(Xlsxrb::Elements::Worksheet, name: "S", date1904: 1, state: "hidden")
    assert_equal([true, :hidden], [flagged.date1904?, flagged.state])

    errors = [Xlsxrb::Elements::ValidationError.new(message: "given")]
    assert_same(errors, Xlsxrb::Elements::Worksheet.new(name: "S", errors: errors).errors)
    assert_equal(errors, Xlsxrb::Elements::Worksheet.new(name: "S", errors: ["given"]).errors)
    styles = Xlsxrb::Elements::Styles.new
    assert_same(styles, Xlsxrb::Elements::Worksheet.new(name: "S", styles: styles).styles)
    assert_true(errors.frozen?)
    assert_equal(Xlsxrb::Elements::Worksheet.validate("Bad/Name", []), Xlsxrb::Elements::Worksheet.new(name: "Bad/Name").errors)
    assert_not_empty(Xlsxrb::Elements::Worksheet.new(name: "Bad/Name").errors)
  end

  test "Worksheet.new builds conditional formats, hyperlinks, and sheet properties from Hashes and keeps elements as given" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    format = Xlsxrb::Elements::ConditionalFormat.new(sqref: "B1", type: :expression, formulas: ["TRUE"])
    formats = Xlsxrb::Elements::Worksheet.new(name: "S", conditional_formats: [{ sqref: "A1", type: :expression, formulas: ["FALSE"] }, format]).conditional_formats
    assert_equal([Xlsxrb::Elements::ConditionalFormat.new(sqref: "A1", type: :expression, formulas: ["FALSE"]), format], formats)
    assert_instance_of(Xlsxrb::Elements::ConditionalFormat, formats.first)
    assert_same(format, formats.last)

    link = Xlsxrb::Elements::Hyperlink.new(location: "S!A1")
    links = Xlsxrb::Elements::Worksheet.new(name: "S", hyperlinks: { A1: { url: "https://a.example" }, "B2" => "https://b.example", "C3" => link }).hyperlinks
    assert_equal([[Xlsxrb::Elements::Hyperlink] * 3, %w[A1 B2 C3]], [links.map(&:class), links.map(&:ref)])
    # A worksheet gives each hyperlink the reference it holds it at, and keeps one that has it as given.
    assert_equal(["https://a.example", "https://b.example", nil, link.with(ref: "C3")], [*links.map(&:url), links[2]])
    placed = Xlsxrb::Elements::Hyperlink.new(location: "S!A1", ref: "C3")
    held = Xlsxrb::Elements::Worksheet.new(name: "S", hyperlinks: { "C3" => placed, D4: placed, "E5" => { url: "https://e.example", ref: "Z9" } })
    listed = Xlsxrb::Elements::Worksheet.new(name: "S", hyperlinks: [placed, { location: "S!A1", ref: "$d$4" }, { url: "https://e.example", ref: "e5" }, link])
    assert_equal([[placed, placed.with(ref: "D4")], %w[C3 D4 E5]], [held.hyperlinks.first(2), held.hyperlinks.map(&:ref)])
    assert_equal([*held.hyperlinks, link], listed.hyperlinks)
    [held, listed].each { |sheet| assert_same(placed, sheet.hyperlinks[0]) }
    assert_equal(held.hyperlinks_by_ref, listed.hyperlinks_by_ref)
    assert_equal([held.hyperlinks, %w[C3 D4 E5]], [held.hyperlinks_by_ref.values, held.hyperlinks_by_ref.keys])
    assert_true([held.hyperlinks, held.hyperlinks_by_ref].all?(&:frozen?))
    unless defined?(RBS::Test)
      other = "expected a Xlsxrb::Elements::Hyperlink or a Hash of its attributes (got 6)"
      [[6], { "F6" => 6 }].each { |links_given| assert_raise(ArgumentError.new(other)) { Xlsxrb::Elements::Worksheet.new(name: "S", hyperlinks: links_given) } }
    end

    tabbed = Xlsxrb::Elements::Worksheet.new(name: "S", sheet_properties: { tab_color_theme: 4, code_name: "Code" }).sheet_properties
    assert_equal(Xlsxrb::Elements::SheetProperties.new(tab_color: Xlsxrb::Elements::Color.new(theme: 4), code_name: "Code"), tabbed)
    properties = Xlsxrb::Elements::SheetProperties.new(code_name: "Kept")
    assert_same(properties, Xlsxrb::Elements::Worksheet.new(name: "S", sheet_properties: properties).sheet_properties)
  end

  test "Worksheet.new builds print titles from rows and columns and keeps PrintTitles as given" do
    titles = Xlsxrb::Elements::PrintTitles.new(rows: "1:1")
    assert_equal(Xlsxrb::Elements::PrintTitles.new(rows: "1:2", columns: "A:B"), Xlsxrb::Elements::Worksheet.new(name: "S", print_titles: { rows: "1:2", columns: "A:B" }).print_titles)
    assert_equal(Xlsxrb::Elements::PrintTitles.new(rows: nil, columns: "C:D"), Xlsxrb::Elements::Worksheet.new(name: "S", print_titles: { columns: "C:D" }).print_titles)
    [{ cols: "C:D" }, { columns: "A:A", cols: "Z:Z" }].each do |given|
      assert_match(/\Aunknown keyword: :cols for Xlsxrb::Elements::PrintTitles/, rejection { Xlsxrb::Elements::Worksheet.new(name: "S", print_titles: given) })
    end
    assert_equal(Xlsxrb::Elements::PrintTitles.new(rows: "3:3"), Xlsxrb::Elements::Worksheet.new(name: "S", print_titles: { rows: "3:3" }).print_titles)
    assert_same(titles, Xlsxrb::Elements::Worksheet.new(name: "S", print_titles: titles).print_titles)
    assert_nil(Xlsxrb::Elements::Worksheet.new(name: "S").print_titles)
  end

  test "Worksheet.new builds sparklines from Hashes, from elements, and from ranges" do
    sparkline = Xlsxrb::Elements::Sparkline.new(sqref: "Z1", formula: "S!Z2:Z3")
    group = Xlsxrb::Elements::SparklineGroup.new(type: :column, sparklines: [sparkline])
    specs = [
      { sqref: :A1, formula: :"S!A2:A3" }, { sqref: "B1", formula: "S!B2:B3" }, { sqref: "C1", formula: "S!C2:C3" },
      { sqref: "D1", formula: "S!D2:D3" }, { sqref: "E1" }, sparkline, :F1, { formula: "S!G2:G3" }
    ]
    groups = Xlsxrb::Elements::Worksheet.new(name: "S", sparkline_groups: [{ type: :line, sparklines: specs }, group, { type: :stacked }]).sparkline_groups
    expected = [
      Xlsxrb::Elements::Sparkline.new(sqref: "A1", formula: "S!A2:A3"), Xlsxrb::Elements::Sparkline.new(sqref: "B1", formula: "S!B2:B3"),
      Xlsxrb::Elements::Sparkline.new(sqref: "C1", formula: "S!C2:C3"), Xlsxrb::Elements::Sparkline.new(sqref: "D1", formula: "S!D2:D3"),
      Xlsxrb::Elements::Sparkline.new(sqref: "E1", formula: nil), sparkline, Xlsxrb::Elements::Sparkline.new(sqref: "F1"),
      Xlsxrb::Elements::Sparkline.new(sqref: nil, formula: "S!G2:G3")
    ]
    assert_equal(Xlsxrb::Elements::SparklineGroup.new(type: :line, sparklines: expected), groups.first)
    assert_equal(expected, groups.first.sparklines)
    assert_nil(groups.first.sparklines[4].formula)
    assert_nil(groups.first.sparklines[7].sqref)
    assert_true(groups.first.sparklines.all?(Xlsxrb::Elements::Sparkline))
    assert_same(sparkline, groups.first.sparklines[5])
    assert_same(group, groups[1])
    assert_equal([], groups.last.sparklines)
    assert_equal(:stacked, groups.last.type)
    assert_true(groups.frozen?)
    assert_equal([], Xlsxrb::Elements::Worksheet.new(name: "S", sparkline_groups: nil).sparkline_groups)
  end

  test "Worksheet.new builds tables, their columns, and their style from Hashes and keeps elements as given" do
    column = Xlsxrb::Elements::TableColumn.new(id: 9, name: "Kept")
    table = Xlsxrb::Elements::Table.new(id: 5, name: "Given", ref: "D1:D2", columns: [column])
    tables = Xlsxrb::Elements::Worksheet.new(name: "S", tables: [
                                               { id: 1, name: "T", ref: "A1:C2", columns: [{ id: 1, name: "One" }, column, :Three], style_info: { name: "TableStyleMedium2", show_row_stripes: true } },
                                               { id: 2, name: "U", ref: "E1:E2", style_info: { name: "TableStyleLight1" } },
                                               table
                                             ]).tables
    assert_equal([Xlsxrb::Elements::TableColumn.new(id: 1, name: "One"), column, Xlsxrb::Elements::TableColumn.new(id: 3, name: "Three")], tables.first.columns)
    assert_instance_of(Xlsxrb::Elements::TableColumn, tables.first.columns.first)
    assert_same(column, tables.first.columns[1])
    assert_equal(Xlsxrb::Elements::TableStyleInfo.new(name: "TableStyleMedium2", show_row_stripes: true), tables.first.style_info)
    assert_equal(Xlsxrb::Elements::TableStyleInfo.new(name: "TableStyleLight1"), tables[1].style_info)
    assert_instance_of(Xlsxrb::Elements::TableStyleInfo, tables[1].style_info)
    assert_equal([], tables[1].columns)
    assert_equal(Xlsxrb::Elements::Table.new(id: 2, name: "U", ref: "E1:E2", columns: [], style_info: Xlsxrb::Elements::TableStyleInfo.new(name: "TableStyleLight1")), tables[1])
    assert_same(table, tables.last)
    assert_true(tables.frozen?)
    assert_equal([], Xlsxrb::Elements::Worksheet.new(name: "S", tables: nil).tables)
  end

  test "Worksheet.new builds filter columns keyed by Integer column from specs, value lists, single values, and elements" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    kept = Xlsxrb::Elements::FilterColumn.new(column_id: 3, filters: ["k"])
    columns = Xlsxrb::Elements::Worksheet.new(name: "S", filter_columns: { "0" => { type: :filters, values: ["a"] }, 1 => %w[b c], 2 => 5, 3 => kept }).filter_columns
    assert_equal({
                   0 => Xlsxrb::Elements::FilterColumn.from_spec(0, { type: :filters, values: ["a"] }),
                   1 => Xlsxrb::Elements::FilterColumn.new(column_id: 1, filters: %w[b c]),
                   2 => Xlsxrb::Elements::FilterColumn.new(column_id: 2, filters: ["5"]),
                   3 => kept
                 }, columns)
    assert_same(kept, columns[3])
    assert_true(columns.frozen?)
    assert_equal({}, Xlsxrb::Elements::Worksheet.new(name: "S").filter_columns)
    from_unmapped = Xlsxrb::Elements::Worksheet.new(name: "S", unmapped_data: { filter_columns: { 4 => ["d"] } }).filter_columns
    assert_equal({ 4 => Xlsxrb::Elements::FilterColumn.new(column_id: 4, filters: ["d"]) }, from_unmapped)
  end

  test "Worksheet#to_h includes the calculation properties" do
    ws = Xlsxrb::Elements::Worksheet.new(name: "S", sheet_calculation_properties: { full_calculation_on_load: true })
    assert_equal(Xlsxrb::Elements::SheetCalculationProperties.new(full_calculation_on_load: true), ws.to_h[:sheet_calculation_properties])
    assert_equal(ws, Xlsxrb::Elements::Worksheet.new(**ws.to_h))
  end

  # Keywords of Worksheet.new that take plain values, each with a value that differs from the default.
  WORKSHEET_PLAIN_VALUES = {
    name: "Full",
    rows: [Xlsxrb::Elements::Row.new(index: 0, cells: [Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 1)])],
    columns: [Xlsxrb::Elements::Column.new(index: 0, width: 12)],
    unmapped_data: { extra: 1 },
    errors: ["given"],
    conditional_formats: [Xlsxrb::Elements::ConditionalFormat.new(sqref: "A1", type: :expression, formulas: ["TRUE"])],
    state: :hidden,
    hyperlinks: [Xlsxrb::Elements::Hyperlink.new(url: "https://a.example", ref: "A1")],
    images: [Xlsxrb::Elements::Image.new(filename: "a.png")],
    styles: Xlsxrb::Elements::Styles.new,
    date1904: true,
    dimension: "A1:C3",
    print_area: "A1:B2",
    print_titles: Xlsxrb::Elements::PrintTitles.new(rows: "1:1"),
    sparkline_groups: [Xlsxrb::Elements::SparklineGroup.new(type: :column)],
    merged_cells: ["A1:B1"],
    auto_filter: Xlsxrb::Elements::AutoFilter.new(ref: "A1:B3"),
    tables: [Xlsxrb::Elements::Table.new(id: 1, name: "T", ref: "D1:D2")],
    sheet_properties: Xlsxrb::Elements::SheetProperties.new(code_name: "Code"),
    row_breaks: [Xlsxrb::Elements::PageBreak.new(id: 3)],
    column_breaks: [Xlsxrb::Elements::PageBreak.new(id: 4)],
    cell_watches: ["A1"],
    filter_columns: { 0 => Xlsxrb::Elements::FilterColumn.new(column_id: 0, filters: ["a"]) }
  }.freeze

  test "Worksheet#with replaces only the given attribute, for every keyword of Worksheet.new" do
    omit "Reads the keywords of Worksheet#initialize, which RBS runtime checks wrap" if defined?(RBS::Test)

    lists = WORKSHEET_LIST_ELEMENTS.transform_values { |klass, spec| [klass.new(**spec)] }
    singles = WORKSHEET_DEFAULTED_ELEMENTS.merge(WORKSHEET_OPTIONAL_ELEMENTS).transform_values { |klass, spec| klass.new(**spec) }
    values = WORKSHEET_PLAIN_VALUES.merge(lists, singles)
    # selection is another keyword of selections.
    keywords = Xlsxrb::Elements::Worksheet.instance_method(:initialize).parameters.map(&:last) - %i[selection]
    assert_equal(keywords.sort, values.keys.sort)

    read = ->(ws) { { **ws.to_h, unmapped_data: ws.unmapped_data, errors: ws.errors.map(&:to_s) } }
    full = Xlsxrb::Elements::Worksheet.new(**values)
    blank = Xlsxrb::Elements::Worksheet.new(name: "Blank", dimension: "Z9")
    # The filter of a worksheet has its criteria and its sort state.
    held = { **values, auto_filter: values[:auto_filter].with(filter_columns: values[:filter_columns], sort_state: values[:sort_state]) }
    assert_equal(held, read.call(full))
    assert_equal(held, read.call(full.with))
    assert_equal(held, read.call(blank.with(**values)))

    values.each do |key, value|
      expected = read.call(blank).merge(key => value)
      expected[:dimension] = nil if key == :rows
      assert_not_equal(read.call(blank)[key], value, key)
      assert_equal(expected, read.call(blank.with(key => value)), key)
    end
  end

  test "Worksheet#with and Cell#with raise for a key that is not an attribute" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 1)
    sheet = Xlsxrb::Elements::Worksheet.new(name: "S", rows: [Xlsxrb::Elements::Row.new(index: 0, cells: [cell])])

    assert_raise(ArgumentError.new("unknown keyword: :bogus")) { sheet.with(bogus: 1) }
    assert_raise(ArgumentError.new("unknown keywords: :bogus, :other")) { sheet.with(name: "T", bogus: 1, other: 2) }
    assert_raise(ArgumentError.new("unknown keyword: :code_name")) { sheet.with(code_name: "Sheet1") }
    assert_raise(ArgumentError.new("unknown keyword: :bogus")) { cell.with(bogus: 1) }
    assert_raise(ArgumentError.new("unknown keyword: :bogus")) { cell.with(value: 2, bogus: 1, other: 2) }
    assert_raise(ArgumentError.new("unknown keyword: :ref")) { cell.with(ref: "B2") }

    every = cell.to_h.merge(errors: [], unmapped_data: {})
    assert_equal(
      %i[row_index column_index value formula style_index unmapped_data errors hyperlink comment raw_value number_format date1904 threaded_comments].sort,
      every.keys.sort
    )
    assert_equal(cell, cell.with(**every))
    assert_equal("T", sheet.with(name: "T").name)
  end

  test "Worksheet#with computes the dimension again for new rows unless a dimension is given" do
    ws = Xlsxrb::Elements::Worksheet.new(name: "S", dimension: "A1:C3")
    row = Xlsxrb::Elements::Row.new(index: 4, cells: [Xlsxrb::Elements::Cell.new(row_index: 4, column_index: 1, value: 1)])
    assert_equal("A1:C3", ws.with(name: "T").dimension)
    assert_equal(Xlsxrb::Elements::Worksheet.new(name: "S", rows: [row]).dimension, ws.with(rows: [row]).dimension)
    assert_not_equal("A1:C3", ws.with(rows: [row]).dimension)
    assert_equal("A1:Z9", ws.with(rows: [row], dimension: "A1:Z9").dimension)
  end

  test "Worksheet#with validates a new name and new rows" do
    ws = Xlsxrb::Elements::Worksheet.new(name: "S")
    bad = ws.with(name: "Bad/Name")
    assert_equal(Xlsxrb::Elements::Worksheet.validate("Bad/Name", []).map(&:to_s), bad.errors.map(&:to_s))
    assert_equal([true, false, true], [ws.valid?, bad.valid?, bad.with(name: "Good").valid?])
    assert_false(Xlsxrb::Elements::Workbook.new(sheets: [bad]).valid?)

    row = Xlsxrb::Elements::Row.new(index: 0)
    twice = ws.with(rows: [row, row])
    assert_equal(Xlsxrb::Elements::Worksheet.validate("S", [row, row]).map(&:to_s), twice.errors.map(&:to_s))
    assert_equal([false, true], [twice.valid?, twice.with(rows: [row]).valid?])
    assert_true(twice.errors.frozen?)
  end

  test "Worksheet#with keeps the errors when neither the name nor the rows change" do
    given = Xlsxrb::Elements::Worksheet.new(name: "S", errors: ["given"])
    assert_equal([["given"], [], []], [given.with(state: :hidden), given.with(name: "T"), given.with(rows: [])].map { |sheet| sheet.errors.map(&:to_s) })
    assert_equal(["other"], given.with(name: "T", rows: [], errors: ["other"]).errors.map(&:to_s))
  end

  test "Row#with validates a new index and new cells" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    row = Xlsxrb::Elements::Row.new(index: 0)
    bad = row.with(index: -1)
    assert_equal(Xlsxrb::Elements::Row.validate(-1, []).map(&:to_s), bad.errors.map(&:to_s))
    assert_equal([true, false, true], [row.valid?, bad.valid?, bad.with(index: 1).valid?])
    assert_equal(Xlsxrb::Elements::Row.validate(0, {}).map(&:to_s), row.with(cells: {}).errors.map(&:to_s))
    assert_false(row.with(cells: {}).valid?)

    given = Xlsxrb::Elements::Row.new(index: 0, errors: ["given"])
    assert_equal([["given"], [], []], [given.with(height: 20), given.with(index: 1), given.with(cells: [])].map { |row| row.errors.map(&:to_s) })
    assert_equal(["other"], given.with(index: 1, cells: [], errors: ["other"]).errors.map(&:to_s))
    assert_same(given, given.with)
  end

  test "Column#with validates a new index" do
    column = Xlsxrb::Elements::Column.new(index: 0)
    bad = column.with(index: 16_384)
    assert_equal(Xlsxrb::Elements::Column.validate(16_384).map(&:to_s), bad.errors.map(&:to_s))
    assert_equal([true, false, true], [column.valid?, bad.valid?, bad.with(index: 1).valid?])

    given = Xlsxrb::Elements::Column.new(index: 0, errors: ["given"])
    assert_equal([["given"], []], [given.with(width: 20), given.with(index: 1)].map { |column| column.errors.map(&:to_s) })
    assert_equal(["other"], given.with(index: 1, errors: ["other"]).errors.map(&:to_s))
    assert_same(given, given.with)
  end

  test "Cell#with validates a new row index, column index, and value" do
    cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 1)
    long = "a" * 32_768
    { row_index: -1, column_index: 16_384, value: long }.each do |key, invalid|
      bad = cell.with(key => invalid)
      assert_equal(Xlsxrb::Elements::Cell.validate(bad.row_index, bad.column_index, bad.value).map(&:to_s), bad.errors.map(&:to_s), key)
      assert_equal([false, true], [bad.valid?, bad.with(key => 1).valid?], key)
    end

    given = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, errors: ["given"])
    assert_equal([["given"], [], [], []], [given.with(style_index: 1), given.with(row_index: 1), given.with(column_index: 1), given.with(value: nil)].map { |cell| cell.errors.map(&:to_s) })
    assert_equal(["other"], given.with(value: 1, errors: ["other"]).errors.map(&:to_s))
  end

  test "Worksheet#with clears optional attributes given as nil" do
    full = Xlsxrb::Elements::Worksheet.new(name: "S", freeze_pane: { row: 1 }, print_area: "A1:B2")
    cleared = full.with(freeze_pane: nil, print_area: nil)
    assert_equal([nil, nil], [cleared.freeze_pane, cleared.print_area])
  end

  test "Worksheet.new reads row breaks and filter column ids given as strings in base 10" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    ws = Xlsxrb::Elements::Worksheet.new(name: "S", row_breaks: ["010"], filter_columns: { "010" => ["a"] })
    assert_equal([10], ws.row_breaks.map(&:id))
    assert_equal({ 10 => 10 }, ws.filter_columns.transform_values(&:column_id))
  end

  test "Worksheet reads its tab color, code name, and fit-to-page flag from the sheet properties" do
    ws = Xlsxrb::Elements::Worksheet.new(name: "S", sheet_properties: { tab_color: "FFFF0000", code_name: "Code", fit_to_page: true })
    assert_equal([Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), "Code", true], [ws.tab_color, ws.code_name, ws.fit_to_page?])
    blank = Xlsxrb::Elements::Worksheet.new(name: "S")
    assert_equal([nil, nil, false], [blank.tab_color, blank.code_name, blank.fit_to_page?])
  end

  test "Worksheet#hash changes with every attribute that Worksheet#== compares" do
    lists = WORKSHEET_LIST_ELEMENTS.transform_values { |klass, spec| [klass.new(**spec)] }
    singles = WORKSHEET_DEFAULTED_ELEMENTS.merge(WORKSHEET_OPTIONAL_ELEMENTS).transform_values { |klass, spec| klass.new(**spec) }
    blank = Xlsxrb::Elements::Worksheet.new(name: "Blank")
    changed = WORKSHEET_PLAIN_VALUES.merge(lists, singles)
    unequal = changed.reject { |key, value| blank == blank.with(key => value) }
    assert_operator(unequal.size, :>, 30)
    unequal.each { |key, value| assert_not_equal(blank.hash, blank.with(key => value).hash, key) }
    assert_equal(blank.hash, Xlsxrb::Elements::Worksheet.new(name: "Blank").hash)
  end

  test "Worksheet objects that are equal have the same hash, also for a subclass" do
    sheet = Xlsxrb::Elements::Worksheet.new(name: "S")
    other = Class.new(Xlsxrb::Elements::Worksheet).new(name: "S")
    assert_equal(sheet, other)
    assert_equal(sheet.hash, other.hash)
  end

  test "Worksheet.validate reports names that are not Strings, rows that are not Arrays, and each duplicate row index once" do
    validate = ->(name, rows) { Xlsxrb::Elements::Worksheet.validate(name, rows).map(&:to_s) }
    [nil, "", 5, [], [1]].each do |name|
      assert_equal(["worksheet name must be a non-empty String (got #{name.inspect})"], validate.call(name, []))
    end
    assert_equal([], validate.call(Class.new(String).new("S"), Class.new(Array).new))
    assert_equal(["rows must be an Array (got Hash)"], validate.call("S", {}))

    rows = [3, 1, 3, 2, 1, 3].map { |index| Xlsxrb::Elements::Row.new(index: index) }
    assert_equal(["duplicate row index: 3, 1 — row indices within a sheet must be unique"], validate.call("S", rows))
  end

  test "Workbook.validate reports each duplicate sheet name once and skips names that are not Strings" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    names = [nil, 5, "A", "A", Class.new(String).new("a"), "B"]
    errors = Xlsxrb::Elements::Workbook.validate(names.map { |name| loaded_object(Xlsxrb::Elements::Worksheet, name: name) }).map(&:message)
    assert_equal(['duplicate sheet name: "A", "a" — sheet names must be unique'], errors.grep(/duplicate/))
  end

  test "Workbook.validate compares scopes given as String subclasses and keeps an out-of-bounds scope apart from the workbook" do
    text = Class.new(String)
    defined = ->(name, **scope) { Xlsxrb::Elements::DefinedName.new(name: name, value: "1", **scope) }
    names = [
      defined.call("Rate", local_sheet_name: text.new("one")), defined.call("Rate", local_sheet_name: text.new("ONE")),
      defined.call("Far", local_sheet_id: 2), defined.call("Far")
    ]
    assert_equal(
      ['duplicate defined name: "Rate" in scope "ONE"', 'defined name "Far" references out-of-bounds local_sheet_id 2'],
      Xlsxrb::Elements::Workbook.validate([Xlsxrb::Elements::Worksheet.new(name: "One")], defined_names: names).map(&:message)
    )
  end

  test "Workbook.validate reports every problem of a sheet with the sheet's name and index" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    sheet = loaded_object(
      Xlsxrb::Elements::Worksheet,
      name: "a/b", state: :bogus,
      merged_cells: [5, nil, "bad", "B2:A1", "D1:E2", "E2:F3", Class.new(String).new("H1:I2")],
      images: [Xlsxrb::Elements::Image.new(filename: "a.png", data: "PNG", from_row: -1)],
      columns: [Xlsxrb::Elements::Column.new(index: 0, width: 257)],
      rows: [Xlsxrb::Elements::Row.new(index: 0, height: 410)]
    )
    assert_equal(
      [
        "worksheet name cannot contain \\, /, ?, *, [, ], or :",
        "invalid sheet state :bogus — allowed states are :visible, :hidden, :very_hidden",
        "invalid merge range format: 5",
        "invalid merge range format: nil",
        'invalid merge range format: "bad"',
        'invalid merge range bounds: "B2:A1"',
        'overlapping merged cell ranges: "D1:E2" and "E2:F3"',
        "Invalid image from_row: -1 (expected non-negative Integer)",
        "column 0: width 257 must be between 0 and 256 characters",
        "row 0: height 410 must be between 0 and 409.5 points"
      ].map { |message| "Sheet \"a/b\" (index 1): #{message}" },
      Xlsxrb::Elements::Workbook.validate([Xlsxrb::Elements::Worksheet.new(name: "S"), sheet]).map(&:to_s)
    )
  end

  test "Workbook.validate checks the anchor of every kind of drawing" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    kinds = {
      "image" => ->(anchor) { { images: [loaded_object(Xlsxrb::Elements::Image, filename: "a.png", data: "PNG", **anchor)] } },
      "shape" => ->(anchor) { { shapes: [loaded_object(Xlsxrb::Elements::Shape, **anchor)] } },
      "chart" => ->(anchor) { { charts: [Xlsxrb::Elements::Chart.new(type: :bar, **anchor)] } }
    }
    none = { from_column: nil, from_row: nil, to_column: nil, to_row: nil }
    errors = lambda do |spec|
      Xlsxrb::Elements::Workbook.validate([Xlsxrb::Elements::Worksheet.new(name: "S", **spec)]).map(&:to_s).map { |e| e.delete_prefix('Sheet "S" (index 0): ') }
    end
    kinds.each do |label, build|
      none.each_key do |key|
        assert_equal([], errors.call(build.call(none.merge(key => 0))), "#{label} #{key}")
        assert_equal(["Invalid #{label} #{key}: -1 (expected non-negative Integer)"], errors.call(build.call(none.merge(key => -1))))
        # Offsets are checked only when a position is given. An image always has one: its column defaults to 0.
        %i[from_column_offset from_row_offset to_column_offset to_row_offset].each do |offset|
          invalid_offset = ["Invalid #{label} #{offset}: -1.0 (expected a non-negative number of points)"]
          assert_equal(invalid_offset, errors.call(build.call(none.merge(key => 0, offset => -1))))
          assert_equal(label == "image" ? invalid_offset : [], errors.call(build.call(none.merge(offset => -1))))
        end
      end
    end

    # A comment is given either no position or all four.
    comment = ->(**anchor) { { comments: [Xlsxrb::Elements::Comment.new(ref: "A1", text: "t", **anchor)] } }
    zero = none.transform_values { 0 }
    assert_equal([[], []], [errors.call(comment.call), errors.call(comment.call(**zero))])
    assert_equal(["Invalid comment to_row: -1 (expected non-negative Integer)"], errors.call(comment.call(**zero, to_row: -1)))

    kinds.each { |label, build| assert_equal(["Invalid #{label} width_emu: -1 (expected non-negative Integer)"], errors.call(build.call({ from_column: 0, from_row: 0, width_emu: -1, height_emu: 1 })), label) }
    kinds.except("chart").each do |label, build|
      assert_equal([], errors.call(build.call({ rotation: 45 })), label)
      turned = Xlsxrb::Elements::Workbook.validate([Xlsxrb::Elements::Worksheet.new(name: "S", **build.call({ rotation: Float::NAN }))])
      assert_equal([["#{label} rotation: takes a finite number, got NaN", 0, "S"]], turned.map { |error| [error.message, error.sheet_index, error.sheet_name] })
      # The angle of a file is an xsd:int.
      [-2_147_483_648, 2_147_483_647].each { |stored| assert_equal([], errors.call(build.call({ rotation: stored / 60_000.0 })), "#{label} #{stored}") }
      [5_400_000, -35_792].each do |degrees|
        assert_equal(["#{label} rotation: takes degrees that fit in 32 bits of 60,000ths, got #{degrees}.0"], errors.call(build.call({ rotation: degrees })))
      end
    end

    shapes = [Xlsxrb::Elements::Shape.new(**none), Xlsxrb::Elements::Shape.new(**none, to_row: -2)]
    assert_equal(["Invalid shape to_row: -2 (expected non-negative Integer)"], errors.call({ shapes: shapes }))
  end

  test "Workbook.validate_optional_ref_into names the given context for every kind of reference" do
    %i[cell range sqref print_area].each do |kind|
      errors = []
      Xlsxrb::Elements::Workbook.send(:validate_optional_ref_into, "?", kind, "some ref", { sheet_index: 1, sheet_name: "S", row_index: 3 }, errors)
      assert_equal(1, errors.size, kind)
      assert_match(/\AInvalid some ref/, errors.first.message, kind)
      assert_equal({ sheet_index: 1, sheet_name: "S", row_index: 3, column_index: nil }, errors.first.to_h.except(:message), kind)
    end
  end

  private

  def capture_stderr_elements(&)
    capture_warnings(&)
  end

  test "frozen_value gives a frozen value and leaves the object it was given as it was" do
    frozen_value = Xlsxrb::Elements.method(:frozen_value)
    # Ruby raises for dup of a Date with a part of a day.
    part = Date.new(2026, 1, 2, Date::ENGLAND) + Rational(1, 4)
    [+"s", Time.utc(2026, 1, 2), Date.new(2026, 1, 2), DateTime.new(2026, 1, 2, 6), part].each do |value|
      copy = frozen_value.call(value)
      assert_equal([value, value.class, true, false, false], [copy, copy.class, copy.frozen?, copy.equal?(value), value.frozen?], value.inspect)
      assert_same(copy, frozen_value.call(copy))
    end
    assert_equal([part.ajd, Date::ENGLAND], frozen_value.call(part).then { |copy| [copy.ajd, copy.start] })
    object = Object.new
    [nil, 1, 1.5, :a, true, object].each { |value| assert_same(value, frozen_value.call(value)) }
    assert_false(object.frozen?)

    list = [+"a", [+"b"], { key: +"v" }]
    copy = frozen_value.call(list)
    assert_equal(list, copy)
    assert_true(Ractor.shareable?(copy))
    assert_equal([false, false, false, false, false], [list.frozen?, list[0].frozen?, list[1].frozen?, list[1][0].frozen?, list[2].frozen?])
    assert_same(copy, frozen_value.call(copy))
    # An Array that is frozen but holds a String that is not.
    held = [+"a"].freeze
    assert_equal([held, true, false, false], frozen_value.call(held).then { |made| [made, made[0].frozen?, made.equal?(held), held[0].frozen?] })

    hash = { [+"k"] => [+"v"], name: +"n" }
    copy = frozen_value.call(hash)
    assert_equal(hash, copy)
    assert_true(Ractor.shareable?(copy))
    assert_equal([false, false, false, false], [hash.frozen?, hash.keys[0].frozen?, hash.values[0].frozen?, hash[:name].frozen?])
    assert_same(copy, frozen_value.call(copy))
    held = { name: +"n" }.freeze
    assert_equal([held, true, false, false], frozen_value.call(held).then { |made| [made, made[:name].frozen?, made.equal?(held), held[:name].frozen?] })
  end

  test "DeepFreeze freezes a value object and holds frozen copies of what its attributes hold" do
    klass = Class.new do
      include Xlsxrb::Elements::DeepFreeze

      attr_reader :list, :text

      def initialize(list, text)
        @list = list
        @text = text
        freeze
      end
    end
    list = [+"a"]
    text = +"t"
    object = klass.new(list, text)
    assert_equal([list, text, true, true], [object.list, object.text, object.frozen?, Ractor.shareable?(object)])
    assert_equal([false, false, false], [list.frozen?, list[0].frozen?, text.frozen?])
    # Freezing it again changes nothing and does not raise.
    assert_same(object, object.freeze)
    assert_same(object.list, object.freeze.list)
  end

  test "the core value types hold frozen copies and return frozen hashes" do
    types = Xlsxrb::Elements
    text = +"text"
    font = { name: +"Arial" }
    run = types::RichTextRun.new(text: text, font: font)
    rich = types::RichText.new(runs: [run])
    link = types::Hyperlink.new(url: +"https://example.com", display: +"d", tooltip: +"t", location: +"Sheet1!A1")
    formula = types::Formula.new(expression: +"A1", cached_value: +"cached")
    error = types::ValidationError.new(message: +"m")
    code = types::CellError.new(code: +"#N/A")
    [run, rich, link, formula, error, code].each { |value| assert_true(Ractor.shareable?(value), value.inspect) }
    assert_equal([false, false], [text.frozen?, font[:name].frozen?])
    [run.to_h, link.to_h, formula.to_h, error.to_h, code.to_h].each { |hash| assert_true(Ractor.shareable?(hash), hash.inspect) }
    assert_equal({ url: "https://example.com", display: "d", tooltip: "t", location: "Sheet1!A1" }, link.to_h)
    assert_equal({ text: "text", font: { name: "Arial" } }, run.to_h)
    assert_true(run.to_h.frozen?)
    assert_true(types::RichTextRun.new(text: "plain").to_h.frozen?)
    assert_true(formula.deconstruct_keys(nil).frozen?)
    assert_equal([{ expression: "A1" }, true], formula.deconstruct_keys([:expression]).then { |keys| [keys, keys.frozen?] })
  end

  test "a metadata record holds frozen copies of its attributes and returns a frozen Hash" do
    types = Xlsxrb::Elements
    columns = [{ name: +"a" }]
    table = types::Table.new(ref: +"A1:B2", name: +"T", columns: columns)
    assert_true(Ractor.shareable?(table))
    assert_equal([false, false], [columns.frozen?, columns[0][:name].frozen?])
    assert_true(Ractor.shareable?(table.to_h), table.to_h.inspect)
    assert_true(table.to_h[:columns].frozen?)
    sort = types::SortState.new(ref: "A1:B2", conditions: [{ ref: "A1:A2" }])
    assert_equal([[{ ref: "A1:A2" }], true, true], sort.to_h.then { |hash| [hash[:conditions], hash.frozen?, hash[:conditions].frozen?] })
  end

  test "Cell holds frozen copies of its unmapped data, raw value, and number format" do
    unmapped = { key: [+"v"] }
    raw = +"1.50"
    format = +"0.00"
    cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 1, value: 1.5, unmapped_data: unmapped, raw_value: raw, number_format: format)
    assert_equal([unmapped, raw, format], [cell.unmapped_data, cell.raw_value, cell.number_format])
    assert_true(Ractor.shareable?(cell))
    assert_equal([false, false, false, false], [unmapped.frozen?, unmapped[:key][0].frozen?, raw.frozen?, format.frozen?])
    assert_equal([{}, true], Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0).unmapped_data.then { |hash| [hash, hash.frozen?] })

    assert_equal(["B1", "1.50", "1.5"], [cell.ref, cell.formatted_value, cell.formatted_value("0.0")])
    [cell.ref, cell.formatted_value, cell.formatted_value("0.0"), cell.deconstruct_keys(nil), cell.to_h].each { |value| assert_true(Ractor.shareable?(value), value.inspect) }
    assert_nil(Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0).formatted_value)
  end

  test "Cell leaves a value the caller gave as it was" do
    text = +"text"
    cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: text)
    assert_same(text, cell.value)
    assert_same(text, cell.formatted_value)
    assert_false(text.frozen?)
    assert_equal(["texttext", true], cell.formatted_value("@@").then { |formatted| [formatted, formatted.frozen?] })

    raw = Xlsxrb::Elements::Cell.method(:_raw_value_for)
    assert_same(text, raw.call(text))
    assert_false(text.frozen?)
    assert_nil(raw.call(nil))
    assert_equal([["1", true], ["0", true], ["1.5", true], ["12", true], ["a", true]], [true, false, BigDecimal("1.5"), 12, :a].map { |value| raw.call(value).then { |made| [made, made.frozen?] } })
  end

  test "Cell#to_date and #to_time read text that has a full date, and #to_time reads one without a time zone as UTC" do
    zone = ENV.fetch("TZ", nil)
    cell = ->(value) { Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: value) }
    rich = Xlsxrb::Elements::RichText.new(runs: [{ text: "2026-01-02 " }, { text: "10:00" }])
    # 2026-03-08 02:30 is no time in New York.
    %w[Asia/Tokyo UTC America/New_York].each do |name|
      ENV["TZ"] = name
      read = ->(value, method) { cell.call(value).public_send(method) }
      assert_equal("", capture_stderr_elements do
        ["12", "mar", "Monday", "report 12", "5/4", "10:30", "10:30 UTC", "2026", "2026-01", "2026-W01", "2026-02-30", "2026-02-30 10:00Z", "no date", "", "1" * 200, nil].each do |value|
          assert_equal([nil, nil], [read.call(value, :to_date), read.call(value, :to_time)], value.inspect)
        end
        ["2026-01-02", "20260102", "2 Jan 2026", "2026-002", "2026-W01-5"].each do |text|
          assert_equal([Date.new(2026, 1, 2), Time.utc(2026, 1, 2)], [read.call(text, :to_date), read.call(text, :to_time)], text)
        end
        ["2026-01-02 10:00", "2026-01-02 10:00 UTC", "2026-01-02T10:00:00Z", "Jan 2 2026 10:00 AM", rich].each do |value|
          assert_equal([Date.new(2026, 1, 2), Time.utc(2026, 1, 2, 10), 0], [read.call(value, :to_date), read.call(value, :to_time), read.call(value, :to_time).utc_offset], value.to_s)
        end
        assert_equal(Time.utc(2026, 3, 8, 2, 30), read.call("2026-03-08 02:30", :to_time))
        assert_predicate(read.call("2026-01-02 10:00", :to_time), :utc?)
        assert_equal(Time.utc(2026, 1, 2, 10, 0, 1.25r), read.call("2026-01-02 10:00:01.25", :to_time))
        offset = read.call("2026-01-02T19:00:00+09:00", :to_time)
        assert_equal([Time.utc(2026, 1, 2, 10), 32_400, true], [offset, offset.utc_offset, offset.frozen?])
        [46_024, Date.new(2026, 1, 2)].each { |value| assert_equal(Time.utc(2026, 1, 2), read.call(value, :to_time)) }
      end)
    end
  ensure
    ENV["TZ"] = zone
  end

  test "Cell converts its value to a frozen Date or Time, and leaves one that the caller gave as it is" do
    cell = ->(value) { Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: value) }
    date = Date.new(2026, 1, 2)
    time = Time.utc(2026, 1, 2, 3, 4, 5)
    assert_equal([date, time], [cell.call(date).to_date, cell.call(time).to_time])
    assert_equal([false, false], [date.frozen?, time.frozen?])
    [time, 46_024, "2026-01-02"].each do |value|
      made = cell.call(value).to_date
      assert_equal([date, true], [made, made.frozen?], value.inspect)
    end
    [[date, Time.utc(2026, 1, 2)], [DateTime.new(2026, 1, 2, 3, 4, 5), time], [46_024.5, Time.utc(2026, 1, 2, 12)], ["2026-01-02 03:04:05 UTC", time]].each do |value, expected|
      made = cell.call(value).to_time
      assert_equal([expected, true], [made, made.frozen?], value.inspect)
    end
    assert_equal([nil, nil], [cell.call("no date").to_date, cell.call("no time").to_time])
    typed = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 46_024, number_format: "yyyy-mm-dd").typed_value
    assert_equal([date, true], [typed, typed.frozen?])
  end

  test "Row holds a frozen copy of its unmapped data and returns frozen collections" do
    unmapped = { key: +"v" }
    cells = [Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 1, value: 1.5, raw_value: "1.5", number_format: "0.00", formula: "A1")]
    row = Xlsxrb::Elements::Row.new(index: 0, cells: cells, unmapped_data: unmapped)
    assert_equal([unmapped, true, false, false], [row.unmapped_data, Ractor.shareable?(row), unmapped.frozen?, unmapped[:key].frozen?])
    assert_equal([[nil, 1.5], [nil, 1.5], [nil, "1.5"], [nil, "1.50"], [nil, "A1"]], [row.values, row.values(type_cast: true), row.raw_values, row.formatted_values, row.formula_expressions])
    [row.values, row.values(type_cast: true), row.raw_values, row.formatted_values, row.formula_expressions, row.to_h, row.deconstruct_keys(nil)].each do |value|
      assert_true(Ractor.shareable?(value), value.inspect)
    end
    empty = Xlsxrb::Elements::Row.new(index: 0)
    [empty.values, empty.raw_values, empty.formatted_values, empty.formula_expressions].each { |value| assert_equal([[], true], [value, value.frozen?]) }
  end

  test "Column and Image hold frozen copies and return frozen values" do
    unmapped = { key: +"v" }
    column = Xlsxrb::Elements::Column.new(index: 0, width: 10, unmapped_data: unmapped)
    assert_equal([unmapped, true, false], [column.unmapped_data, Ractor.shareable?(column), unmapped[:key].frozen?])
    assert_true(column.to_h.frozen?)

    data = +"bytes"
    image = Xlsxrb::Elements::Image.new(filename: +"a.png", data: data, from_column: 1, from_row: 2, to_column: 3, to_row: 4, source_rect: { left: 1 }, line: { color: "FF0000" })
    assert_equal([data, true, false], [image.data, Ractor.shareable?(image), data.frozen?])
    assert_equal(["B3", true, "D5", true], [image.ref, image.ref.frozen?, image.to_cell_ref, image.to_cell_ref.frozen?])
    assert_true(Ractor.shareable?(image.to_h), image.to_h.inspect)
    assert_true(Xlsxrb::Elements::Image.new(filename: "a.png").to_h.frozen?)
  end

  test "Worksheet is frozen with frozen copies of its attributes, and its rows are the ones it was given" do
    types = Xlsxrb::Elements
    text = +"caller"
    rows = [types::Row.new(index: 0, cells: [types::Cell.new(row_index: 0, column_index: 0, value: text)])]
    name = +"S"
    merged = [+"A1:B1"]
    unmapped = { key: +"v" }
    area = +"A1:B2"
    sheet = types::Worksheet.new(name: name, rows: rows, merged_cells: merged, unmapped_data: unmapped, print_area: area,
                                 comments: [{ ref: "a1", text: +"note" }], threaded_comments: [{ ref: "b2", text: "one" }, { ref: "B2", text: "two" }])
    assert_true(sheet.frozen?)
    assert_equal([name, merged, unmapped, area], [sheet.name, sheet.merged_cells, sheet.unmapped_data, sheet.print_area])
    assert_equal([false, false, false, false], [name.frozen?, merged[0].frozen?, unmapped[:key].frozen?, area.frozen?])
    # The rows are kept as they are: a value the caller gave in a cell stays the caller's.
    assert_same(rows, sheet.rows)
    assert_same(text, sheet["A1"].value)
    assert_false(text.frozen?)
    assert_false(Ractor.shareable?(sheet))
    (sheet.instance_variables - [:@rows]).each { |ivar| assert_true(Ractor.shareable?(sheet.instance_variable_get(ivar)), ivar.to_s) }

    assert_equal(["note", %w[one two], [], true], [sheet.comment("A1").text, sheet.threaded_comments_at("B2").map(&:text), sheet.threaded_comments_at("Z9"), sheet.threaded_comments_at("Z9").frozen?])
    assert_equal("one", sheet.threaded_comment("B2").text)
    assert_equal([["A1"], true, ["B2"], true, true], [sheet.comments_by_ref.keys, sheet.comments_by_ref.frozen?, sheet.threaded_comments_by_ref.keys, sheet.threaded_comments_by_ref.frozen?, sheet.threaded_comments_by_ref["B2"].frozen?])
    assert_same(sheet.comments_by_ref, sheet.comments_by_ref)
    assert_same(sheet.threaded_comments_by_ref, sheet.threaded_comments_by_ref)

    assert_equal(["A1", true], [sheet.dimension, sheet.dimension.frozen?])
    given = +"A1:C3"
    assert_equal(["A1:C3", true, false], types::Worksheet.new(name: "S", dimension: given).dimension.then { |dimension| [dimension, dimension.frozen?, given.frozen?] })
    assert_nil(types::Worksheet.new(name: "S").dimension)
    [sheet.to_h, sheet.deconstruct_keys(nil), sheet.deconstruct, sheet.cells, sheet.outline_properties].each { |value| assert_true(value.frozen?, value.inspect) }
    assert_equal([types::OutlineProperties.new(summary_below: false), true], types::Worksheet.new(name: "S", sheet_properties: { summary_below: false }).outline_properties.then { |outline| [outline, outline.frozen?] })
  end

  test "Workbook holds frozen copies and returns frozen collections" do
    types = Xlsxrb::Elements
    name = +"S"
    image = types::Image.new(filename: "a.png", data: "PNG")
    sheets = [types::Worksheet.new(name: name, images: [image])]
    unmapped = { key: +"v" }
    strings = [+"shared"]
    book = types::Workbook.new(sheets: sheets, unmapped_data: unmapped, shared_strings: strings)
    assert_true(Ractor.shareable?(book))
    assert_equal([unmapped, ["shared"], false, false, false], [book.unmapped_data, book.shared_strings, unmapped.frozen?, unmapped[:key].frozen?, strings[0].frozen?])
    assert_equal([["S"], true, true, [image], true], [book.sheet_names, book.sheet_names.frozen?, book.sheet_names[0].frozen?, book.images, book.images.frozen?])
    assert_true(book.to_h.frozen?)
    assert_equal([true, true, true], [book.deconstruct_keys(nil), book.deconstruct_keys([:errors]), book.deconstruct_keys([:sheets])].map(&:frozen?))
    assert_equal({ errors: [] }, book.deconstruct_keys([:errors]))
    assert_equal({ sheets: sheets }, book.deconstruct_keys([:sheets]))
  end

  # The reader of an entry of Styles#to_h, which some entries are read under another name than they are held under.
  def styles_reader(entry)
    { cell_formats: :cell_formats, cell_style_formats: :cell_style_formats, differential_formats: :differential_formats, recent_colors: :recent_colors }.fetch(entry, entry)
  end

  test "Styles is frozen, and a collection that cannot be built raises when it is read" do
    types = Xlsxrb::Elements
    data = { fonts: [{ name: +"Arial", sz: 11 }], number_formats: [{ number_format_id: 164, format_code: +"0.000" }], cell_formats: [{ number_format_id: 164 }], indexed_colors: [+"FF0000"] }
    styles = types::Styles.new(data)
    assert_true(Ractor.shareable?(styles))
    assert_equal([false, false], [data.frozen?, data[:fonts][0][:name].frozen?])
    assert_equal([{ 164 => "0.000" }, true, "0.000", :number, ["FF0000"], true], [styles.number_formats, styles.number_formats.frozen?, styles.number_format(0), styles.format_type(0), styles.indexed_colors, styles.indexed_colors.frozen?])
    assert_true(Ractor.shareable?(types::Styles.new))
    assert_equal([{}, true], types::Styles.new.to_h.then { |hash| [hash, hash.frozen?] })

    { fonts: [{ bogus: 1 }], fills: [{ bogus: 1 }], borders: [{ bogus: 1 }], cell_formats: [{ bogus: 1 }], differential_formats: [{ bogus: 1 }], cell_style_formats: [{ bogus: 1 }],
      cell_styles: [{ bogus: 1 }], table_styles: { bogus: 1 }, recent_colors: [{ bogus: 1 }] }.each do |key, value|
      broken = types::Styles.new(key => value)
      assert_true(Ractor.shareable?(broken), key.to_s)
      messages = Array.new(2) { assert_raise(ArgumentError) { broken.public_send(styles_reader(key)) }.message }
      assert_match(/\Aunknown keyword: :bogus for Xlsxrb::Elements::/, messages[0], key.to_s)
      assert_equal(messages[0], messages[1])
      other = key == :fonts ? :fills : :fonts
      assert_equal([], broken.public_send(other))
    end
    broken = types::Styles.new(cell_formats: [{ bogus: 1 }])
    assert_raise(ArgumentError) { broken.number_format(0) }
    assert_raise(ArgumentError) { broken.format_type(0) }
  end

  test "Cell#deconstruct_keys gives the attributes that the cell was made from" do
    types = Xlsxrb::Elements
    styled = types::Cell.new(row_index: 1, column_index: 2, value: "v", formula: "A1", style_index: 3, hyperlink: "http://example.com", comment: "note",
                             raw_value: "raw", number_format: "0.0", threaded_comments: [{ text: "thread" }])
    assert_equal(
      { ref: "C2", row_index: 1, column_index: 2, value: "v", formula: types::Formula.new(expression: "A1"), style_index: 3, number_format: "0.0", hyperlink: types::Hyperlink.new(url: "http://example.com"),
        comment: styled.comment, threaded_comments: styled.threaded_comments },
      styled.deconstruct_keys(nil)
    )
    assert_equal(["note", ["thread"]], [styled.comment.text, styled.threaded_comments.map(&:text)])
  end

  test "Row gives its style index to pattern matching and an empty Array for a row without cells" do
    types = Xlsxrb::Elements
    row = types::Row.new(index: 0, cells: [types::Cell.new(row_index: 0, column_index: 2, value: 1, raw_value: "1", formula: "A1")], style_index: 4)
    assert_equal(4, row.deconstruct_keys(nil)[:style_index])
    assert_equal([[nil, nil, 1], [nil, nil, "1"], [nil, nil, "1"], [nil, nil, "A1"]], [row.values, row.raw_values, row.formatted_values, row.formula_expressions])
    empty = types::Row.new(index: 0, cells: [])
    assert_equal([[], [], [], []], [empty.values, empty.raw_values, empty.formatted_values, empty.formula_expressions])
  end

  test "Image#to_cell_ref needs both the column and the row of the far corner" do
    image = ->(**anchor) { Xlsxrb::Elements::Image.new(filename: "a.png", **anchor) }
    assert_equal(["B3", nil, nil, nil], [image.call(to_column: 1, to_row: 2), image.call(to_column: 1), image.call(to_row: 2), image.call].map(&:to_cell_ref))
  end

  test "Worksheet keeps frozen copies of the collections it is given and leaves the caller's as they were" do
    types = Xlsxrb::Elements
    column = types::Column.new(index: 0)
    image = types::Image.new(filename: "a.png")
    given = {
      columns: [column], images: [image], merged_cells: [+"A1:B1"], cell_watches: [+"A1"], unmapped_data: { key: +"v" },
      conditional_formats: [{ sqref: "A1", type: :expression, formulas: ["1"] }], hyperlinks: { "A1" => "http://example.com" },
      sparkline_groups: [{ sparklines: [{ sqref: "A1", formula: "B1:C1" }] }], tables: [{ name: "T", ref: "A1:A2", columns: ["a"] }],
      row_breaks: [3], column_breaks: ["B"], filter_columns: { 0 => ["x"] }
    }
    sheet = types::Worksheet.new(name: "S", **given)
    read = given.keys.to_h { |key| [key, sheet.public_send(key)] }
    assert_equal(given.keys.to_h { |key| [key, true] }, read.transform_values { |value| Ractor.shareable?(value) })
    assert_equal(given.keys.to_h { |key| [key, false] }, given.transform_values(&:frozen?))
    assert_equal(given.slice(:columns, :images, :merged_cells, :cell_watches, :unmapped_data), read.slice(:columns, :images, :merged_cells, :cell_watches, :unmapped_data))
    assert_equal(
      [types::ConditionalFormat, types::Hyperlink, types::SparklineGroup, types::Table, types::PageBreak, types::PageBreak, types::FilterColumn],
      [read[:conditional_formats][0], read[:hyperlinks][0], read[:sparkline_groups][0], read[:tables][0], read[:row_breaks][0], read[:column_breaks][0], read[:filter_columns][0]].map(&:class)
    )
    assert_equal(["S", [], [column]], types::Worksheet.new(name: "S", columns: [column]).deconstruct)
    row = types::Row.new(index: 0, cells: [])
    assert_equal(["S", [row], []], types::Worksheet.new(name: "S", rows: [row]).deconstruct)
  end

  test "Worksheet looks its comments up by the upper-case reference and leaves out a comment without one" do
    types = Xlsxrb::Elements
    first = types::Comment.new(ref: "a1", text: "one")
    last = types::Comment.new(ref: "A1", text: "two")
    other = types::Comment.new(ref: "b2", text: "three")
    threads = [{ ref: "c3", text: "one" }, { ref: "C3", text: "two" }, { text: "nowhere" }, { ref: "d4", text: "three" }].map { |thread| types::ThreadedComment.new(**thread) }
    sheet = types::Worksheet.new(name: "S", comments: [first, types::Comment.new(text: "nowhere"), last, other], threaded_comments: threads)
    assert_equal({ "A1" => last, "B2" => other.with(ref: "B2") }, sheet.comments_by_ref)
    assert_equal({ "C3" => threads.values_at(0, 1), "D4" => [threads[3]] }, sheet.threaded_comments_by_ref)
  end

  test "Worksheet looks a comment up by the text of a reference that is not a String" do
    omit "Gives a comment a Symbol reference, which its signature forbids" if defined?(RBS::Test)

    types = Xlsxrb::Elements
    comment = types::Comment.new(ref: :b2, text: "one")
    thread = types::ThreadedComment.new(ref: :c3, text: "two")
    sheet = types::Worksheet.new(name: "S", comments: [comment], threaded_comments: [thread])
    assert_equal([{ "B2" => comment }, { "C3" => [thread] }], [sheet.comments_by_ref, sheet.threaded_comments_by_ref])
  end

  test "Worksheet works its dimension out from the cells it holds, whatever its iteration pads" do
    types = Xlsxrb::Elements
    rows = [types::Row.new(index: 0, cells: []), types::Row.new(index: 2, cells: [types::Cell.new(row_index: 2, column_index: 2, value: 1)])]
    sheet = types::Worksheet.new(name: "S", rows: rows)
    assert_equal([[0, 3], "C3"], [sheet.each_row(pad_empty_cells: true).map { |row| row.cells.size }, sheet.dimension])
  end

  test "Worksheet#outline_properties gives the outline attributes of the sheet properties as an OutlineProperties, without a warning" do
    types = Xlsxrb::Elements
    sheet = ->(**properties) { types::Worksheet.new(name: "S", sheet_properties: types::SheetProperties.new(**properties)) }
    read = sheet.call(apply_styles: true, show_outline_symbols: false, summary_right: true, summary_below: false, code_name: "Sheet").outline_properties
    assert_equal([types::OutlineProperties.new(apply_styles: true, show_outline_symbols: false, summary_right: true, summary_below: false), true], [read, read.frozen?])
    assert_equal([false, true, false, true], [read.summary_below?, read.summary_right?, read.show_outline_symbols?, read.apply_styles?])
    assert_equal(types::OutlineProperties.new, sheet.call(code_name: "Sheet").outline_properties)
    assert_equal(types::OutlineProperties.new, types::Worksheet.new(name: "S").outline_properties)
  end

  test "Styles builds each collection from elements or from the keywords for them" do
    types = Xlsxrb::Elements
    empty = types::Styles.new
    assert_equal([[], [], [], [], [], [], []], [empty.fills, empty.borders, empty.cell_formats, empty.differential_formats, empty.cell_style_formats, empty.cell_styles, empty.recent_colors])
    assert_equal([types::TableStyles.new, {}], [empty.table_styles, empty.number_formats])

    elements = {
      borders: types::Border.new(left: { style: :thin }), cell_formats: types::CellFormat.new(number_format_id: 14), differential_formats: types::DifferentialFormat.new(fill: { pattern_type: :solid }),
      cell_style_formats: types::CellFormat.new(number_format_id: 2), cell_styles: types::CellStyle.new(name: "Normal"), recent_colors: types::Color.new(rgb: "FF0000")
    }
    keywords = {
      borders: { left: { style: :thin } }, cell_formats: { number_format_id: 14 }, differential_formats: { fill: { pattern_type: :solid } },
      cell_style_formats: { number_format_id: 2 }, cell_styles: { name: "Normal" }, recent_colors: { rgb: "FF0000" }
    }
    table_styles = types::TableStyles.new(default_table_style: "T")
    given = types::Styles.new(**elements.transform_values { |element| [element] }, table_styles: table_styles)
    made = types::Styles.new(**keywords.transform_values { |keyword| [keyword] }, table_styles: { default_table_style: "T" })
    elements.each do |name, element|
      reader = styles_reader(name)
      assert_equal([[true], [element], true], [given.public_send(reader).map { |read| read.equal?(element) }, made.public_send(reader), made.public_send(reader).frozen?], name.to_s)
    end
    assert_same(table_styles, given.table_styles)
    assert_equal(table_styles, made.table_styles)
  end

  test "Styles builds a fill from its keywords" do
    types = Xlsxrb::Elements
    fill = types::Fill.new(pattern_type: :solid)
    fills = types::Styles.new(fills: [{ pattern_type: :solid }, { pattern_type: :gray125 }, { pattern_type: :dark_gray }, { foreground_color: "FF0000" }, fill]).fills
    assert_equal([:solid, :gray125, :dark_gray, nil, :solid], fills.map(&:pattern_type))
    assert_equal("FFFF0000", fills[3].foreground_color.rgb)
    assert_same(fill, fills[4])
  end

  test "Styles#number_formats reads a list of formats with Symbol or String keys, or the Hash it was given" do
    types = Xlsxrb::Elements
    listed = types::Styles.new(number_formats: [{ "number_format_id" => 164, "format_code" => "0.0" }, { number_format_id: 165, format_code: "0.00" }]).number_formats
    assert_equal([{ 164 => "0.0", 165 => "0.00" }, true], [listed, listed.frozen?])
    assert_equal({ 164 => "0.0" }, types::Styles.new(number_formats: { 164 => "0.0" }).number_formats)
  end

  test "Fill holds its colors as foreground_color and background_color" do
    red = Xlsxrb::Elements::Color.new(rgb: "FFFF0000")
    blue = Xlsxrb::Elements::Color.new(rgb: "FF0000FF")
    quiet = capture_warnings do
      fill = Xlsxrb::Elements::Fill.new(pattern_type: :dark_gray, foreground_color: "FF0000", background_color: "0000FF")
      assert_equal([red, blue], [fill.foreground_color, fill.background_color])
      assert_equal({ pattern_type: :dark_gray, foreground_color: { rgb: "FFFF0000" }, background_color: { rgb: "FF0000FF" } }, fill.to_h)
      assert_equal([fill, fill.hash], [Xlsxrb::Elements::Fill.new(**fill.to_h), Xlsxrb::Elements::Fill.new(**fill.to_h).hash])
      assert_equal(fill, Xlsxrb::Elements::Fill.new(pattern_type: :dark_gray, foreground_color: red, background_color: blue))
      assert_equal(blue, fill.with(foreground_color: blue).foreground_color)
      assert_equal(%i[pattern_type foreground_color background_color gradient], fill.deconstruct_keys(nil).keys)
      assert_equal({ background_color: blue }, fill.deconstruct_keys([:background_color]))
      assert_include(fill.inspect, ", foreground_color=")
    end
    assert_equal("", quiet)
    assert_removed_attribute(Xlsxrb::Elements::Fill, :foreground_color, :fg_color, red, blue)
    assert_removed_attribute(Xlsxrb::Elements::Fill, :background_color, :bg_color, red, blue)
  end

  test "CellStyle holds its outline level as outline_level" do
    assert_removed_attribute(Xlsxrb::Elements::CellStyle, :outline_level, :i_level, 1, 2)
  end

  test "ConditionalFormat reads its standard deviations as standard_deviation" do
    assert_removed_attribute(Xlsxrb::Elements::ConditionalFormat, :standard_deviation, :std_dev, 2, 3)
    # A keyword of the builder besides the attributes is held beside them.
    assert_equal({ standard_deviation: 1, bold: true }, loaded_object(Xlsxrb::Elements::ConditionalFormat, standard_deviation: 1, bold: true).to_h)
  end

  test "document properties, headers, and ignored errors read whole words" do
    types = Xlsxrb::Elements
    assert_removed_attribute(types::AppProperties, :document_security, :doc_security, 2, 4)
    assert_removed_attribute(types::AppProperties, :shared_document, :shared_doc, true, false, reader: :shared_document?)
    assert_removed_attribute(types::HeaderFooter, :scale_with_document, :scale_with_doc, false, true, reader: :scale_with_document?)
    assert_removed_attribute(types::IgnoredError, :evaluation_error, :eval_error, true, false, reader: :evaluation_error?)
  end

  test "a misspelled keyword is answered with the name that 0.4.0 gives it" do
    types = Xlsxrb::Elements
    assert_raise(ArgumentError.new("unknown keyword: :evaluation_eror for Xlsxrb::Elements::IgnoredError; did you mean :evaluation_error?")) { types::IgnoredError.new(evaluation_eror: true) }
    assert_raise(ArgumentError.new("unknown keyword: :titel for Xlsxrb::Elements::CoreProperties; did you mean :title?")) { types::CoreProperties.new(titel: "a") }
    assert_raise(ArgumentError.new("unknown keyword: :differential_format for Xlsxrb::Elements::SortCondition; did you mean :differential_format_id?")) { types::SortCondition.new(differential_format: 1) }
  end

  test "Styles holds its formats and recent colors under spelled-out names" do
    types = Xlsxrb::Elements
    date = types::CellFormat.new(number_format_id: 14)
    plain = types::CellFormat.new(number_format_id: 0)
    bold = types::DifferentialFormat.new(font: { bold: true })
    red = types::Color.new(rgb: "FFFF0000")
    styles = assert_removed_attribute(types::Styles, :cell_formats, :cell_xfs, [date], [plain], plain: [date.to_h])
    assert_removed_attribute(types::Styles, :cell_style_formats, :cell_style_xfs, [plain], [date], plain: [plain.to_h])
    assert_removed_attribute(types::Styles, :differential_formats, :dxfs, [bold], [], plain: [bold.to_h])
    assert_removed_attribute(types::Styles, :recent_colors, :mru_colors, [red], [], plain: [red.to_h])
    assert_removed_attribute(types::Styles, :number_formats, :num_fmts, { 164 => "0.0" }, {})
    styles = styles.with(cell_style_formats: [plain], differential_formats: [bold], recent_colors: [red])
    assert_equal({ cell_formats: [{ number_format_id: 14 }], cell_style_formats: [{ number_format_id: 0 }], differential_formats: [{ font: { bold: true } }], recent_colors: [{ rgb: "FFFF0000" }] }, styles.to_h)
    assert_equal("", capture_warnings { assert_equal([date, plain, bold], [styles.cell_format(0), styles.cell_style_format(0), styles.differential_format(0)]) })
    # An index is a position from the start: nil, a negative Integer, and a position past the end give nil.
    two = styles.with(cell_formats: [plain, date], cell_style_formats: [date, plain], differential_formats: [types::DifferentialFormat.new, bold])
    %i[cell_format cell_style_format differential_format].zip([date, plain, bold]) do |lookup, second|
      assert_equal([second, nil, nil, nil], [1, 2, -1, nil].map { |id| two.public_send(lookup, id) }, lookup.to_s)
      next if defined?(RBS::Test) # The signature takes an Integer or nil.

      assert_equal([nil, nil], [two.public_send(lookup, "1"), two.public_send(lookup, 1.0)], lookup.to_s)
    end

    %i[cell_xf cell_style_xf dxf].each { |name| assert_not_respond_to(styles, name) }

    assert_equal({ differential_formats: [] }, types::Styles.new(differential_formats: []).to_h)
  end

  test "ColorPalette holds its recent colors as recent" do
    assert_removed_attribute(Xlsxrb::Elements::ColorPalette, :recent, :mru, [Xlsxrb::Elements::Color.new(rgb: "FFFF0000")], [])
  end

  test "an index into the styles is read under a name that spells out the words before _id" do
    types = Xlsxrb::Elements
    [
      [types::SortCondition, :differential_format_id, :dxf_id], [types::ConditionalFormat, :differential_format_id, :dxf_id],
      [types::TableColumn, :data_differential_format_id, :data_dxf_id], [types::TableColumn, :header_row_differential_format_id, :header_row_dxf_id],
      [types::TableColumn, :totals_row_differential_format_id, :totals_row_dxf_id],
      [types::PivotDataField, :number_format_id, :num_fmt_id], [types::CellFormat, :number_format_id, :num_fmt_id], [types::CellFormat, :cell_style_format_id, :xf_id],
      [types::NumberFormat, :number_format_id, :num_fmt_id], [types::CellStyle, :cell_style_format_id, :xf_id]
    ].each { |klass, new, old| assert_removed_attribute(klass, new, old, 3, 4) }

    # The format code of a cell follows the ids.
    styles = types::Styles.new(
      number_formats: [{ number_format_id: 164, format_code: "0.000" }],
      cell_style_formats: [types::CellFormat.new(number_format_id: 164)],
      cell_formats: [types::CellFormat.new(cell_style_format_id: 0), types::CellFormat.new(number_format_id: 2, cell_style_format_id: 0)]
    )
    assert_equal("", capture_warnings { assert_equal(%w[0.000 0.00], [styles.number_format(0), styles.number_format(1)]) })
  end

  test "the calculation properties of a workbook and of a sheet read full_calculation_on_load?" do
    types = Xlsxrb::Elements
    [types::CalculationProperties, types::SheetCalculationProperties].each do |klass|
      assert_removed_attribute(klass, :full_calculation_on_load, :full_calc_on_load, true, false, reader: :full_calculation_on_load?)
      assert_equal("", capture_warnings { assert_equal([false, false], [klass.new.full_calculation_on_load?, klass.new(full_calculation_on_load: false).full_calculation_on_load?]) })
    end
  end

  test "Workbook reads its calculation properties as calculation_properties and full_calculation_on_load?" do
    types = Xlsxrb::Elements
    full = types::CalculationProperties.new(full_calculation_on_load: true)
    workbook = types::Workbook.new(calculation_properties: full)
    assert_same(full, workbook.calculation_properties)
    assert_equal([true, false], [workbook.full_calculation_on_load?, types::Workbook.new.full_calculation_on_load?])
    assert_false(workbook.with(calculation_properties: types::CalculationProperties.new).full_calculation_on_load?)
    assert_equal({ calculation_properties: full, sheets: [] }, workbook.deconstruct_keys(%i[calculation_properties sheets]))
  end

  test "Worksheet takes and reads its calculation properties as sheet_calculation_properties" do
    types = Xlsxrb::Elements
    full = types::SheetCalculationProperties.new(full_calculation_on_load: true)
    off = types::SheetCalculationProperties.new(full_calculation_on_load: false)
    sheet = types::Worksheet.new(name: "S", sheet_calculation_properties: full)
    assert_equal([full, full, true], [sheet.sheet_calculation_properties, sheet.to_h[:sheet_calculation_properties], sheet.full_calculation_on_load?])
    assert_equal(full, types::Worksheet.new(name: "S", sheet_calculation_properties: { full_calculation_on_load: true }).sheet_calculation_properties)
    assert_equal([sheet, sheet.hash], [types::Worksheet.new(**sheet.to_h), types::Worksheet.new(name: "S", sheet_calculation_properties: full).hash])
    assert_not_equal(sheet, sheet.with(sheet_calculation_properties: off))
    assert_equal([off, false], [sheet.with(sheet_calculation_properties: off).sheet_calculation_properties, sheet.with(sheet_calculation_properties: off).full_calculation_on_load?])
    assert_equal([nil, false], [types::Worksheet.new(name: "S").sheet_calculation_properties, types::Worksheet.new(name: "S").full_calculation_on_load?])
    assert_true(sheet.deconstruct_keys([:sheet_calculation_properties]).frozen?)
    matched = case sheet
              in { sheet_calculation_properties: found, name: "S" } then found
              end
    assert_same(full, matched)
  end
end

# Names the method it covers, so a mutation of that method runs only this class.
class ElementsWorksheetValidNameTest < Test::Unit::TestCase
  cover "Xlsxrb::Elements::Worksheet.valid_name?"

  test "worksheet name length is counted in UTF-16 code units, as Excel counts it" do
    emoji = [0x1F600].pack("U")
    assert_true(Xlsxrb::Elements::Worksheet.valid_name?(emoji * 15))
    assert_true(Xlsxrb::Elements::Worksheet.valid_name?("a#{emoji * 15}"))
    assert_false(Xlsxrb::Elements::Worksheet.valid_name?(emoji * 16))
    assert_true(Xlsxrb::Elements::Worksheet.valid_name?([0x3042].pack("U") * 31))
    errs = Xlsxrb::Elements::Worksheet.validate(emoji * 16, []).map(&:to_s)
    assert_include(errs, "worksheet name cannot exceed 31 characters, counted in UTF-16 code units (got 32)")
    assert_equal([], Xlsxrb::Elements::Worksheet.validate(emoji * 15, []))
  end

  test "worksheet valid_name? checks length, forbidden chars, and non-strings" do
    assert_true(Xlsxrb::Elements::Worksheet.valid_name?("Sheet1"))
    assert_true(Xlsxrb::Elements::Worksheet.valid_name?("A" * 31))
    assert_false(Xlsxrb::Elements::Worksheet.valid_name?("A" * 32))
    assert_false(Xlsxrb::Elements::Worksheet.valid_name?(""))
    assert_false(Xlsxrb::Elements::Worksheet.valid_name?(nil))
    assert_false(Xlsxrb::Elements::Worksheet.valid_name?(123))
    assert_false(Xlsxrb::Elements::Worksheet.valid_name?(:Sheet1))
    %w[\\ / ? * [ ] :].each do |char|
      assert_false(Xlsxrb::Elements::Worksheet.valid_name?("Sheet#{char}1"))
    end
    assert_false(Xlsxrb::Elements::Worksheet.valid_name?("'Sheet1"))
    assert_false(Xlsxrb::Elements::Worksheet.valid_name?("Sheet1'"))
    assert_false(Xlsxrb::Elements::Worksheet.valid_name?("History"))
    assert_false(Xlsxrb::Elements::Worksheet.valid_name?("history"))
    assert_false(Xlsxrb::Elements::Worksheet.valid_name?("Sheet\x001"))
    assert_true(Xlsxrb::Elements::Worksheet.valid_name?("John's Sheet"))
  end

  test "Cell holds a Date and a Time as the serial numbers that a file has" do
    elements = Xlsxrb::Elements
    cell = ->(value, **opts) { elements::Cell.new(row_index: 0, column_index: 0, value: value, **opts) }
    day = Date.new(2026, 1, 2)
    noon = Time.new(2026, 1, 2, 12, 0, 0, "+09:00")
    { day => [46_024, "yyyy-mm-dd", day, "2026-01-02"], noon => [46_024.5, "yyyy-mm-dd hh:mm:ss", Time.utc(2026, 1, 2, 12), "2026-01-02 12:00:00"] }.each do |given, expected|
      made = cell.call(given)
      assert_equal(expected, [made.value, made.number_format, made.typed_value, made.formatted_value])
      assert_equal(cell.call(expected[0], number_format: expected[1]), made)
      assert_equal(made, elements::Cell.new(**made.to_h.slice(:row_index, :column_index, :value, :number_format)))
      assert_equal(expected[0] - 1462, cell.call(given, date1904: true).value)
      assert_equal(["d/m/yyyy", expected[0]], cell.call(given, number_format: "d/m/yyyy").then { |formatted| [formatted.number_format, formatted.value] })
      result = cell.call(elements::Formula.new(expression: "A2", cached_value: given))
      assert_equal([expected[0], expected[0]], [result.value, result.formula.cached_value])
      moved = result.with(date1904: true)
      assert_equal([expected[0] - 1462] * 2, [moved.value, moved.formula.cached_value])
    end
    # The format of a date goes with the date, and one that was given stays.
    assert_equal([5, nil], cell.call(day).with(value: 5).then { |changed| [changed.value, changed.number_format] })
    assert_equal([5, "d/m/yyyy"], cell.call(day, number_format: "d/m/yyyy").with(value: 5).then { |changed| [changed.value, changed.number_format] })
    assert_equal([46_024.5, "yyyy-mm-dd hh:mm:ss"], cell.call(day).with(value: noon).then { |changed| [changed.value, changed.number_format] })
    # "General" is no format for a date, and comes back with another value.
    general = cell.call(1, number_format: "General", style_index: 3).with(value: day)
    assert_equal([day, "2026-01-02", "yyyy-mm-dd"], [general.typed_value, general.formatted_value, general.number_format])
    assert_equal([5, "General"], general.with(value: 5).then { |changed| [changed.value, changed.number_format] })
    assert_equal([general] * 3, [nil, "General", "yyyy-mm-dd"].map { |format| general.with(number_format: format) })
    assert_equal(cell.call(day), cell.call(day).with(number_format: nil))
    assert_raise(ArgumentError) { general.with(number_format: "0.00") }
    assert_equal([false, true, nil], [cell.call(day), cell.call(day, date1904: true), cell.call(1)].map { |made| made.to_h[:date1904] })
    # A Date with a part of a day is the day, as in a row of a builder.
    part = day + Rational(1, 4)
    built = Xlsxrb.build { |w| w.sheet("S") { |s| s.row([part]) } }.sheet("S")["A1"]
    assert_equal([built.value] * 3, [46_024, cell.call(part).value, cell.call(1).with(value: part).value])
    # A date that no file has stays, for errors to report.
    old = cell.call(Date.new(1800, 1, 1))
    assert_equal(Date.new(1800, 1, 1), old.value)
    book = elements::Workbook.new(sheets: [elements::Worksheet.new(name: "S", rows: [elements::Row.new(index: 0, cells: [old])])])
    assert_equal(["Date is before the 1900 date system epoch (1899-12-31)"], book.errors.map(&:message))
  end

  test "a workbook writes the dates that its cells are given with a date format in its date system" do
    elements = Xlsxrb::Elements
    given = [Date.new(2026, 1, 2), Time.utc(2026, 1, 2, 12), elements::Formula.new(expression: "TODAY()", cached_value: Date.new(2026, 1, 3))]
    [[false, 0], [true, 1462]].each do |date1904, days|
      cells = given.each_with_index.map { |value, index| elements::Cell.new(row_index: 0, column_index: index, value: value) }
      cells << elements::Cell.new(row_index: 0, column_index: 3, value: given[0], number_format: "d/m/yyyy")
      cells << elements::Cell.new(row_index: 0, column_index: 4, value: 46_024, number_format: "0.00")
      book = elements::Workbook.new(date1904: date1904, sheets: [elements::Worksheet.new(name: "S", rows: [elements::Row.new(index: 0, cells: cells)])])
      read = Xlsxrb.load(StringIO.new(Xlsxrb.write(book))).sheet(0).rows[0].cells
      assert_equal([46_024 - days, 46_024.5 - days, 46_025 - days, 46_024 - days, 46_024], read.map(&:value))
      assert_equal(["yyyy-mm-dd", "yyyy-mm-dd hh:mm:ss", "yyyy-mm-dd", "d/m/yyyy", nil], read.map { |cell| cell.number_format unless cell.number_format == "General" })
      assert_equal([given[0], given[1], Date.new(2026, 1, 3), given[0]], read.first(4).map(&:typed_value))
    end
  end

  test "a date of a cell that says its date system is the same day in a workbook of the other one" do
    elements = Xlsxrb::Elements
    cell = ->(value, **opts) { elements::Cell.new(row_index: 0, column_index: 0, value: value, **opts) }
    write = lambda do |date1904, made|
      Xlsxrb.write(elements::Workbook.new(date1904: date1904, sheets: [elements::Worksheet.new(name: "S", rows: [elements::Row.new(index: 0, cells: [made])])]))
    end
    read = ->(date1904, made) { Xlsxrb.load(StringIO.new(write.call(date1904, made))).sheet(0)["A1"] }
    day = Date.new(2026, 1, 2)
    noon = Time.utc(2026, 1, 2, 12)
    [day, noon].product([false, true], [false, true]).each do |given, from, to|
      copy = elements::Cell.new(**cell.call(given, date1904: from).to_h)
      assert_equal(given, read.call(to, copy).typed_value, [given, from, to].inspect)
    end
    formula = elements::Formula.new(expression: "TODAY()", cached_value: 46_024)
    assert_equal([44_562, 44_562], read.call(true, cell.call(formula, number_format: "yyyy-mm-dd", date1904: false)).then { |made| [made.value, made.formula.cached_value] })
    # A number without a date system is that of the workbook, and neither a duration nor a time is a day.
    assert_equal(46_024, read.call(true, cell.call(46_024, number_format: "yyyy-mm-dd")).value)
    { "[h]:mm" => 1.5, "yyyy-mm-dd" => 0.5, "0.00" => 46_024, nil => 46_024 }.each { |format, value| assert_equal(value, read.call(true, cell.call(value, number_format: format, date1904: false)).value, format) }
    assert_equal([0, 1463], [read.call(true, cell.call(1462, number_format: "yyyy-mm-dd", date1904: false)), read.call(false, cell.call(1, number_format: "yyyy-mm-dd", date1904: true))].map(&:value))
    assert_raise(ArgumentError.new("Date is before the 1904 date system epoch (1904-01-01)")) { write.call(true, cell.call(1461, number_format: "yyyy-mm-dd", date1904: false)) }
  end
end

# Parses five ECMA-376 schema files. It is kept out of ElementsTest and covers
# only the classes whose methods it calls (Elements::Enums, and StrictKeywords
# through the PivotTable constructor), so mutant does not run it for
# mutations of the other Elements classes.
class ElementsEnumsXsdTest < Test::Unit::TestCase
  cover Xlsxrb::Elements::Enums
  cover Xlsxrb::Elements::PivotTable
  cover Xlsxrb::Elements::StrictKeywords

  test "Elements::Enums matches ECMA-376 XSD enumerations and supports bidirectional normalization" do
    require "rexml/document"

    xsd_root = File.expand_path("../fixtures/xsd", __dir__)
    sml = REXML::Document.new(File.read(File.join(xsd_root, "sml.xsd"), encoding: Encoding::UTF_8))
    shared = REXML::Document.new(File.read(File.join(xsd_root, "shared-commonSimpleTypes.xsd"), encoding: Encoding::UTF_8))
    dml_main = REXML::Document.new(File.read(File.join(xsd_root, "dml-main.xsd"), encoding: Encoding::UTF_8))
    dml_draw = REXML::Document.new(File.read(File.join(xsd_root, "dml-spreadsheetDrawing.xsd"), encoding: Encoding::UTF_8))
    dml_chart = REXML::Document.new(File.read(File.join(xsd_root, "dml-chart.xsd"), encoding: Encoding::UTF_8))

    # Indexes each schema's enumeration values by the named simple type that
    # contains them, in one walk per document. This gives the same values as an
    # XPath query `//xsd:simpleType[@name='...']//xsd:enumeration` per type, but
    # those queries each scan the whole document and took most of this test's
    # run time, which mutant spends again for every mutation it selects the
    # test for.
    xsd_ns = "http://www.w3.org/2001/XMLSchema"
    enum_indexes = Hash.new do |indexes, doc|
      index = {}
      walk = lambda do |element, type_names|
        if element.namespace == xsd_ns
          type_names = [*type_names, element.attributes["name"]] if element.name == "simpleType" && element.attributes["name"]
          type_names.each { |name| (index[name] ||= []) << element.attributes["value"] } if element.name == "enumeration"
        end
        element.each_element { |child| walk.call(child, type_names) }
      end
      walk.call(doc.root, [])
      indexes[doc] = index
    end
    enum_values = lambda do |doc, st_name|
      enum_indexes[doc].fetch(st_name, [])
    end

    {
      sheet_state: [sml, "ST_SheetState"],
      formula_type: [sml, "ST_CellFormulaType"],
      orientation: [sml, "ST_Orientation"],
      page_order: [sml, "ST_PageOrder"],
      cell_comments: [sml, "ST_CellComments"],
      cell_errors: [sml, "ST_PrintError"],
      pane_state: [sml, "ST_PaneState"],
      pane: [sml, "ST_Pane"],
      sheet_view_type: [sml, "ST_SheetViewType"],
      update_links: [sml, "ST_UpdateLinks"],
      data_validation_type: [sml, "ST_DataValidationType"],
      data_validation_operator: [sml, "ST_DataValidationOperator"],
      data_validation_error_style: [sml, "ST_DataValidationErrorStyle"],
      data_validation_ime_mode: [sml, "ST_DataValidationImeMode"],
      cf_type: [sml, "ST_CfType"],
      cf_operator: [sml, "ST_ConditionalFormattingOperator"],
      cf_time_period: [sml, "ST_TimePeriod"],
      cf_icon_set: [sml, "ST_IconSetType"],
      underline: [sml, "ST_UnderlineValues"],
      vertical_align_run: [shared, "ST_VerticalAlignRun"],
      font_scheme: [sml, "ST_FontScheme"],
      pattern_type: [sml, "ST_PatternType"],
      gradient_type: [sml, "ST_GradientType"],
      border_style: [sml, "ST_BorderStyle"],
      horizontal_alignment: [sml, "ST_HorizontalAlignment"],
      vertical_alignment: [sml, "ST_VerticalAlignment"],
      totals_row_function: [sml, "ST_TotalsRowFunction"],
      data_consolidate_function: [sml, "ST_DataConsolidateFunction"],
      sort_method: [sml, "ST_SortMethod"],
      phonetic_type: [sml, "ST_PhoneticType"],
      phonetic_alignment: [sml, "ST_PhoneticAlignment"],
      edit_as: [dml_draw, "ST_EditAs"],
      chart_legend_position: [dml_chart, "ST_LegendPos"],
      chart_bar_direction: [dml_chart, "ST_BarDir"],
      chart_axis_position: [dml_chart, "ST_AxPos"],
      chart_label_alignment: [dml_chart, "ST_LblAlgn"],
      chart_data_label_position: [dml_chart, "ST_DLblPos"],
      chart_size_represents: [dml_chart, "ST_SizeRepresents"],
      chart_axis_orientation: [dml_chart, "ST_Orientation"],
      chart_axis_crosses: [dml_chart, "ST_Crosses"],
      chart_axis_cross_between: [dml_chart, "ST_CrossBetween"],
      chart_tick_mark: [dml_chart, "ST_TickMark"],
      chart_tick_label_position: [dml_chart, "ST_TickLblPos"],
      chart_time_unit: [dml_chart, "ST_TimeUnit"],
      chart_built_in_unit: [dml_chart, "ST_BuiltInUnit"],
      chart_display_blanks_as: [dml_chart, "ST_DispBlanksAs"],
      chart_scatter_style: [dml_chart, "ST_ScatterStyle"],
      chart_radar_style: [dml_chart, "ST_RadarStyle"],
      chart_bar_shape: [dml_chart, "ST_Shape"],
      chart_of_pie_type: [dml_chart, "ST_OfPieType"],
      chart_split_type: [dml_chart, "ST_SplitType"],
      chart_marker_style: [dml_chart, "ST_MarkerStyle"],
      chart_trendline_type: [dml_chart, "ST_TrendlineType"],
      chart_error_direction: [dml_chart, "ST_ErrDir"],
      chart_error_bar_type: [dml_chart, "ST_ErrBarType"],
      chart_error_value_type: [dml_chart, "ST_ErrValType"],
      chart_layout_target: [dml_chart, "ST_LayoutTarget"],
      chart_layout_mode: [dml_chart, "ST_LayoutMode"],
      shape_preset: [dml_main, "ST_ShapeType"]
    }.each do |category, (doc, st_name)|
      expected = enum_values.call(doc, st_name).sort
      actual = Xlsxrb::Elements::Enums.xml_values_for(category).sort
      assert_equal(expected, actual, "Mismatch between XSD #{st_name} and Elements::Enums[:#{category}]")
    end

    # Known values round-trip cleanly between XML and canonical snake_case Symbols
    assert_equal(:very_hidden, Xlsxrb::Elements::Enums.from_xml(:sheet_state, "veryHidden"))
    assert_equal(:very_hidden, Xlsxrb::Elements::Enums.from_xml(:sheet_state, :veryHidden))
    assert_equal(:very_hidden, Xlsxrb::Elements::Enums.from_xml(:sheet_state, :very_hidden))
    assert_equal("veryHidden", Xlsxrb::Elements::Enums.to_xml(:sheet_state, :very_hidden))

    # Unknown external XML data_consolidate_function values stay String for round-trip fidelity
    assert_equal(:count_numbers, Xlsxrb::Elements::Enums.from_xml(:data_consolidate_function, "countNums"))
    assert_equal("vendorAgg", Xlsxrb::Elements::Enums.from_xml(:data_consolidate_function, "vendorAgg"))
    assert_equal("vendorAgg", Xlsxrb::Elements::Enums.to_xml(:data_consolidate_function, "vendorAgg"))
    pt_unknown = Xlsxrb::Elements::PivotTable.new(
      name: "P",
      data_fields: [{ name: "Custom", field: 0, subtotal: "vendorAgg" }]
    )
    assert_equal("vendorAgg", pt_unknown.data_fields.first.subtotal)

    # Chart type alias :column maps to "barChart", while "barChart" parses back to :bar
    assert_equal("barChart", Xlsxrb::Elements::Enums.to_xml(:chart_type, :column))
    assert_equal("barChart", Xlsxrb::Elements::Enums.to_xml(:chart_type, :bar))
    assert_equal(:bar, Xlsxrb::Elements::Enums.from_xml(:chart_type, "barChart"))
    assert_equal(:column, Xlsxrb::Elements::Enums.from_xml(:chart_type, :column))

    # Unknown external XML Strings stay Strings (preserving round-trip without dynamic Symbol registration)
    assert_equal("customFuturePreset", Xlsxrb::Elements::Enums.from_xml(:shape_preset, "customFuturePreset"))
    assert_equal("customFuturePreset", Xlsxrb::Elements::Enums.to_xml(:shape_preset, "customFuturePreset"))
    assert_nil(Xlsxrb::Elements::Enums.from_xml(:shape_preset, nil))
    assert_nil(Xlsxrb::Elements::Enums.to_xml(:shape_preset, nil))
    assert_includes(Xlsxrb::Elements::Enums.symbols_for(:header_footer_position), :left_header)

    # Strict input validation rejects Strings, camelCase Symbols, and typos with hints
    assert_nil(Xlsxrb::Elements::Enums.normalize_input!(:orientation, nil))
    assert_equal(:landscape, Xlsxrb::Elements::Enums.normalize_input!(:orientation, :landscape))

    err_str = assert_raises(ArgumentError) { Xlsxrb::Elements::Enums.normalize_input!(:orientation, "landscape") }
    assert_includes(err_str.message, "did you mean :landscape?")

    err_camel = assert_raises(ArgumentError) { Xlsxrb::Elements::Enums.normalize_input!(:cf_operator, :greaterThan) }
    assert_includes(err_camel.message, "did you mean :greater_than?")

    err_xml_str = assert_raises(ArgumentError) { Xlsxrb::Elements::Enums.normalize_input!(:shape_preset, "roundRect") }
    assert_includes(err_xml_str.message, "did you mean :round_rect?")
    assert_includes(err_xml_str.message, "187 values")

    err_typo = assert_raises(ArgumentError) { Xlsxrb::Elements::Enums.normalize_input!(:orientation, :landscpe) }
    assert_includes(err_typo.message, "did you mean :landscape?")

    err_camel_str = assert_raises(ArgumentError) { Xlsxrb::Elements::Enums.normalize_input!(:cf_operator, "greaterThan") }
    assert_includes(err_camel_str.message, "did you mean :greater_than?")

    err_no_match = assert_raises(ArgumentError) do
      Xlsxrb::Elements::Enums.normalize_input!(:orientation, 123, name: :page_orientation)
    end
    assert_includes(err_no_match.message, "Invalid page_orientation: 123")
    refute_includes(err_no_match.message, "did you mean")

    assert_true(Ractor.shareable?(Xlsxrb::Elements::Enums)) unless defined?(RBS::Test)
  end
end
