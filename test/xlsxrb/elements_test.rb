# frozen_string_literal: true

require "test_helper"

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
  cover Xlsxrb::Elements::Comment
  cover Xlsxrb::Elements::FilterColumn
  # The classes below have no other test class covering them. Without a cover
  # here, mutant would select tests for them at the Xlsxrb::Elements namespace
  # level: every test class that covers any Elements class, so a cover added
  # elsewhere for one class would also run for all of these.
  cover Xlsxrb::Elements::Alignment
  cover Xlsxrb::Elements::AppProperties
  cover Xlsxrb::Elements::AttributeTypes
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
  cover Xlsxrb::Elements::ConditionalFormat
  cover Xlsxrb::Elements::CoreProperties
  cover Xlsxrb::Elements::CustomProperty
  cover Xlsxrb::Elements::DataValidation
  cover Xlsxrb::Elements::DefinedName
  cover Xlsxrb::Elements::DimensionBounds
  cover Xlsxrb::Elements::DifferentialFormat
  cover Xlsxrb::Elements::DrawingAutofit
  cover Xlsxrb::Elements::DrawingBlur
  cover Xlsxrb::Elements::DrawingBullet
  cover Xlsxrb::Elements::DrawingColor
  cover Xlsxrb::Elements::DrawingEffects
  cover Xlsxrb::Elements::DrawingFill
  cover Xlsxrb::Elements::DrawingFont
  cover Xlsxrb::Elements::DrawingGlow
  cover Xlsxrb::Elements::DrawingGradient
  cover Xlsxrb::Elements::DrawingInnerShadow
  cover Xlsxrb::Elements::DrawingInsets
  cover Xlsxrb::Elements::DrawingLine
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
  cover Xlsxrb::Elements::DrawingUnits
  cover Xlsxrb::Elements::Enums
  cover Xlsxrb::Elements::Fill
  cover Xlsxrb::Elements::Font
  cover Xlsxrb::Elements::FreezePane
  cover Xlsxrb::Elements::HeaderFooter
  cover Xlsxrb::Elements::HeaderFooterImage
  cover Xlsxrb::Elements::Hyperlink
  cover Xlsxrb::Elements::IgnoredError
  cover Xlsxrb::Elements::MetadataRecord
  cover Xlsxrb::Elements::NumberFormat
  cover Xlsxrb::Elements::PageBreak
  cover Xlsxrb::Elements::PageMargins
  cover Xlsxrb::Elements::PageSetup
  cover Xlsxrb::Elements::PhoneticProperties
  cover Xlsxrb::Elements::PrintOptions
  cover Xlsxrb::Elements::PrintTitles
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
    padded = without_warnings { elements::Worksheet.new(name: "S", rows: [make.call(elements::Row, 0, [2, "c"])], pad_empty_cells: true) }
    assert_equal(["c"], padded.cells.map(&:value))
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
    assert_equal(Time.parse("2025-12-31 15:00:00"), Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "2025-12-31 15:00:00").to_time)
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

    # Time
    time_val = Time.utc(2026, 1, 1, 12, 0, 0)
    assert_equal(1_767_268_800, make.call(time_val).to_i)
    assert_equal(1_767_268_800.0, make.call(time_val).to_f)
    assert_equal(Date.new(2026, 1, 1), make.call(time_val).to_date)
    assert_equal(time_val, make.call(time_val).to_time)

    # Date (to_time yields UTC midnight)
    date_val = Date.new(2026, 1, 1)
    assert_equal(0, make.call(date_val).to_i)
    assert_equal(0.0, make.call(date_val).to_f)
    assert_equal(date_val, make.call(date_val).to_date)
    converted_time = make.call(date_val).to_time
    assert_equal(Time.utc(2026, 1, 1), converted_time)
    assert_true(converted_time.utc?)

    # DateTime subclass falls through to #to_time
    dt_val = DateTime.new(2026, 1, 1, 9, 30, 0, "+09:00")
    assert_equal(dt_val.to_time, make.call(dt_val).to_time)

    # RichText (A1: plain text conversion)
    rt_num = Xlsxrb.rich_text("42.5")
    assert_equal(42, make.call(rt_num).to_i)
    assert_equal(42.5, make.call(rt_num).to_f)
    assert_equal("42.5", make.call(rt_num).to_s)
    rt_date = Xlsxrb.rich_text("2026-01-01")
    assert_equal(Date.new(2026, 1, 1), make.call(rt_date).to_date)
    assert_equal(Time.parse("2026-01-01"), make.call(rt_date).to_time)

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

    # pattern matching (deconstruct & deconstruct_keys)
    assert_equal([1, 1, 10, Xlsxrb::Elements::Formula.new(expression: "A1"), 1, {}, [], nil, nil, nil, nil, []], c1.deconstruct)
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

    cell_str = cell_no_link.with(hyperlink: "https://ruby-lang.org")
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

    cell_str = cell_no_comment.with(comment: "Inline note")
    assert_true(cell_str.comment?)
    assert_equal("Inline note", cell_str.comment_text)

    assert_false(Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, comment: "").comment?)
    assert_false(Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, comment: {}).comment?)
    assert_nil(Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, comment: "").comment_text)
  end

  test "worksheet hyperlinks and hyperlink coordinate lookup" do
    links = { "A1" => { url: "https://example.com" }, "B2" => { location: "Sheet2!A1" } }
    ws = Xlsxrb::Elements::Worksheet.new(name: "Sheet1", hyperlinks: links)

    wrapped_links = links.transform_values { |h| Xlsxrb::Elements::Hyperlink.new(**h) }
    assert_equal(wrapped_links, ws.hyperlinks)
    assert_equal("https://example.com", ws.hyperlink("A1").url)
    assert_equal("https://example.com", ws.hyperlink("a1").url)
    assert_equal("https://example.com", ws.hyperlink(:A1).url)
    assert_equal("https://example.com", ws.hyperlink(0, 0).url)
    assert_equal("https://example.com", ws.hyperlink(nil, 0).url)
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
    assert_equal("Hello", ws.comment(nil, 0).text)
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
    assert_equal(%w[XFE ZZZ], without_warnings { [Xlsxrb.column_letter(16_384), Xlsxrb.column_letter(18_277)] })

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
    assert_equal("Column index must be >= 0, got -1", err_neg_str.message)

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
    assert_equal([], Xlsxrb::Elements::Column.validate(0))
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

    cf_rule = [{ sqref: "A1:A10", type: "cellIs", operator: "greaterThan", formulas: ["100"] }]
    dv_rule = [{ sqref: "B1:B10", type: "whole", operator: "between", formula1: "1", formula2: "10" }]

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
    new_cf = [{ sqref: "C1:C10", type: "containsText" }]
    wrapped_new_cf = new_cf.map { |r| Xlsxrb::Elements::ConditionalFormat.new(**r) }
    ws_updated = ws_with_rules.with(conditional_formats: new_cf)
    assert_equal(wrapped_new_cf, ws_updated.conditional_formats)
    assert_equal(wrapped_dv, ws_updated.data_validations)

    new_dv = [{ sqref: "D1:D10", type: "list", formula1: '"A,B,C"' }]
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
    assert_equal("A1:E10", ws.auto_filter)

    ws_empty = Xlsxrb::Elements::Worksheet.new(name: "EmptySheet")
    assert_equal([], ws_empty.merged_cells)
    assert_nil(ws_empty.auto_filter)

    # with
    ws_updated = ws_empty.with(merged_cells: ["C1:D3"], auto_filter: "B2:F20")
    assert_equal(["C1:D3"], ws_updated.merged_cells)
    assert_equal("B2:F20", ws_updated.auto_filter)

    # deconstruct_keys
    keys = ws.deconstruct_keys(nil)
    assert_equal(["A1:B2"], keys[:merged_cells])
    assert_equal("A1:E10", keys[:auto_filter])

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
    page_setup = { orientation: "landscape" }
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
      workbook_view: { tab_ratio: 500 }, calc_properties: { full_calc_on_load: true }, core_properties: { title: "T" },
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

    wrapped_dns = dns.map { |d| Xlsxrb::Elements::DefinedName.new(**d) }
    assert_equal(wrapped_dns, wb.defined_names)
    assert_equal("Summary!$B$10", wb.defined_name("TotalRevenue").value)
    assert_nil(wb.defined_name("NonExistent"))

    # Sheet-specific lookup
    assert_equal("Details!$A$1", wb.defined_name("LocalRate", scope: "Details").value)
    assert_equal("Details!$A$1", wb.defined_name("LocalRate", scope: 1).value)
    assert_nil(wb.defined_name("LocalRate", scope: "Summary"))

    # Fallback to unmapped_data if defined_names not passed explicitly
    wb_unmapped = Xlsxrb::Elements::Workbook.new(sheets: [ws1], unmapped_data: { defined_names: dns })
    assert_equal(wrapped_dns, wb_unmapped.defined_names)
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
    assert_equal({ url: "https://example.com", display: nil, tooltip: "Tip", location: nil }, hl.deconstruct_keys(nil))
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

  test "inspect of a workbook, worksheet, row, and cell is a one-line summary" do
    elements = Xlsxrb::Elements
    formula = elements::Formula.new(expression: "A1*2")
    plain = elements::Cell.new(row_index: 0, column_index: 0, value: 1)
    full = elements::Cell.new(row_index: 0, column_index: 2, value: 2, formula: formula, style_index: 3, number_format: "0.00")
    named = without_warnings { elements::Cell.new(row_index: 0, column_index: 3, value: "x", style: "bold") }
    invalid = elements::Cell.new(row_index: -1, column_index: 0)
    assert_equal("#<Xlsxrb::Elements::Cell row_index=0, column_index=0, value=1>", plain.inspect)
    assert_equal('#<Xlsxrb::Elements::Cell row_index=0, column_index=2, value=2, formula="A1*2", style_index=3, number_format="0.00">', full.inspect)
    assert_equal('#<Xlsxrb::Elements::Cell row_index=0, column_index=3, value="x", style="bold">', named.inspect)
    assert_equal(
      '#<Xlsxrb::Elements::Cell row_index=-1, column_index=0, value=nil, errors=["row_index must be a non-negative Integer (got -1)"]>',
      invalid.inspect
    )

    row = elements::Row.new(index: 0, cells: [plain, full, named])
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

  test "Worksheet keeps the row iteration options until 0.4.0 and warns where they are given or asked for" do
    omit "Passes values the signatures do not allow, and compares the line a warning names, which RBS runtime checks change" if defined?(RBS::Test)

    worksheet = Xlsxrb::Elements::Worksheet
    options = %i[trim_empty_rows pad_empty_rows pad_empty_cells]
    attributes = "[Xlsxrb DEPRECATION] Elements::Worksheet stops keeping trim_empty_rows, pad_empty_rows, and pad_empty_cells in 0.4.0, " \
                 "where passing them to new or with raises ArgumentError; pass them to each, each_row, each_cell, or each_row_values.\n"
    here = "#{__FILE__}:"
    kept = ->(sheet) { sheet.to_h.values_at(*options) }

    plain = nil
    assert_equal("", capture_warnings { plain = worksheet.new(name: "S", trim_empty_rows: false, pad_empty_rows: nil) })
    assert_equal([false, false, false], kept.call(plain))

    options.each_with_index do |name, position|
      expected = Array.new(3) { |index| index == position }
      [true, 1].each do |value|
        sheet = nil
        line = __LINE__ + 1
        warnings = capture_warnings { sheet = worksheet.new(name: "S", name => value) }
        assert_equal("#{here}#{line}: warning: #{attributes}", warnings, name.inspect)
        assert_equal(expected, kept.call(sheet))
      end

      sheet = nil
      line = __LINE__ + 1
      warnings = capture_warnings { sheet = plain.with(name => true) }
      assert_equal("#{here}#{line}: warning: #{attributes}", warnings, name.inspect)
      assert_equal(expected, kept.call(sheet))
      # A copy that changes something else keeps the options and says nothing.
      renamed = nil
      assert_equal("", capture_warnings { renamed = sheet.with(name: "T") })
      assert_equal(["T", *expected], [renamed.name, *kept.call(renamed)])
      # The key is what goes away, so a false value warns too.
      assert_equal("#{here}#{__LINE__}: warning: #{attributes}", capture_warnings { renamed = sheet.with(name => false) })
      assert_equal([false, false, false], kept.call(renamed))

      asked = nil
      line = __LINE__ + 1
      warnings = capture_warnings { asked = [sheet.public_send(:"#{name}?"), plain.public_send(:"#{name}?")] }
      message = "[Xlsxrb DEPRECATION] Elements::Worksheet##{name}? is deprecated and will be removed in 0.4.0; pass #{name}: to each, each_row, each_cell, or each_row_values.\n"
      assert_equal("#{here}#{line}: warning: #{message}" * 2, warnings)
      assert_equal([true, false], asked)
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
      from_column_offset: 12_700,
      from_row_offset: 25_400,
      to_column_offset: 38_100,
      to_row_offset: 50_800,
      description: "Company logo",
      title: "Logo Title",
      hidden: true,
      macro: "OnLogoClick",
      no_change_aspect: true,
      no_crop: true,
      line_color: { scheme: "accent1" },
      line_width: 25_400,
      rotation: 5_400_000,
      src_rect: { top: 10_000, bottom: 20_000, left: 5_000, right: 15_000 },
      alpha_mod_fix: 75_000,
      edit_as: :two_cell,
      locks_with_sheet: false,
      prints_with_sheet: false,
      published: true
    )

    assert_equal(12_700, direct.from_column_offset)
    assert_equal(25_400, direct.from_row_offset)
    assert_equal(38_100, direct.to_column_offset)
    assert_equal(50_800, direct.to_row_offset)
    assert_equal("Company logo", direct.description)
    assert_equal("Logo Title", direct.title)
    assert_true(direct.hidden?)
    assert_equal("OnLogoClick", direct.macro)
    assert_true(direct.no_change_aspect?)
    assert_true(direct.no_crop?)
    assert_equal({ scheme: "accent1" }, held(direct, :line_color))
    assert_true(held(direct, :line_color).frozen?)
    assert_equal(25_400, held(direct, :line_width))
    assert_equal(5_400_000, direct.rotation)
    assert_equal(Xlsxrb::Elements::SourceRect.new(top: 10_000, bottom: 20_000, left: 5_000, right: 15_000), held(direct, :src_rect))
    assert_equal(75_000, held(direct, :alpha_mod_fix))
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
      from_column_offset: 12_700,
      from_row_offset: 25_400,
      to_column_offset: 38_100,
      to_row_offset: 50_800,
      name: "Logo",
      description: "Company logo",
      title: "Logo Title",
      hidden: true,
      macro: "OnLogoClick",
      no_change_aspect: true,
      no_crop: true,
      line_color: "FF3366",
      line_width: 25_400,
      rotation: 5_400_000,
      src_rect: { top: 10_000, bottom: 20_000, left: 5_000, right: 15_000 },
      alpha_mod_fix: 75_000,
      edit_as: :two_cell,
      locks_with_sheet: false,
      prints_with_sheet: false,
      published: true
    }

    # The keywords an image holds, which warn where image takes them.
    build_bytes = without_warnings do
      Xlsxrb.write(Xlsxrb.build do |wb|
        wb.sheet("Images") { |s| s.image(png_bytes, **image_opts) }
      end)
    end
    stream_bytes = without_warnings do
      Xlsxrb.write do |wb|
        wb.sheet("Images") { |s| s.image(png_bytes, **image_opts) }
      end
    end

    [build_bytes, stream_bytes].each do |initial_bytes|
      wb1 = Xlsxrb.load(StringIO.new(initial_bytes))
      resaved_bytes = Xlsxrb.write(wb1)
      wb2 = Xlsxrb.load(StringIO.new(resaved_bytes))

      [wb1.sheet(0).images.first, wb2.sheet(0).images.first].each do |loaded|
        assert_equal({}, loaded.unmapped_data)
        assert_equal(12_700, loaded.from_column_offset)
        assert_equal(25_400, loaded.from_row_offset)
        assert_equal(38_100, loaded.to_column_offset)
        assert_equal(50_800, loaded.to_row_offset)
        assert_equal("Company logo", loaded.description)
        assert_equal("Logo Title", loaded.title)
        assert_true(loaded.hidden?)
        assert_equal("OnLogoClick", loaded.macro)
        assert_true(loaded.no_change_aspect?)
        assert_true(loaded.no_crop?)
        assert_equal("FF3366", held(loaded, :line_color))
        assert_equal(25_400, held(loaded, :line_width))
        assert_equal(5_400_000, loaded.rotation)
        assert_equal(Xlsxrb::Elements::SourceRect.new(top: 10_000, bottom: 20_000, left: 5_000, right: 15_000), held(loaded, :src_rect))
        assert_equal(75_000, held(loaded, :alpha_mod_fix))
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
    sgs = [{ type: "line", sparklines: [{ formula: "A1:E1", sqref: "F1" }] }]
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
    new_sgs = [{ type: "column", sparklines: [{ formula: "A2:E2", sqref: "F2" }] }]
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

  test "cell threaded_comments accessors, fast_create, equality, with, and deconstruct" do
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

    with_cell = empty_cell.with(threaded_comments: [tc1])
    assert_equal([wrapped_tc.first], with_cell.threaded_comments)
    assert_equal(wrapped_tc.first, with_cell.threaded_comment)

    assert_equal([0, 0, 42, nil, nil, {}, [], nil, nil, nil, nil, wrapped_tc], cell.deconstruct)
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

  test "pivot_table initialization with normalized fields, attributes, and options catch-all" do
    # Defaults
    pt1 = Xlsxrb::Elements::PivotTable.new(name: "Pivot1", ref: "A1:D10")
    assert_equal("Pivot1", pt1.name)
    assert_equal("A1:D10", pt1.destination)
    assert_nil(pt1.source_ref)
    assert_nil(pt1.row_fields)
    assert_equal([], pt1.column_fields)
    assert_nil(pt1.data_fields)
    assert_nil(pt1.page_fields)
    assert_nil(pt1.data_caption)
    assert_nil(pt1.page_wrap)
    assert_true(pt1.column_grand_totals?)
    assert_true(pt1.row_grand_totals?)
    assert_false(pt1.show_row_headers?)
    assert_false(pt1.show_column_headers?)
    assert_false(pt1.show_row_stripes?)
    assert_false(pt1.show_column_stripes?)
    assert_nil(pt1.cache)
    assert_nil(options_of(pt1))

    # Full attributes and unknown kwargs options
    pt2 = without_warnings do
      Xlsxrb::Elements::PivotTable.new(
        name: "Pivot2",
        ref: "B2:E20",
        source_ref: "Source!A1:Z100",
        row_fields: [0],
        column_fields: [1],
        data_fields: [{ name: "Sales", field: 2, subtotal: :sum }],
        page_fields: ["Department"],
        data_caption: "Data",
        page_wrap: 2,
        column_grand_totals: true,
        row_grand_totals: false,
        show_row_headers: true,
        show_column_headers: false,
        show_row_stripes: true,
        show_column_stripes: false,
        cache: { cache_id: 1, source_ref: "Source!A1:Z100" },
        options: { pre_opt: 42 },
        custom_flag: true
      )
    end
    assert_equal("Pivot2", pt2.name)
    assert_equal("B2:E20", pt2.destination)
    assert_equal("Source!A1:Z100", pt2.source_ref)
    assert_equal([0], pt2.row_fields)
    assert_equal([1], pt2.column_fields)
    assert_equal([Xlsxrb::Elements::PivotDataField.new(name: "Sales", field: 2, subtotal: :sum)], pt2.data_fields)
    assert_equal(["Department"], pt2.page_fields)
    assert_equal("Data", pt2.data_caption)
    assert_equal(2, pt2.page_wrap)
    assert_true(pt2.column_grand_totals?)
    assert_false(pt2.row_grand_totals?)
    assert_true(pt2.show_row_headers?)
    assert_false(pt2.show_column_headers?)
    assert_true(pt2.show_row_stripes?)
    assert_false(pt2.show_column_stripes?)
    assert_equal({ cache_id: 1, source_ref: "Source!A1:Z100" }, pt2.cache)
    assert_equal({ pre_opt: 42, custom_flag: true }, options_of(pt2))
    assert_true(options_of(pt2).frozen?)

    # options unrolls into top-level Hash in to_h
    h = pt2.to_h
    assert_equal(true, h[:custom_flag])
    assert_equal(42, h[:pre_opt])
    assert_nil(h[:options])
  end

  # --- PageMargins ---

  test "page_margins holds a margin given as an Integer as the Float a file gives for it" do
    margins = Xlsxrb::Elements::PageMargins.new(left: 1, right: 2, top: 3, bottom: 4, header: 5, footer: 6)
    assert_equal({ left: 1.0, right: 2.0, top: 3.0, bottom: 4.0, header: 5.0, footer: 6.0 }, margins.to_h)
    assert_equal([Float] * 6, margins.to_h.values.map(&:class))
    assert_true(margins.eql?(Xlsxrb::Elements::PageMargins.new(left: 1.0, right: 2.0, top: 3.0, bottom: 4.0, header: 5.0, footer: 6.0)))
    assert_equal({ left: 0.7 }, Xlsxrb::Elements::PageMargins.new(left: 0.7).to_h)
    # A value that is not a number is kept, so that Workbook#errors can report it.
    # It is outside the signature, which RBS runtime checks reject first.
    return if defined?(RBS::Test)

    %i[left right top bottom header footer].each { |name| assert_equal("2cm", Xlsxrb::Elements::PageMargins.new(name => "2cm").public_send(name), name) }
  end

  # --- TableColumn ---

  test "table_column initialization and calculated_column_formula" do
    tc1 = Xlsxrb::Elements::TableColumn.new(
      id: 1,
      name: "Total",
      totals_row_function: "sum",
      totals_row_label: "Sum",
      totals_row_formula: "SUM([Total])",
      data_dxf_id: 5,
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
    attributes = { unique_name: "u1", header_row_dxf_id: 3, totals_row_dxf_id: 4, header_row_cell_style: "Heading 1", totals_row_cell_style: "Total" }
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

    # created: is taken in the place of created_at:, which is the attribute that holds the timestamp.
    klass = Xlsxrb::Elements::ThreadedComment
    tc5 = klass.new(created: "2026-01-01")
    assert_equal("", capture_warnings do
      assert_equal({ created_at: "2026-01-01" }, tc5.to_h.slice(:created, :created_at))
      assert_equal([tc5, tc5.hash], [klass.new(**tc5.to_h), klass.new(created_at: "2026-01-01").hash])
      assert_equal([Time.utc(2026, 1, 2), Time.utc(2026, 1, 3)], [tc5.with(created: "2026-01-02").created, tc5.with(created_at: "2026-01-03").created])
    end)
    [[klass, :new], [tc5, :with]].each do |receiver, method|
      error = assert_raise(ArgumentError) { receiver.public_send(method, created: "2026-01-01", created_at: "2026-01-01") }
      assert_equal("Xlsxrb::Elements::ThreadedComment takes :created or :created_at, not both", error.message)
    end
    assert_deprecated("Elements::ThreadedComment#created_at is deprecated and will be removed in 0.4.0; use created, which returns a Time.") { assert_equal("2026-01-01", tc5.created_at) }
    # created reads what the comment holds as a Time in UTC. A time without a zone is UTC.
    created = ->(held) { Xlsxrb::Elements::ThreadedComment.new(created_at: held).created }
    quiet = capture_warnings do
      {
        "2026-01-01" => Time.utc(2026, 1, 1), "2026-01-01T18:04:05Z" => Time.utc(2026, 1, 1, 18, 4, 5),
        "2019-05-14T16:20:26.52" => Time.utc(2019, 5, 14, 16, 20, Rational(2652, 100)), "2019-05-14T16:20:26" => Time.utc(2019, 5, 14, 16, 20, 26),
        "2026-01-02T03:04:05+09:00" => Time.utc(2026, 1, 1, 18, 4, 5), "2026-01-01T13:04:05-05:00" => Time.utc(2026, 1, 1, 18, 4, 5),
        Time.new(2026, 1, 2, 3, 4, 5, "+09:00") => Time.utc(2026, 1, 1, 18, 4, 5), "2026-01-01T18:04:05.5Z" => Time.utc(2026, 1, 1, 18, 4, Rational(11, 2)),
        nil => nil, "" => nil, "yesterday" => nil, "T12:00:00" => nil, "2026-13-01T00:00:00" => nil, "2026-13-01" => nil, "x2026-01-01" => nil,
        "2026-01-01x" => nil, "2026-01-01T18:04:05Zx" => nil, 45_000 => nil, :now => nil, Date.new(2026, 1, 1) => nil
      }.each do |held, time|
        assert_equal([time, time&.utc?, true], [created.call(held), created.call(held)&.utc?, created.call(held).frozen?], held.inspect)
      end
      comment = Xlsxrb::Elements::ThreadedComment.new(created: "2026-01-01T18:04:05Z", text: "t")
      # A pattern that asks for created gets the Time; one that asks for every attribute gets what to_h holds.
      assert_equal({ created: Time.utc(2026, 1, 1, 18, 4, 5), text: "t" }, comment.deconstruct_keys(%i[created text]))
      assert_true(comment.deconstruct_keys(%i[created]).frozen?)
      assert_equal({ text: "t" }, comment.deconstruct_keys(%i[text]))
      assert_equal({ created_at: "2026-01-01T18:04:05Z" }, comment.deconstruct_keys(%i[created_at]))
      assert_equal([false, "2026-01-01T18:04:05Z"], [comment.deconstruct_keys(nil).key?(:created), comment.deconstruct_keys(nil)[:created_at]])
      assert_equal({ created: nil }, Xlsxrb::Elements::ThreadedComment.new(created: "soon").deconstruct_keys(%i[created]))
      matched = case comment
                in { created: Time => time } then time
                end
      assert_equal(Time.utc(2026, 1, 1, 18, 4, 5), matched)
    end
    assert_equal("", quiet)

    tc6 = Xlsxrb::Elements::ThreadedComment.new(id: "tc_id", text: "Comm", author: "User", parent_id: "pid")
    assert_equal("tc_id", tc6.id)
    assert_equal("Comm", tc6.text)
    assert_equal("User", tc6.author)
    assert_equal("pid", tc6.parent_id)
  end

  # --- Comment ---

  def to_hash_warning(class_name)
    "#{class_name}#to_hash is deprecated and will be removed in 0.4.0; use to_h. Ruby calls to_hash for **object and Hash#merge(object): write **object.to_h."
  end

  test "to_hash of a value object warns where it is called and where Ruby calls it, and to_h does not" do
    font = Xlsxrb::Elements::Font.new(bold: true, name: "Arial")
    link = Xlsxrb::Elements::Hyperlink.new(url: "https://example.com")
    styles = Xlsxrb::Elements::Styles.new({ fonts: [{ name: "Arial" }] })
    font_warning = to_hash_warning("Elements::Font")
    assert_deprecated(font_warning) { assert_equal({ bold: true, name: "Arial" }, font.to_hash) }
    assert_deprecated(to_hash_warning("Elements::Hyperlink")) { assert_equal({ url: "https://example.com" }, link.to_hash) }
    assert_deprecated(to_hash_warning("Elements::Styles")) { assert_equal({ fonts: [{ name: "Arial" }] }, styles.to_hash) }
    assert_same(styles.to_h, without_warnings { styles.to_hash })
    # Ruby calls to_hash to spread an object into keywords and to merge it into a Hash.
    assert_deprecated(font_warning) { assert_equal(font, Xlsxrb::Elements::Font.new(**font)) }
    assert_deprecated(font_warning) { assert_equal({ size: 11, bold: true, name: "Arial" }, { size: 11 }.merge(font)) }
    assert_deprecated(font_warning) { assert_equal({ bold: true, name: "Arial" }, Hash(font)) }

    # The explicit conversion and the rest of a value object do not warn.
    quiet = capture_warnings do
      assert_equal(font, Xlsxrb::Elements::Font.new(**font.to_h))
      assert_equal({ size: 11, bold: true, name: "Arial" }, { size: 11 }.merge(font.to_h))
      assert_equal([false, true, false, true, false], [font.empty?, Xlsxrb::Elements::Font.new.empty?, link.empty?, Xlsxrb::Elements::Hyperlink.new.empty?, styles.empty?])
      assert_equal([font, font.hash, { bold: true }], [font.with, font.with.hash, font.deconstruct_keys([:bold])])
      assert_include(font.inspect, "Arial")
    end
    assert_equal("", quiet)
  end

  test "the library reads a value object as a Hash through to_h" do
    elements = Xlsxrb::Elements
    font = elements::Font.new(bold: true)
    image = elements::Image.new(filename: "a.png", src_rect: elements::SourceRect.new(left: 10))
    sheet = elements::Worksheet.new(name: "S", sheet_properties: { summary_below: false }, sheet_view: { show_grid_lines: false })
    quiet = capture_warnings do
      assert_equal({ text: "x", font: { bold: true } }, elements::RichTextRun.new(text: "x", font: font).to_h)
      assert_equal({ text: "x", font: nil }, elements::RichTextRun.new(text: "x").to_h)
      assert_equal({ left: 10 }, image.to_h[:src_rect])
      assert_equal(elements::OutlineProperties.new(summary_below: false), sheet.outline_properties)
      workbook = elements::Workbook.new(sheets: [sheet], workbook_view: elements::WorkbookView.new(tab_ratio: 500))
      assert_equal([], workbook.errors)
      assert_equal({ ref: "A1", sort_conditions: [{ ref: "A1", descending: true }] }, Xlsxrb::DslHelpers.sort_state_options({ ref: "A1", sort_conditions: [elements::SortCondition.new(ref: "A1", descending: true)] }))
    end
    assert_equal("", quiet)
  end

  test "Column reads its style as style_index, and style warns" do
    column = Xlsxrb::Elements::Column.new(index: 1, style_index: 3)
    assert_deprecated("Elements::Column#style is deprecated and will be removed in 0.4.0; use style_index.") { assert_equal(3, column.style) }
    assert_nil(without_warnings { Xlsxrb::Elements::Column.new(index: 1).style })
    quiet = capture_warnings do
      assert_equal([3, 3, 3], [column.style_index, column.to_h[:style_index], column.deconstruct_keys(nil)[:style_index]])
      assert_equal(column, Xlsxrb::Elements::Column.new(**column.to_h))
      assert_equal([column.hash, 4], [column.with(width: nil).hash, column.with(style_index: 4).style_index])
    end
    assert_equal("", quiet)
  end

  test "Hyperlink knows the reference it is given, and leaves it out of its attributes" do
    klass = Xlsxrb::Elements::Hyperlink
    link = klass.new(url: "https://example.com", ref: "A1")
    assert_equal(["A1", true, nil], [link.ref, link.ref.frozen?, klass.new(url: "https://example.com").ref])
    # In the 0.3 series the reference is not an attribute.
    assert_equal({ url: "https://example.com" }, link.to_h)
    assert_equal([klass.new(url: "https://example.com"), klass.new(url: "https://example.com").hash], [link, link.hash])
    assert_true(link.eql?(klass.new(url: "https://example.com", ref: "B2")))
    assert_equal('#<Xlsxrb::Elements::Hyperlink url="https://example.com", display=nil, tooltip=nil, location=nil>', link.inspect)
    assert_equal([true, false], [klass.new(ref: "A1").empty?, link.empty?])
    assert_equal(["https://example.com", "S!A1", "https://example.com", nil], [link.to_s, klass.new(location: "S!A1").to_s, klass.new(url: "https://example.com", location: "S!A1").to_s, klass.new.to_s])
    # A copy keeps the reference unless it is given another.
    assert_same(link, link.with)
    assert_equal([["A1", "t"], ["B2", "https://example.com"], [nil, "https://example.com"]], [link.with(tooltip: "t"), link.with(ref: "B2"), link.with(ref: nil)].map { |copy| [copy.ref, copy.tooltip || copy.url] })
    # A pattern gets the reference when it asks for it.
    assert_equal({ ref: "A1", url: "https://example.com" }, link.deconstruct_keys(%i[url ref]).sort.to_h)
    assert_true(link.deconstruct_keys(%i[ref]).frozen?)
    assert_equal([{ url: "https://example.com" }, { ref: nil }], [link.deconstruct_keys(%i[url]), klass.new.deconstruct_keys(%i[ref])])
    assert_equal({ url: "https://example.com", display: nil, tooltip: nil, location: nil }, link.deconstruct_keys(nil))
    matched = case link
              in { ref: String => ref, url: } then [ref, url]
              end
    assert_equal(["A1", "https://example.com"], matched)
  end

  test "BackgroundImage and HeaderFooterImage read the name of their file as filename, and path warns" do
    [Xlsxrb::Elements::BackgroundImage, Xlsxrb::Elements::HeaderFooterImage].each do |klass|
      image = klass.new(path: "xl/media/image1.png", extension: "png")
      quiet = capture_warnings do
        assert_equal(["image1.png", true, nil], [image.filename, image.filename.frozen?, klass.new.filename])
        assert_equal("bare.png", klass.new(path: "bare.png").filename)
        # filename: is taken in the place of path:, which is the attribute that holds it.
        named = klass.new(filename: "image2.png")
        assert_equal({ path: "image2.png" }, named.to_h)
        assert_equal([named, named.hash], [klass.new(**named.to_h), klass.new(path: "image2.png").hash])
        assert_equal([{ path: "a/b.png", extension: "png" }, { path: "c/d.png", extension: "png" }], [image.with(filename: "a/b.png").to_h, image.with(path: "c/d.png").to_h])
        # A pattern that asks for filename gets the name; one that asks for every attribute gets what to_h holds.
        assert_equal({ filename: "image1.png", extension: "png" }, image.deconstruct_keys(%i[filename extension]))
        assert_true(image.deconstruct_keys(%i[filename]).frozen?)
        assert_equal({ filename: nil }, klass.new.deconstruct_keys(%i[filename]))
        assert_equal([{ path: "xl/media/image1.png" }, { extension: "png" }], [image.deconstruct_keys(%i[path]), image.deconstruct_keys(%i[extension])])
        assert_equal([false, "xl/media/image1.png"], [image.deconstruct_keys(nil).key?(:filename), image.deconstruct_keys(nil)[:path]])
      end
      assert_equal("", quiet)
      name = klass.name.delete_prefix("Xlsxrb::")
      assert_deprecated("#{name}#path is deprecated and will be removed in 0.4.0; use filename, which returns the name without the directory.") { assert_equal("xl/media/image1.png", image.path) }
      error = assert_raise(ArgumentError) { image.with(filename: "a.png", path: "b.png") }
      assert_equal("#{klass} takes :filename or :path, not both", error.message)
    end
    # A header or footer image is given one of the two names.
    error = assert_raise(ArgumentError) { Xlsxrb::Elements::HeaderFooterImage.new(filename: "a.png", path: "b.png") }
    assert_equal("Xlsxrb::Elements::HeaderFooterImage takes :filename or :path, not both", error.message)
    # A background image was given filename: beside path: by earlier readers, and reads the path.
    assert_equal(["b/c.png", "a.png"], [Xlsxrb::Elements::BackgroundImage.new(filename: "a.png", path: "b/c.png").to_h[:path], Xlsxrb::Elements::BackgroundImage.new(filename: "a.png", path: nil).to_h[:path]])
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

    fc_all = Xlsxrb::Elements::FilterColumn.new(
      column_id: 1,
      filters: ["A"],
      custom_filters: [{ op: "gt", val: "10" }],
      dynamic_filter: { type: "aboveAverage" },
      top10: { val: 5 },
      color_filter: { dxf_id: 0 },
      icon_filter: { icon_id: 1 },
      hidden_button: true,
      show_button: true
    )
    assert_equal(1, fc_all.column_id)
    assert_equal(["A"], fc_all.filters)
    assert_equal([{ op: "gt", val: "10" }], fc_all.custom_filters)
    assert_equal({ type: "aboveAverage" }, fc_all.dynamic_filter)
    assert_equal({ val: 5 }, fc_all.top10)
    assert_equal({ dxf_id: 0 }, fc_all.color_filter)
    assert_equal({ icon_id: 1 }, fc_all.icon_filter)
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
    date_groups = [{ date_time_grouping: "month", year: 2024, month: 3 }]

    filters = fc.from_spec(1, { type: :filters, values: %w[A B], blank: true, calendar_type: "gregorian", date_group_items: date_groups, show_button: false })
    assert_equal([1, %w[A B], true, "gregorian", date_groups], [filters.column_id, filters.filters, filters.blank?, filters.calendar_type, filters.date_group_items])
    assert_equal([false, false], [filters.hidden_button?, filters.show_button?])
    assert_equal({ type: :filters, values: %w[A B], blank: true, calendar_type: "gregorian", date_group_items: date_groups, show_button: false }, filters.to_spec)
    assert_equal(filters, fc.from_spec(1, filters.to_spec))
    assert_equal(["A"], fc.from_spec(0, { type: "filters", values: "A" }).filters)
    assert_equal([], fc.from_spec(0, { type: :filters }).filters)

    assert_equal({ type: :filters, values: [], blank: true }, fc.new(column_id: 0, blank: true).to_spec)
    assert_equal({ type: :filters, values: [], blank: true }, fc.new(column_id: 0, filters: [], blank: true).to_spec)
    assert_equal({ type: :filters, values: [], calendar_type: "japan" }, fc.new(column_id: 0, calendar_type: "japan").to_spec)
    assert_equal({ type: :filters, values: [], date_group_items: date_groups }, fc.new(column_id: 0, filters: [], date_group_items: date_groups).to_spec)
    assert_equal({ type: :filters, values: ["A"], date_group_items: [] }, fc.new(column_id: 0, filters: ["A"], date_group_items: []).to_spec)
    assert_equal({}, fc.new(column_id: 0).to_spec)
    assert_equal({}, fc.new(column_id: 0, filters: [], custom_filters: [], date_group_items: []).to_spec)
    assert_equal({ hidden_button: true }, fc.new(column_id: 0, hidden_button: true).to_spec)
    # An empty list of values or date groups does not hide the filter that follows it.
    assert_equal({ type: :top10, val: 3 }, fc.new(column_id: 0, filters: [], date_group_items: [], top10: { val: 3 }).to_spec)

    single = fc.from_spec(2, { type: :custom, operator: "greaterThan", val: "3", hidden_button: true })
    assert_equal([[{ operator: "greaterThan", val: "3" }], false, true], [single.custom_filters, single.custom_filters_and?, single.hidden_button?])
    assert_equal({ type: :custom, operator: "greaterThan", val: "3", hidden_button: true }, single.to_spec)
    pair = [{ operator: "greaterThan", val: "3" }, { operator: "lessThan", val: "9" }]
    both = fc.from_spec(2, { type: :custom, filters: pair, and: true })
    assert_equal([pair, true], [both.custom_filters, both.custom_filters_and?])
    assert_equal({ type: :custom, filters: pair, and: true }, both.to_spec)
    assert_equal({ type: :custom, filters: pair }, fc.new(column_id: 2, custom_filters: pair).to_spec)

    {
      dynamic: [:dynamic_filter, { dynamic_type: "today", val: 1.0 }],
      top10: [:top10, { top: false, percent: true, val: 5 }],
      color_filter: [:color_filter, { dxf_id: 2, cell_color: false }],
      icon_filter: [:icon_filter, { icon_set: "3Arrows", icon_id: 1 }]
    }.each do |type, (reader, detail)|
      column = fc.from_spec(3, { type: type, hidden_button: true, show_button: false, **detail })
      assert_equal(detail, column.public_send(reader))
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

  # --- Worksheet#full_calc_on_load? ---

  test "worksheet full_calc_on_load? evaluates sheet_calc_properties" do
    ws1 = Xlsxrb::Elements::Worksheet.new(name: "S1", sheet_calc_properties: { full_calc_on_load: true })
    assert_true(ws1.full_calculation_on_load?)

    ws2 = Xlsxrb::Elements::Worksheet.new(name: "S2", sheet_calc_properties: { full_calc_on_load: false })
    assert_false(ws2.full_calculation_on_load?)

    ws3 = Xlsxrb::Elements::Worksheet.new(name: "S3")
    assert_false(ws3.full_calculation_on_load?)

    ws4 = Xlsxrb::Elements::Worksheet.new(name: "S4", sheet_calc_properties: Xlsxrb::Elements::SheetCalculationProperties.new(full_calc_on_load: true))
    assert_true(ws4.full_calculation_on_load?)

    ws5 = Xlsxrb::Elements::Worksheet.new(name: "S5", sheet_calc_properties: Xlsxrb::Elements::SheetCalculationProperties.new(full_calc_on_load: false))
    assert_false(ws5.full_calculation_on_load?)

    ws6 = Xlsxrb::Elements::Worksheet.new(name: "S6", sheet_calc_properties: Xlsxrb::Elements::SheetCalculationProperties.new)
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
        s.threaded_comment "A1", "Thread message", author: "Reviewer"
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

    assert_instance_of(Xlsxrb::Elements::ThreadedComment, cell_a1.threaded_comment)
    assert_instance_of(Xlsxrb::Elements::ThreadedComment, sheet.threaded_comment("A1"))
    assert_equal(sheet.threaded_comment("A1"), cell_a1.threaded_comment)
    assert_equal("Thread message", cell_a1.threaded_comment.text)
    assert_equal("Reviewer", cell_a1.threaded_comment.author)
    assert_equal([cell_a1.threaded_comment], cell_a1.threaded_comments)

    cell_b1 = sheet["B1"]
    assert_nil(cell_b1.hyperlink)
    assert_nil(cell_b1.comment)
    assert_nil(cell_b1.threaded_comment)
    assert_equal([], cell_b1.threaded_comments)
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
    hf1 = Xlsxrb::Elements::HeaderFooter.new(different_first: true, different_odd_even: true, scale_with_doc: true, align_with_margins: true)
    assert_true(hf1.different_first?)
    assert_true(hf1.different_odd_even?)
    assert_true(hf1.scale_with_document?)
    assert_true(hf1.align_with_margins?)

    hf0 = Xlsxrb::Elements::HeaderFooter.new(different_first: false, different_odd_even: false, scale_with_doc: false, align_with_margins: false)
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
    # Not a number: outside the signature, which RBS runtime checks reject first.
    unless defined?(RBS::Test)
      assert_equal(["15", nil], Xlsxrb::Elements::SheetFormat.new(default_row_height: "15").to_h.values_at(:default_row_height, :default_column_width))
      assert_equal("8", Xlsxrb::Elements::SheetFormat.new(default_column_width: "8").default_column_width)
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
    scp1 = Xlsxrb::Elements::SheetCalculationProperties.new(full_calc_on_load: true)
    assert_true(scp1.full_calculation_on_load?)
    scp0 = Xlsxrb::Elements::SheetCalculationProperties.new(full_calc_on_load: false)
    assert_false(scp0.full_calculation_on_load?)

    # PageBreak
    pb1 = Xlsxrb::Elements::PageBreak.new(id: 1, manual: 1, pivot_table: true)
    assert_true(pb1.manual?)
    assert_true(pb1.pivot_table?)
    pb0 = Xlsxrb::Elements::PageBreak.new(id: 1, manual: 0, pivot_table: false)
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
    cp1 = Xlsxrb::Elements::CalculationProperties.new(full_calc_on_load: true)
    assert_true(cp1.full_calculation_on_load?)
    cp0 = Xlsxrb::Elements::CalculationProperties.new(full_calc_on_load: false)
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
      name: "P1", cache_id: 1, data_caption: "Sum",
      column_grand_totals: true, row_grand_totals: true,
      show_row_headers: true, show_column_headers: true,
      show_row_stripes: true, show_column_stripes: true
    )
    assert_true(pt1.column_grand_totals?)
    assert_true(pt1.row_grand_totals?)
    assert_true(pt1.show_row_headers?)
    assert_true(pt1.show_column_headers?)
    assert_true(pt1.show_row_stripes?)
    assert_true(pt1.show_column_stripes?)

    pt0 = Xlsxrb::Elements::PivotTable.new(
      name: "P1", cache_id: 1, data_caption: "Sum",
      column_grand_totals: false, row_grand_totals: false,
      show_row_headers: false, show_column_headers: false,
      show_row_stripes: false, show_column_stripes: false
    )
    assert_false(pt0.column_grand_totals?)
    assert_false(pt0.row_grand_totals?)
    assert_false(pt0.show_row_headers?)
    assert_false(pt0.show_column_headers?)
    assert_false(pt0.show_row_stripes?)
    assert_false(pt0.show_column_stripes?)

    # IgnoredError
    ie1 = Xlsxrb::Elements::IgnoredError.new(
      sqref: "A1:B2", eval_error: true, two_digit_text_year: true,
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
      sqref: "A1:B2", eval_error: false, two_digit_text_year: false,
      number_stored_as_text: false, formula: false, formula_range: false,
      unlocked_formula: false, empty_cell_reference: false,
      list_data_validation: false, calculated_column: false
    )
    assert_false(ie0.evaluation_error?)
    assert_false(ie0.two_digit_text_year?)
    assert_false(ie0.number_stored_as_text?)
    assert_false(ie0.formula?)

    # CellStyle
    cs1 = Xlsxrb::Elements::CellStyle.new(name: "Heading 1", xf_id: 1, builtin_id: 16, outline_level: 1, hidden: true, custom_builtin: true)
    assert_equal("Heading 1", cs1.name)
    assert_equal(1, cs1.outline_level)
    assert_true(cs1.hidden?)
    assert_true(cs1.custom_builtin?)

    cs0 = Xlsxrb::Elements::CellStyle.new(name: "Normal", xf_id: 0, builtin_id: 0)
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
    sparkline = Xlsxrb::Elements::Sparkline.new(sqref: "E1", location_ref: "E1", formula: "S!A1:D1", data_ref: "S!A1:D1")
    assert_equal({ sqref: "E1", formula: "S!A1:D1" }, sparkline.to_h)
  end

  test "value objects with an options member keep collecting extra keys there" do
    chart = Xlsxrb::Elements::Chart.new(type: :bar, width: 480)
    assert_equal(480, options_of(chart)[:width])
  end

  test "MetadataRecord#to_h keeps nested arrays such as heading pairs" do
    app = Xlsxrb::Elements::AppProperties.new(heading_pairs: [["Worksheets", 2]], titles_of_parts: %w[Data Summary])
    assert_equal({ heading_pairs: [["Worksheets", 2]], titles_of_parts: %w[Data Summary] }, app.to_h)
  end

  test "ADR 0004 & 0006 metadata predicates and normalization" do
    # AppProperties predicates
    app_t = Xlsxrb::Elements::AppProperties.new(scale_crop: true, links_up_to_date: true, shared_doc: true, hyperlinks_changed: true)
    assert_true(app_t.scale_crop?)
    assert_true(app_t.links_up_to_date?)
    assert_true(app_t.shared_document?)
    assert_true(app_t.hyperlinks_changed?)

    app_f = Xlsxrb::Elements::AppProperties.new(scale_crop: false, links_up_to_date: false, shared_doc: false, hyperlinks_changed: false)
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
    refute_respond_to(sp_t, :full_calc_on_load?)
    assert_raises(ArgumentError) { Xlsxrb::Elements::SheetProperties.new(full_calc_on_load: true) } unless defined?(RBS::Test)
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
      start: { style: "thin" },
      end: { style: "medium" },
      vertical: { style: "dotted" },
      horizontal: { style: "dashed" },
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

    # The predicates of a table read its style, and warn: the style is read through style_info.
    predicates = %i[show_first_column? show_last_column? show_row_stripes? show_column_stripes?]
    tbl_t = Xlsxrb::Elements::Table.new(id: 1, name: "SalesTable", ref: "A1:B2", style_info: tsi_t.with(name: "TableStyleLight1"))
    tbl_f = Xlsxrb::Elements::Table.new(id: 1, name: "SalesTable", ref: "A1:B2", style_info: tsi_f)
    tbl_nil = Xlsxrb::Elements::Table.new(id: 1, name: "SalesTable", ref: "A1:B2")
    without_warnings do
      assert_equal([[true] * 4, [false] * 4, [false] * 4], [tbl_t, tbl_f, tbl_nil].map { |table| predicates.map { |predicate| table.public_send(predicate) } })
      assert_equal(["TableStyleLight1", nil, nil], [tbl_t, tbl_f, tbl_nil].map(&:style_name))
    end
    one = Xlsxrb::Elements::TableStyleInfo
    removed = "is deprecated and will be removed in 0.4.0; use"
    assert_deprecated("Elements::Table#style_name #{removed} style_info&.name.") { assert_equal("N", tbl_nil.with(style_info: { name: "N" }).style_name) }
    assert_deprecated("Elements::Table#show_first_column? #{removed} style_info&.show_first_column?.") { assert_true(tbl_nil.with(style_info: one.new(show_first_column: true)).show_first_column?) }
    assert_deprecated("Elements::Table#show_last_column? #{removed} style_info&.show_last_column?.") { assert_true(tbl_nil.with(style_info: one.new(show_last_column: true)).show_last_column?) }
    assert_deprecated("Elements::Table#show_row_stripes? #{removed} style_info&.show_row_stripes?.") { assert_true(tbl_nil.with(style_info: one.new(show_row_stripes: true)).show_row_stripes?) }
    assert_deprecated("Elements::Table#show_column_stripes? #{removed} style_info&.show_column_stripes?.") { assert_true(tbl_nil.with(style_info: one.new(show_column_stripes: true)).show_column_stripes?) }
    # The value object and its conversions do not warn.
    assert_equal("", capture_warnings { [tbl_t.to_h, tbl_t.hash, tbl_t == tbl_f, tbl_t.inspect, tbl_t.deconstruct_keys(nil), Xlsxrb::Elements::Table.new(**tbl_t.to_h)] })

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
    styles = Xlsxrb::Elements::Styles.new({ fills: [{ pattern: "none" }, { pattern: "solid", fg_color: "FFFF0000" }], num_fmts: { 164 => "0.0", -1 => "0.00", **other_keys } })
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
      { page_setup: elements::PageSetup.new(orientation: :foo) } => "page_setup: Invalid orientation: :foo",
      { sheet_view: elements::SheetView.new(view: "foo") } => "sheet_view: Invalid view: \"foo\"",
      { freeze_pane: elements::FreezePane.new(row: 1, state: :foo) } => "freeze_pane: Invalid state: :foo",
      { data_validations: [elements::DataValidation.new(sqref: "A1", type: :foo, formula1: "1")] } => "data_validation: Invalid type: :foo",
      { conditional_formats: [elements::ConditionalFormat.new(sqref: "A1", type: :cell_is, operator: :foo, formulas: ["1"])] } =>
        "conditional_format: Invalid operator: :foo",
      { auto_filter: "A1:A3", filter_columns: { 0 => elements::FilterColumn.new(custom_filters: [{ operator: :foo, val: "1" }]) } } =>
        "filter_column: Invalid operator: :foo",
      { tables: [elements::Table.new(ref: "A1:A3", name: "tab_a", columns: [elements::TableColumn.new(name: "a", totals_row_function: :foo)])] } =>
        "table: Invalid totals_row_function: :foo",
      { sparkline_groups: [elements::SparklineGroup.new(type: :foo, sparklines: [{ formula: "S!A1:A2", sqref: "B1" }])] } =>
        "sparkline_group: Invalid type: :foo",
      { charts: [elements::Chart.new(type: :line, grouping: :foo)] } => "chart: Invalid grouping: :foo",
      { shapes: [elements::Shape.new(preset: :foo)] } => "shape: Invalid preset: :foo",
      { images: [elements::Image.new(filename: "a.png", data: "x", edit_as: :foo)] } => "image: Invalid edit_as: :foo",
      { rows: [sheet.rows[0].with(cells: [sheet.rows[0].cells[0].with(value: elements::RichText.new(runs: [{ text: "a", font: { underline: :foo } }]))])] } =>
        "Invalid underline: :foo"
    }.each do |change, message|
      assert_equal([message], messages.call(book.with(sheets: [sheet.with(**change)])))
    end
    {
      { fonts: [elements::Font.new(underline: :foo)] } => "font: Invalid underline: :foo",
      { fills: [elements::Fill.new(pattern_type: :foo)] } => "fill: Invalid pattern_type: :foo",
      { borders: [elements::Border.new(top: { style: :foo })] } => "border: Invalid style: :foo",
      { cell_xfs: styles.cell_formats.map { |format| format.with(alignment: { horizontal: :foo }) } } => "cell_format: Invalid horizontal: :foo",
      { dxfs: [{ font: { underline: :foo } }] } => "differential_format: Invalid underline: :foo"
    }.each do |change, message|
      assert_equal([message], messages.call(book.with(styles: styles.with(**change))).uniq)
    end
    assert_equal(["workbook_properties: Invalid update_links: :foo"], messages.call(book.with(workbook_properties: { update_links: :foo })))
    assert_equal([], messages.call(book.with(sheets: [sheet.with(page_setup: { orientation: "landscape" })])))
    assert_equal([], messages.call(book.with(styles: styles.with(fonts: [elements::Font.new(underline: true)]))))
  end

  test "Workbook#with keeps local names and the active sheet on their sheets" do
    local = ->(name, id) { { name: name, value: "'A'!$A$1", local_sheet_id: id } }
    sheets = %w[A B C].map { |name| Xlsxrb::Elements::Worksheet.new(name: name, print_area: ("A1:B2" if name == "B")) }
    book = Xlsxrb::Elements::Workbook.new(
      sheets: sheets, workbook_view: { active_sheet_index: 1, first_sheet_index: 2, tab_ratio: 500 },
      defined_names: [local["a", 0], local["b", 1], local["c", 2], local["none", nil], local["out", 7], { name: "_xlnm.Print_Area", value: "'B'!$A$1:$B$2", local_sheet_id: 1, hidden: true }]
    )
    a, b, c = sheets
    extra = Xlsxrb::Elements::Worksheet.new(name: "N")
    summary = lambda do |changed|
      ids = changed.defined_names.to_h { |name| [name.name.delete_prefix("_xlnm."), name.local_sheet_id] }
      [changed.active_sheet_index, changed.workbook_view.first_sheet_index, ids]
    end
    outside = { "none" => nil, "out" => 7 }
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
      { images: { width_emu: -1 } } => "Invalid image width_emu: -1 (expected non-negative Integer)",
      { shapes: { name: 7 } } => "shape name: takes a String, got 7",
      { shapes: { height_emu: "9" } } => 'Invalid shape height_emu: "9" (expected non-negative Integer)',
      { charts: { gap_width: "x" } } => 'chart gap_width: takes an Integer in 0..4294967295, got "x"'
    }.each do |change, message|
      name, attributes = change.first
      part = nil
      capture_warnings { part = sheet.public_send(name).first.with(**attributes) }
      assert_equal([message], book.with(sheets: [sheet.with(name => [part])]).errors.map(&:message))
    end
    changed = { sheet_protection: sheet.sheet_protection.with(allow_sort: 1), sort_state: sheet.sort_state.with(case_sensitive: 1), hyperlinks: { "B2" => Xlsxrb::Elements::Hyperlink.new(url: 5) } }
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
      assert_equal("Column index must be >= 0, got -1", assert_raises(ArgumentError) { ws[0, "-1"] }.message)
      assert_equal("Column index must be >= 0, got -1", assert_raises(ArgumentError) { ws[-1, "-1"] }.message)
      assert_equal("Invalid column letter: 0..1", assert_raises(ArgumentError) { ws[0, 0..1] }.message) unless defined?(RBS::Test)
    end
    assert_equal("", quiet)
  end

  test "CoordinateAccess#[] warns for a row that is not an Integer beside a column" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "Hello")
    ws = Xlsxrb::Elements::Worksheet.new(name: "Coords", rows: [Xlsxrb::Elements::Row.new(index: 0, cells: [cell])])
    [["A", 0, nil], [:A1, "A", nil], ["0", 0, nil], ["0", -1, nil], [nil, 0, nil], [0..1, 0, nil], [0.0, 0, cell]].each do |row, column, found|
      result = nil
      warnings = capture_stderr_elements { result = ws[row, column] }
      assert_equal(found, result, row.inspect)
      message = "Worksheet#[] takes an Integer row index with a column, got #{row.inspect}. Another row will raise ArgumentError in version 0.4.0."
      assert_match(/\A#{Regexp.escape(__FILE__)}:\d+: warning: \[Xlsxrb DEPRECATION\] #{Regexp.escape(message)}\n\z/, warnings)
    end
    assert_equal("", capture_stderr_elements { [ws[0, 0], ws[-1, "A"], ws[7, 0], ws["A1"], ws["A1", nil]] })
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
    cell = without_warnings do
      Xlsxrb::Elements::Cell.new(
        row_index: 2,
        column_index: 1,
        value: 42,
        formula: formula,
        style: :total,
        style_index: 3,
        unmapped_data: { extra: "1" },
        hyperlink: hyperlink,
        comment: comment,
        raw_value: "42",
        number_format: "0.00",
        date1904: true,
        threaded_comments: [tc]
      )
    end

    h = cell.to_h
    assert_equal(
      %i[row_index column_index value formula style style_index hyperlink comment raw_value number_format date1904 threaded_comments],
      h.keys
    )
    assert_equal(true, h[:date1904])
    refute_includes(h.keys, :errors)
    refute_includes(h.keys, :unmapped_data)
    assert_equal(cell.with(unmapped_data: {}), without_warnings { Xlsxrb::Elements::Cell.new(**h) })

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
    assert_equal(29, img.to_h.size)
  end

  test "all MetadataRecord classes are frozen non-Data value objects supporting ValueObject and to_h contracts" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    bool_attrs = %i[blank custom_filters_and hide_drop_down totals_row_shown pt no_line].freeze
    float_attrs = %i[header footer tab_color_tint tint manual_max manual_min line_weight x_split y_split default_row_height default_column_width base_column_width width height].freeze
    int_attrs = %i[
      doc_security active_sheet_index first_sheet_index tab_ratio spin_count revisions_spin_count
      paper_size scale fit_to_width fit_to_height first_page_number copies horizontal_dpi vertical_dpi
      active_cell_id row outline_level_row outline_level_column workbook_view_id
      zoom_scale zoom_scale_normal zoom_scale_page_layout_view zoom_scale_sheet_layout_view color_id
      tab_color_theme tab_color_indexed font_id column_id local_sheet_id id max min man shape_id author_id
      dxf_id data_dxf_id header_row_dxf_id totals_row_dxf_id priority rank std_dev totals_row_count header_row_count page_wrap family charset
      text_rotation indent relative_indent reading_order num_fmt_id fill_id border_id xf_id
      builtin_id i_level indexed theme
      from_column from_row to_column to_row
      from_column_offset from_row_offset to_column_offset to_row_offset
      min_row max_row min_column max_column
    ].freeze
    hash_attrs = %i[
      page_setup_properties outline_properties dynamic_filter top10 color_filter icon_filter
      color_scale data_bar icon_set auto_filter options cache color fg_color bg_color gradient
      protection
    ].freeze
    array_attrs = %i[
      heading_pairs titles_of_parts conditions styles indexed mru filters custom_filters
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
      when :stops then [{ position: seed + 0.5, color: drawing_color }]
      when :custom_dash then [{ dash: seed + 0.5, space: seed + 1.5 }]
      when :head_end, :tail_end then { type: :triangle, width: :small }
      when :tile_rect then { left: seed + 0.5 }
      when :gradient then Xlsxrb::Elements::DrawingGradient.new(angle: seed)
      when :pattern then Xlsxrb::Elements::DrawingPattern.new(preset: :wave)
      when :alpha, :angle, :width, :miter_limit then seed + 0.5
      when :none, :scaled, :rotate_with_shape then seed.even?
      else "v#{seed}"
      end
    end
    sample_value_for = lambda do |klass, attr, seed|
      return drawing_value_for.call(attr, seed) if drawing_classes.include?(klass)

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
      return ["f#{seed}"] if attr == :formulas
      return [{ name: "Col#{seed}" }] if attr == :columns && klass == Xlsxrb::Elements::Table
      return { name: "Style#{seed}" } if attr == :style_info
      return [{ sqref: "A#{seed}", formula: "B#{seed}" }] if attr == :sparklines
      return format("FF%06X", seed) if attr == :rgb && klass == Xlsxrb::Elements::Color
      return format("%04X", seed) if %i[legacy_password_hash legacy_revisions_password_hash].include?(attr)
      return ((seed % 10) - 5) / 10.0 if attr == :tint && klass == Xlsxrb::Elements::Color
      return Xlsxrb::Elements::Color.new(rgb: format("FF%06X", seed)) if %i[color fg_color bg_color tab_color color_series color_negative color_axis color_markers color_first color_last color_high color_low].include?(attr)
      return { size: seed } if attr == :font && [Xlsxrb::Elements::ChartLegend, Xlsxrb::Elements::ChartLegendEntry].include?(klass)
      return Xlsxrb::Elements::Font.new(name: "Font#{seed}", bold: seed.odd?) if attr == :font
      return Xlsxrb::Elements::Fill.new(pattern_type: :solid) if attr == :fill
      return Xlsxrb::Elements::Border.new(left: { style: :thin }) if attr == :border
      return Xlsxrb::Elements::Alignment.new(horizontal: :center) if attr == :alignment && [Xlsxrb::Elements::DifferentialFormat, Xlsxrb::Elements::CellFormat].include?(klass)
      return Xlsxrb::Elements::CellProtection.new(locked: true) if attr == :protection
      return Xlsxrb::Elements::NumberFormat.new(num_fmt_id: seed) if attr == :number_format
      return [Xlsxrb::Elements::SortCondition.new(ref: "A#{seed}")] if attr == :conditions && klass == Xlsxrb::Elements::SortState
      return Xlsxrb::Elements::ChartLegend.new(line_width: seed) if attr == :legend
      return [Xlsxrb::Elements::ChartLegendEntry.new(idx: seed)] if attr == :entries
      return seed if attr == :idx || klass == Xlsxrb::Elements::SourceRect
      return Xlsxrb::Elements::GradientFill.new(degree: seed) if attr == :gradient
      return [Xlsxrb::Elements::GradientStop.new(position: seed)] if attr == :stops
      return seed + 0.5 if [Xlsxrb::Elements::GradientFill, Xlsxrb::Elements::GradientStop].include?(klass) && attr != :type && attr != :color
      return [Xlsxrb::Elements::PivotDataField.new(field: seed)] if attr == :data_fields
      return [seed] if %i[row_fields column_fields].include?(attr)
      return seed if %i[field base_field base_item].include?(attr) && klass == Xlsxrb::Elements::PivotDataField
      return "set#{seed}" if attr == :icon_set && klass == Xlsxrb::Elements::SortCondition
      return seed if %i[dxf_id icon_id].include?(attr) && klass == Xlsxrb::Elements::SortCondition
      return seed + 0.5 if %i[x y w h line_width].include?(attr) && [Xlsxrb::Elements::ChartLayout, Xlsxrb::Elements::ChartLegend].include?(klass)
      return Xlsxrb::Elements::ChartLayout.new(x: seed) if attr == :layout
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
      return [{ k: seed }] if %i[conditions styles mru date_group_items].include?(attr)
      return ["i#{seed}"] if array_attrs.include?(attr)

      "v#{seed}"
    end

    metadata_classes = Xlsxrb::Elements.constants.filter_map do |const_name|
      val = Xlsxrb::Elements.const_get(const_name)
      val if val.is_a?(Class) && val.include?(Xlsxrb::Elements::MetadataRecord)
    end.uniq

    assert_equal(88, metadata_classes.size)

    empty_defaults = {
      [Xlsxrb::Elements::FreezePane, :state] => :frozen,
      [Xlsxrb::Elements::FilterColumn, :hidden_button] => false,
      [Xlsxrb::Elements::FilterColumn, :show_button] => true,
      [Xlsxrb::Elements::DefinedName, :value] => "",
      [Xlsxrb::Elements::Comment, :visible] => false,
      [Xlsxrb::Elements::Table, :columns] => [],
      [Xlsxrb::Elements::SparklineGroup, :sparklines] => [],
      [Xlsxrb::Elements::PivotTable, :column_fields] => [],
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

      attrs = klass.const_get(:VALUE_ATTRIBUTES, false)
      empty_deconstructed = empty_obj.deconstruct_keys(nil)
      expected_empty_h = {}
      attrs.each do |attr|
        if empty_defaults.key?([klass, attr])
          expected_default = empty_defaults.fetch([klass, attr])
          assert_equal(expected_default, empty_deconstructed[attr], "#{klass}##{attr} default mismatch")
          expected_empty_h[attr] = expected_default
        else
          assert_nil(empty_deconstructed[attr], "#{klass}##{attr} should default to nil")
        end
      end
      assert_equal(expected_empty_h, empty_obj.to_h, "#{klass}.new.to_h mismatch")

      kwargs = {}
      attrs.each_with_index do |attr, idx|
        kwargs[attr] = sample_value_for.call(klass, attr, idx + 1)
      end

      obj = without_warnings { klass.new(**kwargs) }
      obj_dup = without_warnings { klass.new(**kwargs) }
      assert_predicate(obj, :frozen?)
      assert_equal(obj, obj_dup)
      assert_true(obj.eql?(obj_dup))
      assert_equal(obj.hash, obj_dup.hash)
      refute_equal(obj, Object.new)

      deconstructed = obj.deconstruct_keys(nil)
      assert_equal(attrs, deconstructed.keys)
      attrs.each do |attr|
        expected_val = if klass == Xlsxrb::Elements::Table && attr == :columns
                         kwargs[:columns].map { |c| Xlsxrb::Elements::TableColumn.new(**c) }
                       elsif klass == Xlsxrb::Elements::Table && attr == :style_info
                         Xlsxrb::Elements::TableStyleInfo.new(**kwargs[:style_info])
                       elsif klass == Xlsxrb::Elements::SparklineGroup && attr == :sparklines
                         kwargs[:sparklines].map { |s| Xlsxrb::Elements::Sparkline.new(**s) }
                       else
                         kwargs[attr]
                       end
        assert_equal(expected_val, deconstructed[attr], "#{klass}##{attr} deconstruct_keys value mismatch")
        # Some readers are deprecated and warn; what they return is still checked.
        capture_warnings { assert_equal(deconstructed[attr], obj.public_send(attr), "#{klass}##{attr} reader mismatch") } if klass.public_method_defined?(attr, false)
      end
      first_attr = attrs.first
      assert_equal({ first_attr => deconstructed[first_attr] }, obj.deconstruct_keys([first_attr, :missing_attr]))
      assert_equal({}, obj.deconstruct_keys([]))

      updated_val = sample_value_for.call(klass, first_attr, 98)
      updated = obj.with(first_attr => updated_val)
      assert_equal(updated_val, updated.deconstruct_keys([first_attr])[first_attr]) unless klass == Xlsxrb::Elements::FreezePane && updated_val == :frozen
      refute_equal(obj, updated)

      as_h = obj.to_h
      # to_hash returns the same Hash and warns: 0.4.0 removes it.
      warnings = capture_warnings { assert_equal(as_h, obj.to_hash) }
      assert_match(/\A.*: warning: \[Xlsxrb DEPRECATION\] #{Regexp.escape(klass.name.delete_prefix("Xlsxrb::"))}#to_hash is deprecated and will be removed in 0\.4\.0; use to_h\. /, warnings)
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
    dv = Xlsxrb::Elements::DataValidation.new(sqref: "A1:A5", type: "list", formula1: '"A,B"', hide_drop_down: true)
    copied = nil
    warn_output = capture_stderr_elements do
      copied = dv.with(type: "whole")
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

    extended = without_warnings do
      [
        Xlsxrb::Elements::Chart.new(type: "bar", custom_x: 1),
        Xlsxrb::Elements::Shape.new(preset: "rect", custom_x: 1),
        Xlsxrb::Elements::ConditionalFormat.new(sqref: "A1", custom_x: 1),
        Xlsxrb::Elements::PivotTable.new(name: "PT1", custom_x: 1)
      ]
    end
    extended.each do |ext|
      ext_copy = without_warnings { ext.with(custom_y: 2) }
      assert_equal(1, ext_copy.to_h[:custom_x])
      assert_equal(2, ext_copy.to_h[:custom_y])
    end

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
      calc_properties: Xlsxrb::Elements::CalculationProperties.new(full_calc_on_load: true)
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
        calc_properties: { full_calc_on_load: true }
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
        calc_properties: { full_calc_on_load: true }
      }
    )
    assert_equal(1, wb_from_unmapped.first_sheet_index)
    assert_true(wb_from_unmapped.full_calculation_on_load?)

    updated_wb = wb_from_unmapped.with(
      workbook_view: { first_sheet_index: 0 },
      calc_properties: { full_calc_on_load: false }
    )
    assert_equal(0, updated_wb.first_sheet_index)
    assert_false(updated_wb.full_calculation_on_load?)
    assert_nil(updated_wb.unmapped_data[:workbook_view])
    assert_nil(updated_wb.unmapped_data[:calc_properties])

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

    bad_sheet = Xlsxrb::Elements::Worksheet.new(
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
    defined = ->(name, id) { Xlsxrb::Elements::DefinedName.new(name: name, value: "1", local_sheet_id: id) }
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
    palette = Xlsxrb::Elements::ColorPalette.new(indexed: ["FF000000"], mru: [{ rgb: "FFFF0000" }])
    assert_equal(["FF000000"], palette.indexed)
    assert_equal([{ rgb: "FFFF0000" }], palette.recent)
    given = Xlsxrb::Elements::Styles.new({ colors: palette })
    assert_equal([palette, { indexed_colors: palette.indexed, mru_colors: palette.recent }], [given.colors, given.to_h])
    from_hash = Xlsxrb::Elements::Styles.new({ colors: { indexed: ["FF000000"], mru: [{ rgb: "FFFF0000" }] } })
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
    assert_deprecated(to_hash_warning("Elements::Styles")) { assert_equal(styles.to_h, styles.to_hash) }
    assert_false(styles.empty?)

    assert_false(data.frozen?)
    assert_false(data[:fonts].frozen?)
    assert_true(Ractor.shareable?(styles.to_h))
    assert_same(styles.to_h, styles.to_h)
    shareable = Ractor.make_shareable({ fonts: [{ name: "Arial" }] })
    assert_same(shareable, Xlsxrb::Elements::Styles.new(shareable).to_h)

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

    added = styles.with(num_fmts: { 164 => "0.00" }, cell_xfs: [{ num_fmt_id: 164 }])
    assert_equal(%i[fonts fills num_fmts cell_xfs], added.to_h.keys)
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
      num_fmts: { 164 => "yyyy-mm-dd hh:mm", 165 => "0.000", 2 => "0.0000" },
      cell_style_xfs: [{ num_fmt_id: 14 }, {}, { num_fmt_id: 165 }],
      cell_xfs: [
        {},                                # no id and no parent
        { num_fmt_id: 0, xf_id: 0 },       # General takes the format of the parent
        { num_fmt_id: 164, xf_id: 2 },     # its own custom format wins over the parent
        { num_fmt_id: 20 },                # a built-in format
        { xf_id: 2 },                      # no id takes the format of the parent
        { num_fmt_id: 0, xf_id: 7 },       # a parent that does not exist
        { num_fmt_id: 0, xf_id: -1 },      # a negative parent is not counted from the end
        { xf_id: 1 },                      # a parent without a format
        { num_fmt_id: 0, xf_id: 2**70 },   # a parent index that is no machine word
        { num_fmt_id: 2, xf_id: 0 }        # a custom format given a built-in id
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

    array_form = Xlsxrb::Elements::Styles.new(num_fmts: [{ num_fmt_id: 170, format_code: "hh:mm:ss" }], cell_xfs: [{ num_fmt_id: 170 }])
    assert_equal(["hh:mm:ss", :time], [array_form.number_format(0), array_form.format_type(0)])
    assert_equal([nil, nil, false], [Xlsxrb::Elements::Styles.new.number_format(0), Xlsxrb::Elements::Styles.new.format_type(0), Xlsxrb::Elements::Styles.new.date_format?(0)])
  end

  test "Styles#fonts maps the sz and vert_align aliases without changing the given hashes and keeps Font objects" do
    font = Xlsxrb::Elements::Font.new(name: "Calibri")
    inputs = [{ name: "Arial", sz: 11, vert_align: :superscript }, { size: 12, sz: 9 }, { vert_align: :subscript, vertical_align: :superscript }, { bold: true }, font]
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

  test "Table#totals_row_shown? prefers the explicit flag and otherwise reports whether totals_row_count is positive" do
    assert_true(Xlsxrb::Elements::Table.new(ref: "A1:B2", totals_row_shown: true, totals_row_count: 0).totals_row_shown?)
    assert_false(Xlsxrb::Elements::Table.new(ref: "A1:B2", totals_row_shown: false, totals_row_count: 1).totals_row_shown?)
    assert_true(Xlsxrb::Elements::Table.new(ref: "A1:B2", totals_row_count: 2).totals_row_shown?)
    assert_false(Xlsxrb::Elements::Table.new(ref: "A1:B2", totals_row_count: 0).totals_row_shown?)
    assert_false(Xlsxrb::Elements::Table.new(ref: "A1:B2").totals_row_shown?)
  end

  test "SortState accepts sort_conditions as an alias for conditions, and warns for it" do
    condition = Xlsxrb::Elements::SortCondition
    message = "unknown keyword: :sort_conditions for Xlsxrb::Elements::SortState; use :conditions. It will be rejected in version 0.4.0."
    assert_deprecated(message) { assert_equal([condition.new(ref: "A1:A2")], Xlsxrb::Elements::SortState.new(ref: "A1:B2", sort_conditions: [{ ref: "A1:A2" }]).conditions) }
    assert_equal([condition.new(ref: "B1:B2")], Xlsxrb::Elements::SortState.new(ref: "A1:B2", conditions: [{ ref: "B1:B2" }], sort_conditions: [{ ref: "A1:A2" }]).conditions)
  end

  test "SortState holds its conditions as SortConditions and whether it sorts columns" do
    condition = Xlsxrb::Elements::SortCondition.new(ref: "B1:B2", descending: true)
    state = Xlsxrb::Elements::SortState.new(ref: "A1:B2", column_sort: true, conditions: [{ ref: "A1:A2", icon_set: "3Arrows" }, condition])
    assert_equal(Xlsxrb::Elements::SortCondition.new(ref: "A1:A2", icon_set: :three_arrows), state.conditions[0])
    assert_same(condition, state.conditions[1])
    assert_true(state.conditions.frozen?)
    assert_true(state.column_sort?)
    assert_equal({ ref: "A1:B2", column_sort: true, conditions: [{ ref: "A1:A2", icon_set: :three_arrows }, { ref: "B1:B2", descending: true }] }, state.to_h)
    assert_equal(state, Xlsxrb::Elements::SortState.new(**state.to_h))
    assert_not_equal(state, state.with(column_sort: false))
    assert_equal(true, state.deconstruct_keys([:column_sort])[:column_sort])

    plain = Xlsxrb::Elements::SortState.new(ref: "A1:B2")
    assert_nil(plain.conditions)
    assert_false(plain.column_sort?)
    assert_false(Xlsxrb::Elements::SortState.new(column_sort: false).column_sort?)
    assert_true(Xlsxrb::Elements::SortState.new(column_sort: 1).column_sort?) unless defined?(RBS::Test)
    assert_equal([], Xlsxrb::Elements::SortState.new(conditions: []).conditions)

    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    error = assert_raise(ArgumentError) { Xlsxrb::Elements::SortState.new(conditions: [{ col_id: 0 }]) }
    assert_equal("unknown keyword: :col_id for Xlsxrb::Elements::SortCondition; did you mean :icon_id?", error.message)
    error = assert_raise(ArgumentError) { Xlsxrb::Elements::SortState.new(conditions: { ref: "A1" }) }
    assert_equal("conditions must be an Array or nil (got #{{ ref: "A1" }.inspect})", error.message)
    error = assert_raise(ArgumentError) { without_warnings { Xlsxrb::Elements::SortState.new(sort_conditions: ["A1"]) } }
    assert_equal('conditions must hold Elements::SortCondition or Hash values (got "A1")', error.message)
  end

  test "SortCondition is a value with a range and an order, and to_h gives the keywords it was made from" do
    condition = Xlsxrb::Elements::SortCondition.new(ref: "A1:A9", descending: true, sort_by: "icon", custom_list: "a,b", dxf_id: 2, icon_set: "3Arrows", icon_id: 1)
    assert_equal(["A1:A9", "icon", "a,b", 2, :three_arrows, 1], [condition.ref, condition.sort_by, condition.custom_list, condition.differential_format_id, condition.icon_set, condition.icon_id])
    assert_true(condition.descending?)
    assert_equal({ ref: "A1:A9", descending: true, sort_by: "icon", custom_list: "a,b", dxf_id: 2, icon_set: :three_arrows, icon_id: 1 }, condition.to_h)
    assert_equal(condition, Xlsxrb::Elements::SortCondition.new(**condition.to_h))
    assert_equal(condition, condition.with(icon_set: :three_arrows))
    %i[ref descending sort_by custom_list dxf_id icon_set icon_id].each { |name| assert_not_equal(condition, condition.with(name => nil), name.to_s) }
    assert_true(condition.frozen?)

    plain = Xlsxrb::Elements::SortCondition.new
    assert_true(plain.empty?)
    assert_false(plain.descending?)
    assert_false(Xlsxrb::Elements::SortCondition.new(descending: false).descending?)
    assert_true(Xlsxrb::Elements::SortCondition.new(descending: 1).descending?) unless defined?(RBS::Test)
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
    assert_equal([Xlsxrb::Elements::NumberFormat.new(num_fmt_id: 1)], Xlsxrb::Elements::MetadataRecord.parts(Xlsxrb::Elements::NumberFormat, :formats, [{ num_fmt_id: 1 }]))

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

  test "Elements::Chart normalizes closed DrawingML enums and preserves unknown XML strings" do
    chart = Xlsxrb::Elements::Chart.new(
      type: "barChart",
      grouping: "clustered",
      legend: { position: "tr", layout: { target: "inner", x_mode: "edge" } },
      data_labels: { position: "outEnd", labels: [{ idx: 0, position: "inBase", layout: { w_mode: "factor" } }] },
      category_axis: { position: "b", orientation: "minMax", tick_lbl_pos: "nextTo", major_tick_mark: "cross", crosses: "autoZero", lbl_algn: "ctr", base_time_unit: "days" },
      value_axis: { position: "l", cross_between: "midCat", disp_units: { built_in_unit: "thousands" } },
      series: [{
        type: "lineChart",
        shape: "coneToMax",
        marker: { symbol: "diamond" },
        marker_symbol: "circle",
        data_points: [{ idx: 0, marker_symbol: "square" }],
        trendline: { type: "movingAvg", label: { layout: { y_mode: "edge" } } },
        error_bars: { direction: "y", bar_type: "both", val_type: "fixedVal" }
      }],
      bar_dir: "col",
      disp_blanks_as: "zero",
      scatter_style: "smoothMarker",
      radar_style: "filled",
      size_represents: "w",
      of_pie_type: "bar",
      split_type: "cust",
      val_axis_disp_units: "millions",
      series_axis: { position: "b", orientation: "maxMin" },
      print_settings: { page_setup: { orientation: "landscape" } },
      pivot_fmts: [{ idx: 0, marker: { symbol: "triangle" } }]
    )

    assert_equal(:top_right, chart.legend.position)
    assert_equal(Xlsxrb::Elements::ChartLayout.new(target: :inner, x_mode: :edge), chart.legend.layout)
    assert_equal(:out_end, chart.data_labels[:position])
    assert_equal(:in_base, chart.data_labels[:labels][0][:position])
    assert_equal({ w_mode: :factor }, chart.data_labels[:labels][0][:layout])
    assert_equal(:bottom, chart.category_axis[:position])
    assert_equal(:min_max, chart.category_axis[:orientation])
    assert_equal(:next_to, chart.category_axis[:tick_lbl_pos])
    assert_equal(:cross, chart.category_axis[:major_tick_mark])
    assert_equal(:auto_zero, chart.category_axis[:crosses])
    assert_equal(:center, chart.category_axis[:lbl_algn])
    assert_equal(:days, chart.category_axis[:base_time_unit])
    assert_equal(:left, chart.value_axis[:position])
    assert_equal(:mid_cat, chart.value_axis[:cross_between])
    assert_equal({ built_in_unit: :thousands }, chart.value_axis[:disp_units])
    ser = chart.series.first
    assert_equal(:line, ser[:type])
    assert_equal(:cone_to_max, ser[:shape])
    assert_equal({ symbol: :diamond }, ser[:marker])
    assert_equal(:circle, ser[:marker_symbol])
    assert_equal(:square, ser[:data_points][0][:marker_symbol])
    assert_equal(:moving_avg, ser[:trendline][:type])
    assert_equal({ y_mode: :edge }, ser[:trendline][:label][:layout])
    assert_equal({ direction: :y, bar_type: :both, val_type: :fixed_val }, ser[:error_bars])
    assert_equal(:column, options_of(chart)[:bar_dir])
    assert_equal(:zero, options_of(chart)[:disp_blanks_as])
    assert_equal(:smooth_marker, options_of(chart)[:scatter_style])
    assert_equal(:filled, options_of(chart)[:radar_style])
    assert_equal(:width, options_of(chart)[:size_represents])
    assert_equal(:bar, options_of(chart)[:of_pie_type])
    assert_equal(:cust, options_of(chart)[:split_type])
    assert_equal(:millions, options_of(chart)[:val_axis_disp_units])
    assert_equal({ position: :bottom, orientation: :max_min }, options_of(chart)[:series_axis])
    assert_equal(:landscape, options_of(chart)[:print_settings][:page_setup][:orientation])
    assert_equal(:triangle, options_of(chart)[:pivot_fmts][0][:marker][:symbol])

    unknown = Xlsxrb::Elements::Chart.new(type: "barChart", legend: { position: "extPos" }, bar_dir: "extDir")
    assert_equal("extPos", unknown.legend.position)
    assert_instance_of(String, unknown.legend.position)
    assert_equal("extDir", options_of(unknown)[:bar_dir])
    assert_instance_of(String, options_of(unknown)[:bar_dir])
  end

  test "ConditionalFormat normalizes color scale, data bar, and icon set hashes into frozen copies and keeps other values as given" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    hash_subclass = Class.new(Hash)
    color_scale = hash_subclass[{ cfvo: [{ type: "min" }, { type: "percentile", val: 50 }, { type: "max", val: nil }, { val: 7 }, "raw"], colors: %w[FF0000 00FF00], extra: 1 }]
    data_bar = hash_subclass[{ cfvo: [{ type: "num", val: 1.5 }], color: "0000FF", min_length: 10 }]
    icon_set = hash_subclass[{ icon_set: "3Arrows", cfvo: [{ type: "percent", val: 33 }], reverse: true }]
    given = [color_scale, data_bar, icon_set].map { |h| Marshal.load(Marshal.dump(h.to_h)) }
    cf = without_warnings do
      Xlsxrb::Elements::ConditionalFormat.new(
        sqref: "A1:A9", type: "colorScale", operator: "greaterThan", formulas: 5, time_period: "today",
        color_scale: color_scale, data_bar: data_bar, icon_set: icon_set, options: { a: 1 }, b: 2
      )
    end
    color = ->(rgb) { Xlsxrb::Elements::Color.new(rgb: rgb) }
    assert_equal(
      { cfvo: [{ type: :min }, { type: :percentile, val: "50" }, { type: :max, val: nil }, { val: "7" }, "raw"], colors: [color.call("FFFF0000"), color.call("FF00FF00")], extra: 1 },
      cf.color_scale
    )
    assert_equal({ cfvo: [{ type: :num, val: "1.5" }], color: color.call("FF0000FF"), min_length: 10 }, cf.data_bar)
    assert_equal({ icon_set: :three_arrows, cfvo: [{ type: :percent, val: "33" }], reverse: true }, cf.icon_set)
    assert_equal(["5"], cf.formulas)
    assert_equal({ a: 1, b: 2 }, options_of(cf))
    assert_equal(given, [color_scale, data_bar, icon_set].map(&:to_h))
    [cf.color_scale, cf.color_scale[:cfvo], cf.color_scale[:cfvo][0], cf.color_scale[:colors], cf.data_bar, cf.data_bar[:cfvo], cf.icon_set, cf.icon_set[:cfvo], cf.formulas].each do |value|
      assert_true(value.frozen?, value.inspect)
    end

    passthrough = Xlsxrb::Elements::ConditionalFormat.new(color_scale: "x", data_bar: "y", icon_set: "z")
    assert_equal(%w[x y z], [passthrough.color_scale, passthrough.data_bar, passthrough.icon_set])
    assert_nil(passthrough.formulas)
    assert_nil(options_of(passthrough))
    assert_true(Xlsxrb::Elements::ConditionalFormat.normalize_cfvo_list([{ type: "min" }]).frozen?)
    partial = Xlsxrb::Elements::ConditionalFormat.new(color_scale: { cfvo: "raw", colors: "FF0000" }, data_bar: { min_length: 1 }, icon_set: { show_value: false })
    assert_equal({ cfvo: "raw", colors: "FF0000" }, partial.color_scale)
    assert_equal({ min_length: 1 }, partial.data_bar)
    assert_equal({ show_value: false }, partial.icon_set)
  end

  test "RichTextRun holds its font as an Elements::Font, made from a Hash of its keywords, and rejects anything else" do
    font = Xlsxrb::Elements::Font.new(bold: true, underline: :single, vertical_align: :superscript, scheme: :minor, color: Xlsxrb::Elements::Color.new(rgb: "FFFF0000"))
    run_font = ->(given) { Xlsxrb::Elements::RichTextRun.new(text: "a", font: given).font }
    assert_nil(run_font.call(nil))
    assert_same(font, run_font.call(font))
    given = { bold: true, underline: true, vertical_align: "superscript", scheme: "minor", color: "FF0000" }
    assert_equal(font, run_font.call(given))
    assert_equal({ bold: true, underline: true, vertical_align: "superscript", scheme: "minor", color: "FF0000" }, given)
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

  test "Cell.new converts hyperlink, comment, and threaded comment inputs and derives style_index from an Integer style" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    cell = ->(**kwargs) { without_warnings { Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, **kwargs) } }
    assert_equal([3, 3], cell.call(style: 3).then { |c| [c.unresolved_style, c.style_index] })
    assert_equal([:bold, nil], cell.call(style: :bold).then { |c| [c.unresolved_style, c.style_index] })
    assert_equal(5, cell.call(style: 3, style_index: 5).style_index)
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
    full = without_warnings do
      Xlsxrb::Elements::Cell.new(
        row_index: 1, column_index: 2, value: 3, formula: "A1", style: :bold, style_index: 4, unmapped_data: { u: 1 }, errors: ["e"],
        hyperlink: "http://a", comment: "c", raw_value: "3", number_format: "0.0", date1904: true, threaded_comments: [{ ref: "C2", text: "t" }]
      )
    end
    kept = full.with
    assert_equal(full.to_h, kept.to_h)
    assert_equal([{ u: 1 }, ["e"]], [kept.unmapped_data, kept.errors.map(&:to_s)])
    changes = {
      row_index: 5, column_index: 6, value: 7, formula: Xlsxrb::Elements::Formula.new(expression: "B1"), style: :italic, style_index: 8,
      hyperlink: Xlsxrb::Elements::Hyperlink.new(url: "http://b"), comment: Xlsxrb::Elements::Comment.new(text: "d"), raw_value: "7", number_format: "0",
      date1904: false, threaded_comments: []
    }
    changes.each do |key, value|
      # The text of a value goes with it.
      expected = key == :value ? full.to_h.merge(raw_value: nil) : full.to_h
      assert_equal(expected.merge(key => value), without_warnings { full.with(key => value) }.to_h, key.inspect)
    end
    assert_equal({ v: 2 }, full.with(unmapped_data: { v: 2 }).unmapped_data)
    assert_equal(["f"], full.with(errors: ["f"]).errors.map(&:to_s))
    assert_false(Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0).with(value: 1).to_h[:date1904])
    assert_raise(ArgumentError.new("unknown keyword: :format_code for Xlsxrb::Elements::Cell#with; use :number_format")) { full.with(format_code: "0") }
  end

  test "Image picks a content type from the file extension, defaults from_column to zero, and freezes hash options" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    line_color = { rgb: "x" }
    image = Xlsxrb::Elements::Image.new(filename: "a.PNG", line_color: line_color)
    assert_equal(["image/png", 0], [image.content_type, image.from_column])
    assert_equal(line_color, held(image, :line_color))
    assert_true(held(image, :line_color).frozen?)
    assert_false(line_color.frozen?)
    assert_equal("x", held(Xlsxrb::Elements::Image.new(filename: "a.png", line_color: "x"), :line_color))
    assert_equal("application/octet-stream", Xlsxrb::Elements::Image.new(filename: "a.xyz").content_type)
    assert_equal("application/octet-stream", Xlsxrb::Elements::Image.new(filename: "noext").content_type)
    assert_equal("x/y", Xlsxrb::Elements::Image.new(filename: "a.png", content_type: "x/y").content_type)
    assert_equal(4, Xlsxrb::Elements::Image.new(filename: "a.png", from_column: 4).from_column)

    %i[hidden no_change_aspect no_crop published].each do |flag|
      assert_equal([true, false, false], [1, false, nil].map { |value| Xlsxrb::Elements::Image.new(filename: "a.png", flag => value).public_send(:"#{flag}?") }, flag.inspect)
    end
    %i[locks_with_sheet prints_with_sheet].each do |flag|
      assert_equal([true, false, true], [1, false, nil].map { |value| Xlsxrb::Elements::Image.new(filename: "a.png", flag => value).public_send(:"#{flag}?") }, flag.inspect)
    end
    %i[always_calculate_array assign_to_name data_table_2d data_table_row].each do |flag|
      assert_equal([true, false, false], [1, false, nil].map { |value| Xlsxrb::Elements::Formula.new(expression: "A1", flag => value).public_send(:"#{flag}?") }, flag.inspect)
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
    border = Xlsxrb::Elements::Border.new(left: { style: "thin", color: "FF0000" }, right: { color: nil }, top: side, bottom: {})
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
    format = Xlsxrb::Elements::NumberFormat.new(num_fmt_id: 164, format_code: "0.00")
    assert_same(format, part.call(format))
    subclassed = Class.new(Xlsxrb::Elements::NumberFormat).new
    assert_same(subclassed, part.call(subclassed))
    assert_nil(part.call(nil))
    assert_equal(format, part.call({ num_fmt_id: 164, format_code: "0.00" }))
    assert_equal(format, part.call(Class.new(Hash)[num_fmt_id: 164, format_code: "0.00"]))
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
    format = Xlsxrb::Elements::NumberFormat.new(num_fmt_id: 164, format_code: "0.00")
    assert_equal([164, "0.00"], [format.number_format_id, format.format_code])
    assert_equal({ num_fmt_id: 164, format_code: "0.00" }, format.to_h)
    assert_equal(format, Xlsxrb::Elements::NumberFormat.new(**format.to_h))
    assert_not_equal(format, format.with(num_fmt_id: 165))
    assert_not_equal(format, format.with(format_code: "0.0"))
    assert_equal({ num_fmt_id: 164, format_code: "0.00" }, format.deconstruct_keys(nil))
    assert_true(format.frozen?)
    assert_true(Xlsxrb::Elements::NumberFormat.new.empty?)
    assert_equal([nil, nil], [Xlsxrb::Elements::NumberFormat.new.number_format_id, Xlsxrb::Elements::NumberFormat.new.format_code])

    dxf = Xlsxrb::Elements::DifferentialFormat.new(number_format: { num_fmt_id: 164, format_code: "0.00" })
    assert_equal(format, dxf.number_format)
    assert_same(format, Xlsxrb::Elements::DifferentialFormat.new(number_format: format).number_format)
    assert_nil(Xlsxrb::Elements::DifferentialFormat.new.number_format)
    assert_equal({ number_format: { num_fmt_id: 164, format_code: "0.00" } }, dxf.to_h)
    assert_equal(dxf, Xlsxrb::Elements::DifferentialFormat.new(**dxf.to_h))

    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    error = assert_raise(ArgumentError) { Xlsxrb::Elements::DifferentialFormat.new(number_format: "0.00") }
    assert_equal('number_format must be an Elements::NumberFormat, a Hash, or nil (got "0.00")', error.message)
    assert_raise(ArgumentError) { Xlsxrb::Elements::DifferentialFormat.new(number_format: { code: "0.00" }) }
  end

  test "BorderSide is a value with a style and a color, and to_h gives the keywords it was made from" do
    side = Xlsxrb::Elements::BorderSide.new(style: "mediumDashed", color: { theme: 1, tint: 0.5 })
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

  test "MetadataRecord#to_h converts nested records and structs to hashes, keeps rich text, and folds options under the attributes" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    point = Struct.new(:a)
    assert_equal({ name: "n", text: { a: 1 }, bar: 2, foo: 1 }, without_warnings { Xlsxrb::Elements::Shape.new(name: "n", text: point.new(1), options: { name: "ignored", bar: 2 }, foo: 1) }.to_h)
    assert_equal({ name: "n", text: { x: 1 } }, Xlsxrb::Elements::Shape.new(name: "n", text: { x: 1 }).to_h)
    assert_equal(
      { heading_pairs: [["Worksheets", 2], { a: 1 }], titles_of_parts: ["Sheet1"] },
      Xlsxrb::Elements::AppProperties.new(heading_pairs: [["Worksheets", 2], point.new(1)], titles_of_parts: ["Sheet1"]).to_h
    )
    pairs = Class.new(Array)
    assert_equal(
      { heading_pairs: [["Worksheets", 2], { a: 1 }] },
      Xlsxrb::Elements::AppProperties.new(heading_pairs: pairs[pairs["Worksheets", 2].freeze, point.new(1)]).to_h
    )
    assert_equal({ name: "n", k: 1 }, without_warnings { Xlsxrb::Elements::Shape.new(name: "n", options: Class.new(Hash)[k: 1]) }.to_h)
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
    gradient = { type: "path", degree: 90, stops: [{ position: 0, color: "FF0000" }, { position: 1 }] }
    fill = Xlsxrb::Elements::Fill.new(pattern_type: "solid", foreground_color: "00FF00", background_color: :red, gradient: gradient)
    assert_equal(:solid, fill.pattern_type)
    assert_equal([Xlsxrb::Elements::Color.new(rgb: "FF00FF00"), Xlsxrb::Elements::Color.new(rgb: "FFFF0000")], [fill.foreground_color, fill.background_color])
    stop = Xlsxrb::Elements::GradientStop
    expected = Xlsxrb::Elements::GradientFill.new(type: :path, degree: 90.0, stops: [stop.new(position: 0.0, color: "FFFF0000"), stop.new(position: 1.0)])
    assert_equal(expected, fill.gradient)
    assert_true(fill.gradient.eql?(expected))
    assert_equal({ type: "path", degree: 90, stops: [{ position: 0, color: "FF0000" }, { position: 1 }] }, gradient)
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
    gradient = Xlsxrb::Elements::GradientFill.new(type: "path", degree: 45, left: 0, right: 1, top: Rational(1, 4), bottom: Rational(3, 4), stops: [{ position: 0, color: "FFFFFF" }, stop])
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

  test "FilterColumn.from_spec builds each filter type and to_spec turns it back into the same spec" do
    filter_column = Xlsxrb::Elements::FilterColumn
    two = [{ operator: :less_than, val: 1 }, { operator: :greater_than, val: 9 }]
    [
      [{ type: :filters, values: "x", blank: true, hidden_button: true, show_button: false },
       { column_id: 3, filters: ["x"], hidden_button: true, show_button: false, blank: true },
       { type: :filters, values: ["x"], blank: true, hidden_button: true, show_button: false }],
      [{ type: "custom", operator: :greater_than, val: 5 }, { column_id: 3, custom_filters: [{ operator: :greater_than, val: 5 }], hidden_button: false, show_button: true },
       { type: :custom, operator: :greater_than, val: 5 }],
      [{ type: :custom, filters: two, and: true }, { column_id: 3, custom_filters: two, hidden_button: false, show_button: true, custom_filters_and: true },
       { type: :custom, filters: two, and: true }],
      [{ type: :dynamic, kind: :today, hidden_button: nil, show_button: nil }, { column_id: 3, dynamic_filter: { kind: :today }, hidden_button: false, show_button: true },
       { type: :dynamic, kind: :today }],
      [{ type: :top10, top: true, val: 3 }, { column_id: 3, top10: { top: true, val: 3 }, hidden_button: false, show_button: true }, { type: :top10, top: true, val: 3 }],
      [{ type: :color_filter, dxf_id: 1 }, { column_id: 3, color_filter: { dxf_id: 1 }, hidden_button: false, show_button: true }, { type: :color_filter, dxf_id: 1 }],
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

  # The values that 0.4.0 renames: the Symbol of the 0.3 series and the Symbol of 0.4.0, by category.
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

  test "Enums takes the Symbol that 0.4.0 gives to a renamed value and holds the Symbol of the 0.3 series" do
    enums = Xlsxrb::Elements::Enums
    RENAMED_ENUM_VALUES.each do |category, values|
      values.each do |old, new|
        token = enums.to_xml(category, old)
        assert_equal([old, old], [enums.held(category, new), enums.held(category, old)], new.inspect)
        assert_equal([new, new], [enums.renamed(category, old), enums.renamed(category, new)], new.inspect)
        assert_equal([old, old], [enums.normalize_input!(category, new), enums.normalize_input!(category, old)], new.inspect)
        assert_equal([old, old, old, old], [new, old, token, token.to_sym].map { |given| enums.from_xml(category, given) }, new.inspect)
        assert_equal([token, token], [enums.to_xml(category, new), enums.to_xml(category, token)], new.inspect)
        # The text of a Symbol is not taken where a file is read: a String that is no token stays as it is.
        assert_equal([new.to_s, new.to_s], [enums.from_xml(category, new.to_s), enums.held(category, new.to_s)], new.inspect)
        assert_false(enums.symbols_for(category).include?(new), new.inspect)
        assert_false(enums.xml_values_for(category).include?(new.to_s), new.inspect)
      end
    end
    # A value that is not renamed stays, and the Symbol of another category is not taken.
    assert_equal(%i[percent percent hidden hidden], [enums.held(:cfvo_type, :percent), enums.renamed(:cfvo_type, :percent), enums.held(:sheet_state, :hidden), enums.renamed(:sheet_state, :hidden)])
    assert_equal([:number, :num, nil, nil], [enums.held(:sheet_state, :number), enums.renamed(:sheet_state, :num), enums.held(:cfvo_type, nil), enums.renamed(:cfvo_type, nil)])
    assert_equal(%w[number variance_p], [enums.to_xml(:totals_row_function, :number), enums.to_xml(:totals_row_function, :variance_p)])
    assert_raise(ArgumentError) { enums.normalize_input!(:totals_row_function, :number) }
    assert_raise(ArgumentError) { enums.normalize_input!(:totals_row_function, :variance_p) }
  end

  test "Enums.normalize_input! lists and suggests the Symbols that 0.4.0 gives to the renamed values" do
    enums = Xlsxrb::Elements::Enums
    expected = "(expected a canonical Symbol such as :custom, :fixed_value, :percentage, :standard_deviation, :standard_error)"
    {
      "stdDev" => ":standard_deviation", :stdDev => ":standard_deviation", "std_dev" => ":standard_deviation", "standard_deviation" => ":standard_deviation",
      "percentage" => ":percentage", :standard_eror => ":standard_error", "fixed_vale" => ":fixed_value", "zzzz" => nil, :std_er => nil
    }.each do |given, suggestion|
      message = "Invalid val_type: #{given.inspect} #{expected}#{"; did you mean #{suggestion}?" if suggestion}"
      assert_raise(ArgumentError.new(message)) { enums.normalize_input!(:chart_error_value_type, given, name: :val_type) }
    end
    functions = "(expected a canonical Symbol such as :average, :count, :count_numbers, :max, :min, :product, :standard_deviation, :standard_deviation_p, :sum, :variance, :variance_p)"
    assert_raise(ArgumentError.new("Invalid data_consolidate_function: \"varp\" #{functions}; did you mean :variance_p?")) { enums.normalize_input!(:data_consolidate_function, "varp") }
  end

  test "Enums.warn_renamed warns at the caller for a Symbol that 0.4.0 renames and names the new one" do
    enums = Xlsxrb::Elements::Enums
    deprecated = "[Xlsxrb DEPRECATION] %s is deprecated; use %s. It will be rejected in version 0.4.0."
    {
      [:cfvo_type, :num, { name: "cfvo type" }] => format(deprecated, "cfvo type: :num", ":number"),
      [:cfvo_type, :num, {}] => format(deprecated, "cfvo_type: :num", ":number"),
      [:chart_split_type, :pos, { name: :split_type }] => format(deprecated, "split_type: :pos", ":position"),
      [:cfvo_type, :number, { name: :type }] => nil,
      [:cfvo_type, :percent, {}] => nil,
      [:cfvo_type, "num", {}] => nil,
      [:cfvo_type, nil, {}] => nil,
      [:sheet_state, :num, {}] => nil
    }.each do |(category, value, kwargs), message|
      line = __LINE__ + 1
      warnings = capture_warnings { assert_nil(enums.warn_renamed(category, value, **kwargs)) }
      assert_equal(message ? "#{__FILE__}:#{line}: warning: #{message}\n" : "", warnings, [category, value].inspect) unless defined?(RBS::Test)
      assert_equal([message].compact, warnings.lines.map { |warning| warning[/\[Xlsxrb DEPRECATION\].*/] }, [category, value].inspect)
    end
    # The warning names the first caller outside the library, however deep in it the value was found.
    line = __LINE__ + 1
    warnings = capture_warnings { Xlsxrb::DslHelpers.warn_renamed_values(:table_columns, [{ totals_row_function: :var }]) }
    assert_equal("#{__FILE__}:#{line}: warning: #{format(deprecated, "totals_row_function: :var", ":variance")}\n", warnings) unless defined?(RBS::Test)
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
    color = color_class.new(rgb: "FF0000", alpha: 50, transforms: [{ type: "lumMod", value: 75 }, { type: :gray }, { type: :hue, value: nil }, { type: "unknownOne", value: "x" }])
    assert_equal("FF0000", color.rgb)
    assert_nil(color.scheme)
    assert_equal(50.0, color.alpha)
    assert_instance_of(Float, color.alpha)
    assert_equal([{ type: :luminance_modulation, value: 75.0 }, { type: :gray }, { type: :hue }, { type: "unknownOne", value: "x" }], color.transforms)
    assert_instance_of(Float, color.transforms.first[:value])
    assert_true(Ractor.shareable?(color))
    assert_equal({ rgb: "FF0000", alpha: 50.0, transforms: color.transforms }, color.to_h)

    scheme = color_class.new(scheme: "bg1")
    assert_equal(:background1, scheme.scheme)
    assert_equal(:accent1, color_class.new(scheme: :accent1).scheme)
    assert_equal("phClr2", color_class.new(scheme: "phClr2").scheme)
    assert_equal([], scheme.transforms)
    assert_true(scheme.transforms.frozen?)
    assert_nil(scheme.alpha)
    assert_equal({ scheme: :background1, transforms: [] }, scheme.to_h)
    assert_equal(scheme, color_class.new(**scheme.to_h))
    assert_equal(color_class.new(scheme: :background1, transforms: []), scheme)
    assert_equal(:tint, color_class.new(transforms: [{ type: "tint" }]).transforms.first[:type])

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
    pattern = pattern_class.new(preset: "ltHorz", foreground_color: "FF0000", background_color: { scheme: :background1 })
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

    held = { preset: "pct5", fg_color: { scheme: "tx1", transforms: [{ type: "alpha", val: 25_000 }] }, bg_color: { scheme: "bg1", transforms: [{ type: "alpha", val: 50_000 }] } }
    expected = pattern_class.new(preset: :percent5, foreground_color: { scheme: :text1, alpha: 25 }, background_color: { scheme: :background1, alpha: 50 })
    assert_equal(expected, pattern_class.from_ooxml(held))
    assert_equal(pattern_class.new(preset: :wave), pattern_class.from_ooxml({ preset: "wave" }))
    assert_equal(pattern_class.new, pattern_class.from_ooxml({}))
  end

  test "DrawingGradient holds its stops, its direction or path, and its tile rectangle" do
    gradient_class = Xlsxrb::Elements::DrawingGradient
    color_class = Xlsxrb::Elements::DrawingColor
    red = color_class.new(rgb: "FF0000")
    gradient = gradient_class.new(
      stops: [{ position: 0, color: "FF0000" }, { position: 100, color: { scheme: :accent2, alpha: 50 } }, { position: 50 }],
      angle: 90, scaled: true, path: "rect", flip: "xy", rotate_with_shape: false, tile_rect: { left: 10, bottom: -5 }
    )
    assert_equal([{ position: 0.0, color: red }, { position: 100.0, color: color_class.new(scheme: :accent2, alpha: 50) }, { position: 50.0 }], gradient.stops)
    assert_instance_of(Float, gradient.stops.first[:position])
    assert_true(gradient.stops.frozen?)
    assert_equal(90.0, gradient.angle)
    assert_instance_of(Float, gradient.angle)
    assert_true(gradient.scaled?)
    assert_true(gradient.scaled?)
    assert_equal(:rectangle, gradient.path)
    assert_equal(:xy, gradient.flip)
    assert_false(gradient.to_h[:rotate_with_shape])
    assert_false(gradient.rotate_with_shape?)
    assert_equal({ left: 10.0, bottom: -5.0 }, gradient.tile_rect)
    assert_instance_of(Float, gradient.tile_rect[:left])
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
    assert_true(gradient_class.new(rotate_with_shape: 1).rotate_with_shape?) unless defined?(RBS::Test)
    assert_true(gradient_class.new(scaled: 1).scaled?) unless defined?(RBS::Test)
    assert_false(gradient_class.new(scaled: false).scaled?)
    assert_equal("newPath", gradient_class.new(path: "newPath").path)
    assert_equal("newFlip", gradient_class.new(flip: "newFlip").flip)
    assert_same(red, gradient_class.new(stops: [{ color: red }]).stops.first[:color])

    assert_raise(ArgumentError.new("stops must be an Array (got 5)")) { gradient_class.new(stops: 5) } unless defined?(RBS::Test)
    assert_raise(ArgumentError.new("stops must be a Hash of position:, color: (got {pos: 1})")) { gradient_class.new(stops: [{ pos: 1 }]) }
    assert_raise(ArgumentError.new("invalid drawing color: 5")) { gradient_class.new(stops: [{ color: 5 }]) }
    assert_raise(ArgumentError.new("tile_rect must be a Hash of left:, top:, right:, bottom: (got {l: 1})")) { gradient_class.new(tile_rect: { l: 1 }) }
    assert_raise(ArgumentError.new("tile_rect must be a Hash of left:, top:, right:, bottom: (got [1])")) { gradient_class.new(tile_rect: [1]) } unless defined?(RBS::Test)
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
    assert_equal("tile_rect must be a Hash of left:, top:, right:, bottom: (got {x: 0.001})", error.message)
  end

  test "DrawingFill holds one kind of fill" do
    fill_class = Xlsxrb::Elements::DrawingFill
    color = Xlsxrb::Elements::DrawingColor.new(scheme: :accent1, alpha: 50)
    gradient = Xlsxrb::Elements::DrawingGradient.new(angle: 90)
    pattern = Xlsxrb::Elements::DrawingPattern.new(preset: :wave)

    solid = fill_class.new(color: { scheme: "accent1", alpha: 50 })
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
    assert_true(fill_class.new(none: 1).none?) unless defined?(RBS::Test)
    assert_false(fill_class.new(none: false).none?)
    assert_false(fill_class.new(none: false).to_h[:none])
    assert_same(gradient, fill_class.new(gradient: gradient).gradient)
    assert_equal(gradient, fill_class.new(gradient: { angle: 90 }).gradient)
    assert_same(pattern, fill_class.new(pattern: pattern).pattern)
    assert_equal(pattern, fill_class.new(pattern: { preset: "wave" }).pattern)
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
    held_pattern = { preset: "pct5", fg_color: "FF0000" }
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
        paragraph: [{ level: 1 }, elements::DrawingParagraph.new(level: 1)], end_paragraph_font: font
      }
    }
  end

  test "the value objects of the effects and the text of a shape hold points, percent, degrees, and canonical Symbols" do
    drawing_part_members.each do |klass, members|
      assert_equal(members.keys, klass.new.deconstruct_keys(nil).keys, klass.name)
      members.each do |name, (given, held)|
        part = klass.new(name => given)
        read = part.public_send(held.equal?(true) ? :"#{name}?" : name)
        assert_equal(held, read, "#{klass}##{name}")
        assert_instance_of(held.class, read, "#{klass}##{name}")
        assert_equal([name], part.to_h.keys)
        assert_equal(part, klass.new(**part.to_h))
        assert_nil(klass.new.deconstruct_keys(nil)[name])
      end
      part = klass.new(**members.transform_values(&:first))
      assert_equal(members.transform_values(&:last), part.deconstruct_keys(nil))
      assert_equal(part, klass.new(**part.to_h))
      assert_true(Ractor.shareable?(part), klass.name)
      assert_raise(ArgumentError.new("unknown keyword: :zz for #{klass}")) { klass.new(zz: 1) }
    end
  end

  test "a flag is read with a question mark, and its reader without one warns" do
    drawing_classes = [Xlsxrb::Elements::DrawingLine, Xlsxrb::Elements::DrawingFill, Xlsxrb::Elements::DrawingGradient]
    flags = drawing_part_members.transform_values { |members| members.select { |_name, (_given, held)| held.equal?(true) }.keys }
    flags.merge!(drawing_classes.zip([%i[none], %i[none], %i[scaled rotate_with_shape]]).to_h)
    flags[Xlsxrb::Elements::FilterColumn] = %i[blank custom_filters_and]
    flags[Xlsxrb::Elements::Shape] = %i[locks_text no_group no_rotation]
    assert_equal(33, flags.values.sum(&:size))
    flags.each do |klass, names|
      names.each do |name|
        warning = "#{klass.name.delete_prefix("Xlsxrb::")}##{name} is deprecated and will be removed in 0.4.0; use #{name}?."
        [true, false, nil].each do |value|
          object = klass.new(name => value)
          assert_deprecated(warning) { assert_equal([value], [object.public_send(name)]) }
          assert_equal(value, object.public_send(:"#{name}?"), warning) unless value.nil?
        end
      end
    end
    # No other value object has a reader of a flag under both names.
    both = Xlsxrb::Elements.constants.filter_map { |name| Xlsxrb::Elements.const_get(name) if name != :Cell }.grep(Class).flat_map do |klass|
      klass.public_instance_methods(false).select { |name| name.match?(/\w\z/) && klass.method_defined?(:"#{name}?") }.map { |name| [klass, name] }
    end
    assert_equal(flags.reject { |_klass, names| names.empty? }.flat_map { |klass, names| names.map { |name| [klass, name] } }.sort_by(&:to_s), both.uniq.sort_by(&:to_s)) unless defined?(RBS::Test)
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
        assert_equal(true, klass.new(name => 1).public_send(:"#{name}?")) unless defined?(RBS::Test)
      end
    end
  end

  test "DrawingLine holds the parts of a line in points, percent, and canonical Symbols" do
    line_class = Xlsxrb::Elements::DrawingLine
    color = Xlsxrb::Elements::DrawingColor.new(rgb: "FF0000")
    line = line_class.new(
      color: "FF0000", width: 1, dash: "sysDash", custom_dash: [{ dash: 300, space: 100 }], cap: "rnd", compound: "dbl", alignment: "ctr",
      join: "miter", miter_limit: 800, head_end: { type: "triangle", width: "sm", length: "lg" }, tail_end: { type: :arrow, width: nil }
    )
    assert_equal(color, line.color)
    assert_nil(line.to_h[:none])
    assert_false(line.none?)
    assert_equal(1.0, line.width)
    assert_instance_of(Float, line.width)
    assert_equal(:system_dash, line.dash)
    assert_equal([{ dash: 300.0, space: 100.0 }], line.custom_dash)
    assert_instance_of(Float, line.custom_dash.first[:dash])
    assert_true(line.custom_dash.frozen?)
    assert_equal(:round, line.cap)
    assert_equal(:double, line.compound)
    assert_equal(:center, line.alignment)
    assert_equal(:miter, line.join)
    assert_equal(800.0, line.miter_limit)
    assert_instance_of(Float, line.miter_limit)
    assert_equal({ type: :triangle, width: :small, length: :large }, line.head_end)
    assert_true(line.head_end.frozen?)
    assert_equal({ type: :arrow }, line.tail_end)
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
    assert_true(line_class.new(none: 1).none?) unless defined?(RBS::Test)
    assert_false(line_class.new(none: false).none?)
    assert_equal([], line_class.new(custom_dash: []).custom_dash)
    assert_same(color, line_class.new(color: color).color)
    assert_equal(%w[a b c d e], line_class.new(dash: "a", cap: "b", compound: "c", alignment: "d", join: "e").then { |l| [l.dash, l.cap, l.compound, l.alignment, l.join] })
    assert_equal({ type: "newType", width: "xl", length: :medium }, line_class.new(head_end: { type: "newType", width: "xl", length: "med" }).head_end)
    assert_equal({ width: :large }, line_class.new(tail_end: { width: "lg" }).tail_end)

    assert_raise(ArgumentError.new("invalid drawing color: 5")) { line_class.new(color: 5) }
    assert_raise(ArgumentError.new("custom_dash must be an Array (got {dash: 1})")) { line_class.new(custom_dash: { dash: 1 }) } unless defined?(RBS::Test)
    assert_raise(ArgumentError.new("custom_dash must be a Hash of dash:, space: (got {d: 1})")) { line_class.new(custom_dash: [{ d: 1 }]) }
    assert_raise(ArgumentError.new("head_end must be a Hash of type:, width:, length: (got {w: :small})")) { line_class.new(head_end: { w: :small }) }
    assert_raise(ArgumentError.new("tail_end must be a Hash of type:, width:, length: (got :arrow)")) { line_class.new(tail_end: :arrow) } unless defined?(RBS::Test)
    assert_raise(ArgumentError.new("unknown keyword: :line_width for Xlsxrb::Elements::DrawingLine")) { line_class.new(line_width: 1) }
  end

  test "DrawingLine.from_ooxml reads the line the writer writes for what a part holds" do
    line_class = Xlsxrb::Elements::DrawingLine
    assert_nil(line_class.from_ooxml)
    assert_nil(line_class.from_ooxml(none: false, alpha: 50_000, transforms: [{ type: "gray" }], miter_limit: 800_000))
    assert_equal(line_class.new(none: true), line_class.from_ooxml(none: true))
    assert_equal(line_class.new(none: true), line_class.from_ooxml(none: true, color: "FF0000", width: 12_700))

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
    assert_equal({ tab_color: nil }, Xlsxrb::Elements::Color.fold_tab_color({ tab_color_tint: 0.5 }))
    existing = Xlsxrb::Elements::Color.new(rgb: "FF000000")
    assert_equal({ tab_color: existing }, Xlsxrb::Elements::Color.fold_tab_color({ tab_color: existing, tab_color_theme: 1 }))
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
      font = Xlsxrb::Elements::Font.new(underline: given)
      underline.nil? ? assert_nil(font.underline, given.inspect) : assert_equal(underline, font.underline, given.inspect)
    end
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), Xlsxrb::Elements::Font.new(color: :red).color)
  end

  test "FreezePane is frozen unless another state is given" do
    assert_equal(:frozen, Xlsxrb::Elements::FreezePane.new(row: 1).state)
    assert_equal(:frozen, Xlsxrb::Elements::FreezePane.new(row: 1, state: nil).state)
    assert_equal(:frozen_split, Xlsxrb::Elements::FreezePane.new(row: 1, state: "frozenSplit").state)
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
      assert_equal(expected, formula.new(expression: "A1", type: type).array?, type.inspect)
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

  test "DifferentialFormat ignores nil vert_align and pattern aliases" do
    dxf = Xlsxrb::Elements::DifferentialFormat.new(font: { vert_align: nil, bold: true }, fill: { pattern: nil, foreground_color: :red })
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
      day => [day, Time.utc(2026, 5, 4)], noon => [day, noon], DateTime.new(2026, 5, 4, 12, 30) => [DateTime.new(2026, 5, 4, 12, 30), noon],
      46_146 => [day, Time.utc(2026, 5, 4)], "4 May 2026" => [day, Time.parse("4 May 2026")], rich => [day, Time.parse("4 May 2026")],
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
    column = ->(width) { errors.call(columns: [elements::Column.new(index: 2, width: width, errors: [])]) }
    row = ->(height) { errors.call(rows: [elements::Row.new(index: 3, height: height, errors: [])]) }
    [nil, 0, 0.5, 255.7109375, 256].each { |width| assert_equal([], column.call(width)) }
    [-1, 256.5, "9"].each { |width| assert_equal(["column 2: width #{width.inspect} must be between 0 and 256 characters"], column.call(width)) }
    [nil, 0, 0.5, 409.5].each { |height| assert_equal([], row.call(height)) }
    [-1, 409.6, "9"].each { |height| assert_equal(["row 3: height #{height.inspect} must be between 0 and 409.5 points"], row.call(height)) }
    column_level = ->(level) { errors.call(columns: [elements::Column.new(index: 2, outline_level: level, errors: [])]) }
    row_level = ->(level) { errors.call(rows: [elements::Row.new(index: 3, outline_level: level, errors: [])]) }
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
    cell = elements::Cell.fast_create(5, 2, :bad)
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
    assert_true(workbook.errors[9].to_s.start_with?('Sheet "Bad/Name" (index 1): row 5, column 2: unsupported value type: Symbol (:bad)'))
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

    [nil, :m, 1].each do |message|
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

  test "Workbook#defined_name prefers the scope it is asked for" do
    elements = Xlsxrb::Elements
    first = elements::DefinedName.new(name: "Rate", value: "1", local_sheet_id: 1)
    global = elements::DefinedName.new(name: "Rate", value: "2")
    local = elements::DefinedName.new(name: "Total", value: "3", local_sheet_id: 0)
    workbook = elements::Workbook.new(sheets: %w[One Two].map { |name| elements::Worksheet.new(name: name) }, defined_names: [local, first, global])
    lookup = ->(*args, **opts) { workbook.defined_name(*args, **opts)&.value }
    assert_equal(%w[2 3], [lookup.call("Rate"), lookup.call("Total")])
    [1, "Two", :Two].each { |sheet| assert_equal(["1", nil], [lookup.call("Rate", sheet: sheet), lookup.call("Total", sheet: sheet)], sheet.inspect) }
    assert_equal(["3", nil], [lookup.call("Total", sheet: 0), lookup.call("Rate", sheet: 0)])
    assert_equal(%w[2 3], [lookup.call("Rate", sheet: "Other"), lookup.call("Total", sheet: "Other")])
    assert_nil(lookup.call("Missing"))
  end

  test "Worksheet#each_row and #each_cell trim, pad, and follow the sheet unless an option is given" do
    elements = Xlsxrb::Elements
    row = lambda do |index, *cells|
      elements::Row.new(index: index, cells: cells.map { |column, value| elements::Cell.new(row_index: index, column_index: column, value: value) })
    end
    rows = [row.call(1, [0, "a"]), row.call(2, [0, nil]), row.call(4, [1, "b"]), row.call(5, [0, ""]), row.call(7)]
    options = %i[trim_empty_rows pad_empty_rows pad_empty_cells]
    [false, true].repeated_permutation(3) do |trim, pad_rows, pad_cells|
      expected = [[1, [[0, "a"]]], [2, [[0, nil]]], [4, pad_cells ? [[0, nil], [1, "b"]] : [[1, "b"]]]]
      expected.push([5, [[0, ""]]], [7, []]) unless trim
      expected.push([0, []], [3, []], *([[6, []]] unless trim)).sort_by!(&:first) if pad_rows
      cells = expected.flat_map { |index, pairs| pairs.map { |column, value| [index, column, value] } }

      given = options.zip([trim, pad_rows, pad_cells]).to_h
      opposite = given.transform_values(&:!)
      # The options come from the sheet, from the call, or from the call against the sheet.
      [[given, {}], [{}, given], [opposite, given]].each do |sheet_options, call_options|
        sheet = nil
        capture_warnings { sheet = elements::Worksheet.new(name: "S", rows: rows, **sheet_options) }
        listed = []
        sheet.each_row(**call_options) { |r| listed << r }
        [listed, sheet.each_row(**call_options).to_a].each do |result|
          assert_equal(expected, result.map { |r| [r.index, r.cells.map { |c| [c.column_index, c.value] }] }, [sheet_options, call_options].inspect)
        end
        listed = []
        sheet.each_cell(**call_options) { |c| listed << c }
        [listed, sheet.each_cell(**call_options).to_a].each do |result|
          assert_equal(cells, result.map { |c| [c.row_index, c.column_index, c.value] }, [sheet_options, call_options].inspect)
        end
      end
    end

    blank = elements::Worksheet.new(name: "S", rows: [row.call(0), row.call(1, [0, nil])])
    assert_equal([], blank.each_row(trim_empty_rows: true).to_a)
  end

  test "Worksheet#each_cell passes its options to #each_row with and without a block" do
    recorder = Class.new(Xlsxrb::Elements::Worksheet) do
      def each_row(**options)
        yield Xlsxrb::Elements::Row.new(index: 0, cells: [Xlsxrb::Elements::Cell.fast_create(0, 0, options)])
      end
    end
    sheet = recorder.new(name: "S")
    %i[trim_empty_rows pad_empty_rows pad_empty_cells].each do |name|
      options = { trim_empty_rows: nil, pad_empty_rows: nil, pad_empty_cells: nil, name => true }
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
      tables: [{ ref: "A1:B2", columns: %w[a b] }], shapes: [{ preset: "rect" }], freeze_pane: { row: 1 },
      page_setup: { orientation: :landscape }, page_margins: { left: 1.0 }, header_footer: { odd_header: "h" }, print_options: { grid_lines: true },
      sheet_protection: { sheet: true }, sheet_view: { zoom_scale: 50 }, sheet_properties: { tab_color: "FFFF0000" }, sheet_format: { default_row_height: 20 },
      row_breaks: [{ id: 1 }], column_breaks: [{ id: 1 }], protected_ranges: [{ name: "E", sqref: "A1" }], cell_watches: ["A1"],
      ignored_errors: [{ sqref: "A1" }], phonetic_properties: { font_id: 1 }, selection: { active_cell: "B2" },
      sheet_calc_properties: { full_calc_on_load: true }, background_image: { data: "x" },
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
    [["B9"], [:b9], ["b9"], [8, 1], [8, "B"], [8, :b], %w[08 B]].each do |position|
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
    { 0 => 0, 5 => 5, "010" => 10, "5": 5, "A" => 0, "aB" => 27, xfd: 16_383 }.each { |column, index| assert_equal(index, read.call(column), column.inspect) }
    { "010" => 10, "5": 5 }.each { |column, index| assert_match(/The column #{column.inspect} is taken as the index #{index}, /, capture_warnings { read.call(column) }) }
    assert_equal("", capture_warnings { [5, "A", :b].each(&read) })
    { -1 => -1, "-2" => -2 }.each { |column, index| assert_raise(ArgumentError.new("Column index must be >= 0, got #{index}")) { read.call(column) } }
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
    kinds = ->(type) { %i[shared? array? data_table?].map { |question| Xlsxrb::Elements::Formula.new(expression: "A1", type: type).public_send(question) } }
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

  test "Cell.fast_create stores what it is given and tells a style name from a style index" do
    create = ->(*args) { Xlsxrb::Elements::Cell.fast_create(*args) }
    formula = Xlsxrb::Elements::Formula.new(expression: "A1")
    cell = create.call(1, 2, "v", 5, formula, "raw", "0.00", true)
    assert_equal([1, 2, "v", 5, nil, formula, "raw", "0.00", true], [cell.row_index, cell.column_index, cell.value, cell.style_index, cell.unresolved_style, cell.formula, cell.raw_value, cell.number_format, cell.date1904?])
    assert_equal([{}, [], nil, nil, []], [cell.unmapped_data, cell.errors.map(&:to_s), cell.hyperlink, cell.comment, cell.threaded_comments])
    assert_true(cell.frozen?)
    plain = create.call(0, 0, nil)
    assert_equal([nil, nil, nil, nil, nil, false], [plain.style_index, plain.unresolved_style, plain.formula, plain.raw_value, plain.number_format, plain.date1904?])
    # Cells of both constructors share an object shape.
    assert_equal(Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: nil).instance_variables, plain.instance_variables)
    assert_equal(plain.instance_variables, cell.instance_variables)
    named = create.call(0, 0, nil, "title")
    assert_equal([nil, "title"], [named.style_index, named.unresolved_style])
  end

  test "Chart takes its series as an Array only" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    build = ->(series) { Xlsxrb::Elements::Chart.new(series: series).series }
    assert_nil(build.call(nil))
    assert_equal([5, { values: "S!$A$1" }], build.call([5, { values: "S!$A$1" }]))
    [5, "S!$A$1"].each { |series| assert_raise(NoMethodError) { build.call(series) } }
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

    { :sym => "Symbol", [1] => "Array", { value: 1 } => "Hash", Xlsxrb::Elements::Formula.new(expression: "B1") => "Xlsxrb::Elements::Formula" }.each do |value, name|
      error = assert_raise(ArgumentError) { Xlsxrb::Elements::Formula.new(expression: "A1", cached_value: value) }
      assert_equal(
        "unsupported cached_value type #{name} for Xlsxrb::Elements::Formula; " \
        "pass a String, a number, true, false, a Date, a Time, an Xlsxrb::Elements::CellError, or nil",
        error.message
      )
    end
    formula = Xlsxrb::Elements::Formula.new(expression: "A1", cached_value: 1)
    assert_raise(ArgumentError) { formula.with(cached_value: :sym) }
    # The signature of Xlsxrb.formula names the kinds of cached value, so RBS runtime checks reject a Symbol first.
    assert_raise(ArgumentError) { Xlsxrb.formula("A1", cached_value: :sym) } unless defined?(RBS::Test)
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

  test "Elements::Chart normalizes each closed enum of its axes and options" do
    axis = {
      orientation: %w[maxMin max_min], position: %w[r right], tick_lbl_pos: %w[nextTo next_to], major_tick_mark: %w[out out], minor_tick_mark: %w[in in],
      crosses: %w[autoZero auto_zero], cross_between: %w[midCat mid_cat], lbl_algn: %w[ctr center], base_time_unit: %w[days days], major_time_unit: %w[months months], minor_time_unit: %w[years years]
    }
    options = {
      edit_as: %w[oneCell one_cell], bar_dir: %w[col column], disp_blanks_as: %w[span span], display_blanks_as: %w[gap gap], scatter_style: %w[lineMarker line_marker],
      radar_style: %w[filled filled], bar_shape: %w[coneToMax cone_to_max], size_represents: %w[area area], of_pie_type: %w[pie pie], split_type: %w[percent percent]
    }
    %w[cat val sec_val ser].each do |prefix|
      { orientation: :orientation, pos: :position, tick_lbl_pos: :tick_lbl_pos, major_tick_mark: :major_tick_mark, minor_tick_mark: :minor_tick_mark }.each do |suffix, key|
        options[:"#{prefix}_axis_#{suffix}"] = axis[key]
      end
    end
    %w[cat val sec_val].each { |prefix| options[:"#{prefix}_axis_crosses"] = axis[:crosses] }
    %w[val sec_val].each { |prefix| options[:"#{prefix}_axis_cross_between"] = axis[:cross_between] }
    options[:cat_axis_lbl_algn] = axis[:lbl_algn]
    %i[base_time_unit major_time_unit minor_time_unit].each { |key| options[:"cat_axis_#{key}"] = axis[key] }

    xml = ->(pairs) { pairs.transform_values(&:first) }
    canonical = ->(pairs) { pairs.transform_values { |pair| pair.last.to_sym } }
    chart = without_warnings { Xlsxrb::Elements::Chart.new(type: "barChart", category_axis: xml.call(axis), value_axis: xml.call(axis), secondary_value_axis: xml.call(axis), options: xml.call(options)) }
    assert_equal([canonical.call(axis)] * 3, [chart.category_axis, chart.value_axis, chart.secondary_value_axis])
    assert_equal(canonical.call(options), options_of(chart))
    assert_nil(options_of(Xlsxrb::Elements::Chart.new(type: "barChart")))
  end

  test "Comment requires all four cell positions and Integer offsets once one coordinate is given" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    comment = Xlsxrb::Elements::Comment
    position = { from_column: 1, from_row: 2, to_column: 3, to_row: 4 }
    offsets = { from_column_offset: 5, from_row_offset: 6, to_column_offset: 7, to_row_offset: 8 }
    position.each_key do |key|
      missing = position.keys.find { |other| other != key }
      assert_raise(ArgumentError.new("comment #{missing} must be an Integer when positioning a comment, got nil")) { comment.new(key => 1) }
      assert_raise(ArgumentError.new("comment #{key} must be an Integer when positioning a comment, got \"1\"")) { comment.new(**position, key => "1") }
    end
    offsets.each_key do |key|
      assert_raise(ArgumentError.new("comment from_column must be an Integer when positioning a comment, got nil")) { comment.new(key => 1) }
      assert_raise(ArgumentError.new("comment #{key} must be an Integer, got \"1\"")) { comment.new(**position, key => "1") }
    end
    assert_equal([1, 0, 2, 0, 3, 0, 4, 0], comment.new(**position).vml_anchor)
    assert_equal([1, 5, 2, 6, 3, 7, 4, 8], comment.new(**position, **offsets).vml_anchor)
    assert_nil(comment.new(ref: "A1").vml_anchor)
    assert_equal([6, 15, 7, 10, 8, 15, 11, 4], comment.default_anchor(5, 7))
  end

  test "ConditionalFormat takes the thresholds under the names of 0.4.0 and holds them under those of 0.3" do
    format = Xlsxrb::Elements::ConditionalFormat
    given = [{ type: :number, value: 5, greater_than_or_equal: false }, { type: :max }]
    held = [{ type: :num, val: "5", gte: false }, { type: :max }]
    %i[color_scale data_bar icon_set].each do |part|
      warnings = capture_warnings { assert_equal({ cfvo: held }, format.new(part => { thresholds: given }).public_send(part)) }
      assert_not_include(warnings, "is deprecated")
      assert_raise(ArgumentError.new("a conditional format takes :thresholds or :cfvo, not both")) { format.new(part => { thresholds: given, cfvo: held }) }
      assert_raise(ArgumentError.new("a threshold takes :value or :val, not both")) { format.new(part => { thresholds: [{ value: 1, val: 1 }] }) }
    end
  end

  test "ConditionalFormat keeps the unnamed cfvo entries and reads an above average rule" do
    format = Xlsxrb::Elements::ConditionalFormat
    cfvo = [{ type: "num", val: 5, gte: false }, { type: :max, val: nil }]
    assert_equal([{ type: :num, val: "5", gte: false }, { type: :max, val: nil }], format.new(type: "iconSet", icon_set: { cfvo: cfvo }).icon_set[:cfvo])
    { nil => true, true => true, false => false }.each do |given, expected|
      assert_equal(expected, format.new(type: :above_average, above_average: given).above_average?, given.inspect)
      assert_equal(given ? true : false, format.new(type: :top10, above_average: given).above_average?, given.inspect)
    end
  end

  test "Border normalizes the style and color of every side" do
    sides = %i[left right top bottom diagonal start end vertical horizontal]
    border = Xlsxrb::Elements::Border.new(**sides.to_h { |side| [side, { style: "mediumDashed", color: "#ff0000" }] })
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

  test "SheetProperties reads flags from the nested property hashes unless they are given directly" do
    nested = {
      page_setup_properties: %i[fit_to_page auto_page_breaks],
      outline_properties: %i[apply_styles summary_below summary_right show_outline_symbols]
    }
    nested.each do |group, flags|
      flags.each do |flag|
        klass = Xlsxrb::Elements::SheetProperties
        assert_not_include(klass.new.to_h, flag)
        assert_not_include(klass.new(group => {}).to_h, flag)
        assert_equal(false, klass.new(flag => false).to_h[flag])
        [true, false].each do |value|
          properties = without_warnings { klass.new(group => { flag => value }) }
          assert_equal(value, properties.to_h[flag], flag)
          assert_equal({ flag => value }, properties.to_h[group])
          assert_equal(value, klass.new(group => { flag => !value }, flag => value).to_h[flag], flag)
        end
      end
    end
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), Xlsxrb::Elements::SheetProperties.new(tab_color: :red).tab_color)
  end

  test "Shape takes effects: and holds it as the keywords of the 0.3 series" do
    shape_class = Xlsxrb::Elements::Shape
    effects = { glow: { radius: 5, color: { rgb: "ffc000", alpha: 40 } }, soft_edge: { radius: 2 }, blur: { grow: false } }
    held = { glow: { rad: 63_500, color: "FFC000", alpha: 40_000 }, soft_edge: { rad: 25_400 }, blur: { grow: false } }
    shape = nil
    assert_equal("", capture_warnings { shape = shape_class.new(name: "n", effects: effects) })
    assert_equal({ name: "n", **held }, shape.to_h)
    assert_equal(shape_class.new(name: "n", **held), shape)
    assert_equal({ name: "n", soft_edge: { rad: 12_700 } }, shape.with(effects: { soft_edge: { radius: 1 } }).to_h)
    assert_equal({ name: "n" }, shape.with(effects: nil).to_h)
    assert_raise(ArgumentError.new("Elements::Shape takes :effects or :glow, not both")) { shape_class.new(effects: effects, glow: { rad: 1, color: "FF0000" }) }
    assert_raise(ArgumentError.new("Missing Elements::Shape effects: { glow: { color: } }")) { shape_class.new(effects: { glow: {} }) }
  end

  test "Shape takes font: and end_paragraph_font: and holds them as the keywords of the 0.3 series" do
    shape_class = Xlsxrb::Elements::Shape
    shape = nil
    assert_equal("", capture_warnings { shape = shape_class.new(text: "x", font: { size: 10.5, bold: false, capitals: :all }, end_paragraph_font: { kerning: 12 }) })
    assert_equal({ text: "x", text_font: { size: 1050, bold: 0, cap: "all" }, text_end_para_rpr: { kern: 1200 } }, shape.to_h)
    assert_equal(shape, shape_class.new(**shape.to_h))
    assert_equal({ text: "x", text_font: { italic: true } }, shape.with(font: { italic: true }, end_paragraph_font: nil).to_h)
    # A shape that takes a font and no text holds an empty text, which the writer needs to write the font.
    empty = shape_class.new(name: "n", font: { italic: true })
    assert_equal({ name: "n", text: "", text_font: { italic: true } }, empty.to_h)
    assert_equal("", empty.text)
    assert_equal(empty, shape_class.new(**empty.to_h))
    assert_equal("", shape_class.new(name: "n").with(end_paragraph_font: {}).text)
    assert_nil(shape_class.new(name: "n", font: nil).text)
    assert_nil(shape_class.new(name: "n", text_font: { italic: true }).text)
    assert_nil(without_warnings { shape_class.new(options: { text: "y" }, font: {}) }.text)
    assert_raise(ArgumentError.new("Elements::Shape takes :font or :text_font, not both")) { shape_class.new(font: {}, text_font: {}) }
    assert_raise(ArgumentError.new("Invalid Elements::Shape font: { size: }: 1400 (expected a number from 1 to 409, in points)")) { shape_class.new(font: { size: 1400 }) }
  end

  test "Shape takes paragraph: and holds it as the keywords of the 0.3 series" do
    shape_class = Xlsxrb::Elements::Shape
    shape = nil
    assert_equal("", capture_warnings { shape = shape_class.new(text: "x", paragraph: { alignment: :center, margin_left: 27, rtl: false, bullet: { type: :none } }) })
    held = { text: "x", text_align: "ctr", text_indent: { left: 342_900 }, text_rtl: 0, text_bullet: { type: "none" } }
    assert_equal(held, shape.to_h)
    assert_equal(shape, shape_class.new(**held))
    assert_equal({ text: "x", text_level: 1 }, shape.with(paragraph: { level: 1 }).to_h)
    assert_equal({ text: "x" }, shape.with(paragraph: nil).to_h)
    assert_equal("", shape_class.new(paragraph: { level: 1 }).text)
    assert_raise(ArgumentError.new("Elements::Shape takes :paragraph or :text_bullet, not both")) { shape_class.new(paragraph: {}, text_bullet: {}) }
    assert_raise(ArgumentError.new("Invalid Elements::Shape paragraph: { level: }: 9 (expected an Integer from 0 to 8)")) { shape_class.new(paragraph: { level: 9 }) }
  end

  test "Shape takes text_body: and holds it as the keywords of the 0.3 series" do
    shape_class = Xlsxrb::Elements::Shape
    shape = nil
    assert_equal("", capture_warnings { shape = shape_class.new(text: "x", text_body: { anchor: :center, upright: false, insets: { left: 7.2 }, autofit: :shape }) })
    held = { text: "x", text_anchor: "ctr", text_upright: 0, text_insets: { left: 91_440 }, autofit: "shape" }
    assert_equal(held, shape.to_h)
    assert_equal(shape, shape_class.new(**held))
    assert_equal({ text: "x", text_num_col: 2 }, shape.with(text_body: { column_count: 2 }).to_h)
    assert_equal({ text: "x" }, shape.with(text_body: nil).to_h)
    assert_equal("", shape_class.new(text_body: { wrap: :none }).text)
    assert_raise(ArgumentError.new("Elements::Shape takes :text_body or :text_insets, not both")) { shape_class.new(text_body: {}, text_insets: {}) }
    assert_raise(ArgumentError.new("Invalid Elements::Shape text_body: { column_count: }: 17 (expected an Integer from 1 to 16)")) { shape_class.new(text_body: { column_count: 17 }) }
  end

  test "Shape takes paragraphs: and holds it as text_paragraphs" do
    shape_class = Xlsxrb::Elements::Shape
    shape = nil
    paragraphs = [{ text: "a", paragraph: { alignment: :right } }, { runs: [{ text: "b", font: { bold: false } }] }]
    assert_equal("", capture_warnings { shape = shape_class.new(name: "n", paragraphs: paragraphs) })
    held = { name: "n", text_paragraphs: [{ text: "a", align: "r" }, { runs: [{ text: "b", font: { bold: 0 } }] }] }
    assert_equal(held, shape.to_h)
    assert_equal(shape, shape_class.new(**held))
    assert_nil(shape.text)
    assert_equal({ name: "n", text_paragraphs: [{}] }, shape.with(paragraphs: [{}]).to_h)
    assert_equal({ name: "n" }, shape.with(paragraphs: nil).to_h)
    # A text and paragraphs replace each other.
    assert_equal({ text: "y", text_paragraphs: nil }, shape_class.new(paragraphs: [{ text: "a" }]).with(text: "y").to_h)
    assert_equal({ text_paragraphs: [{ text: "a" }] }, shape_class.new(text: "x").with(paragraphs: [{ text: "a" }]).to_h)
    assert_raise(ArgumentError.new("Elements::Shape takes :paragraphs or :paragraph, not both")) { shape_class.new(paragraphs: [{}], paragraph: {}) }
    assert_raise(ArgumentError.new("Elements::Shape paragraphs: takes one paragraph or more")) { shape_class.new(paragraphs: []) }
    # A font given to a shape of several paragraphs has no paragraph to go to.
    assert_raise(ArgumentError.new("Elements::Shape takes :text_paragraphs or :font, not both")) { shape.with(font: { bold: true }) }
    assert_equal({ name: "n", text: "c", text_font: { bold: true } }, shape.with(paragraphs: nil, text: "c", font: { bold: true }).to_h)
  end

  test "Shape takes the renamed keywords and holds them as the keywords of the 0.3 series" do
    shape_class = Xlsxrb::Elements::Shape
    shape = nil
    given = { text_link: "$A$1", locks_text: false, no_group: true, no_rotation: true, adjust_values: [{ name: "adj", formula: "val 1" }] }
    assert_equal("", capture_warnings { shape = shape_class.new(name: "n", **given) })
    held = { name: "n", adjust_values: [{ name: "adj", fmla: "val 1" }], textlink: "$A$1", f_locks_text: 0, no_grp: true, no_rot: true }
    assert_equal(held, shape.to_h)
    assert_equal(shape, shape_class.new(**held))
    assert_equal("", capture_warnings { shape_class.new(**held) })
    assert_equal({ name: "n", textlink: "$A$1", f_locks_text: 0, no_grp: true }, shape.with(no_rotation: nil).to_h.except(:adjust_values))
    assert_raise(ArgumentError.new("Elements::Shape takes :no_group or :no_grp, not both")) { shape_class.new(no_group: true, no_grp: true) }
    assert_raise(ArgumentError.new("Missing Elements::Shape adjust_values: [{ name: }]")) { shape_class.new(adjust_values: [{ formula: "val 1" }]) }
  end

  test "Shape reads its effects, its text body, and the renamed keywords from what it holds" do
    elements = Xlsxrb::Elements
    shape = elements::Shape.new(
      text: "x", glow: { rad: 63_500, color: { scheme: "accent1" }, alpha: 40_000 }, reflection: {}, text_wrap: "none", text_upright: 0, text_insets: { left: 91_440 },
      autofit: "shape", textlink: "$A$1", f_locks_text: 0, no_grp: true, no_rot: false
    )
    effects = elements::DrawingEffects.new(glow: { radius: 5, color: { scheme: :accent1, alpha: 40 } }, reflection: {})
    assert_equal(effects, shape.effects)
    body = elements::DrawingTextBody.new(wrap: :none, upright: false, insets: { left: 7.2 }, autofit: { type: :shape })
    assert_equal(body, shape.text_body)
    assert_equal(["$A$1", false, true, false], [shape.text_link, shape.locks_text?, shape.no_group?, shape.no_rotation?])
    assert_equal(shape, shape.with(effects: shape.effects, text_body: shape.text_body))

    [elements::Shape.new, elements::Shape.new(title: "t"), elements::Shape.new(text: "x")].each do |plain|
      %i[effects text_body font paragraph end_paragraph_font text_link].each { |name| assert_nil(plain.public_send(name), name) }
      assert_equal([true, false, false], [plain.locks_text?, plain.no_group?, plain.no_rotation?])
    end
    # The writer writes the text body of a shape that holds a text only.
    assert_nil(shape.with(text: nil).text_body)
    assert_equal(body, elements::Shape.new(text_paragraphs: [{ text: "x" }], text_body: body).text_body)
    assert_nil(elements::Shape.new(text_paragraphs: [], text_wrap: "none").text_body)
  end

  test "Shape reads the font and the settings of its one paragraph, and the paragraphs of a text of several" do
    elements = Xlsxrb::Elements
    font = elements::DrawingFont.new(bold: true, size: 10.5)
    last = elements::DrawingFont.new(size: 9)
    paragraph = elements::DrawingParagraph.new(alignment: :center, level: 1)
    entry = elements::DrawingTextParagraph.new(text: "x", font: font, paragraph: paragraph, end_paragraph_font: last)
    held = { text_font: { bold: true, size: 1050 }, text_align: "ctr", text_level: 1, text_end_para_rpr: { size: 900 } }
    one = elements::Shape.new(text: "x", **held)
    given_as_paragraphs = elements::Shape.new(paragraphs: [entry])
    [one, given_as_paragraphs].each do |shape|
      assert_equal([font, paragraph, last, [entry]], [shape.font, shape.paragraph, shape.end_paragraph_font, shape.paragraphs])
      assert_true(shape.paragraphs.frozen?)
    end
    assert_equal(one, one.with(font: one.font, paragraph: one.paragraph, end_paragraph_font: one.end_paragraph_font))
    assert_equal([elements::DrawingTextParagraph.new(text: "x")], elements::Shape.new(text: "x").paragraphs)
    assert_equal([elements::DrawingTextParagraph.new(text: "")], elements::Shape.new(text: "", title: "t").paragraphs)
    [elements::Shape.new, elements::Shape.new(text_paragraphs: []), elements::Shape.new(**held)].each { |shape| assert_nil(shape.paragraphs) }

    run = { text: "bold", font: { bold: true } }
    several = elements::Shape.new(paragraphs: [{ text: "x", font: font }, { runs: [{ text: "plain " }, run], paragraph: paragraph }])
    assert_equal([nil, nil, nil], [several.font, several.paragraph, several.end_paragraph_font])
    assert_equal([nil, true], [several.paragraphs[1].text, several.paragraphs[1].runs[1].font.bold?])
    assert_equal(several, several.with(paragraphs: several.paragraphs))
  end

  test "Shape takes line: and fill: and holds them as the keywords of the 0.3 series" do
    shape_class = Xlsxrb::Elements::Shape
    elements = Xlsxrb::Elements
    line = { color: { scheme: :accent1, alpha: 50 }, width: 1.5, dash: :system_dash, cap: :round, compound: :double, alignment: :inset, join: :miter, miter_limit: 800,
             head_end: { type: :triangle, width: :small }, tail_end: { length: :large } }
    held_line = { line_width: 19_050, line_dash: "sysDash", line_cap: "rnd", line_compound: "dbl", line_align: "in", line_join: "miter", line_miter_limit: 800_000,
                  head_end: { type: "triangle", w: "sm" }, tail_end: { len: "lg" }, line_color: { scheme: "accent1" }, line_alpha: 50_000 }
    shape = nil
    assert_equal("", capture_warnings { shape = shape_class.new(name: "n", line: line, fill: { color: "ff0000" }) })
    assert_equal({ name: "n", **held_line, fill_color: "FF0000" }, shape.to_h)
    assert_equal(shape_class.new(name: "n", **held_line, fill_color: "FF0000"), shape)
    assert_equal(shape, shape_class.new(**shape.to_h))
    assert_equal(shape, without_warnings { shape_class.new(name: "n", options: { line: line }, fill: elements::DrawingFill.new(color: "FF0000")) })
    assert_equal(elements::DrawingLine.new(**line), shape.line)
    assert_equal(elements::DrawingFill.new(color: "FF0000"), shape.fill)
    assert_true(shape.frozen?)

    # Each reader gives what the shape holds, whatever keyword gave it, and nil for a shape that holds none.
    assert_nil(shape_class.new(name: "n").line)
    assert_nil(shape_class.new(name: "n").fill)
    assert_nil(shape_class.new(name: "n", fill: {}, line: {}).fill)
    assert_equal({ name: "n" }, shape_class.new(name: "n", fill: {}, line: {}).to_h)
    assert_equal(elements::DrawingLine.new(none: true), shape_class.new(no_line: true, line_width: 5).line)
    assert_equal(elements::DrawingLine.new(width: 1), shape_class.new(no_line: false, line_width: 12_700).line)
    assert_equal(elements::DrawingFill.new(color: "FF0000"), shape_class.new(no_fill: false, fill_color: "FF0000").fill)
    assert_equal(elements::DrawingLine.new(custom_dash: [{ dash: 300, space: 100 }]), shape_class.new(line_custom_dash: [{ d: 300_000, sp: 100_000 }], line_dash: "dash").line)
    assert_equal(elements::DrawingLine.new(color: { rgb: "00FF00", transforms: [{ type: :tint, value: 10 }] }), shape_class.new(line_color: "00FF00", line_color_transforms: [{ type: "tint", val: 10_000 }]).line)
    assert_equal(elements::DrawingFill.new(none: true), shape_class.new(no_fill: true, fill_color: "FF0000").fill)
    color = { scheme: :accent2, alpha: 25, transforms: [{ type: :luminance_modulation, value: 75 }] }
    assert_equal(elements::DrawingFill.new(color: color), shape_class.new(fill_color: { scheme: "accent2" }, fill_alpha: 25_000, fill_color_transforms: [{ type: "lumMod", val: 75_000 }]).fill)
    gradient = { stops: [{ position: 0, color: "FF0000" }, { position: 100, color: "0000FF" }], angle: 90, scaled: false }
    assert_equal(elements::DrawingFill.new(gradient: gradient), shape_class.new(gradient_fill: { stops: [{ pos: 0, color: "FF0000" }, { pos: 100_000, color: "0000FF" }], angle: 5_400_000 }).fill)
    assert_equal(elements::DrawingFill.new(pattern: { preset: :percent5, foreground_color: "FF0000" }), shape_class.new(pattern_fill: { preset: "pct5", fg_color: "FF0000" }).fill)
    assert_equal(shape_class.new(fill: { gradient: gradient }), shape_class.new(fill: shape_class.new(fill: { gradient: gradient }).fill))
    assert_equal(shape, shape_class.new(name: "n", line: shape.line, fill: shape.fill))

    # with replaces everything the shape holds for the part, and nil clears it.
    changed = shape.with(line: { width: 2 }, fill: { none: true })
    assert_equal({ name: "n", line_width: 25_400, no_fill: true }, changed.to_h)
    assert_equal({ name: "n", fill_color: "FF0000" }, shape.with(line: nil).to_h)
    assert_equal({ name: "n", **held_line }, shape.with(fill: nil).to_h)
    assert_equal({ name: "m", **held_line, fill_color: "FF0000" }, shape.with(name: "m").to_h)
    assert_equal({ name: "n", **held_line, fill_color: "00FF00", no_fill: true }, shape.with(fill_color: "00FF00", no_fill: true).to_h)
    assert_same(shape, shape.with)
    assert_equal({ fill_color: "FF0000" }, shape_class.new.with(fill: { color: :red }).to_h)

    assert_raise(ArgumentError.new("Elements::Shape takes :line or :line_width, not both")) { shape_class.new(line: {}, line_width: 1) }
    assert_raise(ArgumentError.new("Elements::Shape takes :fill or :fill_color, not both")) { shape.with(fill: {}, fill_color: "00FF00") }
    assert_raise(ArgumentError.new("Invalid Elements::Shape line: { width: }: 12700 (expected a number from 0 to 1584, in points)")) { shape_class.new(line: { width: 12_700 }) }
    assert_raise(ArgumentError.new("unknown keyword: :fill_color for Elements::Shape fill:; use :color")) { shape_class.new(fill: { fill_color: "FF0000" }) }
  end

  # The classes that hold options besides their attributes, each with one that is written. A rule has none.
  OPTIONS_CLASSES = {
    Xlsxrb::Elements::Chart => :style, Xlsxrb::Elements::Shape => :rotation, Xlsxrb::Elements::PivotTable => :indent, Xlsxrb::Elements::ConditionalFormat => nil
  }.freeze

  test "Chart, Shape, PivotTable, and ConditionalFormat warn for reading options, which leaves in 0.4.0, at the line that reads it" do
    omit "Under RBS runtime checks the caller the library asks about is their wrapper, so its own calls warn as calls from outside do" if defined?(RBS::Test)
    # Under RBS runtime checks the caller of a method is the wrapper, so the line is compared without them.
    place = ->(warnings) { defined?(RBS::Test) ? nil : warnings[/\A(.*?): warning: /, 1] }
    attribute = ->(klass) { klass.equal?(Xlsxrb::Elements::ConditionalFormat) ? :sqref : :name }
    OPTIONS_CLASSES.each do |klass, option|
      name = klass.name.delete_prefix("Xlsxrb::")
      record = without_warnings { klass.new(attribute.call(klass) => "A1", option || :custom => 1) }
      read = nil
      line = __LINE__ + 1
      warnings = capture_warnings { read = record.options }
      assert_equal({ option || :custom => 1 }, read)
      assert_equal("[Xlsxrb DEPRECATION] #{name}#options is deprecated and will be removed in 0.4.0; " \
                   "read an option from to_h, which holds each one under its own key.\n", warnings.sub(/\A.*?: warning: /, ""))
      assert_include([nil, "#{__FILE__}:#{line}"], place.call(warnings))
      # to_h holds the option under its own key and does not warn, and neither do ==, hash, and inspect.
      quiet = capture_warnings do
        assert_equal(1, record.to_h[option || :custom])
        assert_equal(record, klass.new(**record.to_h)) if option
        assert_equal(record.hash, klass.new(**record.to_h).hash) if option
        assert_equal(record, record.with(**record.to_h))
        record.inspect
      end
      assert_equal("", quiet)
    end
  end

  test "Chart, Shape, PivotTable, and ConditionalFormat warn for an options Hash given to new or with, at the line that gives it" do
    omit "Under RBS runtime checks the caller the library asks about is their wrapper, so its own calls warn as calls from outside do" if defined?(RBS::Test)

    place = ->(warnings) { defined?(RBS::Test) ? nil : warnings[/\A(.*?): warning: /, 1] }
    attribute = ->(klass) { klass.equal?(Xlsxrb::Elements::ConditionalFormat) ? :sqref : :name }
    OPTIONS_CLASSES.each do |klass, option|
      message = "[Xlsxrb DEPRECATION] options: for #{klass.name.delete_prefix("Xlsxrb::")} is deprecated and will be removed in 0.4.0; " \
                "pass its keys as keywords instead.\n"
      record = nil
      line = __LINE__ + 1
      warnings = capture_warnings { record = klass.new(options: { custom: 1 }) }
      assert_equal(message, warnings.sub(/\A.*?: warning: /, ""))
      assert_include([nil, "#{__FILE__}:#{line}"], place.call(warnings))
      changed = nil
      line = __LINE__ + 1
      warnings = capture_warnings { changed = record.with(options: { custom: 2 }) }
      assert_equal(message, warnings.sub(/\A.*?: warning: /, ""))
      assert_include([nil, "#{__FILE__}:#{line}"], place.call(warnings))
      # The keys given as keywords make the same object and do not warn, and neither does a change of
      # another attribute, although with gives the options Hash it holds to new.
      assert_equal([record, changed], without_warnings { [klass.new(custom: 1), klass.new(custom: 2)] })
      quiet = capture_warnings do
        assert_equal(klass.new(option => 1), klass.new.with(option => 1)) if option
        assert_equal({ attribute.call(klass) => "A1", custom: 1 }, record.with(attribute.call(klass) => "A1").to_h.slice(attribute.call(klass), :custom))
        assert_equal(klass.new, klass.new(options: nil))
        assert_equal(klass.new, record.with(options: nil))
      end
      assert_equal("", quiet)
    end
  end

  test "Chart, Shape, PivotTable, and ConditionalFormat warn for a keyword they do not have, given to new or with, and hold it" do
    omit "Under RBS runtime checks the caller the library asks about is their wrapper, so its own calls warn as calls from outside do" if defined?(RBS::Test)

    unknown = ->(key, klass, hint = ".") { "unknown keyword: #{key.inspect} for #{klass}#{hint} It will be rejected in version 0.4.0." }
    types = Xlsxrb::Elements
    {
      types::Chart => [:titel, "; did you mean :title?"], types::Shape => [:rotaton, "; did you mean :rotation?"],
      types::PivotTable => [:row_feilds, "; did you mean :row_fields?"], types::ConditionalFormat => [:operater, "; did you mean :operator?"]
    }.each do |klass, (misspelled, hint)|
      assert_deprecated(unknown.call(misspelled, klass, hint)) { assert_equal({ misspelled => 1 }, klass.new(misspelled => 1).to_h.slice(misspelled)) }
      record = nil
      assert_deprecated(unknown.call(:zzzzzz, klass)) { record = klass.new.with(zzzzzz: 1) }
      assert_equal("", capture_warnings { assert_equal(record, record.with(zzzzzz: 1)) })
      assert_equal("", capture_warnings { klass.new(zzzzzz: nil) })
    end
    # The options that a file gives and that change nothing are held, and warn when they are changed.
    pivot = types::PivotTable.new(fields: %w[a b], cache_id: 1, col_fields: [0])
    message = ->(key, hint) { "keyword #{key.inspect} for Elements::PivotTable#with is not written to the file#{hint}. It will be rejected in version 0.4.0." }
    assert_equal("", capture_warnings { pivot.with(**pivot.to_h) })
    assert_deprecated(message.call(:fields, "; use field_names:")) { pivot.with(fields: %w[a c]) }
    assert_deprecated(message.call(:col_fields, "; use column_fields:")) { pivot.with(col_fields: [1]) }
    assert_deprecated(message.call(:cache_id, "")) { pivot.with(cache_id: 2) }
  end

  test "SortState, SparklineGroup, and Table warn for a keyword they do not have, given to new or with" do
    types = Xlsxrb::Elements
    unknown = ->(key, klass, hint = ".") { "unknown keyword: #{key.inspect} for #{klass}#{hint} It will be rejected in version 0.4.0." }
    # Under RBS runtime checks the call of new inside with warns too.
    warned = ->(message, &block) { defined?(RBS::Test) ? assert_include(capture_warnings(&block), message) : assert_deprecated(message, &block) }
    {
      types::SortState => [{ ref: "A1:B2" }, :reff, "; did you mean :ref?", { sort_conditions: :conditions }],
      types::SparklineGroup => [{ line_weight: 1.5 }, :line_wieght, "; did you mean :line_weight?", { max: :manual_max, min: :manual_min, display_empty: :display_empty_cells_as }],
      types::Table => [{ ref: "A1:B2" }, :header_row_shwn, "; did you mean :header_row_shown?", { style: :style_info }]
    }.each do |klass, (attributes, misspelled, hint, aliases)|
      record = klass.new(**attributes)
      # The keyword is dropped, as in 0.3.3: the object made is the one without it.
      assert_deprecated(unknown.call(misspelled, klass, hint)) { assert_equal(record, klass.new(**attributes, misspelled => 1)) }
      warned.call(unknown.call(misspelled, klass, hint)) { assert_equal(record, record.with(misspelled => 1)) }
      assert_deprecated(unknown.call(:zzzzzz, klass)) { assert_equal(record, klass.new(**attributes, zzzzzz: nil)) }
      aliases.each do |old, member|
        assert_deprecated(unknown.call(old, klass, "; use #{member.inspect}.")) { klass.new(old => nil) }
        warned.call(unknown.call(old, klass, "; use #{member.inspect}.")) { record.with(old => nil) }
      end
      quiet = capture_warnings do
        assert_equal(record, klass.new(**record.to_h))
        assert_equal(record, record.with(**attributes))
      end
      assert_equal("", quiet)
    end
    # A flag of a table that is not one of its attributes, and an old name next to the new one, which is read instead.
    quiet = capture_warnings do
      assert_equal(0, types::Table.new(header_row_shown: false).header_row_count)
      assert_equal(5, types::SparklineGroup.new(max: 1, manual_max: 5).manual_max)
    end
    assert_equal("", quiet)
  end

  test "UnknownKeywords.warn warns once for each keyword that is not allowed, in the order given" do
    klass = Class.new do
      const_set(:ALLOWED_KEYWORDS, %i[size].freeze)
      const_set(:KEY_ALIASES, { sz: :size }.freeze)

      def self.to_s
        "Sample"
      end
    end
    messages = ->(kwargs) { capture_warnings { Xlsxrb::Elements::UnknownKeywords.warn(klass, kwargs) }.lines.map { |line| line.sub(/\A.*?: warning: /, "") } }
    zzz = "[Xlsxrb DEPRECATION] unknown keyword: :zzz for Sample. It will be rejected in version 0.4.0.\n"
    old = "[Xlsxrb DEPRECATION] unknown keyword: :sz for Sample; use :size. It will be rejected in version 0.4.0.\n"
    sise = "[Xlsxrb DEPRECATION] unknown keyword: :sise for Sample; did you mean :size? It will be rejected in version 0.4.0.\n"
    assert_equal([zzz, old, sise], messages.call({ zzz: 1, sz: 2, sise: false }))
    assert_equal([zzz], messages.call({ sz: 2, size: 1, zzz: nil }))
    assert_equal([], messages.call({ size: 1 }))
  end

  test "a workbook with a sort state, a sparkline group, and a table is built, written, and read without a warning" do
    omit "Under RBS runtime checks the caller the library asks about is their wrapper, so its own calls warn as calls from outside do" if defined?(RBS::Test)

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
    omit "Under RBS runtime checks the caller the library asks about is their wrapper, so its own calls warn as calls from outside do" if defined?(RBS::Test)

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

  test "Cell warns for a style given to new or with and for reading it, which leave in 0.4.0, at the line of the call" do
    omit "Under RBS runtime checks the caller the library asks about is their wrapper, so its own calls warn as calls from outside do" if defined?(RBS::Test)

    # Under RBS runtime checks the caller of a method is the wrapper, so the line is compared without them.
    place = ->(warnings) { defined?(RBS::Test) ? nil : warnings[/\A(.*?): warning: /, 1] }
    keyword = "[Xlsxrb DEPRECATION] style: for Elements::Cell is deprecated and will be removed in 0.4.0; " \
              "give the Integer index of a style in the styles of the workbook as style_index: instead.\n"
    cell = nil
    line = __LINE__ + 1
    warnings = capture_warnings { cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, style: :bold) }
    assert_equal(keyword, warnings.sub(/\A.*?: warning: /, ""))
    assert_include([nil, "#{__FILE__}:#{line}"], place.call(warnings))
    changed = nil
    line = __LINE__ + 1
    warnings = capture_warnings { changed = cell.with(style: "title") }
    assert_equal(keyword, warnings.sub(/\A.*?: warning: /, ""))
    assert_include([nil, "#{__FILE__}:#{line}"], place.call(warnings))
    assert_equal(keyword, capture_warnings { Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, style: false) }.sub(/\A.*?: warning: /, ""))
    read = nil
    line = __LINE__ + 1
    warnings = capture_warnings { read = [cell.style, changed.style] }
    assert_equal([:bold, "title"], read)
    assert_equal("[Xlsxrb DEPRECATION] Elements::Cell#style is deprecated and will be removed in 0.4.0; " \
                 "read style_index, the index of the style in the styles of the workbook.\n" * 2, warnings.gsub(/^.*?: warning: /, ""))
    assert_include([nil, "#{__FILE__}:#{line}"], place.call(warnings))
    # A change of another attribute gives the style the cell holds to new and does not warn, and
    # neither do a style of nil, the reader the library uses, to_h, ==, hash, deconstruct, and inspect.
    quiet = capture_warnings do
      assert_equal(:bold, cell.with(value: 1).unresolved_style)
      assert_nil(cell.with(style: nil).unresolved_style)
      assert_nil(Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, style: nil).unresolved_style)
      assert_equal(:bold, cell.to_h[:style])
      assert_equal([cell, cell.hash], [cell.with(value: nil), cell.with(value: nil).hash])
      assert_equal(:bold, cell.deconstruct[4])
      cell.inspect
    end
    assert_equal("", quiet)
  end

  test "Cell#== and #hash compare every attribute but the raw value, and == takes a cell of a subclass and no other object" do
    given = {
      row_index: 1, column_index: 2, value: 3, formula: "A1", style: :bold, style_index: 4, unmapped_data: { u: 1 }, errors: ["e"],
      hyperlink: "http://a", comment: "c", raw_value: "3", number_format: "0.0", threaded_comments: [{ ref: "C2", text: "t" }]
    }
    make = ->(klass, **changes) { without_warnings { klass.new(**given, **changes) } }
    cell = make.call(Xlsxrb::Elements::Cell)
    same = make.call(Xlsxrb::Elements::Cell)
    assert_equal([true, true, true], [cell == same, cell.eql?(same), cell.hash == same.hash])
    changes = {
      row_index: 2, column_index: 3, value: 4, formula: "B1", style: :italic, style_index: 5, unmapped_data: { u: 2 }, errors: ["f"],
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

  test "Cell, Row, and Column warn for a style index that is not an Integer, which 0.4.0 rejects, at the line of the call" do
    omit "Under RBS runtime checks the caller the library asks about is their wrapper, so its own calls warn as calls from outside do" if defined?(RBS::Test)

    place = ->(warnings) { defined?(RBS::Test) ? nil : warnings[/\A(.*?): warning: /, 1] }
    makers = {
      Xlsxrb::Elements::Cell => ->(**kwargs) { Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, **kwargs) },
      Xlsxrb::Elements::Row => ->(**kwargs) { Xlsxrb::Elements::Row.new(index: 0, **kwargs) },
      Xlsxrb::Elements::Column => ->(**kwargs) { Xlsxrb::Elements::Column.new(index: 0, **kwargs) }
    }
    makers.each do |klass, make|
      message = lambda do |value|
        "[Xlsxrb DEPRECATION] style_index: #{value.inspect} for #{klass.name.delete_prefix("Xlsxrb::")} is deprecated; " \
          "give the Integer index of a style in the styles of the workbook, or nil. It will be rejected in version 0.4.0.\n"
      end
      ["title", :title, { bold: true }, 1.0].each do |value|
        record = nil
        warnings = capture_warnings { record = make.call(style_index: value) }
        assert_equal(message.call(value), warnings.sub(/\A.*?: warning: /, ""))
        assert_include([nil, __FILE__], place.call(warnings)&.sub(/:\d+\z/, ""))
        assert_equal(value, record.style_index)
        changed = nil
        line = __LINE__ + 1
        warnings = capture_warnings { changed = make.call.with(style_index: value) }
        assert_equal(message.call(value), warnings.sub(/\A.*?: warning: /, ""))
        assert_include([nil, "#{__FILE__}:#{line}"], place.call(warnings))
        assert_equal(record, changed)
        # A change of another attribute gives the style index the object holds to new and does not warn.
        assert_equal("", capture_warnings { assert_equal(value, record.with(unmapped_data: { a: 1 }).style_index) })
      end
      quiet = capture_warnings do
        assert_equal([3, nil, 4, nil], [make.call(style_index: 3), make.call(style_index: nil), make.call.with(style_index: 4), make.call(style_index: 3).with(style_index: nil)].map(&:style_index))
      end
      assert_equal("", quiet)
    end
    both = capture_warnings { Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, style: :bold, style_index: :title) }
    assert_equal(["style: for Elements::Cell is", "style_index: :title for Elements::Cell is"], both.lines.map { |line| line[/DEPRECATION\] (.*?) deprecated/, 1] })
  end

  test "a workbook built with style names and inline styles for cells, rows, and columns warns for none of them" do
    omit "Under RBS runtime checks the caller the library asks about is their wrapper, so its own calls warn as calls from outside do" if defined?(RBS::Test)

    warnings = capture_warnings do
      built = Xlsxrb.build do |b|
        b.style(:head, bold: true)
        b.sheet("S") do |s|
          s.column(0, column_style: :head)
          s.column(1, column_style: { italic: true })
          s.row([1, 2], cell_styles: [:head, { italic: true }], row_style: :head)
          assert_equal([:head, { italic: true }], s.columns.map(&:style_index))
        end
      end
      sheet = built.sheets.first
      assert_true([sheet.columns, sheet.rows, sheet.rows.first.cells].flatten.all? { |part| part.style_index.is_a?(Integer) })
      Xlsxrb.write(StringIO.new, built)
    end
    assert_equal("", warnings)
  end

  test "SheetProperties warns for a nested property Hash given to new or with that says what its own keywords do not, at the line that gives it" do
    omit "Under RBS runtime checks the caller the library asks about is their wrapper, so its own calls warn as calls from outside do" if defined?(RBS::Test)

    # Under RBS runtime checks the caller of a method is the wrapper, so the line is compared without them.
    place = ->(warnings) { defined?(RBS::Test) ? nil : warnings[/\A(.*?): warning: /, 1] }
    klass = Xlsxrb::Elements::SheetProperties
    page = "[Xlsxrb DEPRECATION] page_setup_properties: for Elements::SheetProperties is deprecated and will be removed in 0.4.0; " \
           "give fit_to_page: and auto_page_breaks: instead.\n"
    outline = "[Xlsxrb DEPRECATION] outline_properties: for Elements::SheetProperties is deprecated and will be removed in 0.4.0; " \
              "give apply_styles:, summary_below:, summary_right:, and show_outline_symbols: instead.\n"
    messages = ->(warnings) { warnings.lines.map { |line| line.sub(/\A.*?: warning: /, "") } }
    properties = nil
    line = __LINE__ + 1
    warnings = capture_warnings { properties = klass.new(page_setup_properties: { fit_to_page: true }, outline_properties: { summary_below: false }) }
    assert_equal([page, outline], messages.call(warnings))
    assert_include([nil, "#{__FILE__}:#{line}"], place.call(warnings))
    assert_equal([true, false], [properties.fit_to_page?, properties.summary_below?])
    line = __LINE__ + 1
    warnings = capture_warnings { klass.new.with(outline_properties: Class.new(Hash)[summary_right: false]) }
    assert_equal([outline], messages.call(warnings))
    assert_include([nil, "#{__FILE__}:#{line}"], place.call(warnings))
    # One property that the keywords of its own do not give is enough.
    assert_equal([page], messages.call(capture_warnings { klass.new(page_setup_properties: { fit_to_page: true, auto_page_breaks: false }, fit_to_page: true) }))
    assert_equal([page], messages.call(capture_warnings { klass.new(page_setup_properties: { fit_to_page: true, auto_page_breaks: false }, auto_page_breaks: false) }))
    # A Hash that repeats the keywords of its own is what to_h returns, and it does not warn. Neither
    # do nil, an empty Hash, the keywords alone, and a change of another attribute.
    quiet = capture_warnings do
      assert_equal(properties, klass.new(**properties.to_h))
      assert_equal(properties, properties.with(**properties.to_h))
      assert_equal(klass.new(fit_to_page: true, summary_below: false), klass.new(page_setup_properties: nil, fit_to_page: true, summary_below: false, outline_properties: {}).with(outline_properties: nil))
      assert_equal([Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), true], properties.with(tab_color: "FF0000").then { |changed| [changed.tab_color, changed.fit_to_page?] })
    end
    assert_equal("", quiet)
    # Something other than a Hash is not looked into, and the constructor raises for it as before.
    # RBS runtime checks reject it first, by the signature.
    assert_equal("", capture_warnings { assert_raise(TypeError) { klass.new(outline_properties: 5) } }) unless defined?(RBS::Test)
  end

  test "sheet_properties of a built workbook and of a stream warns once for a nested property Hash, at the line that gives it" do
    omit "Under RBS runtime checks the caller the library asks about is their wrapper, so its own calls warn as calls from outside do" if defined?(RBS::Test)

    place = ->(warnings) { defined?(RBS::Test) ? nil : warnings[/\A(.*?): warning: /, 1] }
    message = "[Xlsxrb DEPRECATION] page_setup_properties: for sheet_properties is deprecated and will be removed in 0.4.0; " \
              "give fit_to_page: and auto_page_breaks: instead.\n"
    line = nil
    built = nil
    warnings = capture_warnings do
      built = Xlsxrb.build do |b|
        b.sheet("S") do |s|
          line = __LINE__ + 1
          s.sheet_properties(page_setup_properties: { fit_to_page: true })
          s.row([1])
        end
      end
    end
    assert_equal([message], warnings.lines.map { |text| text.sub(/\A.*?: warning: /, "") })
    assert_include([nil, "#{__FILE__}:#{line}"], place.call(warnings))
    assert_true(built.sheets.first.sheet_properties.fit_to_page?)
    warnings = capture_warnings do
      Xlsxrb.write(StringIO.new) do |w|
        w.sheet("S") do |s|
          line = __LINE__ + 1
          s.sheet_properties = { page_setup_properties: { fit_to_page: true } }
          s.row([1])
        end
      end
    end
    assert_equal([message], warnings.lines.map { |text| text.sub(/\A.*?: warning: /, "") })
    assert_include([nil, "#{__FILE__}:#{line}"], place.call(warnings))
    # The keywords alone do not warn, and neither do the sheet properties of another sheet.
    quiet = capture_warnings do
      Xlsxrb.build do |b|
        b.sheet("S") do |s|
          s.sheet_properties(fit_to_page: true, summary_below: false)
          s.sheet_properties = built.sheets.first.sheet_properties
          s.row([1])
        end
      end
    end
    assert_equal("", quiet)
  end

  test "SheetProperties warns for the nested property hashes, which leave in 0.4.0, at the line that reads them" do
    page = { fit_to_page: true }
    outline = { summary_below: false }
    properties = without_warnings { Xlsxrb::Elements::SheetProperties.new(page_setup_properties: page, outline_properties: outline) }
    # Under RBS runtime checks the caller of a method is the wrapper, so the line is compared without them.
    place = ->(warnings) { defined?(RBS::Test) ? nil : warnings[/\A(.*?): warning: /, 1] }
    read = nil
    line = __LINE__ + 1
    warnings = capture_warnings { read = properties.page_setup_properties }
    assert_equal([page, true, false], [read, read.frozen?, page.frozen?])
    assert_equal("[Xlsxrb DEPRECATION] Elements::SheetProperties#page_setup_properties is deprecated and will be removed in 0.4.0; " \
                 "read fit_to_page? and auto_page_breaks? instead.\n", warnings.sub(/\A.*?: warning: /, ""))
    assert_include([nil, "#{__FILE__}:#{line}"], place.call(warnings))
    line = __LINE__ + 1
    warnings = capture_warnings { read = properties.outline_properties }
    assert_equal([outline, true, false], [read, read.frozen?, outline.frozen?])
    assert_equal("[Xlsxrb DEPRECATION] Elements::SheetProperties#outline_properties is deprecated and will be removed in 0.4.0; " \
                 "read apply_styles?, summary_below?, summary_right?, and show_outline_symbols? instead.\n", warnings.sub(/\A.*?: warning: /, ""))
    assert_include([nil, "#{__FILE__}:#{line}"], place.call(warnings))
    # The flat attributes hold the same values and do not warn, and neither do to_h, ==, and inspect.
    quiet = capture_warnings do
      assert_equal([true, false], [properties.fit_to_page?, properties.summary_below?])
      assert_equal({ page_setup_properties: page, fit_to_page: true, outline_properties: outline, summary_below: false }, properties.to_h)
      assert_equal(properties, Xlsxrb::Elements::SheetProperties.new(**properties.to_h))
      properties.inspect
      properties.hash
    end
    assert_equal("", quiet)
    assert_equal([nil, nil], capture_warnings { read = Xlsxrb::Elements::SheetProperties.new.then { |empty| [empty.page_setup_properties, empty.outline_properties] } }.then { read })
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

  test "Workbook#sheet warns for a name that is another one of a sheet only in the way that Excel ignores" do
    workbook = Xlsxrb::Elements::Workbook.new(sheets: %w[Sales Ä 売上ア].map { |name| Xlsxrb::Elements::Worksheet.new(name: name) })
    { "sales" => "Sales", SALES: "Sales", "ä" => "Ä", "売上ｱ" => "売上ア" }.each do |given, name|
      message = "Elements::Workbook#sheet found no sheet #{given.to_s.inspect}, and will find #{name.inspect}, whose name is the same in Excel, in version 0.4.0. Give #{name.inspect} to get it now."
      assert_deprecated(message) { assert_nil(workbook.sheet(given)) }
      assert_deprecated(message) { assert_nil(workbook[given]) }
    end
    assert_equal("", capture_warnings do
      assert_equal(["Sales", "Ä", nil, nil, nil], ["Sales", :Ä, "Sale", "", 5].map { |given| workbook[given]&.name })
      assert_nil(Xlsxrb::Elements::Workbook.new(sheets: [])["Sales"])
      assert_nil(Xlsxrb::Elements::Workbook.new(sheets: [Xlsxrb::Elements::Worksheet.new(name: nil)])["Sales"])
    end)
    # Two sheets of a file may have names that differ by case only, and each is found by its own.
    both = Xlsxrb::Elements::Workbook.new(sheets: %w[a A].map { |name| Xlsxrb::Elements::Worksheet.new(name: name) })
    assert_equal("", capture_warnings { assert_equal(%w[A a], [both["A"].name, both["a"].name]) })
  end

  test "PivotTable#destination is the place of a pivot table, and ref warns" do
    pivot = Xlsxrb::Elements::PivotTable
    both = pivot.new(ref: "A1", destination: "A1")
    assert_equal(["E1", { destination: "E1" }], pivot.new(destination: "E1").then { |table| [table.destination, table.deconstruct_keys([:destination])] })
    [pivot.new(ref: "E1"), pivot.new(ref: "A1").with(destination: "E1"), pivot.new(destination: "A1").with(ref: "E1"), both.with(ref: "E1"), both.with(destination: "E1")].each do |table|
      assert_equal("", capture_warnings { assert_equal(["E1", { destination: "E1" }], [table.destination, table.deconstruct_keys([:destination])]) })
      assert_deprecated("Elements::PivotTable#ref is deprecated and will be removed in 0.4.0; use destination.") { assert_equal("E1", table.ref) }
    end
    assert_nil(pivot.new.destination)
    assert_nil(pivot.new(tag: "t").destination)
  end

  test "PivotTable#style_info is the style and its flags, and the flags of the pivot table itself warn" do
    omit "Under RBS runtime checks the caller the library asks about is their wrapper, so its own calls warn as calls from outside do" if defined?(RBS::Test)

    pivot = Xlsxrb::Elements::PivotTable
    info = Xlsxrb::Elements::PivotTableStyleInfo
    assert_equal("", capture_warnings do
      assert_nil(pivot.new.style_info)
      assert_nil(pivot.new(tag: "t").style_info)
      assert_nil(without_warnings { pivot.new(style_info: 5) }.style_info)
      [{ style_info: "S" }, { pivot_table_style: "S" }, { style_info: { name: "S" } }, { style_info: info.new(name: "S") }].each { |given| assert_equal(info.new(name: "S"), pivot.new(**given).style_info) }
      full = { name: "S", show_row_headers: true, show_column_headers: false, show_row_stripes: true, show_column_stripes: false, show_last_column: true }
      table = pivot.new(style_info: full)
      assert_equal([info.new(**full), table.style_info], [table.style_info, table.with(style_info: table.style_info).style_info])
      assert_equal(info.new(**full, show_column_headers: true), table.with(show_column_headers: true).style_info)
      assert_equal(info.new(show_row_stripes: false), pivot.new(show_row_stripes: false).style_info)
      assert_equal([{ style_info: table.style_info }, {}, true], [table.deconstruct_keys([:style_info]), table.deconstruct_keys([]), table.deconstruct_keys(nil).key?(:name)])
    end)
    assert_raise(ArgumentError.new("Elements::PivotTable takes :style_info or :pivot_table_style, not both")) { pivot.new(style_info: "S", pivot_table_style: "S") }
    table = pivot.new(style_info: { show_row_headers: true, show_column_headers: true, show_row_stripes: true, show_column_stripes: true })
    removed = "is deprecated and will be removed in 0.4.0; use"
    assert_deprecated("Elements::PivotTable#show_row_headers? #{removed} style_info&.show_row_headers?.") { assert_true(table.show_row_headers?) }
    assert_deprecated("Elements::PivotTable#show_column_headers? #{removed} style_info&.show_column_headers?.") { assert_true(table.show_column_headers?) }
    assert_deprecated("Elements::PivotTable#show_row_stripes? #{removed} style_info&.show_row_stripes?.") { assert_true(table.show_row_stripes?) }
    assert_deprecated("Elements::PivotTable#show_column_stripes? #{removed} style_info&.show_column_stripes?.") { assert_true(table.show_column_stripes?) }
  end

  test "PivotTable predicates read the options a builder and the reader keep" do
    style = { show_row_headers: true, show_col_headers: true, show_row_stripes: true, show_col_stripes: true }
    predicates = %i[show_row_headers? show_column_headers? show_row_stripes? show_column_stripes?]
    read = ->(pivot_table) { predicates.map { |predicate| pivot_table.public_send(predicate) } }

    assert_equal([true, true, true, true], read.call(Xlsxrb::Elements::PivotTable.new(pivot_table_style: style)))
    style.each_key do |key|
      expected = style.keys.map { |other| other != key }
      assert_equal(expected, read.call(Xlsxrb::Elements::PivotTable.new(pivot_table_style: style.merge(key => false))), key.inspect)
      assert_equal(expected, read.call(Xlsxrb::Elements::PivotTable.new(pivot_table_style: style.except(key))), key.inspect)
    end
    # An attribute given by keyword wins over the style kept in the options.
    assert_equal([false, false, false, false],
                 read.call(Xlsxrb::Elements::PivotTable.new(show_row_headers: false, show_column_headers: false, show_row_stripes: false,
                                                            show_column_stripes: false, pivot_table_style: style)))
    all_off = style.transform_values { false }
    assert_equal([true, true, true, true],
                 read.call(Xlsxrb::Elements::PivotTable.new(show_row_headers: true, show_column_headers: true, show_row_stripes: true,
                                                            show_column_stripes: true, pivot_table_style: all_off)))
    # Options without a style, and a style that is not a Hash, leave the predicates false.
    assert_equal([false, false, false, false], read.call(Xlsxrb::Elements::PivotTable.new(tag: "t")))
    assert_equal([false, false, false, false], read.call(Xlsxrb::Elements::PivotTable.new(pivot_table_style: "PivotStyleLight16")))
    assert_equal([true, true, true, true], read.call(Xlsxrb::Elements::PivotTable.new(pivot_table_style: Class.new(Hash)[style])))

    assert_false(Xlsxrb::Elements::PivotTable.new(col_grand_totals: false).column_grand_totals?)
    assert_true(Xlsxrb::Elements::PivotTable.new(col_grand_totals: true).column_grand_totals?)
    assert_true(Xlsxrb::Elements::PivotTable.new(col_grand_totals: nil).column_grand_totals?)
    assert_true(Xlsxrb::Elements::PivotTable.new(tag: "t").column_grand_totals?)
    assert_true(Xlsxrb::Elements::PivotTable.new(column_grand_totals: true, col_grand_totals: false).column_grand_totals?)
    assert_false(Xlsxrb::Elements::PivotTable.new(column_grand_totals: false, col_grand_totals: true).column_grand_totals?)
  end

  test "PivotTable holds its data fields as PivotDataFields and keeps extra options" do
    field = Xlsxrb::Elements::PivotDataField.new(field: 1)
    fields = [{ field: 0, subtotal: "countNums" }, field]
    pivot = without_warnings { Xlsxrb::Elements::PivotTable.new(data_fields: fields, options: { a: 1 }, b: 2) }
    assert_equal([Xlsxrb::Elements::PivotDataField.new(field: 0, subtotal: :count_nums), field], pivot.data_fields)
    assert_same(field, pivot.data_fields[1])
    assert_true(pivot.data_fields.frozen?)
    assert_equal([{ field: 0, subtotal: "countNums" }, field], fields)
    # to_h gives the data fields as the Hashes the constructor takes.
    assert_equal([{ field: 0, subtotal: :count_nums }, { field: 1 }], pivot.to_h[:data_fields])
    assert_equal(pivot, Xlsxrb::Elements::PivotTable.new(**pivot.to_h))
    assert_not_equal(pivot, pivot.with(data_fields: [{ field: 0 }, field]))
    assert_equal([], Xlsxrb::Elements::PivotTable.new(data_fields: []).data_fields)
    unless defined?(RBS::Test)
      error = assert_raise(ArgumentError) { Xlsxrb::Elements::PivotTable.new(data_fields: ["Plain"]) }
      assert_equal('data_fields must hold Elements::PivotDataField or Hash values (got "Plain")', error.message)
      error = assert_raise(ArgumentError) { Xlsxrb::Elements::PivotTable.new(data_fields: { field: 0 }) }
      assert_equal("data_fields must be an Array or nil (got #{{ field: 0 }.inspect})", error.message)
    end
    error = assert_raise(ArgumentError) { Xlsxrb::Elements::PivotTable.new(data_fields: [{ fld: 0 }]) }
    assert_equal("unknown keyword: :fld for Xlsxrb::Elements::PivotDataField", error.message)
    assert_equal({ a: 1, b: 2 }, options_of(pivot))
    assert_nil(options_of(Xlsxrb::Elements::PivotTable.new))
    assert_nil(Xlsxrb::Elements::PivotTable.new.data_fields)
    assert_equal({ a: 1, b: 2 }, options_of(without_warnings { Xlsxrb::Elements::Shape.new(options: { a: 1 }, b: 2) }))
    assert_nil(options_of(Xlsxrb::Elements::Shape.new))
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
    column = Xlsxrb::Elements::TableColumn.new(name: "A")
    style = Xlsxrb::Elements::TableStyleInfo.new(name: "TableStyleLight1", show_row_stripes: true)
    table = Xlsxrb::Elements::Table.new(columns: [column, { name: "B" }], style_info: { name: "TableStyleLight1", show_row_stripes: true })
    assert_same(column, table.columns.first)
    assert_equal(Xlsxrb::Elements::TableColumn.new(name: "B"), table.columns.last)
    assert_equal(style, table.style_info)
    assert_same(style, Xlsxrb::Elements::Table.new(style_info: style).style_info)
    assert_nil(Xlsxrb::Elements::Table.new.style_info)
    assert_equal([], Xlsxrb::Elements::Table.new.columns)
  end

  test "Table.style_info_from adds the root flags to a style name only" do
    flags = { show_first_column: true, show_last_column: false, show_row_stripes: true, show_column_stripes: false }
    from = Xlsxrb::Elements::Table.method(:style_info_from)
    assert_equal({ name: "TableStyleLight1", **flags }, from.call({ style: :TableStyleLight1, ref: "A1:B2", **flags }))
    assert_equal({ name: "TableStyleLight1" }, from.call({ style: "TableStyleLight1" }))
    info = Xlsxrb::Elements::TableStyleInfo.new(name: "TableStyleLight1")
    assert_same(info, from.call({ style: info, **flags }))
    assert_equal({ name: "TableStyleLight1" }, from.call({ style: { name: "TableStyleLight1" }, **flags }))
    assert_nil(from.call(flags))
  end

  test "ThreadedComment converts to its text" do
    assert_equal("hi", Xlsxrb::Elements::ThreadedComment.new(text: "hi").to_s)
    assert_equal("", Xlsxrb::Elements::ThreadedComment.new.to_s)
  end

  test "PageBreak is manual when the flag is 1 or true" do
    { 1 => true, true => true, 0 => false, false => false, nil => false }.each do |given, expected|
      assert_equal(expected, Xlsxrb::Elements::PageBreak.new(manual: given).manual?, given.inspect)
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
    line = { rgb: "FF0000" }
    image = Xlsxrb::Elements::Image.new(filename: "a.png", line_color: line)
    assert_equal(line, held(image, :line_color))
    assert_equal([true, false], [held(image, :line_color).frozen?, line.frozen?])
    assert_equal([0, 0], [image.from_row, image.from_column])
    plain = Xlsxrb::Elements::Image.new(filename: "a.png", line_color: "FF0000")
    assert_equal("FF0000", held(plain, :line_color))
    assert_nil(held(plain, :src_rect))
  end

  test "Image reads its line, its source rectangle, and its opacity in points and percent" do
    elements = Xlsxrb::Elements
    image = elements::Image.new(filename: "a.png", line_color: { scheme: "accent1", transforms: [{ type: "alpha", val: 50_000 }] }, line_width: 19_050,
                                src_rect: { top: 10_000, left: 2_500 }, alpha_mod_fix: 75_000)
    assert_equal(elements::DrawingLine.new(color: { scheme: :accent1, alpha: 50 }, width: 1.5), image.line)
    assert_equal(elements::SourceRect.new(top: 10.0, left: 2.5), image.source_rect)
    assert_true(image.source_rect.eql?(elements::SourceRect.new(top: 10.0, left: 2.5)))
    assert_equal([75.0, Float], [image.alpha_modulation, image.alpha_modulation.class])
    assert_equal([true, true], [image.line, image.source_rect].map { |part| Ractor.shareable?(part) })
    assert_equal(elements::DrawingLine.new(width: 1), elements::Image.new(filename: "a.png", line_width: 12_700).line)
    assert_equal(elements::DrawingLine.new(color: "FF0000"), elements::Image.new(filename: "a.png", line_color: "FF0000").line)
    plain = elements::Image.new(filename: "a.png")
    assert_equal([nil, nil, nil], [plain.line, plain.source_rect, plain.alpha_modulation])
  end

  test "Image takes line:, source_rect:, and alpha_modulation: and holds them as line_color, line_width, src_rect, and alpha_mod_fix" do
    elements = Xlsxrb::Elements
    line = elements::DrawingLine.new(color: { scheme: :accent1, alpha: 50 }, width: 1.5)
    held = { line_color: { scheme: "accent1", transforms: [{ type: "alpha", val: 50_000 }] }, line_width: 19_050, src_rect: { top: 10_000, left: 2_500 }, alpha_mod_fix: 75_000 }
    image = elements::Image.new(filename: "a.png", line: line, source_rect: { top: 10, left: 2.5 }, alpha_modulation: 75)
    assert_equal(elements::Image.new(filename: "a.png", **held), image)
    assert_equal(held, image.to_h.slice(*held.keys))
    assert_equal(image, elements::Image.new(filename: "a.png", line: line.to_h, source_rect: image.source_rect, alpha_modulation: 75.0))
    assert_equal([line, 75.0], [image.line, image.alpha_modulation])
    # What an image holds is taken as before, without a warning, so that new(**to_h) gives the image.
    assert_equal("", capture_warnings { assert_equal(image, elements::Image.new(**image.to_h)) })
    assert_equal(%i[line source_rect alpha_modulation], elements::Image.const_get(:ALLOWED_KEYWORDS).last(3))

    # A keyword and the one it replaces are not taken together.
    { line: [{ width: 1 }, :line_color, "FF0000"], source_rect: [{ top: 1 }, :src_rect, { top: 1 }], alpha_modulation: [50, :alpha_mod_fix, 50_000] }.each do |name, (value, old, old_value)|
      error = assert_raise(ArgumentError) { elements::Image.new(filename: "a.png", name => value, old => old_value) }
      assert_equal("Elements::Image takes #{name.inspect} or #{old.inspect}, not both", error.message)
    end
    assert_raise(ArgumentError.new("Elements::Image takes :line or :line_width, not both")) { elements::Image.new(filename: "a.png", line: { color: "FF0000" }, line_width: 1) }
    # A value is checked as image checks it.
    assert_raise(ArgumentError.new("Invalid image line: { width: }: 12700 (expected a number from 0 to 1584, in points)")) { elements::Image.new(filename: "a.png", line: { width: 12_700 }) }
    assert_raise(ArgumentError.new("Invalid image alpha_modulation: 75000 (expected a number from 0 to 100, in percent)")) { elements::Image.new(filename: "a.png", alpha_modulation: 75_000) }
  end

  test "Image#with replaces what line:, source_rect:, and alpha_modulation: stand for, and clears it for nil" do
    elements = Xlsxrb::Elements
    image = elements::Image.new(filename: "a.png", line: { color: "FF0000", width: 1.5 }, source_rect: { top: 10 }, alpha_modulation: 75, title: "t")
    assert_same(image, image.with)
    assert_equal(image.to_h.merge(title: "u"), image.with(title: "u").to_h)
    assert_equal(image.to_h.merge(line_color: nil, line_width: 25_400), image.with(line: { width: 2 }).to_h)
    assert_equal(image.to_h.merge(line_color: nil, line_width: nil), image.with(line: nil).to_h)
    assert_equal(image.to_h.merge(src_rect: { left: 5000 }), image.with(source_rect: { left: 5 }).to_h)
    assert_equal(image.to_h.except(:src_rect), image.with(source_rect: nil).to_h.except(:src_rect))
    assert_nil(image.with(source_rect: nil).source_rect)
    assert_equal(image.to_h.merge(alpha_mod_fix: 50_000), image.with(alpha_modulation: 50).to_h)
    assert_nil(image.with(alpha_modulation: nil).alpha_modulation)
    assert_equal(image.to_h.merge(line_width: 1), image.with(line_width: 1).to_h)
    assert_raise(ArgumentError.new("Elements::Image takes :line or :line_color, not both")) { image.with(line: { width: 2 }, line_color: "00FF00") }
    assert_equal(image.to_h.merge(line_color: nil, line_width: 25_400), image.with(line: { width: 2 }, line_color: nil).to_h)
  end

  test "Image warns for the readers of line_color, line_width, src_rect, and alpha_mod_fix, which leave in 0.4.0, at the line that reads them" do
    color = { scheme: "accent1" }
    image = Xlsxrb::Elements::Image.new(filename: "a.png", line_color: color, line_width: 19_050, src_rect: { top: 10_000 }, alpha_mod_fix: 75_000)
    # Under RBS runtime checks the caller of a method is the wrapper, so the line is compared without them.
    place = ->(warnings) { defined?(RBS::Test) ? nil : warnings[/\A(.*?): warning: /, 1] }
    message = ->(name, advice) { "[Xlsxrb DEPRECATION] Elements::Image##{name} is deprecated and will be removed in 0.4.0; #{advice}\n" }
    read = nil
    line = __LINE__ + 1
    warnings = capture_warnings { read = image.line_color }
    assert_equal([color, true], [read, read.frozen?])
    assert_equal(message.call(:line_color, "read line, whose color holds it."), warnings.sub(/\A.*?: warning: /, ""))
    assert_include([nil, "#{__FILE__}:#{line}"], place.call(warnings))
    line = __LINE__ + 1
    warnings = capture_warnings { read = image.line_width }
    assert_equal(19_050, read)
    assert_equal(message.call(:line_width, "read line, whose width holds it in points."), warnings.sub(/\A.*?: warning: /, ""))
    assert_include([nil, "#{__FILE__}:#{line}"], place.call(warnings))
    line = __LINE__ + 1
    warnings = capture_warnings { read = image.src_rect }
    assert_equal(Xlsxrb::Elements::SourceRect.new(top: 10_000), read)
    assert_equal(message.call(:src_rect, "read source_rect, which holds the sides in percent."), warnings.sub(/\A.*?: warning: /, ""))
    assert_include([nil, "#{__FILE__}:#{line}"], place.call(warnings))
    line = __LINE__ + 1
    warnings = capture_warnings { read = image.alpha_mod_fix }
    assert_equal(75_000, read)
    assert_equal(message.call(:alpha_mod_fix, "read alpha_modulation, which holds it in percent."), warnings.sub(/\A.*?: warning: /, ""))
    assert_include([nil, "#{__FILE__}:#{line}"], place.call(warnings))
    # The new readers and what compares, copies, or shows an image do not warn.
    quiet = capture_warnings do
      [image.line, image.source_rect, image.alpha_modulation, image.to_h, image.hash, image.inspect, image.deconstruct_keys(nil)]
      assert_equal(image, image.with(title: nil))
      assert_equal(image, Xlsxrb::Elements::Image.new(**image.to_h))
    end
    assert_equal("", quiet)
  end

  test "Image holds its source rectangle as a SourceRect, made from a Hash of its sides" do
    rect = Xlsxrb::Elements::SourceRect.new(top: 1, right: 4)
    crop = { top: 1, right: 4 }
    image = Xlsxrb::Elements::Image.new(filename: "a.png", src_rect: crop)
    assert_equal(rect, held(image, :src_rect))
    assert_instance_of(Xlsxrb::Elements::SourceRect, held(image, :src_rect))
    assert_false(crop.frozen?)
    assert_same(rect, held(Xlsxrb::Elements::Image.new(filename: "a.png", src_rect: rect), :src_rect))
    # to_h gives the rectangle as the Hash the constructor takes, and leaves it out when there is none.
    assert_equal({ top: 1, right: 4 }, image.to_h[:src_rect])
    assert_equal(image, Xlsxrb::Elements::Image.new(**image.to_h))
    assert_equal(image, image.with(src_rect: rect))
    assert_not_equal(image, image.with(src_rect: { top: 2, right: 4 }))
    assert_equal({}, Xlsxrb::Elements::Image.new(filename: "a.png", src_rect: {}).to_h[:src_rect])
    plain = Xlsxrb::Elements::Image.new(filename: "a.png", unmapped_data: { x: 1 })
    assert_true(plain.to_h.key?(:src_rect))
    assert_nil(plain.to_h[:src_rect])
    assert_false(plain.to_h.key?(:unmapped_data))
    assert_equal("a.png", plain.to_h[:filename])

    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    error = assert_raise(ArgumentError) { Xlsxrb::Elements::Image.new(filename: "a.png", src_rect: { l: 1 }) }
    assert_equal("unknown keyword: :l for Xlsxrb::Elements::SourceRect", error.message)
    error = assert_raise(ArgumentError) { Xlsxrb::Elements::Image.new(filename: "a.png", src_rect: "y") }
    assert_equal('src_rect must be an Elements::SourceRect, a Hash, or nil (got "y")', error.message)
  end

  test "Chart holds its legend as a ChartLegend, with entries and a layout as value objects" do
    entry = Xlsxrb::Elements::ChartLegendEntry.new(idx: 1, font: { bold: true })
    layout = Xlsxrb::Elements::ChartLayout.new(target: :inner, x: 0.5)
    given = { position: "tr", overlay: false, entries: [{ idx: 0, delete: true }, entry], layout: { target: "inner", x: 0.5 }, line_width: 2 }
    chart = Xlsxrb::Elements::Chart.new(type: :bar, legend: given)
    legend = chart.legend
    assert_instance_of(Xlsxrb::Elements::ChartLegend, legend)
    assert_equal(:top_right, legend.position)
    assert_equal([Xlsxrb::Elements::ChartLegendEntry.new(idx: 0, delete: true), entry], legend.entries)
    assert_same(entry, legend.entries[1])
    assert_true(legend.entries.frozen?)
    assert_equal(layout, legend.layout)
    assert_same(layout, Xlsxrb::Elements::ChartLegend.new(layout: layout).layout)
    assert_same(legend, Xlsxrb::Elements::Chart.new(type: :bar, legend: legend).legend)
    assert_nil(Xlsxrb::Elements::Chart.new(type: :bar).legend)
    # to_h gives the legend, its entries, and its layout as the Hashes the constructors take.
    as_hash = { position: :top_right, overlay: false, entries: [{ idx: 0, delete: true }, { idx: 1, font: { bold: true } }], layout: { target: :inner, x: 0.5 }, line_width: 2.0 }
    assert_equal(as_hash, legend.to_h)
    assert_equal(as_hash, chart.to_h[:legend])
    assert_equal(chart, Xlsxrb::Elements::Chart.new(**chart.to_h))
    assert_not_equal(chart, chart.with(legend: { position: :top }))

    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    {
      { legend: "bottom" } => 'legend must be an Elements::ChartLegend, a Hash, false, or nil (got "bottom")',
      { legend: { pos: :top } } => "unknown keyword: :pos for Xlsxrb::Elements::ChartLegend",
      { legend: { layout: "keep" } } => 'layout must be an Elements::ChartLayout, a Hash, or nil (got "keep")',
      { legend: { layout: { left: 1 } } } => "unknown keyword: :left for Xlsxrb::Elements::ChartLayout",
      { legend: { entries: { idx: 0 } } } => "entries must be an Array or nil (got #{{ idx: 0 }.inspect})",
      { legend: { entries: [{ position: 0 }] } } => "unknown keyword: :position for Xlsxrb::Elements::ChartLegendEntry"
    }.each do |options, message|
      assert_equal(message, assert_raise(ArgumentError) { Xlsxrb::Elements::Chart.new(type: :bar, **options) }.message)
    end
  end

  test "ChartLegend is a value with a position, a box, and a font, and keeps its line width as a Float" do
    font = { bold: true }
    legend = Xlsxrb::Elements::ChartLegend.new(position: "b", overlay: true, fill_color: "FF0000", no_fill: true, line_color: "00FF00", line_width: 2, line_dash: "dash", font: font)
    assert_equal([:bottom, "FF0000", "00FF00", "dash"], [legend.position, held(legend, :fill_color), held(legend, :line_color), held(legend, :line_dash)])
    assert_equal([font, true, false], [legend.font, legend.font.frozen?, font.frozen?])
    assert_equal([Float, 2.0], [held(legend, :line_width).class, held(legend, :line_width)])
    assert_equal([true, true], [legend.overlay?, without_warnings { legend.no_fill? }])
    assert_equal({ position: :bottom, overlay: true, fill_color: "FF0000", no_fill: true, line_color: "00FF00", line_width: 2.0, line_dash: "dash", font: { bold: true } }, legend.to_h)
    assert_equal(legend, Xlsxrb::Elements::ChartLegend.new(**legend.to_h))
    assert_equal(legend, legend.with(position: :bottom))
    %i[position overlay fill_color no_fill line_color line_width line_dash font].each { |name| assert_not_equal(legend, legend.with(name => nil), name.to_s) }
    assert_not_equal(legend, legend.with(entries: []))
    assert_not_equal(legend, legend.with(layout: {}))
    assert_true(legend.frozen?)

    plain = Xlsxrb::Elements::ChartLegend.new
    assert_true(plain.empty?)
    assert_equal([nil] * 6, [plain.position, plain.entries, plain.layout, plain.line, plain.fill, plain.font])
    assert_equal([false, false], [plain.overlay?, without_warnings { plain.no_fill? }])
    off = Xlsxrb::Elements::ChartLegend.new(overlay: false, no_fill: false)
    assert_equal([false, false, nil], [off.overlay?, without_warnings { off.no_fill? }, off.fill])
    assert_equal({ overlay: false, no_fill: false }, off.to_h)
    unless defined?(RBS::Test)
      on = Xlsxrb::Elements::ChartLegend.new(overlay: 1, no_fill: 1)
      assert_equal([true, true], [on.overlay?, without_warnings { on.no_fill? }])
    end
    # A position that is not one of the schema's names is kept, so that a file that has it still loads.
    assert_equal("extPos", Xlsxrb::Elements::ChartLegend.new(position: "extPos").position)
    assert_raise(ArgumentError) { Xlsxrb::Elements::ChartLegend.new(pos: :top) }
  end

  test "ChartLegend takes line: and fill: for what it holds as flat attributes, reads them as value objects, and its flat readers warn" do
    line = Xlsxrb::Elements::DrawingLine
    fill = Xlsxrb::Elements::DrawingFill
    scheme = { scheme: "accent1", transforms: [{ type: "alpha", val: 50_000 }] }
    legend = Xlsxrb::Elements::ChartLegend.new(position: :top, line: { color: "#ff0000", width: 2, dash: :system_dash }, fill: { color: { scheme: :accent1, alpha: 50 } })
    assert_equal("", capture_warnings do
      assert_equal({ position: :top, fill_color: scheme, line_color: "FF0000", line_width: 2.0, line_dash: :system_dash }, legend.to_h)
      assert_equal(line.new(color: "FF0000", width: 2, dash: :system_dash), legend.line)
      assert_equal(fill.new(color: { scheme: :accent1, alpha: 50 }), legend.fill)
      assert_equal(legend, Xlsxrb::Elements::ChartLegend.new(**legend.to_h))
      assert_equal(legend, Xlsxrb::Elements::ChartLegend.new(position: :top, line: legend.line, fill: legend.fill))
      # A file holds the tokens of a dash.
      assert_equal(line.new(dash: :system_dash), Xlsxrb::Elements::ChartLegend.new(line_dash: "sysDash").line)
      assert_equal(line.new(width: 0.75), Xlsxrb::Elements::ChartLegend.new(line_width: 0.75).line)
      assert_equal(fill.new(none: true), Xlsxrb::Elements::ChartLegend.new(fill: { none: true }).fill)

      assert_equal({ position: :top, fill_color: scheme, line_width: 3.0 }, legend.with(line: { width: 3 }).to_h)
      assert_equal({ position: :top, no_fill: true, line_color: "FF0000", line_width: 2.0, line_dash: :system_dash }, legend.with(fill: { none: true }).to_h)
      assert_equal({ position: :top, fill_color: scheme, no_line: true }, legend.with(line: { none: true }).to_h)
      assert_equal(line.new(none: true), legend.with(line: { none: true }).line)
      assert_equal({ position: :top, fill_color: scheme, line_width: 3.0 }, legend.with(line: { none: true }).with(line: { width: 3 }).to_h)
      assert_equal({ position: :top }, legend.with(line: nil, fill: nil).to_h)
      assert_equal(legend.to_h.merge(line_color: "00FF00"), legend.with(line_color: "00FF00").to_h)
      assert_same(legend, legend.with)
      assert_equal({ line_width: 2.0 }, legend.deconstruct_keys([:line_width]))
      assert_equal(line.new(color: "FF0000"), Xlsxrb::Elements::Chart.new(type: :bar, legend: { line: { color: "FF0000" } }).legend.line)
    end)
    { line_color: "FF0000", line_width: 1, line_dash: :dash, no_line: true }.each do |old, value|
      assert_raise(ArgumentError.new("chart legend takes :line or #{old.inspect}, not both")) { Xlsxrb::Elements::ChartLegend.new(line: {}, old => value) }
    end
    { fill_color: "FF0000", no_fill: true }.each do |old, value|
      assert_raise(ArgumentError.new("chart legend takes :fill or #{old.inspect}, not both")) { legend.with(fill: {}, old => value) }
    end
    assert_raise(ArgumentError.new("chart legend: { line: { cap: } } is not available for that part yet; that part takes none:, color:, width:, dash:")) do
      Xlsxrb::Elements::ChartLegend.new(line: { cap: :round })
    end
    return if defined?(RBS::Test)

    {
      fill_color: [scheme, "read fill, whose color holds it"], line_color: ["FF0000", "read line, whose color holds it"], line_width: [2.0, "read line, whose width holds it"],
      line_dash: [:system_dash, "read line, whose dash holds it"], no_fill?: [false, "read fill, whose none? says it"]
    }.each do |name, (value, use)|
      warnings = capture_warnings { assert_equal(value, legend.public_send(name)) }
      assert_equal(["#{__FILE__}:#{__LINE__ - 1}: warning: [Xlsxrb DEPRECATION] Elements::ChartLegend##{name} is deprecated and will be removed in 0.4.0; #{use}.\n"], warnings.lines)
    end
  end

  test "ChartLegendEntry is a value with an index, whether it is removed, and a font" do
    font = { size: 9 }
    entry = Xlsxrb::Elements::ChartLegendEntry.new(idx: 2, delete: true, font: font)
    assert_equal(2, entry.index)
    assert_equal([font, true, false], [entry.font, entry.font.frozen?, font.frozen?])
    assert_true(entry.delete?)
    assert_equal({ idx: 2, delete: true, font: { size: 9 } }, entry.to_h)
    assert_equal(entry, Xlsxrb::Elements::ChartLegendEntry.new(**entry.to_h))
    %i[idx delete font].each { |name| assert_not_equal(entry, entry.with(name => nil), name.to_s) }
    assert_true(entry.frozen?)
    plain = Xlsxrb::Elements::ChartLegendEntry.new
    assert_equal([nil, nil, false], [plain.index, plain.font, plain.delete?])
    assert_false(Xlsxrb::Elements::ChartLegendEntry.new(delete: false).delete?)
    assert_true(Xlsxrb::Elements::ChartLegendEntry.new(delete: 1).delete?) unless defined?(RBS::Test)
    assert_equal({ delete: false }, Xlsxrb::Elements::ChartLegendEntry.new(delete: false).to_h)
    assert_raise(ArgumentError) { Xlsxrb::Elements::ChartLegendEntry.new(position: 0) }
  end

  test "ChartLegendEntry takes index: for what it holds as idx, and its idx reader warns" do
    entry = Xlsxrb::Elements::ChartLegendEntry.new(index: 2, delete: true)
    assert_equal("", capture_warnings do
      assert_equal(2, entry.index)
      assert_equal({ idx: 2, delete: true }, entry.to_h)
      assert_equal(entry, Xlsxrb::Elements::ChartLegendEntry.new(idx: 2, delete: true))
      assert_equal(entry, Xlsxrb::Elements::ChartLegendEntry.new(**entry.to_h))
      assert_equal([3, 4, 2, nil], [entry.with(index: 3), entry.with(idx: 4), entry.with(delete: false), entry.with(index: nil)].map(&:index))
      assert_same(entry, entry.with)
      assert_equal({ idx: 2 }, entry.deconstruct_keys([:idx]))
    end)
    assert_raise(ArgumentError.new("Elements::ChartLegendEntry takes :index or :idx, not both")) { Xlsxrb::Elements::ChartLegendEntry.new(index: 1, idx: 1) }
    assert_raise(ArgumentError.new("Elements::ChartLegendEntry takes :index or :idx, not both")) { entry.with(index: 1, idx: 1) }
    unless defined?(RBS::Test)
      warnings = capture_warnings { assert_equal(2, entry.idx) }
      assert_equal(["#{__FILE__}:#{__LINE__ - 1}: warning: [Xlsxrb DEPRECATION] Elements::ChartLegendEntry#idx is deprecated and will be removed in 0.4.0; use index.\n"], warnings.lines)
    end
  end

  test "MetadataRecord.renamed gives the value of the one keyword that has one, and raises for two" do
    renamed = Xlsxrb::Elements::MetadataRecord.method(:renamed)
    assert_equal(1, renamed.call(Xlsxrb::Elements::ChartLayout, :width, 1, :w, nil))
    assert_equal(2, renamed.call(Xlsxrb::Elements::ChartLayout, :width, nil, :w, 2))
    assert_nil(renamed.call(Xlsxrb::Elements::ChartLayout, :width, nil, :w, nil))
    assert_equal(false, renamed.call(Xlsxrb::Elements::ChartLayout, :width, false, :w, nil))
    assert_equal(false, renamed.call(Xlsxrb::Elements::ChartLayout, :width, nil, :w, false))
    assert_raise(ArgumentError.new("Elements::ChartLayout takes :width or :w, not both")) { renamed.call(Xlsxrb::Elements::ChartLayout, :width, 1, :w, 1) }
    assert_raise(ArgumentError.new("Elements::Font takes :size or :sz, not both")) { renamed.call(Xlsxrb::Elements::Font, :size, false, :sz, false) }
  end

  test "ChartLayout is a value with a target, modes, and a position and size kept as Floats" do
    layout = Xlsxrb::Elements::ChartLayout.new(target: "inner", x_mode: "edge", y_mode: "factor", w_mode: "edge", h_mode: "factor", x: 1, y: 2, w: 3, h: 4)
    assert_equal(%i[inner edge factor edge factor], [layout.target, layout.x_mode, layout.y_mode, layout.width_mode, layout.height_mode])
    assert_equal([[Float, 1.0], [Float, 2.0], [Float, 3.0], [Float, 4.0]], [layout.x, layout.y, layout.width, layout.height].map { |value| [value.class, value] })
    assert_equal({ target: :inner, x_mode: :edge, y_mode: :factor, w_mode: :edge, h_mode: :factor, x: 1.0, y: 2.0, w: 3.0, h: 4.0 }, layout.to_h)
    assert_equal(layout, Xlsxrb::Elements::ChartLayout.new(**layout.to_h))
    assert_true(layout.eql?(Xlsxrb::Elements::ChartLayout.new(**layout.to_h)))
    assert_equal(layout.hash, Xlsxrb::Elements::ChartLayout.new(**layout.to_h).hash)
    %i[target x_mode y_mode w_mode h_mode x y w h].each { |name| assert_not_equal(layout, layout.with(name => nil), name.to_s) }
    assert_true(layout.frozen?)
    plain = Xlsxrb::Elements::ChartLayout.new
    assert_true(plain.empty?)
    assert_equal([nil] * 9, [plain.target, plain.x_mode, plain.y_mode, plain.width_mode, plain.height_mode, plain.x, plain.y, plain.width, plain.height])
    # Names that are not the schema's are kept, each read as the enum of its own attribute.
    assert_equal(%w[outer2 edge2], [Xlsxrb::Elements::ChartLayout.new(target: "outer2").target, Xlsxrb::Elements::ChartLayout.new(w_mode: "edge2").width_mode])
    assert_equal(:outer, Xlsxrb::Elements::ChartLayout.new(target: "outer").target)
    assert_equal("outer", Xlsxrb::Elements::ChartLayout.new(x_mode: "outer").x_mode)
    assert_equal("factor", Xlsxrb::Elements::ChartLayout.new(target: "factor").target)
    assert_raise(ArgumentError) { Xlsxrb::Elements::ChartLayout.new(left: 1) }
  end

  test "ChartLayout takes width:, height:, and their modes for what it holds as w, h, w_mode, and h_mode, and the old readers warn" do
    layout = Xlsxrb::Elements::ChartLayout.new(x: 1, width: 3, height: 4, width_mode: "edge", height_mode: "factor")
    held = { x: 1.0, w: 3.0, h: 4.0, w_mode: :edge, h_mode: :factor }
    assert_equal("", capture_warnings do
      assert_equal([3.0, 4.0, :edge, :factor], [layout.width, layout.height, layout.width_mode, layout.height_mode])
      assert_equal(held, layout.to_h)
      assert_equal(layout, Xlsxrb::Elements::ChartLayout.new(**held))
      assert_equal(layout, Xlsxrb::Elements::ChartLayout.new(**layout.to_h))
      assert_equal(held.merge(w: 5.0), layout.with(width: 5).to_h)
      assert_equal(held.merge(h: 6.0), layout.with(height: 6).to_h)
      assert_equal(held.merge(w_mode: :factor), layout.with(width_mode: :factor).to_h)
      assert_equal(held.merge(h_mode: :edge), layout.with(height_mode: :edge).to_h)
      assert_equal(held.except(:w, :h_mode), layout.with(width: nil, height_mode: nil).to_h)
      assert_equal(held.merge(w: 7.0, x: 2.0), layout.with(w: 7, x: 2).to_h)
      assert_same(layout, layout.with)
    end)
    { width: :w, height: :h, width_mode: :w_mode, height_mode: :h_mode }.each do |kept, old|
      message = "Elements::ChartLayout takes #{kept.inspect} or #{old.inspect}, not both"
      value = old.end_with?("mode") ? :edge : 1
      assert_raise(ArgumentError.new(message)) { Xlsxrb::Elements::ChartLayout.new(kept => value, old => value) }
      assert_raise(ArgumentError.new(message)) { layout.with(kept => value, old => value) }
    end
    unless defined?(RBS::Test)
      { w: [3.0, "width"], h: [4.0, "height"], w_mode: [:edge, "width_mode"], h_mode: [:factor, "height_mode"] }.each do |old, (value, kept)|
        warnings = capture_warnings { assert_equal(value, layout.public_send(old)) }
        assert_equal(["#{__FILE__}:#{__LINE__ - 1}: warning: [Xlsxrb DEPRECATION] Elements::ChartLayout##{old} is deprecated and will be removed in 0.4.0; use #{kept}.\n"], warnings.lines)
      end
    end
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
    field = Xlsxrb::Elements::PivotDataField.new(name: "Share", field: 2, subtotal: "countNums", show_data_as: "percentOfTotal", base_field: 0, base_item: 1, num_fmt_id: 10)
    assert_equal(["Share", 2, :count_nums, "percentOfTotal", 0, 1, 10], [field.name, field.field, field.subtotal, field.show_data_as, field.base_field, field.base_item, field.number_format_id])
    assert_equal({ name: "Share", field: 2, subtotal: :count_nums, show_data_as: "percentOfTotal", base_field: 0, base_item: 1, num_fmt_id: 10 }, field.to_h)
    assert_equal(field, Xlsxrb::Elements::PivotDataField.new(**field.to_h))
    assert_equal(field, field.with(subtotal: :count_nums))
    %i[name field subtotal show_data_as base_field base_item num_fmt_id].each { |name| assert_not_equal(field, field.with(name => nil), name.to_s) }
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
    held.each { |value, expected| assert_equal({ manager: expected }, Xlsxrb::Elements::AppProperties.new(manager: value).to_h, value.inspect) }
    text = Xlsxrb.rich_text("a")
    assert_same(text, Xlsxrb::Elements::AppProperties.new(manager: text).to_h[:manager])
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
          different_first: false, scale_with_doc: true, align_with_margins: false },
        { odd_header: { left: "L" }, odd_footer: 1, even_header: :a, even_footer: [], first_header: true, first_footer: 1.5, different_odd_even: 1,
          different_first: "no", scale_with_doc: 0, align_with_margins: :a }
      ],
      elements::PrintOptions => [
        { grid_lines: true, grid_lines_set: false, headings: true, horizontal_centered: false, vertical_centered: true },
        { grid_lines: 1, grid_lines_set: "a", headings: 0, horizontal_centered: :a, vertical_centered: [] }
      ],
      elements::SheetProperties => [
        { filter_mode: true, enable_format_conditions_calculation: false, code_name: "Sheet1", fit_to_page: true, auto_page_breaks: false,
          sync_horizontal: true, sync_vertical: false, sync_ref: "A1", transition_evaluation: true, transition_entry: false, published: true,
          apply_styles: false, summary_below: true, summary_right: false, show_outline_symbols: true, tab_color: 1, outline_properties: 1 },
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
      elements::CalculationProperties => [{ full_calc_on_load: true }, { full_calc_on_load: 1 }],
      elements::SheetCalculationProperties => [{ full_calc_on_load: false }, { full_calc_on_load: "a" }]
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
    errors = ->(**spec) { elements::Workbook.validate([elements::Worksheet.new(name: "S", **spec)]).map(&:to_s) }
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
    view = ->(**opts) { elements::Workbook.validate(sheets, workbook_view: elements::WorkbookView.new(**opts)).map(&:to_s) }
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
      calc_properties: [elements::CalculationProperties, { full_calc_on_load: true }],
      core_properties: [elements::CoreProperties, { title: "T" }],
      app_properties: [elements::AppProperties, { company: "C" }],
      workbook_protection: [elements::WorkbookProtection, { lock_structure: true }]
    }.each do |name, (klass, fields)|
      record = klass.new(**fields)
      other = { name => { fields.keys.first => fields.values.first == true ? false : fields.values.first * 2 } }
      reader = name == :calc_properties ? :calculation_properties : name
      assert_equal(klass.new, defaults.public_send(reader), name) unless name == :workbook_protection
      assert_equal(record, workbook.new(name => fields).public_send(reader), name)
      assert_equal(record, workbook.new(unmapped_data: { name => fields }).public_send(reader), name)
      assert_same(record, workbook.new(name => record, unmapped_data: other).public_send(reader), name)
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

  test "Workbook date1904: adds the flag to its properties and to the unmapped ones" do
    workbook = Xlsxrb::Elements::Workbook
    unmapped = { workbook_properties: { code_name: "Book" }, other: 1 }
    dated = workbook.new(date1904: true, unmapped_data: unmapped)
    assert_true(dated.date1904?)
    assert_equal("Book", dated.code_name)
    assert_equal({ workbook_properties: { code_name: "Book", date1904: true }, other: 1 }, dated.unmapped_data)
    assert_equal({ workbook_properties: { code_name: "Book" }, other: 1 }, unmapped)
    assert_equal({ workbook_properties: { date1904: true } }, workbook.new(date1904: true).unmapped_data)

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
    unmapped = { calc_properties: { full_calc_on_load: true }, core_properties: { title: "T" }, sheets: 1 }
    workbook = Xlsxrb::Elements::Workbook.new(unmapped_data: unmapped)
    changed = workbook.with(calc_properties: { full_calc_on_load: false }, sheets: [])
    assert_equal({ core_properties: { title: "T" }, sheets: 1 }, changed.unmapped_data)
    assert_equal({ calc_properties: { full_calc_on_load: true }, core_properties: { title: "T" }, sheets: 1 }, unmapped)
    assert_equal({ a: 1 }, workbook.with(calc_properties: { full_calc_on_load: false }, unmapped_data: { a: 1 }).unmapped_data)
    assert_equal(["e"], workbook.with(errors: ["e"]).deconstruct_keys(%i[errors])[:errors].map(&:to_s))
  end

  test "Styles#fonts reads the size and vertical alignment aliases" do
    font = Xlsxrb::Elements::Font.new(size: 8)
    entries = [font, { sz: 11, vert_align: :superscript, bold: true }, { size: 12, sz: 11, vertical_align: :subscript, vert_align: :superscript }, { sz: nil, vert_align: nil }]
    fonts = Xlsxrb::Elements::Styles.new({ fonts: entries }).fonts
    assert_same(font, fonts.first)
    assert_equal([[8, nil], [11, :superscript], [12, :subscript], [nil, nil]], fonts.map { |entry| [entry.size, entry.vertical_align] })
    assert_true(fonts[1].bold?)
    assert_true(fonts.frozen?)
  end

  test "FilterColumn reads filter hashes with only the keys their type needs" do
    filter = Xlsxrb::Elements::FilterColumn
    plain = filter.from_spec(2, { type: "filters" })
    assert_equal([2, [], false, true], [plain.column_id, plain.filters, plain.to_h[:hidden_button], plain.show_button?])
    assert_false(plain.blank?)
    assert_nil(plain.to_h[:blank])
    custom = filter.from_spec(0, { type: :custom, val: 5, hidden_button: true, show_button: false })
    assert_equal([[{ operator: nil, val: 5 }], true, false], [custom.custom_filters, custom.hidden_button?, custom.show_button?])
    assert_equal({ type: :custom, operator: nil, val: 5, hidden_button: true, show_button: false }, custom.to_spec)
    assert_equal([{ operator: :equal, val: nil }], filter.from_spec(0, { type: :custom, operator: :equal }).custom_filters)
    assert_equal({ type: :custom, operator: nil, val: nil }, filter.new(custom_filters: [{}]).to_spec)
    assert_raise(ArgumentError.new("unknown filter type: :nope")) { filter.from_spec(0, { type: :nope }) }
  end

  test "DifferentialFormat builds style objects from hashes, maps the vert_align and pattern aliases, and keeps other values as given" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    font = { bold: true, vert_align: :superscript }
    fill = { pattern: :solid, foreground_color: "FF0000" }
    dxf = Xlsxrb::Elements::DifferentialFormat.new(font: font, fill: fill, border: { left: { style: :thin } }, number_format: { format_code: "0.0" }, alignment: { horizontal: :center }, protection: { locked: false })
    assert_equal(Xlsxrb::Elements::Font.new(bold: true, vertical_align: :superscript), dxf.font)
    assert_equal(Xlsxrb::Elements::Fill.new(pattern_type: :solid, foreground_color: "FF0000"), dxf.fill)
    assert_equal(Xlsxrb::Elements::Border.new(left: { style: :thin }), dxf.border)
    assert_equal(Xlsxrb::Elements::NumberFormat.new(format_code: "0.0"), dxf.number_format)
    assert_equal(Xlsxrb::Elements::Alignment.new(horizontal: :center), dxf.alignment)
    assert_equal(Xlsxrb::Elements::CellProtection.new(locked: false), dxf.protection)
    assert_equal([{ bold: true, vert_align: :superscript }, { pattern: :solid, foreground_color: "FF0000" }], [font, fill])

    both = Xlsxrb::Elements::DifferentialFormat.new(font: { vert_align: :subscript, vertical_align: :superscript }, fill: { pattern: :solid, pattern_type: :gray125 })
    assert_equal([Xlsxrb::Elements::Font.new(vertical_align: :superscript), Xlsxrb::Elements::Fill.new(pattern_type: :gray125)], [both.font, both.fill])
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
      { ref: "B2", text: "t", visible: false, from_column: 1, from_column_offset: 0, from_row: 2, from_row_offset: 0, to_column: 3, to_column_offset: 0, to_row: 4, to_row_offset: 0 },
      anchored.to_h
    )
    assert_equal([1, 0, 2, 0, 3, 0, 4, 0], anchored.vml_anchor)
    offsets = Xlsxrb::Elements::Comment.new(ref: "B2", from_column: 1, from_column_offset: 5, from_row: 2, from_row_offset: 6, to_column: 3, to_column_offset: 7, to_row: 4, to_row_offset: 8)
    assert_equal([1, 5, 2, 6, 3, 7, 4, 8], offsets.vml_anchor)
    unanchored = Xlsxrb::Elements::Comment.new(ref: "B2")
    assert_nil(unanchored.vml_anchor)
    assert_equal({ ref: "B2", visible: false }, unanchored.to_h)

    corners = { from_column: 1, from_row: 1, to_column: 2, to_row: 2 }
    corners.each_key do |key|
      assert_raise(ArgumentError.new("comment #{key} must be an Integer when positioning a comment, got \"1\"")) { Xlsxrb::Elements::Comment.new(ref: "A1", **corners, key => "1") }
    end
    %i[from_column_offset from_row_offset to_column_offset to_row_offset].each do |key|
      assert_raise(ArgumentError.new("comment #{key} must be an Integer, got 1.5")) { Xlsxrb::Elements::Comment.new(ref: "A1", **corners, key => 1.5) }
      assert_raise(ArgumentError.new("comment from_column must be an Integer when positioning a comment, got nil")) { Xlsxrb::Elements::Comment.new(ref: "A1", key => 3) }
    end
  end

  test "Elements::Chart normalizes enums in series, legends, and data labels without changing the given hashes" do
    hash_subclass = Class.new(Hash)
    array_subclass = Class.new(Array)
    build_series = lambda do
      [
        {
          type: "lineChart", chart_type: "barChart", shape: "box", marker_symbol: "dash",
          marker: hash_subclass[{ symbol: "star", size: 5 }], data_labels: hash_subclass[{ position: "ctr" }],
          data_points: array_subclass[{ idx: 0, marker_symbol: "plus" }, { idx: 1 }, "raw"],
          trendline: { type: "poly", label: { layout: hash_subclass[{ x_mode: "edge" }] } },
          trendlines: array_subclass[{ type: "exp" }, "raw"], error_bars: { direction: "x" },
          error_bars_list: array_subclass[{ bar_type: "minus" }, "raw"]
        },
        { name: "S2" },
        { marker: "m", data_labels: "d", data_points: "p", trendline: "t", trendlines: "ts", error_bars: "e", error_bars_list: "el" },
        { marker: { size: 2 }, trendline: { label: "x" } },
        { trendline: { label: { text: "a" }, order: 2 } },
        { trendline: { label: { layout: "keep" } } }
      ]
    end
    series = build_series.call
    legend = { layout: hash_subclass[{ y_mode: "factor" }] }
    chart = Xlsxrb::Elements::Chart.new(type: "barChart", series: series, legend: legend)
    assert_equal(
      [
        {
          type: :line, chart_type: :bar, shape: :box, marker_symbol: :dash, marker: { symbol: :star, size: 5 }, data_labels: { position: :center },
          data_points: [{ idx: 0, marker_symbol: :plus }, { idx: 1 }, "raw"], trendline: { type: :poly, label: { layout: { x_mode: :edge } } },
          trendlines: [{ type: :exp }, "raw"], error_bars: { direction: :x }, error_bars_list: [{ bar_type: :minus }, "raw"]
        },
        { name: "S2" },
        { marker: "m", data_labels: "d", data_points: "p", trendline: "t", trendlines: "ts", error_bars: "e", error_bars_list: "el" },
        { marker: { size: 2 }, trendline: { label: "x" } },
        { trendline: { label: { text: "a" }, order: 2 } },
        { trendline: { label: { layout: "keep" } } }
      ],
      chart.series
    )
    assert_equal(build_series.call, series)
    assert_equal({ layout: { y_mode: :factor } }, chart.legend.to_h)
    assert_equal({ layout: { y_mode: "factor" } }, legend)

    assert_equal({ labels: "keep" }, Xlsxrb::Elements::Chart.new(type: "barChart", data_labels: { labels: "keep" }).data_labels)
    assert_equal(
      { labels: [{ layout: { h_mode: :edge } }, "raw", { position: :top, layout: "keep" }] },
      Xlsxrb::Elements::Chart.new(type: "barChart", data_labels: { labels: [{ layout: hash_subclass[{ h_mode: "edge" }] }, "raw", { position: "t", layout: "keep" }] }).data_labels
    )
  end

  test "Elements::Chart normalizes enums in nested chart options, including Hash subclasses, and keeps other values as given" do
    # A Hash subclass stands in for hashes such as ActiveSupport::HashWithIndifferentAccess.
    hash_subclass = Class.new(Hash)
    chart = Xlsxrb::Elements::Chart.new(
      type: "barChart",
      title_layout: hash_subclass[{ target: "inner", x_mode: "edge" }],
      plot_area_layout: hash_subclass[{ y_mode: "factor" }],
      cat_axis_title_layout: hash_subclass[{ w_mode: "edge" }],
      val_axis_title_layout: hash_subclass[{ h_mode: "factor" }],
      sec_val_axis_disp_units: { built_in_unit: "hundreds" },
      series_axis: hash_subclass[{ position: "t" }],
      print_settings: hash_subclass[{ page_setup: hash_subclass[{ orientation: "portrait" }] }],
      pivot_fmts: Class.new(Array)[hash_subclass[{ idx: 0, marker: hash_subclass[{ symbol: "x" }] }], { idx: 1 }, "raw", { marker: "plain" }, { marker: { size: 3 } }]
    )
    assert_equal(
      {
        title_layout: { target: :inner, x_mode: :edge },
        plot_area_layout: { y_mode: :factor },
        cat_axis_title_layout: { w_mode: :edge },
        val_axis_title_layout: { h_mode: :factor },
        sec_val_axis_disp_units: { built_in_unit: :hundreds },
        series_axis: { position: :top },
        print_settings: { page_setup: { orientation: :portrait } },
        pivot_fmts: [{ idx: 0, marker: { symbol: :x } }, { idx: 1 }, "raw", { marker: "plain" }, { marker: { size: 3 } }]
      },
      options_of(chart)
    )
    assert_equal({ sec_val_axis_disp_units: :thousands }, options_of(Xlsxrb::Elements::Chart.new(type: "barChart", sec_val_axis_disp_units: "thousands")))

    kept = { title_layout: "keep", plot_area_layout: "keep", cat_axis_title_layout: "keep", val_axis_title_layout: "keep", series_axis: "keep", print_settings: "keep", pivot_fmts: "keep" }
    assert_equal(kept, options_of(Xlsxrb::Elements::Chart.new(type: "barChart", **kept)))
    assert_equal({ print_settings: { page_setup: "keep" } }, options_of(Xlsxrb::Elements::Chart.new(type: "barChart", print_settings: { page_setup: "keep" })))
    assert_equal({ print_settings: { page_setup: { paper_size: 9 } } }, options_of(Xlsxrb::Elements::Chart.new(type: "barChart", print_settings: { page_setup: { paper_size: 9 } })))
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

    # Non-removed unknown passthrough keys remain stored in options.
    chart = Xlsxrb::Elements::Chart.new(type: :bar, custom_flag: true)
    assert_equal({ custom_flag: true }, options_of(chart))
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
    ignored_errors: [Xlsxrb::Elements::IgnoredError, { sqref: "A1", eval_error: true }],
    pivot_tables: [Xlsxrb::Elements::PivotTable, { name: "P", ref: "A1:B2" }],
    header_footer_images: [Xlsxrb::Elements::HeaderFooterImage, { position: "LH", path: "a.png" }]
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
    selection: [Xlsxrb::Elements::Selection, { active_cell: "B2" }],
    sheet_calc_properties: [Xlsxrb::Elements::SheetCalculationProperties, { full_calc_on_load: true }],
    background_image: [Xlsxrb::Elements::BackgroundImage, { path: "bg.png" }],
    split_pane: [Xlsxrb::Elements::SplitPane, { x_split: 100 }],
    sort_state: [Xlsxrb::Elements::SortState, { ref: "A1:A3" }]
  }.freeze
  # The reader of an attribute of Worksheet: one that does not warn where 0.4.0 renames the attribute.
  def worksheet_reader(key)
    key == :sheet_calc_properties ? :sheet_calculation_properties : key
  end

  # Keywords that Worksheet.new also reads from unmapped_data when the keyword is omitted or nil.
  WORKSHEET_UNMAPPED_FALLBACKS = %i[sheet_format protected_ranges ignored_errors phonetic_properties sheet_calc_properties background_image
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
    WORKSHEET_DEFAULTED_ELEMENTS.merge(WORKSHEET_OPTIONAL_ELEMENTS.except(:selection)).each do |key, (klass, spec)|
      element = klass.new(**spec)
      built = Xlsxrb::Elements::Worksheet.new(name: "S", key => spec).public_send(worksheet_reader(key))
      assert_equal(element, built, key)
      assert_instance_of(klass, built, key)
      assert_same(element, Xlsxrb::Elements::Worksheet.new(name: "S", key => element).public_send(worksheet_reader(key)), key)

      expected_nil = WORKSHEET_DEFAULTED_ELEMENTS.key?(key) ? klass.new : nil
      assert_equal(expected_nil, Xlsxrb::Elements::Worksheet.new(name: "S", key => nil).public_send(worksheet_reader(key)), key)
    end
  end

  test "Worksheet.new reads elements from unmapped_data when their keyword is omitted" do
    WORKSHEET_UNMAPPED_FALLBACKS.each do |key|
      klass, spec = WORKSHEET_LIST_ELEMENTS[key] || WORKSHEET_DEFAULTED_ELEMENTS[key] || WORKSHEET_OPTIONAL_ELEMENTS.fetch(key)
      value = WORKSHEET_LIST_ELEMENTS.key?(key) ? [spec] : spec
      expected = WORKSHEET_LIST_ELEMENTS.key?(key) ? [klass.new(**spec)] : klass.new(**spec)
      assert_equal(expected, Xlsxrb::Elements::Worksheet.new(name: "S", unmapped_data: { key => value }).public_send(worksheet_reader(key)), key)

      given = WORKSHEET_LIST_ELEMENTS.key?(key) ? [] : klass.new
      assert_equal(given, Xlsxrb::Elements::Worksheet.new(name: "S", key => given, unmapped_data: { key => value }).public_send(worksheet_reader(key)), key)
    end

    calc = Xlsxrb::Elements::Worksheet.new(name: "S", unmapped_data: { sheet_calc_pr: { full_calc_on_load: true } })
    assert_equal(Xlsxrb::Elements::SheetCalculationProperties.new(full_calc_on_load: true), calc.sheet_calculation_properties)
    assert_equal(%w[A1], Xlsxrb::Elements::Worksheet.new(name: "S", unmapped_data: { cell_watches: %w[A1] }).cell_watches)
  end

  test "Worksheet.new takes one selection or a list, and selections reads them as an Array" do
    warning = "Elements::Worksheet#selection is deprecated and will be removed in 0.4.0; use selections, which is always an Array."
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
      assert_false(ws.deconstruct_keys(nil).key?(:selections))
    end
    assert_equal(sheet.call(selection: [top, bottom]), sheet.call(selections: [top, bottom]))
    assert_not_equal(sheet.call(selections: [bottom]), sheet.call(selections: [top, bottom]))
    assert_deprecated(warning) { assert_equal([top, bottom], sheet.call(selection: [top, bottom]).selection) }
    assert_deprecated(warning) { assert_equal([top, bottom], sheet.call(selection: [top, bottom]).with(name: "T").selection) }
    assert_deprecated(warning) { assert_same(bottom, sheet.call(selections: [top, bottom]).selection) }
    assert_deprecated(warning) { assert_same(bottom, sheet.call(selections: [top, bottom]).with(name: "T").selection) }
    assert_deprecated(warning) { assert_same(top, sheet.call(selection: top).selection) }
    assert_deprecated(warning) { assert_nil(sheet.call.selection) }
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
    assert_equal([[], [], [], [], [], [], {}, {}, :visible], [ws.rows, ws.columns, ws.images, ws.merged_cells, ws.cell_watches, ws.conditional_formats, ws.hyperlinks, ws.unmapped_data, ws.state])
    assert_true([ws.rows, ws.columns, ws.images, ws.merged_cells, ws.cell_watches, ws.conditional_formats, ws.hyperlinks, ws.errors].all?(&:frozen?))
    assert_equal([false, false, false, false], [ws.date1904?, *ws.to_h.values_at(:trim_empty_rows, :pad_empty_rows, :pad_empty_cells)])
    assert_equal([Xlsxrb::Elements::SheetProperties.new, Xlsxrb::Elements::PageSetup.new], [ws.sheet_properties, ws.page_setup])

    flagged = Xlsxrb::Elements::Worksheet.new(name: "S", date1904: 1, state: "hidden")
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
    assert_equal({ "A1" => Xlsxrb::Elements::Hyperlink.new(url: "https://a.example"), "B2" => Xlsxrb::Elements::Hyperlink.new(url: "https://b.example"), "C3" => link }, links)
    assert_instance_of(Xlsxrb::Elements::Hyperlink, links["A1"])
    assert_instance_of(Xlsxrb::Elements::Hyperlink, links["B2"])
    # A worksheet gives each hyperlink the reference it holds it at, and keeps one that has it as given.
    assert_equal(%w[A1 B2 C3], links.values.map(&:ref))
    assert_equal([nil, link], [link.ref, links["C3"]])
    placed = Xlsxrb::Elements::Hyperlink.new(location: "S!A1", ref: "C3")
    held = Xlsxrb::Elements::Worksheet.new(name: "S", hyperlinks: { "C3" => placed, D4: placed, "E5" => { url: "https://e.example", ref: "Z9" } })
    assert_same(placed, held.hyperlinks["C3"])
    assert_equal([%w[C3 D4 E5], placed], [held.hyperlinks.values.map(&:ref), held.hyperlinks["D4"]])
    assert_same(held.hyperlinks, held.hyperlinks_by_ref)
    assert_true(held.hyperlinks_by_ref.frozen?)
    # A value of another kind is held as it is given.
    other = Struct.new(:url).new("https://f.example").freeze
    assert_same(other, Xlsxrb::Elements::Worksheet.new(name: "S", hyperlinks: { "F6" => other }).hyperlinks["F6"])

    tabbed = Xlsxrb::Elements::Worksheet.new(name: "S", sheet_properties: { tab_color_theme: 4, code_name: "Code" }).sheet_properties
    assert_equal(Xlsxrb::Elements::SheetProperties.new(tab_color: Xlsxrb::Elements::Color.new(theme: 4), code_name: "Code"), tabbed)
    properties = Xlsxrb::Elements::SheetProperties.new(code_name: "Kept")
    assert_same(properties, Xlsxrb::Elements::Worksheet.new(name: "S", sheet_properties: properties).sheet_properties)
  end

  test "Worksheet.new builds print titles from rows and columns or cols and keeps PrintTitles as given" do
    titles = Xlsxrb::Elements::PrintTitles.new(rows: "1:1")
    assert_equal(Xlsxrb::Elements::PrintTitles.new(rows: "1:2", columns: "A:B"), Xlsxrb::Elements::Worksheet.new(name: "S", print_titles: { rows: "1:2", columns: "A:B" }).print_titles)
    assert_equal(Xlsxrb::Elements::PrintTitles.new(rows: nil, columns: "C:D"), Xlsxrb::Elements::Worksheet.new(name: "S", print_titles: { cols: "C:D" }).print_titles)
    assert_equal(Xlsxrb::Elements::PrintTitles.new(columns: "A:A"), Xlsxrb::Elements::Worksheet.new(name: "S", print_titles: { columns: "A:A", cols: "Z:Z" }).print_titles)
    assert_equal(Xlsxrb::Elements::PrintTitles.new(rows: "3:3"), Xlsxrb::Elements::Worksheet.new(name: "S", print_titles: { rows: "3:3" }).print_titles)
    assert_same(titles, Xlsxrb::Elements::Worksheet.new(name: "S", print_titles: titles).print_titles)
    assert_nil(Xlsxrb::Elements::Worksheet.new(name: "S").print_titles)
  end

  test "Worksheet.new builds sparklines from Hashes with any of their key spellings, from elements, and from ranges" do
    sparkline = Xlsxrb::Elements::Sparkline.new(sqref: "Z1", formula: "S!Z2:Z3")
    group = Xlsxrb::Elements::SparklineGroup.new(type: :column, sparklines: [sparkline])
    specs = [
      { sqref: :A1, formula: :"S!A2:A3" }, { location_ref: "B1", data_ref: "S!B2:B3" }, { location: "C1", f: "S!C2:C3" },
      { location: "D1", data: "S!D2:D3" }, { sqref: "E1" }, sparkline, :F1, { formula: "S!G2:G3" }
    ]
    groups = Xlsxrb::Elements::Worksheet.new(name: "S", sparkline_groups: [{ type: :line, sparklines: specs }, group, { type: :win_loss }]).sparkline_groups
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
    assert_equal(:win_loss, groups.last.type)
    assert_true(groups.frozen?)
    assert_equal([], Xlsxrb::Elements::Worksheet.new(name: "S", sparkline_groups: nil).sparkline_groups)
  end

  test "Worksheet.new builds tables, their columns, and their style from Hashes and keeps elements as given" do
    column = Xlsxrb::Elements::TableColumn.new(id: 9, name: "Kept")
    table = Xlsxrb::Elements::Table.new(id: 5, name: "Given", ref: "D1:D2", columns: [column])
    tables = Xlsxrb::Elements::Worksheet.new(name: "S", tables: [
                                               { id: 1, name: "T", ref: "A1:C2", columns: [{ id: 1, name: "One" }, column, :Three], style: "TableStyleMedium2", show_row_stripes: true },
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
    ws = Xlsxrb::Elements::Worksheet.new(name: "S", sheet_calc_properties: { full_calc_on_load: true })
    assert_equal(Xlsxrb::Elements::SheetCalculationProperties.new(full_calc_on_load: true), ws.to_h[:sheet_calc_properties])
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
    hyperlinks: { "A1" => Xlsxrb::Elements::Hyperlink.new(url: "https://a.example") },
    images: [Xlsxrb::Elements::Image.new(filename: "a.png")],
    styles: Xlsxrb::Elements::Styles.new,
    date1904: true,
    dimension: "A1:C3",
    trim_empty_rows: true,
    pad_empty_rows: true,
    pad_empty_cells: true,
    print_area: "A1:B2",
    print_titles: Xlsxrb::Elements::PrintTitles.new(rows: "1:1"),
    sparkline_groups: [Xlsxrb::Elements::SparklineGroup.new(type: :column)],
    merged_cells: ["A1:B1"],
    auto_filter: "A1:B3",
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
    # sheet_calculation_properties and selections are the other keywords of sheet_calc_properties and selection.
    keywords = Xlsxrb::Elements::Worksheet.instance_method(:initialize).parameters.map(&:last) - %i[sheet_calculation_properties selections]
    assert_equal(keywords.sort, values.keys.sort)

    read = ->(ws) { { **ws.to_h, unmapped_data: ws.unmapped_data, errors: ws.errors.map(&:to_s) } }
    # The row iteration options among the keywords warn until they are removed in 0.4.0.
    quietly = lambda do |&block|
      result = nil
      capture_warnings { result = block.call }
      result
    end
    full = quietly.call { Xlsxrb::Elements::Worksheet.new(**values) }
    blank = Xlsxrb::Elements::Worksheet.new(name: "Blank", dimension: "Z9")
    assert_equal(values, read.call(full))
    assert_equal(values, read.call(full.with))
    assert_equal(values, read.call(quietly.call { blank.with(**values) }))

    values.each do |key, value|
      expected = read.call(blank).merge(key => value)
      expected[:dimension] = nil if key == :rows
      assert_not_equal(read.call(blank)[key], value, key)
      assert_equal(expected, read.call(quietly.call { blank.with(key => value) }), key)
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
      %i[row_index column_index value formula style style_index unmapped_data errors hyperlink comment raw_value number_format date1904 threaded_comments].sort,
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
    assert_equal([["given"], [], [], []], [without_warnings { given.with(style: :bold) }, given.with(row_index: 1), given.with(column_index: 1), given.with(value: nil)].map { |cell| cell.errors.map(&:to_s) })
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
    unequal = nil
    # The row iteration options among the keywords warn until they are removed in 0.4.0.
    capture_warnings { unequal = changed.reject { |key, value| blank == blank.with(key => value) } }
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
    errors = Xlsxrb::Elements::Workbook.validate(names.map { |name| Xlsxrb::Elements::Worksheet.new(name: name) }).map(&:message)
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

    sheet = Xlsxrb::Elements::Worksheet.new(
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
      "image" => ->(anchor) { { images: [Xlsxrb::Elements::Image.new(filename: "a.png", data: "PNG", **anchor)] } },
      "shape" => ->(anchor) { { shapes: [Xlsxrb::Elements::Shape.new(**anchor)] } },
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
          invalid_offset = ["Invalid #{label} #{offset}: -1 (expected non-negative Integer)"]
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
    [+"s", Time.utc(2026, 1, 2), Date.new(2026, 1, 2), DateTime.new(2026, 1, 2)].each do |value|
      copy = frozen_value.call(value)
      assert_equal([value, true, false, false], [copy, copy.frozen?, copy.equal?(value), value.frozen?], value.inspect)
      assert_same(copy, frozen_value.call(copy))
    end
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

  test "Cell holds frozen copies of its style, unmapped data, raw value, and number format" do
    style = { font: { name: +"Arial" } }
    unmapped = { key: [+"v"] }
    raw = +"1.50"
    format = +"0.00"
    cell = without_warnings { Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 1, value: 1.5, style: style, unmapped_data: unmapped, raw_value: raw, number_format: format) }
    assert_equal([style, unmapped, raw, format], [cell.unresolved_style, cell.unmapped_data, cell.raw_value, cell.number_format])
    assert_true(Ractor.shareable?(cell))
    assert_equal([false, false, false, false, false, false], [style.frozen?, style[:font][:name].frozen?, unmapped.frozen?, unmapped[:key][0].frozen?, raw.frozen?, format.frozen?])
    assert_equal([{}, true], Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0).unmapped_data.then { |hash| [hash, hash.frozen?] })

    assert_equal(["B1", "1.50", "1.5"], [cell.ref, cell.formatted_value, cell.formatted_value("0.0")])
    [cell.ref, cell.formatted_value, cell.formatted_value("0.0"), cell.deconstruct, cell.deconstruct_keys(nil), cell.to_h].each { |value| assert_true(Ractor.shareable?(value), value.inspect) }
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

  test "Cell#to_date and #to_time warn for text without a full date, and #to_time for text without a time zone" do
    omit "Compares the line a warning names, which is the wrapper's under RBS runtime checks" if defined?(RBS::Test)

    zone = ENV.fetch("TZ", nil)
    ENV["TZ"] = "Asia/Tokyo"
    cell = ->(value) { Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: value) }
    warned = lambda do |value, method|
      made = nil
      warnings = capture_stderr_elements { made = cell.call(value).public_send(method) }
      warnings.each_line { |line| assert_match(/\A#{Regexp.escape(__FILE__)}:\d+: warning: /, line) }
      [made, warnings.scan(/DEPRECATION\] (.*)\n/).flatten]
    end
    incomplete = lambda do |method, text|
      "Cell#to_#{method} fills in what #{text.inspect} leaves out of a year, a month, and a day; use #{method.capitalize}.parse(cell.to_s) for that. It will return nil in version 0.4.0."
    end
    ["12", "mar", "Monday", "report 12", "5/4"].each { |text| assert_equal([Date.parse(text), [incomplete.call("date", text)]], warned.call(text, :to_date)) }
    ["12", "10:30", "5/4", "10:30 UTC"].each { |text| assert_equal([Time.parse(text), [incomplete.call("time", text)]], warned.call(text, :to_time)) }
    rich = Xlsxrb::Elements::RichText.new(runs: [{ text: "1" }, { text: "2" }])
    assert_equal([Date.parse("12"), [incomplete.call("date", "12")]], warned.call(rich, :to_date))
    ["2026-01-02", "20260102", "2 Jan 2026", "2026-002", "2026-W01-5", "2026-01-02 10:00"].each { |text| assert_equal([Date.new(2026, 1, 2), []], warned.call(text, :to_date)) }

    ["2026-01-02", "2026-01-02 10:00"].each do |text|
      message = "Cell#to_time reads #{text.inspect} in the local time zone; use Time.parse(cell.to_s) for that. It will be read as UTC in version 0.4.0."
      assert_equal([Time.parse(text), [message]], warned.call(text, :to_time))
    end
    ["2026-01-02 10:00 UTC", "2026-01-02T10:00:00Z", "2026-01-02T19:00:00+09:00"].each { |text| assert_equal([Time.utc(2026, 1, 2, 10), []], warned.call(text, :to_time)) }
    [46_024, Date.new(2026, 1, 2)].each { |value| assert_equal([Time.utc(2026, 1, 2), []], warned.call(value, :to_time)) }
    ["no date", "", "1" * 200, nil].each { |value| assert_equal([[nil, []]] * 2, [warned.call(value, :to_date), warned.call(value, :to_time)]) }
    ENV["TZ"] = "UTC"
    assert_equal([Time.utc(2026, 1, 2), []], warned.call("2026-01-02", :to_time))
  ensure
    ENV["TZ"] = zone
  end

  test "Cell converts its value to a frozen Date or Time, and returns a Date or Time the caller gave as it is" do
    cell = ->(value) { Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: value) }
    date = Date.new(2026, 1, 2)
    time = Time.utc(2026, 1, 2, 3, 4, 5)
    assert_same(date, cell.call(date).to_date)
    assert_same(time, cell.call(time).to_time)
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
    image = Xlsxrb::Elements::Image.new(filename: +"a.png", data: data, from_column: 1, from_row: 2, to_column: 3, to_row: 4, src_rect: { left: 1 })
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
    { cell_xfs: :cell_formats, cell_style_xfs: :cell_style_formats, dxfs: :differential_formats, mru_colors: :recent_colors }.fetch(entry, entry)
  end

  test "Styles is frozen, and a collection that cannot be built raises when it is read" do
    types = Xlsxrb::Elements
    data = { fonts: [{ name: +"Arial", sz: 11 }], num_fmts: [{ num_fmt_id: 164, format_code: +"0.000" }], cell_xfs: [{ num_fmt_id: 164 }], indexed_colors: [+"FF0000"] }
    styles = types::Styles.new(data)
    assert_true(Ractor.shareable?(styles))
    assert_equal([false, false], [data.frozen?, data[:fonts][0][:name].frozen?])
    assert_equal([{ 164 => "0.000" }, true, "0.000", :number, ["FF0000"], true], [styles.number_formats, styles.number_formats.frozen?, styles.number_format(0), styles.format_type(0), styles.indexed_colors, styles.indexed_colors.frozen?])
    assert_true(Ractor.shareable?(types::Styles.new))
    assert_equal([{}, true], types::Styles.new.to_h.then { |hash| [hash, hash.frozen?] })

    { fonts: [{ bogus: 1 }], fills: [{ bogus: 1 }], borders: [{ bogus: 1 }], cell_xfs: [{ bogus: 1 }], dxfs: [{ bogus: 1 }], cell_style_xfs: [{ bogus: 1 }],
      cell_styles: [{ bogus: 1 }], table_styles: { bogus: 1 }, mru_colors: [{ bogus: 1 }] }.each do |key, value|
      broken = types::Styles.new(key => value)
      assert_true(Ractor.shareable?(broken), key.to_s)
      messages = Array.new(2) { assert_raise(ArgumentError) { broken.public_send(styles_reader(key)) }.message }
      assert_match(/\Aunknown keyword: :bogus for Xlsxrb::Elements::/, messages[0], key.to_s)
      assert_equal(messages[0], messages[1])
      other = key == :fonts ? :fills : :fonts
      assert_equal([], broken.public_send(other))
    end
    broken = types::Styles.new(cell_xfs: [{ bogus: 1 }])
    assert_raise(ArgumentError) { broken.number_format(0) }
    assert_raise(ArgumentError) { broken.format_type(0) }
  end

  test "Cell#deconstruct lists every attribute, with the style where there is no style index" do
    types = Xlsxrb::Elements
    styled = without_warnings do
      types::Cell.new(row_index: 1, column_index: 2, value: "v", formula: "A1", style: { bold: true }, hyperlink: "http://example.com", comment: "note",
                      raw_value: "raw", number_format: "0.0", threaded_comments: [{ text: "thread" }])
    end
    assert_equal(
      [1, 2, "v", types::Formula.new(expression: "A1"), { bold: true }, {}, [], types::Hyperlink.new(url: "http://example.com"), styled.comment, "raw", "0.0", styled.threaded_comments],
      styled.deconstruct
    )
    assert_equal(["note", ["thread"]], [styled.comment.text, styled.threaded_comments.map(&:text)])
    assert_equal(3, without_warnings { types::Cell.new(row_index: 0, column_index: 0, style_index: 3, style: { bold: true }) }.deconstruct[4])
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
      [read[:conditional_formats][0], read[:hyperlinks]["A1"], read[:sparkline_groups][0], read[:tables][0], read[:row_breaks][0], read[:column_breaks][0], read[:filter_columns][0]].map(&:class)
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
    padded = nil
    capture_warnings { padded = types::Worksheet.new(name: "S", rows: rows, pad_empty_cells: true) }
    assert_equal([[0, 3], "C3"], [padded.map { |row| row.cells.size }, padded.dimension])
  end

  test "Worksheet#outline_properties gives the outline attributes of the sheet properties as an OutlineProperties, without a warning" do
    types = Xlsxrb::Elements
    sheet = ->(**properties) { types::Worksheet.new(name: "S", sheet_properties: types::SheetProperties.new(**properties)) }
    read = sheet.call(apply_styles: true, show_outline_symbols: false, summary_right: true, summary_below: false, code_name: "Sheet").outline_properties
    assert_equal([types::OutlineProperties.new(apply_styles: true, show_outline_symbols: false, summary_right: true, summary_below: false), true], [read, read.frozen?])
    assert_equal([false, true, false, true], [read.summary_below?, read.summary_right?, read.show_outline_symbols?, read.apply_styles?])
    assert_equal(types::OutlineProperties.new, sheet.call(code_name: "Sheet").outline_properties)
    assert_equal(types::OutlineProperties.new, types::Worksheet.new(name: "S").outline_properties)

    # An attribute given on its own takes precedence over the same key of the nested Hash, as in the predicates of SheetProperties.
    nested = nil
    capture_warnings { nested = sheet.call(outline_properties: { summary_below: true, apply_styles: true }, summary_below: false, summary_right: true) }
    read = nil
    assert_equal("", capture_warnings { read = nested.outline_properties })
    assert_equal(types::OutlineProperties.new(summary_below: false, summary_right: true, apply_styles: true), read)
    assert_equal([nested.sheet_properties.summary_below?, nested.sheet_properties.apply_styles?], [read.summary_below?, read.apply_styles?])
  end

  test "Styles builds each collection from elements or from the keywords for them" do
    types = Xlsxrb::Elements
    empty = types::Styles.new
    assert_equal([[], [], [], [], [], [], []], [empty.fills, empty.borders, empty.cell_formats, empty.differential_formats, empty.cell_style_formats, empty.cell_styles, empty.recent_colors])
    assert_equal([types::TableStyles.new, {}], [empty.table_styles, empty.number_formats])

    elements = {
      borders: types::Border.new(left: { style: :thin }), cell_xfs: types::CellFormat.new(num_fmt_id: 14), dxfs: types::DifferentialFormat.new(fill: { pattern_type: :solid }),
      cell_style_xfs: types::CellFormat.new(num_fmt_id: 2), cell_styles: types::CellStyle.new(name: "Normal"), mru_colors: types::Color.new(rgb: "FF0000")
    }
    keywords = {
      borders: { left: { style: :thin } }, cell_xfs: { num_fmt_id: 14 }, dxfs: { fill: { pattern_type: :solid } },
      cell_style_xfs: { num_fmt_id: 2 }, cell_styles: { name: "Normal" }, mru_colors: { rgb: "FF0000" }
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

  test "Styles builds a fill from its keywords, reading pattern where pattern_type is not given" do
    types = Xlsxrb::Elements
    fill = types::Fill.new(pattern_type: :solid)
    fills = types::Styles.new(fills: [{ pattern: :solid }, { pattern: :solid, pattern_type: :gray125 }, { pattern_type: :dark_gray }, { foreground_color: "FF0000" }, fill]).fills
    assert_equal([:solid, :gray125, :dark_gray, nil, :solid], fills.map(&:pattern_type))
    assert_equal("FFFF0000", fills[3].foreground_color.rgb)
    assert_same(fill, fills[4])
  end

  test "Styles#number_formats reads a list of formats with Symbol or String keys, or the Hash it was given" do
    types = Xlsxrb::Elements
    listed = types::Styles.new(num_fmts: [{ "num_fmt_id" => 164, "format_code" => "0.0" }, { num_fmt_id: 165, format_code: "0.00" }]).number_formats
    assert_equal([{ 164 => "0.0", 165 => "0.00" }, true], [listed, listed.frozen?])
    assert_equal({ 164 => "0.0" }, types::Styles.new(num_fmts: { 164 => "0.0" }).number_formats)
  end

  test "Styles#number_formats reads nil for the id or the code that a listed format lacks" do
    omit "Lists formats without an id or a code, which the signature of number_formats forbids" if defined?(RBS::Test)

    assert_equal({ 166 => nil, nil => "0%" }, Xlsxrb::Elements::Styles.new(num_fmts: [{ num_fmt_id: 166 }, { format_code: "0%" }]).number_formats)
  end

  # A value object whose attributes :long and :wide are held as :lng and :wid, and one attribute that keeps its name.
  def renamed_sample
    Class.new do
      include Xlsxrb::Elements::MetadataRecord
      # Records the attributes that the class is asked for.
      include(Module.new { define_method(:deconstruct_keys) { |keys| self.class.const_get(:ASKED).push(keys) && super(keys) } })
      include Xlsxrb::Elements::RenamedAttributes

      singleton_class.prepend(Xlsxrb::Elements::RenamedAttributes::Keywords)
      const_set(:RENAMED_ATTRIBUTES, { long: :lng, wide: :wid }.freeze)
      const_set(:ASKED, [])
      value_attributes :lng, :wid, :other

      def initialize(lng: nil, wid: nil, other: nil)
        @lng = lng
        @wid = wid
        @other = other
        freeze
      end

      def self.to_s
        "Sample"
      end
    end
  end

  test "RenamedAttributes takes an attribute under its new name in new and with, and holds it under the name of the 0.3 series" do
    klass = renamed_sample
    record = klass.new(long: 1, wid: 2, other: 3)
    assert_equal({ lng: 1, wid: 2, other: 3 }, record.to_h)
    assert_equal(record, klass.new(**record.to_h))
    assert_equal({ lng: 1, wid: 2, other: 3 }, klass.new(lng: 1, wide: 2, other: 3).to_h)
    assert_equal({ lng: 4, wid: 2, other: 3 }, record.with(long: 4).to_h)
    assert_equal({ lng: 1, wid: 5, other: 6 }, record.with(wid: 5, other: 6).to_h)
    assert_same(record, record.with)
    assert_equal({ lng: false }, klass.new(long: false).to_h)
    assert_equal("#<Sample lng=1, wid=2, other=3>", record.inspect)
  end

  test "RenamedAttributes raises for an attribute given under both of its names, in either order" do
    klass = renamed_sample
    message = "Sample takes :long or :lng, not both"
    assert_raise(ArgumentError.new(message)) { klass.new(long: 1, lng: 1) }
    assert_raise(ArgumentError.new(message)) { klass.new(lng: nil, long: nil) }
    assert_raise(ArgumentError.new("Sample takes :wide or :wid, not both")) { klass.new.with(other: 1, wid: 1, wide: 2) }
    assert_raise(ArgumentError.new("unknown keyword: :longer for Sample; did you mean :long?")) { klass.new(longer: 1) }
  end

  test "RenamedAttributes.held returns the keywords under the names that hold them, in the order given" do
    held = Xlsxrb::Elements::RenamedAttributes.held(renamed_sample, { other: 1, wide: 2, lng: 3 })
    assert_equal([[:other, 1], [:wid, 2], [:lng, 3]], held.to_a)
    assert_equal({}, Xlsxrb::Elements::RenamedAttributes.held(renamed_sample, {}))
  end

  test "RenamedAttributes gives a pattern an attribute under the name it asks by" do
    record = renamed_sample.new(long: 1, wide: nil, other: 3)
    assert_equal({ lng: 1, wid: nil, other: 3 }, record.deconstruct_keys(nil))
    assert_equal({ long: 1, wid: nil }, record.deconstruct_keys(%i[long wid missing]))
    assert_equal([nil, %i[lng wid missing]], record.class.const_get(:ASKED))
    assert_equal([[:lng, 1], [:long, 1], [:wide, nil], [:other, 3]], record.deconstruct_keys(%i[lng long wide other]).to_a)
    assert_equal([{}, true], [record.deconstruct_keys([]), record.deconstruct_keys([:long]).frozen?])
    matched = case record
              in { long: Integer => long, other: }
                [long, other]
              end
    assert_equal([1, 3], matched)
  end

  test "Fill reads its colors as foreground_color and background_color, and warns for fg_color and bg_color" do
    red = Xlsxrb::Elements::Color.new(rgb: "FFFF0000")
    blue = Xlsxrb::Elements::Color.new(rgb: "FF0000FF")
    fill = nil
    quiet = capture_warnings do
      fill = Xlsxrb::Elements::Fill.new(pattern_type: :dark_gray, foreground_color: "FF0000", background_color: "0000FF")
      assert_equal([red, blue], [fill.foreground_color, fill.background_color])
      assert_equal({ pattern_type: :dark_gray, fg_color: { rgb: "FFFF0000" }, bg_color: { rgb: "FF0000FF" } }, fill.to_h)
      assert_equal([fill, fill.hash], [Xlsxrb::Elements::Fill.new(**fill.to_h), Xlsxrb::Elements::Fill.new(**fill.to_h).hash])
      assert_equal(fill, Xlsxrb::Elements::Fill.new(pattern_type: :dark_gray, fg_color: red, bg_color: blue))
      assert_equal(blue, fill.with(foreground_color: blue).foreground_color)
      assert_equal(%i[pattern_type fg_color bg_color gradient], fill.deconstruct_keys(nil).keys)
      assert_equal({ background_color: blue }, fill.deconstruct_keys([:background_color]))
      assert_include(fill.inspect, "fg_color=")
    end
    assert_equal("", quiet)
    assert_deprecated("Elements::Fill#fg_color is deprecated and will be removed in 0.4.0; use foreground_color.") { assert_equal(red, fill.fg_color) }
    assert_deprecated("Elements::Fill#bg_color is deprecated and will be removed in 0.4.0; use background_color.") { assert_equal(blue, fill.bg_color) }
    assert_raise(ArgumentError.new("Xlsxrb::Elements::Fill takes :foreground_color or :fg_color, not both")) { Xlsxrb::Elements::Fill.new(foreground_color: red, fg_color: red) }
    assert_raise(ArgumentError.new("Xlsxrb::Elements::Fill takes :background_color or :bg_color, not both")) { fill.with(bg_color: red, background_color: red) }
  end

  test "CellStyle reads its outline level as outline_level, and warns for i_level" do
    style = assert_renamed_attribute(Xlsxrb::Elements::CellStyle, :outline_level, :i_level, 1, 2)
    assert_deprecated("Elements::CellStyle#i_level is deprecated and will be removed in 0.4.0; use outline_level.") { assert_equal(1, style.i_level) }
  end

  test "ConditionalFormat reads its standard deviations as standard_deviation, and warns for std_dev" do
    rule = assert_renamed_attribute(Xlsxrb::Elements::ConditionalFormat, :standard_deviation, :std_dev, 2, 3)
    assert_deprecated("Elements::ConditionalFormat#std_dev is deprecated and will be removed in 0.4.0; use standard_deviation.") { assert_equal(2, rule.std_dev) }
    # A keyword that is not an attribute is still held as an option beside the renamed one.
    assert_equal({ std_dev: 1, custom: true }, Xlsxrb::Elements::ConditionalFormat.new(standard_deviation: 1, custom: true).to_h)
  end

  test "document properties, headers, and ignored errors read whole words, and warn for doc and eval" do
    types = Xlsxrb::Elements
    app = assert_renamed_attribute(types::AppProperties, :document_security, :doc_security, 2, 4)
    assert_deprecated("Elements::AppProperties#doc_security is deprecated and will be removed in 0.4.0; use document_security.") { assert_equal(2, app.doc_security) }
    app = assert_renamed_attribute(types::AppProperties, :shared_document, :shared_doc, true, false, reader: :shared_document?)
    assert_deprecated("Elements::AppProperties#shared_doc? is deprecated and will be removed in 0.4.0; use shared_document?.") { assert_true(app.shared_doc?) }
    header = assert_renamed_attribute(types::HeaderFooter, :scale_with_document, :scale_with_doc, false, true, reader: :scale_with_document?)
    assert_deprecated("Elements::HeaderFooter#scale_with_doc? is deprecated and will be removed in 0.4.0; use scale_with_document?.") { assert_false(header.scale_with_doc?) }
    error = assert_renamed_attribute(types::IgnoredError, :evaluation_error, :eval_error, true, false, reader: :evaluation_error?)
    assert_deprecated("Elements::IgnoredError#eval_error? is deprecated and will be removed in 0.4.0; use evaluation_error?.") { assert_true(error.eval_error?) }
  end

  test "a misspelled keyword is answered with the name that 0.4.0 gives it" do
    types = Xlsxrb::Elements
    assert_raise(ArgumentError.new("unknown keyword: :evaluation_eror for Xlsxrb::Elements::IgnoredError; did you mean :evaluation_error?")) { types::IgnoredError.new(evaluation_eror: true) }
    assert_raise(ArgumentError.new("unknown keyword: :titel for Xlsxrb::Elements::CoreProperties; did you mean :title?")) { types::CoreProperties.new(titel: "a") }
    assert_not_include(types::StrictKeywords.suggested_names(types::AppProperties), :doc_security)
    assert_equal(%i[document_security shared_document], types::StrictKeywords.suggested_names(types::AppProperties).last(2))
  end

  test "a class that 0.3.4 renamed is still found under its old name, with a warning where it is named" do
    types = Xlsxrb::Elements
    assert_deprecated("Elements::CellXf is deprecated and will be removed in 0.4.0; use Elements::CellFormat.") { assert_same(types::CellFormat, types::CellXf) }
    assert_deprecated("Elements::Dxf is deprecated and will be removed in 0.4.0; use Elements::DifferentialFormat.") { assert_same(types::DifferentialFormat, types::Dxf) }
    assert_deprecated("Elements::CalcProperties is deprecated and will be removed in 0.4.0; use Elements::CalculationProperties.") { assert_same(types::CalculationProperties, types::CalcProperties) }
    assert_deprecated("Elements::SheetCalcProperties is deprecated and will be removed in 0.4.0; use Elements::SheetCalculationProperties.") { assert_same(types::SheetCalculationProperties, types.const_get(:SheetCalcProperties)) }
    assert_equal("", capture_warnings { assert_equal("Xlsxrb::Elements::CellFormat", types::CellFormat.name) })
    error = assert_raise(NameError) { types.const_get(:CellXfs) }
    assert_equal(["uninitialized constant Xlsxrb::Elements::CellXfs", :CellXfs], [error.message, error.name])
    assert_equal([], %i[CellXf Dxf CalcProperties SheetCalcProperties].select { |name| types.const_defined?(name) })
  end

  test "Styles reads its formats and recent colors under spelled-out names, and warns for the shortened ones" do
    types = Xlsxrb::Elements
    date = types::CellFormat.new(num_fmt_id: 14)
    plain = types::CellFormat.new(num_fmt_id: 0)
    bold = types::DifferentialFormat.new(font: { bold: true })
    red = types::Color.new(rgb: "FFFF0000")
    styles = assert_renamed_attribute(types::Styles, :cell_formats, :cell_xfs, [date], [plain])
    assert_renamed_attribute(types::Styles, :cell_style_formats, :cell_style_xfs, [plain], [date])
    assert_renamed_attribute(types::Styles, :differential_formats, :dxfs, [bold], [])
    assert_renamed_attribute(types::Styles, :recent_colors, :mru_colors, [red], [])
    styles = styles.with(cell_style_formats: [plain], differential_formats: [bold], recent_colors: [red])
    assert_equal({ cell_xfs: [date], cell_style_xfs: [plain], dxfs: [bold], mru_colors: [red] }, styles.to_h)
    assert_equal("", capture_warnings { assert_equal([date, plain, bold], [styles.cell_format(0), styles.cell_style_format(0), styles.differential_format(0)]) })
    # An index is a position from the start: nil, a negative Integer, and a position past the end give nil.
    two = styles.with(cell_formats: [plain, date], cell_style_formats: [date, plain], differential_formats: [types::DifferentialFormat.new, bold])
    %i[cell_format cell_style_format differential_format].zip([date, plain, bold]) do |lookup, second|
      assert_equal([second, nil, nil, nil], [1, 2, -1, nil].map { |id| two.public_send(lookup, id) }, lookup.to_s)
      next if defined?(RBS::Test) # The signature takes an Integer or nil.

      assert_equal([nil, nil], [two.public_send(lookup, "1"), two.public_send(lookup, 1.0)], lookup.to_s)
    end

    assert_deprecated("Elements::Styles#cell_xfs is deprecated and will be removed in 0.4.0; use cell_formats.") { assert_same(styles.cell_formats, styles.cell_xfs) }
    assert_deprecated("Elements::Styles#cell_xf is deprecated and will be removed in 0.4.0; use cell_format.") { assert_same(date, styles.cell_xf(0)) }
    assert_deprecated("Elements::Styles#cell_style_xfs is deprecated and will be removed in 0.4.0; use cell_style_formats.") { assert_same(styles.cell_style_formats, styles.cell_style_xfs) }
    assert_deprecated("Elements::Styles#cell_style_xf is deprecated and will be removed in 0.4.0; use cell_style_format.") { assert_same(plain, styles.cell_style_xf(0)) }
    assert_deprecated("Elements::Styles#dxfs is deprecated and will be removed in 0.4.0; use differential_formats.") { assert_same(styles.differential_formats, styles.dxfs) }
    assert_deprecated("Elements::Styles#dxf is deprecated and will be removed in 0.4.0; use differential_format.") { assert_same(bold, styles.dxf(0)) }
    assert_deprecated("Elements::Styles#mru_colors is deprecated and will be removed in 0.4.0; use recent_colors.") { assert_same(styles.recent_colors, styles.mru_colors) }

    # Styles that name no entry in the new way hold the frozen Hash they are given, as before.
    given = { cell_xfs: [date].freeze, borders: [].freeze }.freeze
    assert_same(given, types::Styles.new(given).to_h)
    assert_equal({ dxfs: [] }, types::Styles.new(differential_formats: []).to_h)
  end

  test "ColorPalette reads its recent colors as recent, and warns for mru" do
    palette = assert_renamed_attribute(Xlsxrb::Elements::ColorPalette, :recent, :mru, [{ rgb: "FFFF0000" }], [])
    assert_deprecated("Elements::ColorPalette#mru is deprecated and will be removed in 0.4.0; use recent.") { assert_equal([{ rgb: "FFFF0000" }], palette.mru) }
  end

  test "an index into the styles is read under a name that spells out the words before _id, and the shortened names warn" do
    types = Xlsxrb::Elements
    [
      [types::SortCondition, "SortCondition", :differential_format_id, :dxf_id],
      [types::ConditionalFormat, "ConditionalFormat", :differential_format_id, :dxf_id],
      [types::TableColumn, "TableColumn", :data_differential_format_id, :data_dxf_id],
      [types::TableColumn, "TableColumn", :header_row_differential_format_id, :header_row_dxf_id],
      [types::TableColumn, "TableColumn", :totals_row_differential_format_id, :totals_row_dxf_id],
      [types::PivotDataField, "PivotDataField", :number_format_id, :num_fmt_id],
      [types::CellFormat, "CellFormat", :number_format_id, :num_fmt_id],
      [types::CellFormat, "CellFormat", :cell_style_format_id, :xf_id],
      [types::NumberFormat, "NumberFormat", :number_format_id, :num_fmt_id],
      [types::CellStyle, "CellStyle", :cell_style_format_id, :xf_id]
    ].each do |klass, name, new, old|
      record = assert_renamed_attribute(klass, new, old, 3, 4)
      warnings = capture_warnings { assert_equal(3, record.public_send(old), "#{name}##{old}") }
      assert_include(warnings, "[Xlsxrb DEPRECATION] Elements::#{name}##{old} is deprecated and will be removed in 0.4.0; use #{new}.\n")
      assert_equal("", capture_warnings { assert_equal([nil, nil], [klass.new.public_send(new), klass.new.to_h[old]], "#{name}##{new}") })
    end
    column = types::TableColumn.new(name: "a", data_differential_format_id: 1)
    assert_deprecated("Elements::TableColumn#data_dxf_id is deprecated and will be removed in 0.4.0; use data_differential_format_id.") { assert_equal(1, column.data_dxf_id) }

    # The format code of a cell follows the ids under their new names.
    styles = types::Styles.new(
      num_fmts: [{ num_fmt_id: 164, format_code: "0.000" }],
      cell_style_formats: [types::CellFormat.new(number_format_id: 164)],
      cell_formats: [types::CellFormat.new(cell_style_format_id: 0), types::CellFormat.new(number_format_id: 2, cell_style_format_id: 0)]
    )
    assert_equal("", capture_warnings { assert_equal(%w[0.000 0.00], [styles.number_format(0), styles.number_format(1)]) })
  end

  test "the calculation properties of a workbook and of a sheet read full_calculation_on_load?, and warn for full_calc_on_load?" do
    types = Xlsxrb::Elements
    { types::CalculationProperties => "CalculationProperties", types::SheetCalculationProperties => "SheetCalculationProperties" }.each do |klass, name|
      properties = assert_renamed_attribute(klass, :full_calculation_on_load, :full_calc_on_load, true, false, reader: :full_calculation_on_load?)
      assert_deprecated("Elements::#{name}#full_calc_on_load? is deprecated and will be removed in 0.4.0; use full_calculation_on_load?.") { assert_true(properties.full_calc_on_load?) }
      assert_equal("", capture_warnings { assert_equal([false, false], [klass.new.full_calculation_on_load?, klass.new(full_calculation_on_load: false).full_calculation_on_load?]) })
      assert_deprecated("Elements::#{name}#full_calc_on_load? is deprecated and will be removed in 0.4.0; use full_calculation_on_load?.") { assert_false(klass.new.full_calc_on_load?) }
    end
  end

  test "Workbook reads its calculation properties as calculation_properties and full_calculation_on_load?, and warns for the calc names" do
    types = Xlsxrb::Elements
    full = types::CalculationProperties.new(full_calculation_on_load: true)
    workbook = assert_renamed_attribute(types::Workbook, :calculation_properties, :calc_properties, full, types::CalculationProperties.new)
    assert_equal("", capture_warnings { assert_equal([true, false], [workbook.full_calculation_on_load?, types::Workbook.new.full_calculation_on_load?]) })
    assert_deprecated("Elements::Workbook#calc_properties is deprecated and will be removed in 0.4.0; use calculation_properties.") { assert_same(full, workbook.calc_properties) }
    assert_deprecated("Elements::Workbook#full_calc_on_load? is deprecated and will be removed in 0.4.0; use full_calculation_on_load?.") { assert_true(workbook.full_calc_on_load?) }
    assert_deprecated("Elements::Workbook#full_calc_on_load? is deprecated and will be removed in 0.4.0; use full_calculation_on_load?.") { assert_false(types::Workbook.new.full_calc_on_load?) }

    # A pattern is given what it asks for under either name, with the errors when it asks for them.
    assert_equal("", capture_warnings { assert_equal({ calculation_properties: full, sheets: [] }, workbook.deconstruct_keys(%i[calculation_properties sheets])) })
    assert_equal({ calc_properties: full, calculation_properties: full, errors: workbook.errors }, workbook.deconstruct_keys(%i[calc_properties calculation_properties errors]))
  end

  test "Worksheet takes and reads its calculation properties as sheet_calculation_properties, and warns for the calc readers" do
    types = Xlsxrb::Elements
    full = types::SheetCalculationProperties.new(full_calculation_on_load: true)
    off = types::SheetCalculationProperties.new(full_calculation_on_load: false)
    sheet = nil
    quiet = capture_warnings do
      sheet = types::Worksheet.new(name: "S", sheet_calculation_properties: full)
      assert_equal([full, full, true], [sheet.sheet_calculation_properties, sheet.to_h[:sheet_calc_properties], sheet.full_calculation_on_load?])
      assert_not_include(sheet.to_h, :sheet_calculation_properties)
      assert_equal(full, types::Worksheet.new(name: "S", sheet_calculation_properties: { full_calc_on_load: true }).sheet_calculation_properties)
      assert_equal([sheet, sheet.hash], [types::Worksheet.new(**sheet.to_h), types::Worksheet.new(name: "S", sheet_calc_properties: full).hash])
      assert_not_equal(sheet, sheet.with(sheet_calculation_properties: off))
      assert_equal([off, off], [sheet.with(sheet_calculation_properties: off).sheet_calculation_properties, sheet.with(sheet_calc_properties: off).sheet_calculation_properties])
      assert_equal([nil, false], [types::Worksheet.new(name: "S").sheet_calculation_properties, types::Worksheet.new(name: "S").full_calculation_on_load?])
      assert_equal(false, sheet.with(sheet_calculation_properties: off).full_calculation_on_load?)

      # A pattern is given the properties under the name it asks by, beside the attributes it was given before.
      assert_equal(sheet.deconstruct_keys(nil).merge(sheet_calculation_properties: full), sheet.deconstruct_keys(%i[name sheet_calculation_properties]))
      assert_not_include(sheet.deconstruct_keys(nil), :sheet_calculation_properties)
      assert_not_include(sheet.deconstruct_keys([:name]), :sheet_calculation_properties)
      assert_true(sheet.deconstruct_keys([:sheet_calculation_properties]).frozen?)
      matched = case sheet
                in { sheet_calculation_properties: found, name: "S" } then found
                end
      assert_same(full, matched)
    end
    assert_equal("", quiet)

    error = assert_raise(ArgumentError) { types::Worksheet.new(name: "S", sheet_calculation_properties: full, sheet_calc_properties: full) }
    assert_equal("Xlsxrb::Elements::Worksheet takes :sheet_calculation_properties or :sheet_calc_properties, not both", error.message)
    error = assert_raise(ArgumentError) { sheet.with(sheet_calculation_properties: full, sheet_calc_properties: full) }
    assert_equal("Xlsxrb::Elements::Worksheet takes :sheet_calculation_properties or :sheet_calc_properties, not both", error.message)

    assert_deprecated("Elements::Worksheet#sheet_calc_properties is deprecated and will be removed in 0.4.0; use sheet_calculation_properties.") { assert_same(full, sheet.sheet_calc_properties) }
    assert_deprecated("Elements::Worksheet#full_calc_on_load? is deprecated and will be removed in 0.4.0; use full_calculation_on_load?.") { assert_true(sheet.full_calc_on_load?) }
    assert_deprecated("Elements::Worksheet#full_calc_on_load? is deprecated and will be removed in 0.4.0; use full_calculation_on_load?.") { assert_false(types::Worksheet.new(name: "S").full_calc_on_load?) }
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
    assert_equal(:count_nums, Xlsxrb::Elements::Enums.from_xml(:data_consolidate_function, "countNums"))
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
