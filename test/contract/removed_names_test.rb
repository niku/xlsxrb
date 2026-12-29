# frozen_string_literal: true

require "test_helper"

# The names that 0.3.x deprecated and 0.4.0 removes: a keyword raises ArgumentError with the name to
# use, and a method or a constant does not exist. docs/UPGRADING-0.4.md lists them.
class RemovedNamesTest < Test::Unit::TestCase
  E = Xlsxrb::Elements

  # The class, the keywords for an object of it, and what the message says about each removed keyword.
  CLASS_KEYWORDS = [
    [E::SheetProperties, {}, {
      page_setup_properties: "use :fit_to_page and :auto_page_breaks",
      outline_properties: "use :apply_styles, :summary_below, :summary_right, and :show_outline_symbols"
    }],
    [E::Cell, { row_index: 0, column_index: 0 }, { style: "give the Integer index of a style in the styles of the workbook as :style_index" }],
    [E::Chart, {}, { options: "pass its keys as keywords" }],
    [E::Shape, {}, { options: "pass its keys as keywords" }],
    [E::PivotTable, {}, { options: "pass its keys as keywords" }],
    [E::ConditionalFormat, {}, { options: "pass its keys as keywords" }]
  ].freeze

  # The class and the public methods that it no longer has.
  METHODS = {
    Xlsxrb.singleton_class => %i[valid_excel_date?],
    Xlsxrb::StreamSheet => %i[trim_empty_rows? pad_empty_rows? pad_empty_cells? type_cast? selection],
    Xlsxrb::StreamRow => %i[pad_empty_cells?],
    E::Worksheet => %i[trim_empty_rows? pad_empty_rows? pad_empty_cells? selection],
    E::MetadataRecord => %i[to_hash],
    E::Hyperlink => %i[to_hash],
    E::Cell => %i[style],
    E::Column => %i[style],
    E::Chart => %i[options],
    E::Shape => %i[options],
    E::PivotTable => %i[options],
    E::ConditionalFormat => %i[options],
    E::Styles => %i[to_hash],
    E::SheetProperties => %i[page_setup_properties outline_properties]
  }.freeze

  # The constants that Elements no longer has.
  CONSTANTS = %i[CellXf Dxf CalcProperties SheetCalcProperties].freeze

  # What a sheet is given, and the message.
  SHEET_CALLS = [
    [->(s) { s.sheet_properties(page_setup_properties: { fit_to_page: true }) },
     "unknown keyword: :page_setup_properties for Xlsxrb::Elements::SheetProperties; use :fit_to_page and :auto_page_breaks"],
    [->(s) { s.sheet_properties = { outline_properties: { summary_below: false } } },
     "unknown keyword: :outline_properties for Xlsxrb::Elements::SheetProperties; use :apply_styles, :summary_below, :summary_right, and :show_outline_symbols"],
    [->(s) { s.column(0, style: 1) }, "unknown keyword: :style"],
    [->(s) { s.group_columns(0, style: 1) }, "unknown keyword: :style"],
    [->(s) { s.group_columns(0, level: 1) }, "unknown keyword: :level"],
    [->(s) { s.group_rows(level: 1) { s.row([1]) } }, "unknown keyword: :level"]
  ].freeze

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

  test "a sheet rejects a removed keyword in a build and in a stream, and names the one to use" do
    SHEET_CALLS.each do |call, message|
      errors = %i[build write].map { |way| assert_raise(ArgumentError, message) { Xlsxrb.public_send(way) { |w| w.sheet("S") { |s| call.call(s) } } }.message }
      assert_equal([message, message], errors)
    end
  end
end
