# frozen_string_literal: true

require "test_helper"
require "json"

# What 0.4.x warns about, because 0.5.0 changes it. Each warning names the line of the caller.
class DeprecationsTest < Test::Unit::TestCase
  E = Xlsxrb::Elements
  REJECTED = "It will raise ArgumentError in version 0.5.0."

  # Yields a sheet of a built workbook and one of a stream.
  def each_mode(&)
    Xlsxrb.build { |workbook| workbook.sheet("Data", &) }
    Xlsxrb.write(StringIO.new) { |workbook| workbook.sheet("Data", &) }
  end

  # Returns the workbook with one sheet that a file gives.
  def loaded(&)
    Xlsxrb.load(StringIO.new(Xlsxrb.write(Xlsxrb.build { |workbook| workbook.sheet("Data", &) })))
  end

  def assert_quiet(&)
    assert_equal("", capture_warnings(&))
  end

  test "a table with an id and without a style or a filter" do
    message = lambda do |names, them|
      "Elements::Table with id: and without #{names.map { |name| "#{name}:" }.join(" and ")} is written without #{them}. Version 0.5.0 will give it the default, " \
        "as a table without id: has it; give #{names.map { |name| "#{name}: false" }.join(" and ")} for none."
    end
    both = message[%w[style_info auto_filter], "them"]
    options = { ref: "A1:B3", columns: %w[a b] }
    none = { style_info: false, auto_filter: false }
    table = nil
    assert_deprecated(both) { table = E::Table.new(id: 1, **options) }
    assert_deprecated(message[%w[style_info], "it"]) { E::Table.new(id: 1, auto_filter: true, style_info: nil, **options) }
    assert_deprecated(message[%w[auto_filter], "it"]) { E::Table.new(id: 1, style_info: { name: "TableStyleLight1" }, **options) }
    assert_deprecated(message[%w[style_info], "it"]) { E::Table.new(id: 1, header_row_count: 0, **options) }
    assert_deprecated(message[%w[style_info], "it"]) { table.with(style_info: nil) }
    assert_deprecated(message[%w[auto_filter], "it"]) { table.with(auto_filter: nil, name: "T") }
    assert_deprecated(both) { E::Worksheet.new(name: "S", tables: [{ id: 1, **options }, { id: 2, **none, **options }]) }
    assert_deprecated(both) { E::Worksheet.new(name: "S").with(tables: [{ id: 1, **options }, table]) }
    assert_quiet do
      own = E::Table.new(**options)
      own.with(style_info: nil, name: "T")
      E::Table.new(id: 1, **none, **options)
      E::Table.new(**table.to_h).with(ref: "A1:B9", name: "T", style_info: false)
      own.with(id: 5, **none)
      E::Worksheet.new(name: "S", tables: [own, table, { **options }, table.to_h]).with(name: "T")
      file = Xlsxrb.write do |workbook|
        workbook.sheet("S") do |sheet|
          [%w[a b], [1, 2]].each { |values| sheet.row(values) }
          sheet.table("A1:B2", columns: %w[a b], id: 3)
        end
      end
      loaded = Xlsxrb.load(StringIO.new(file)).sheets.first
      loaded.with(tables: loaded.tables.map { |held| held.with(name: "U").to_h })
    end
    assert_deprecated(both) { E::Table.new(**options).with(id: 5) }
  end
end
