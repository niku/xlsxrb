# frozen_string_literal: true

require "test_helper"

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

  test "criteria of a second kind for one column of a filter" do
    message = "filter_column has filters: and custom_filters:, a column has criteria of one kind, and only filters: is written. #{REJECTED}"
    both = { filters: ["a"], custom_filters: [{ operator: :equal, value: "b" }] }
    each_mode do |sheet|
      sheet.auto_filter = "A1:C3"
      assert_deprecated(message) { sheet.filter_column(0, both) }
      column = nil
      assert_deprecated(message.sub("filter_column", "Elements::FilterColumn")) { column = E::FilterColumn.new(column_id: 1, **both) }
      assert_deprecated(message) { sheet.filter_column(1, column) }
      assert_quiet do
        sheet.filter_column(2, { filters: ["a"], blank: true, custom_filters: [], top10: nil })
        sheet.filter_column(2, { type: :custom, operator: :equal, value: "b" })
      end
    end
  end

  test "an unknown keyword with the value nil" do
    message = ->(context) { "unknown keyword: :zzz for #{context}. #{REJECTED}" }
    each_mode do |sheet|
      sheet.auto_filter = "A1:C3"
      assert_deprecated(message["Xlsxrb::Elements::SheetProtection"]) { sheet.sheet_protection(allow_sort: true, zzz: nil) }
      assert_deprecated(message["filter_column type: :top10"]) { sheet.filter_column(0, { type: :top10, value: 5, zzz: nil }) }
      assert_quiet do
        sheet.sheet_protection = { allow_sort: nil, password: nil }
        sheet.filter_column(0, { type: :top10, value: 5, filter_value: nil, operator: nil, dynamic_type: nil, values: nil, show_button: nil })
      end
    end
    format = E::ConditionalFormat.new(sqref: "A1", type: :unique_values)
    assert_deprecated(message["Xlsxrb::Elements::ConditionalFormat"]) { E::ConditionalFormat.new(sqref: "A1", type: :unique_values, zzz: nil) }
    assert_deprecated(message["Xlsxrb::Elements::ConditionalFormat"]) { format.with(priority: 2, zzz: nil) }
    assert_quiet { format.with(priority: 2, stop_if_true: nil) }
    assert_quiet { assert_raise(ArgumentError) { E::Shape.new(zzz: nil) } }
  end

  test "an unknown keyword in a Hash that is given to a worksheet" do
    message = ->(name) { "unknown keyword: :zzz for Xlsxrb::Elements::#{name}. #{REJECTED}" }
    sheet = loaded { |data| data.conditional_format("A1:A3", type: :top10, rank: 1, fill_color: "FF0000") }.sheets.first
    [nil, 1].each do |value|
      assert_deprecated(message["ConditionalFormat"]) { sheet.with(conditional_formats: [{ sqref: "A1", type: :unique_values, zzz: value }]) }
      assert_deprecated(message["PrintTitles"]) { sheet.with(print_titles: { rows: 0..0, zzz: value }) }
    end
    titles = nil
    assert_deprecated("print_titles of Elements::Worksheet has cols:. Use columns:. #{REJECTED}") { titles = sheet.with(print_titles: { cols: 0..1 }).print_titles }
    assert_equal("A:B", titles.columns)
    assert_quiet do
      sheet.with(conditional_formats: [{ sqref: "A1", type: :unique_values, fill_color: "FF0000", font: { bold: true } }, *sheet.conditional_formats.map(&:to_h)])
      sheet.with(print_titles: { rows: 0..0, columns: nil })
    end
  end

  test "criteria of a second kind in a value object" do
    message = "Elements::FilterColumn has filters: and custom_filters:, a column has criteria of one kind, and only filters: is written. #{REJECTED}"
    conditions = [{ operator: :equal, value: "b" }]
    both = { filters: ["a"], custom_filters: conditions }
    book = loaded { |sheet| (sheet.auto_filter = "A1:C3") && sheet.filter_column(0, ["a"]) }
    sheet = book.sheets.first
    column = sheet.filter_columns.fetch(0)
    changed = nil
    assert_deprecated(message) { changed = column.with(custom_filters: conditions) }
    assert_deprecated(message) { sheet.with(filter_columns: { 0 => both }) }
    assert_deprecated(message) { sheet.with(auto_filter: { ref: "A1:C3", filter_columns: { 0 => both } }) }
    assert_deprecated(message) { E::AutoFilter.new(ref: "A1:C3", filter_columns: { 0 => both }) }
    assert_deprecated(message) { E::Table.new(name: "T", ref: "A1:C3", filter_columns: { 0 => both }) }
    assert_quiet do
      E::FilterColumn.new(filters: ["a"], blank: true, calendar_type: :gregorian, custom_filters: [])
      column.with(filters: nil, custom_filters: conditions)
      column.with(blank: true)
      changed.with(hidden_button: true)
      sheet.with(filter_columns: { 1 => changed })
      sheet.with(name: "Other")
      Xlsxrb.load(StringIO.new(Xlsxrb.write(book)))
    end
  end

  test "a kind of the categories of a chart that is not :number" do
    [:num, :str, *(false unless defined?(RBS::Test))].each do |type|
      message = "chart series category_ref_type: takes :number, or nil for texts, got #{type.inspect}. #{REJECTED}"
      series = { values: "A1:A2", categories: "B1:B2" }
      each_mode do |sheet|
        assert_deprecated(message) { sheet.chart(:line, series: [{ **series, category_ref_type: type }]) }
        assert_quiet { [:number, nil].each { |known| sheet.chart(:line, series: [{ **series, category_ref_type: known }]) } }
      end
      assert_deprecated(message) { E::ChartSeries.new(**series, category_ref_type: type) }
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
      }.each { |filter, message| assert_deprecated("#{message}. #{REJECTED}") { sheet.filter_column(0, filter) } }
      sort = 'sort_state conditions sort_by: takes :cell_color, got "cellColor"'
      assert_deprecated("#{sort}. #{REJECTED}") { sheet.sort_state("A2:D3", conditions: [{ ref: "A2:A3", sort_by: "cellColor" }]) }
      assert_quiet do
        sheet.filter_column(1, { type: "custom", operator: :less_than, value: 1 })
        sheet.filter_column(2, { icon_filter: { icon_set: :three_arrows, icon_id: 0 } })
        sheet.filter_column(3, E::FilterColumn.new(column_id: 3, custom_filters: [{ operator: "lessThan", value: 1 }]))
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
        message = "filter_column type: :#{given}. Leave out type: and use the names of Elements::FilterColumn: #{names}. #{REJECTED}"
        assert_deprecated(message) { sheet.filter_column(0, filter) }
      end
      assert_quiet do
        sheet.filter_column(0, { filters: ["a"] })
        sheet.filter_column(1, { custom_filters: [{ operator: :equal, value: 1 }], custom_filters_and: true })
        sheet.filter_column(2, { dynamic_filter: { type: :today } })
        sheet.filter_column(3, { type: :top10, value: 3 })
      end
    end
  end

  test "the old name of the format of a rule" do
    message = "dxf: of a conditional format will be rejected in version 0.5.0. Use differential_format:."
    rule = { type: :expression, formulas: "A1>0" }
    border = { border: { top: { style: :thin } } }
    each_mode do |sheet|
      assert_deprecated(message) { sheet.conditional_format("A1:A2", **rule, dxf: border) }
      assert_deprecated(message) { sheet.conditional_format("A1:A2", **rule, dxf: border) { |format| format.priority = 9 } }
      assert_quiet { sheet.conditional_format("A1:A2", **rule, differential_format: border) }
      sheet.conditional_format("A1:A2", **rule) do |format|
        assert_quiet { format.differential_format = border }
        assert_deprecated("ConditionalFormatBuilder#dxf will be removed in version 0.5.0. Use differential_format.") { assert_equal(border, format.dxf) }
        assert_deprecated("ConditionalFormatBuilder#dxf= will be removed in version 0.5.0. Use differential_format=.") { format.dxf = border }
      end
      both = ArgumentError.new("a conditional format is given differential_format: and dxf:, which is its old name")
      assert_raise(both) { sheet.conditional_format("A1:A2", **rule, dxf: border, differential_format: border) }
    end
    written = %i[dxf differential_format].map do |name|
      Xlsxrb.write { |workbook| workbook.sheet("S") { |sheet| capture_warnings { sheet.conditional_format("A1", **rule, name => border) } } }
    end
    assert_equal(1, written.map { |file| Xlsxrb.load(StringIO.new(file)).styles.differential_formats }.uniq.size)
  end

  test "readers that 0.5.0 removes" do
    cell = E::Cell.new(row_index: 0, column_index: 0, value: 1)
    message = "Elements::Cell#deconstruct will be removed in version 0.5.0. Match the attributes by name, as in `in { value: }`."
    assert_deprecated(message) { assert_equal(12, cell.deconstruct.size) }
    assert_quiet { cell => { value: 1 } }
    [[E::FilterColumn.new(column_id: 0, blank: true), true], [E::FilterColumn.new(column_id: 0), false]].each do |column, blanks|
      assert_deprecated("Elements::FilterColumn#blank? will be removed in version 0.5.0. Use blanks?.") { assert_equal(blanks, column.blank?) }
      assert_quiet { assert_equal(blanks, column.blanks?) }
    end
  end

  test "methods that 0.5.0 does not make public" do
    message = "NumberFormatter.format will not be public in version 0.5.0. Use Xlsxrb.format_value, which takes the same."
    assert_deprecated(message) { assert_equal("1.50", Xlsxrb::NumberFormatter.format(1.5, "0.00")) }
    cell = E::Cell.new(row_index: 0, column_index: 0, value: 1.5, number_format: "0.00")
    assert_quiet { assert_equal(["1.50"] * 2, [Xlsxrb.format_value(1.5, "0.00"), cell.formatted_value]) }

    writer = Xlsxrb::StreamWriter.new(StringIO.new)
    assert_quiet { writer.sheet("S") { |sheet| sheet.row([1]) } }
    assert_deprecated("StreamWriter#close will not be public in version 0.5.0. Xlsxrb.write closes the workbook at the end of its block.") { writer.close }

    { TableBuilder: :table, DataValidationBuilder: :data_validation, ConditionalFormatBuilder: :conditional_format }.each do |name, method|
      klass = Xlsxrb.const_get(name)
      assert_deprecated("#{name}.new will not be public in version 0.5.0. The block of #{method} is given one.") { klass.new("A1:A2") }
    end
    each_mode do |sheet|
      assert_quiet do
        sheet.row(["A"])
        sheet.table("A1:A3") { |table| table.columns = ["A"] }
        sheet.data_validation("B1") do |validation|
          validation.type = :whole
          validation.formula1 = 1
          validation.formula2 = 2
        end
        sheet.conditional_format("C1", type: :expression, formulas: "TRUE") { |format| format.priority = 1 }
      end
    end
  end

  test "a sheet of a file that is read after the block" do
    file = Xlsxrb.write { |workbook| workbook.sheet("S") { |sheet| sheet.row([1]) } }
    message = "A sheet of Xlsxrb.read is used after the block, when its file is closed. It will raise Xlsxrb::Error in version 0.5.0. " \
              "Use it in the block, or load the workbook with Xlsxrb.load."
    Dir.mktmpdir do |directory|
      path = File.join(directory, "a.xlsx")
      File.binwrite(path, file)
      [path, Pathname.new(path), StringIO.new(file)].each do |source|
        held = nil
        assert_quiet { Xlsxrb.read(source) { |sheet| held = sheet.tap { |read| read.each_row.to_a } } }
        assert_deprecated(message) { assert_equal([[1]], held.each_row.map(&:values)) }
      end
    end
  end

  test "a limit of nil for the size of an entry" do
    file = Xlsxrb.write { |workbook| workbook.sheet("S") { |sheet| sheet.row([1]) } }
    message = "max_uncompressed_size: nil is taken for the default of 500 MiB. Version 0.5.0 will take it for no limit; leave it out for the default."
    assert_deprecated(message) { Xlsxrb.load(StringIO.new(file), max_uncompressed_size: nil) }
    assert_deprecated(message) { Xlsxrb.read(StringIO.new(file), max_uncompressed_size: nil) { |sheet| sheet } }
    assert_quiet { [{}, { max_uncompressed_size: 10_000 }].each { |options| Xlsxrb.load(StringIO.new(file), **options) } }
  end

  test "the field of view of a chart in three dimensions" do
    each_mode do |sheet|
      { 30 => 15, 45 => 22.5 }.each do |half, degrees|
        message = "is taken as half degrees. Version 0.5.0 takes degrees, as #{degrees} for the same view."
        assert_deprecated("chart view_3d perspective: #{half} #{message}") { sheet.chart(:column3d, view_3d: { perspective: half }, series: [{ values: "A1:A2" }]) }
        assert_deprecated("chart view_3d perspective: #{half} #{message}") { E::ChartView3D.new(perspective: half) }
      end
      assert_quiet { sheet.chart(:column3d, view_3d: { rotation_x: 1 }, series: [{ values: "A1:A2" }]) }
    end
  end

  test "a type of a chart besides another one" do
    each_mode do |sheet|
      assert_deprecated("chart is given the type :pie and type: :line, and the second is not used. #{REJECTED}") { sheet.chart(:pie, type: :line) }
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
      message = "A table column has calculated_column_formula: \"1+1\" and formula: \"2+2\", and the second is not written. #{REJECTED}"
      assert_deprecated(message) { sheet.table("A1:A3", columns: [{ **column, formula: "2+2" }], header_row_count: 0) }
      assert_quiet { sheet.table("C1:C3", columns: [{ **column, formula: "1+1" }], header_row_count: 0) }
    end
  end

  test "a merge of one cell" do
    each_mode do |sheet|
      assert_deprecated("merge(\"A1\") merges a cell with no other. #{REJECTED}") { sheet.merge("A1") }
      assert_deprecated("merge(\"$B$2:B2\") merges a cell with no other. #{REJECTED}") { sheet.merge("$B$2:B2") }
      assert_quiet { ["A3:B3", "A4:A5"].each { |range| sheet.merge(range) } }
    end
  end

  test "a merge of one cell and a pane that freezes nothing in a value object" do
    merge = "Elements::Worksheet merged_cells: %s merges a cell with no other. #{REJECTED}"
    pane = "Elements::Worksheet freeze_pane: without a row: or a column: above 0 freezes nothing. #{REJECTED}"
    sheet = loaded { |s| s.merge("C1:D1") }.sheets.first
    changed = nil
    assert_deprecated(format(merge, '"A1"')) { changed = sheet.with(merged_cells: ["C1:D1", "A1"]) }
    assert_deprecated(format(merge, '"B2:B2"')) { E::Worksheet.new(name: "S", merged_cells: ["B2:B2", "A1:B1"]) }
    idle = nil
    assert_deprecated(pane) { idle = sheet.with(freeze_pane: { row: 0, column: 0 }) }
    [{}, { row: 0 }, { column: "a" }].each { |given| assert_deprecated(pane) { sheet.with(freeze_pane: E::FreezePane.new(**given)) } }
    assert_deprecated(pane) { E::Worksheet.new(name: "S", freeze_pane: { column: 0 }) }
    assert_quiet do
      # What a sheet has already, as from a file, is not what the caller gives.
      changed.with(merged_cells: ["A1", "E1:F1"])
      changed.with(name: "Other", freeze_pane: { row: 1 })
      idle.with(freeze_pane: idle.freeze_pane)
      idle.with(merged_cells: nil, freeze_pane: nil)
      Xlsxrb.load(StringIO.new(Xlsxrb.write(Xlsxrb.build { |w| w.sheet("S") }.with(sheets: [changed.with(freeze_pane: { column: 1 })])))).sheets.first.with(name: "T")
      [{ row: 1 }, { column: 1 }, { row: 0, column: "B" }, { row: 2, column: 0 }].each { |given| sheet.with(freeze_pane: given) }
    end
  end

  test "a frozen pane that freezes nothing" do
    message = "freeze_pane without a row: or a column: above 0 freezes nothing. #{REJECTED}"
    each_mode do |sheet|
      assert_deprecated(message) { sheet.freeze_pane(row: 0) }
      assert_deprecated(message) { sheet.freeze_pane = { row: 0, column: 0 } }
      assert_quiet { [{ row: 1 }, { column: 1 }, { row: 2, column: "B" }, nil].each { |pane| sheet.freeze_pane = pane } }
    end
  end

  test "number formats of the styles in a form that is not read" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    message = "Elements::Styles number_formats: takes a Hash of format codes by their id, such as { 164 => \"0.000\" }, and %s is not written. #{REJECTED}"
    assert_deprecated(format(message, { id: 164, code: "0.0" }.inspect)) { E::Styles.new({ number_formats: [{ id: 164, code: "0.0" }] }) }
    assert_deprecated(format(message, '"0.0"')) { E::Styles.new({ number_formats: ["0.0"] }) }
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
      attributes = "pivot_table field_attrs: takes the index of a field, from 0 to 1, and what it has for %s is not written. #{REJECTED}"
      assert_deprecated(format(attributes, '"Region", :Amount, 2')) { sheet.pivot_table("Data!A1:B2", **given, destination: "D1", field_attrs: { 0 => {}, "Region" => {}, Amount: {}, 2 => {} }) }
      assert_deprecated(format(attributes, "2")) { sheet.pivot_table("Data!A1:B2", **given, destination: "D11", field_attrs: [nil, {}, {}]) }
      items = "pivot_table items: takes the index of a field, from 0 to 1, and what it has for 9 is not written. #{REJECTED}"
      assert_deprecated(items) { sheet.pivot_table("Data!A1:B2", **given, destination: "D21", items: { 0 => ["North"], 9 => ["x"] }) }
      assert_quiet { sheet.pivot_table("Data!A1:B2", **given, destination: "D31", items: { 0 => ["North"], **(defined?(RBS::Test) ? {} : { 9 => nil }) }, field_attrs: { 0 => { sort_type: :ascending } }) }
      assert_deprecated(items) { E::PivotTable.new(source_ref: "Data!A1:B2", **given, items: { 9 => ["x"] }) }
      assert_deprecated(items) { E::PivotTable.new(source_ref: "Data!A1:B2", **given).with(items: { 9 => ["x"] }) }
    end
  end

  test "a value of field_attrs that fields does not take" do
    given = { row_fields: [0], data_fields: [1] }
    each_mode do |sheet|
      sheet.row(%w[Region Amount])
      sheet.row(["North", 1])
      warnings = capture_warnings { sheet.pivot_table("Data!A1:B2", **given, destination: "D1", field_attrs: { 0 => { sort_type: :asc } }) }
      assert_match(/sort_type.*:asc.*\. It will raise ArgumentError in version 0\.5\.0\.\n\z/, warnings)
      assert_equal(1, warnings.scan("DEPRECATION").size)
      assert_quiet { sheet.pivot_table("Data!A1:B2", **given, destination: "D9", field_attrs: { 0 => { sort_type: :descending, cache_caption: "C", default_subtotal: false } }) }
    end
  end
end
