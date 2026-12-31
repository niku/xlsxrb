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

  test "a formula that Excel does not read and that was written without a word" do
    text = ->(what, problem) { "The formula #{what} #{problem}. Excel does not open a file with it, and version 0.5.0 will raise ArgumentError." }
    { ")SUM(" => 'has a ")" that nothing opens', "=A1)+(B1" => 'has a ")" that nothing opens', "1 2 3" => 'has no operator before "2"', "A1,,B1" => "has a comma outside of a call without a range before it",
      "@@" => 'has "@" without a value after it', "1\\" => "has 1\\, which is neither a number nor a name", "1..2".encode("UTF-16LE") => "has 1..2, which is neither a number nor a name" }.each do |formula, problem|
      message = text[formula.encode("UTF-8").delete_prefix("=").inspect, problem]
      assert_deprecated(message) { Xlsxrb.build { |book| book.sheet("S") { |sheet| sheet.row([Xlsxrb.formula(formula)]) } } }
      assert_deprecated(message) { Xlsxrb.write { |book| book.sheet("S") { |sheet| sheet.row([Xlsxrb.formula(formula)]) } } }
      assert_deprecated(message) { Xlsxrb.write { |book| book.sheet("S") { |sheet| sheet.row([Xlsxrb.formula(formula)], cell_styles: [{ bold: true }]) } } }
    end
    each_mode do |sheet|
      assert_deprecated(text['"{A1}>0" of a conditional format', "has the array {A1}, whose items are not all constants"]) { sheet.conditional_format("A1", type: :expression, formulas: ["{A1}>0"], bold: true) }
      assert_deprecated(text['"1(2)" of a data validation', 'has no operator before "("']) { sheet.data_validation("A1", type: :custom, formula1: "1(2)") }
    end
    quiet = ["SUM(A1)", 'IF(A1>1,")(",2)', "A1 B1", "A1,B1", "@A1", "SUM({1,2;3,4})", "1:3 A:A"]
    [[quiet, {}], [[")SUM(", "1 2"], { strict_excel_mode: false }]].each do |formulas, options|
      content = ->(book) { book.sheet("S") { |sheet| formulas.each { |formula| sheet.row([Xlsxrb.formula(formula)]) } } }
      assert_quiet { [Xlsxrb.build(**options, &content), Xlsxrb.write(**options, &content)] }
    end
    assert_quiet { assert_equal([], Xlsxrb.build(strict_excel_mode: false) { |book| book.sheet("S") { |sheet| sheet.row([Xlsxrb.formula(")SUM(")]) } }.errors) }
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
      column = nil
      assert_deprecated("Elements::CustomFilter operator: takes :less_than, got \"lessThan\". #{REJECTED}") { column = E::FilterColumn.new(column_id: 3, custom_filters: [{ operator: "lessThan", value: 1 }]) }
      assert_quiet do
        sheet.filter_column(1, { type: "custom", operator: :less_than, value: 1 })
        sheet.filter_column(2, { icon_filter: { icon_set: :three_arrows, icon_id: 0 } })
        sheet.filter_column(3, column)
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

  # What the value objects warn about: the class, what it is given, the message, and what it holds then.
  GIVEN_VALUES = {
    "a drawing" => [
      [:DrawingLine, { dash: :zigzag }, "dash: takes one of :solid, :dot, :dash, :large_dash, :dash_dot, :large_dash_dot, :large_dash_dot_dot, :system_dash, :system_dot, :system_dash_dot, :system_dash_dot_dot, got :zigzag", :zigzag],
      [:DrawingLine, { dash: "sysDash" }, 'dash: takes :system_dash, got "sysDash"', :system_dash],
      [:DrawingLine, { width: "wide" }, 'width: takes a finite number, got "wide"', "wide"],
      [:DrawingFont, { bold: 1 }, "bold: takes true or false, got 1", 1],
      [:DrawingFont, { name: 5 }, "name: takes a String or a Symbol, got 5", 5],
      [:DrawingColor, { scheme: "accent1" }, 'scheme: takes :accent1, got "accent1"', :accent1],
      [:Shape, { preset: "rect" }, 'preset: takes :rect, got "rect"', :rect],
      [:Shape, { from_column: 1.5 }, "from_column: takes an Integer, got 1.5", 1.5],
      [:Image, { edit_as: :twoCell }, "edit_as: takes :two_cell, got :twoCell", :two_cell]
    ],
    "a chart" => [
      [:Chart, { type: "barChart" }, 'type: takes :bar, got "barChart"', :bar],
      [:Chart, { from_row: "5" }, 'from_row: takes an Integer, got "5"', "5"],
      [:ChartLegend, { position: :middle }, "position: takes one of :bottom, :top_right, :left, :right, :top, got :middle", :middle],
      [:ChartNumberFormat, { source_linked: 1 }, "source_linked: takes true or false, got 1", 1]
    ],
    "a table and a filter" => [
      [:Table, { id: "1" }, 'id: takes an Integer, got "1"', "1"],
      [:TableColumn, { totals_row_function: "countNums" }, 'totals_row_function: takes :count_numbers, got "countNums"', :count_numbers],
      [:TableStyleInfo, { show_row_stripes: 1 }, "show_row_stripes: takes true or false, got 1", 1],
      [:SortState, { case_sensitive: 1 }, "case_sensitive: takes true or false, got 1", 1],
      [:SortCondition, { sort_by: "cellColor" }, 'sort_by: takes :cell_color, got "cellColor"', :cell_color],
      [:AutoFilter, { ref: 5 }, "ref: takes a String or a Symbol, got 5", 5],
      [:FilterColumn, { column_id: "0" }, 'column_id: takes an Integer, got "0"', "0"]
    ],
    "a pivot table" => [
      [:PivotTable, { first_data_row: "1" }, 'first_data_row: takes an Integer, got "1"', "1"],
      [:PivotField, { axis: :side }, "axis: takes one of :row, :column, :page, :values, got :side", :side],
      [:PivotDataField, { subtotal: "countNums" }, 'subtotal: takes :count_numbers, got "countNums"', :count_numbers]
    ],
    "a sheet and a style" => [
      [:PageSetup, { orientation: "landscape" }, 'orientation: takes :landscape, got "landscape"', :landscape],
      [:Column, { width: "9" }, 'width: takes a finite number, got "9"', "9"],
      [:Alignment, { indent: 1.5 }, "indent: takes an Integer, got 1.5", 1.5],
      [:Font, { underline: 5 }, "underline: takes one of :single, :double, :single_accounting, :double_accounting, :none or true or false, got 5", 5],
      [:Hyperlink, { url: 5 }, "url: takes a String or a Symbol, got 5", 5]
    ]
  }.freeze
  # What these classes cannot be made without.
  GIVEN_LEAST = {
    Table: { style_info: false, auto_filter: false },
    Cell: { row_index: 0, column_index: 0 }, CellError: { code: "#N/A" }, Column: { index: 0 }, DimensionBounds: { min_row: 0, max_row: 0, min_column: 0, max_column: 0 },
    Formula: { expression: "A1" }, Image: { filename: "a.png" }, RichText: { runs: [] }, Row: { index: 0 }, ValidationError: { message: "m" }, Worksheet: { name: "Data" }
  }.freeze

  GIVEN_VALUES.each do |family, entries|
    test "a value of another type, an unknown Symbol, and a word of a file in #{family}" do
      omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
      entries.each do |name, given, message, held|
        least = GIVEN_LEAST.fetch(name, {})
        record = E.const_get(name).new(**least)
        made = changed = nil
        assert_deprecated("Elements::#{name} #{message}. #{REJECTED}") { made = record.class.new(**least, **given) }
        assert_deprecated("Elements::#{name} #{message}. #{REJECTED}") { changed = record.with(**given) }
        assert_equal([[held], [held]], [made, changed].map { |object| object.to_h.fetch_values(*given.keys) }, "#{name} #{given}")
        # What an object holds is not given again.
        assert_quiet { changed.with(**changed.to_h) }
      end
    end
  end

  test "a value in a Hash that a value object is given" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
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
      assert_deprecated("#{message}. #{REJECTED}") { klass.new(**least, **given) }
      assert_deprecated("#{message}. #{REJECTED}") { klass.new(**least).with(**given) }
    end
  end

  test "the values that a value object takes give no warning" do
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

  test "the values that a builder takes beside those of the signatures give no warning" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    assert_quiet do
      E::DrawingFont.new(name: :Arial, size: 10)
      E::Font.new(size: "11", underline: true)
      E::TableColumn.new(name: 2026, totals_row_label: :Total)
      E::Comment.new(ref: :A1, text: Xlsxrb.rich_text("a"), author: "b")
      E::Hyperlink.new(url: "https://example.com", display: 5)
      E::DefinedName.new(name: :Rate, value: 5)
      E::DrawingLine.new(width: 3r / 2, custom_dash: [{ dash: 1, space: 2 }])
    end
  end

  test "a value of another type for a sparkline group, phonetic properties, and a formula" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    group = { sparklines: [{ sqref: "D1", formula: "Data!A1:C1" }] }
    each_mode do |sheet|
      assert_deprecated("sparkline_group line_weight: takes a finite number, got \"abc\". #{REJECTED}") { sheet.sparkline_group(**group, line_weight: "abc") }
      assert_deprecated("sparkline_group manual_max: takes a finite number, got \"9\". #{REJECTED}") { sheet.sparkline_group(**group, manual_max: "9") }
      assert_deprecated("sparkline_group markers: takes true or false, got 1. #{REJECTED}") { sheet.sparkline_group(**group, markers: 1) }
      assert_deprecated("phonetic_properties= font_id: takes an Integer, got \"x\". #{REJECTED}") { sheet.phonetic_properties = { font_id: "x" } }
      assert_quiet do
        sheet.sparkline_group(**group, line_weight: 1.5, manual_max: 9, manual_min: 0, color_axis: "FF0000", markers: true, high: false)
        [1, { "fontId" => 1 }, { type: :hiragana }].each { |given| sheet.phonetic_properties = given }
      end
    end
    assert_deprecated("formula ref: takes a String or a Symbol, got 5. #{REJECTED}") { Xlsxrb.formula("A1", ref: 5) }
    assert_deprecated("formula shared_index: takes an Integer, got \"0\". #{REJECTED}") { Xlsxrb.formula("A1", shared_index: "0") }
    assert_deprecated("formula dynamic: takes true or false, got 1. #{REJECTED}") { Xlsxrb.formula("A1", dynamic: 1) }
    assert_deprecated("shared_formula shared_index: takes an Integer, got 0.5. #{REJECTED}") { Xlsxrb.shared_formula(shared_index: 0.5) }
    assert_deprecated("array_formula dynamic: takes true or false, got \"yes\". #{REJECTED}") { Xlsxrb.array_formula("A1", dynamic: "yes") }
    assert_quiet do
      Xlsxrb.formula("A1", ref: :A1, shared_index: 0)
      Xlsxrb.formula("A1", dynamic: false)
      Xlsxrb.array_formula("A1", ref: "A1:B1", dynamic: true)
    end
  end

  test "a place, a name, and a time that a value object holds as it is given or not at all" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    assert_deprecated("Elements::Worksheet name: takes a String or a Symbol, got 5. #{REJECTED}") { E::Worksheet.new(name: 5) }
    assert_deprecated("Elements::Worksheet print_area: takes a String or a Symbol, got [\"A1\"]. #{REJECTED}") { E::Worksheet.new(name: "S").with(print_area: ["A1"]) }
    assert_deprecated("Elements::PivotTable destination: takes a String or a Symbol, got 5. #{REJECTED}") { E::PivotTable.new(source_ref: "S!A1:B2", destination: 5) }
    ["soon", 5].each do |time|
      assert_deprecated("Elements::ThreadedComment created: takes a Time, a Date, or a String in ISO 8601, got #{time.inspect}. #{REJECTED}") { E::ThreadedComment.new(ref: "A1", created: time) }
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

  test "each attribute of a value object rejects or warns about a value that it does not take" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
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

  # Whether the block raises or gives one warning, which names this file.
  def given_rejected?(&)
    warnings = capture_warnings(&).lines
    warnings.size == 1 && warnings.first.start_with?("#{__FILE__}:") && warnings.first.include?(REJECTED)
  rescue ArgumentError
    true
  end
end
