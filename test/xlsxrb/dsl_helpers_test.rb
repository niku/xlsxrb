# frozen_string_literal: true

require "test_helper"
require_relative "../support/chart_samples"

class DslHelpersTest < Test::Unit::TestCase
  cover Xlsxrb::DslHelpers
  # A class that covers a method by its name is the only one that mutant runs for it.
  cover "Xlsxrb::DslHelpers.normalize_conditional_format"

  # --- normalize_merge_range ---

  test "normalize_merge_range with string range" do
    assert_equal("A1:C3", Xlsxrb::DslHelpers.normalize_merge_range("A1:C3"))
    ["$a$1:$c$3", :"A1:C3"].each { |range| assert_equal("A1:C3", Xlsxrb::DslHelpers.normalize_merge_range(range, strict_excel_mode: false)) }

    # Invalid range in strict mode
    assert_raises(ArgumentError) { Xlsxrb::DslHelpers.normalize_merge_range("invalid_range") }
    assert_raises(ArgumentError) { Xlsxrb::DslHelpers.normalize_merge_range("123:456") }

    # Lenient mode bypasses format check
    assert_equal("custom_range", Xlsxrb::DslHelpers.normalize_merge_range("custom_range", strict_excel_mode: false))
  end

  # --- normalize_page_margins ---

  test "normalize_page_margins compacts nil values" do
    margins = Xlsxrb::DslHelpers.normalize_page_margins(top: 0.75, bottom: 0.75)
    assert_equal({ top: 0.75, bottom: 0.75 }, margins)

    all_margins = Xlsxrb::DslHelpers.normalize_page_margins(
      left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3
    )
    assert_equal(6, all_margins.size)
  end

  test "normalize_page_margins rejects margins that are not non-negative finite numbers" do
    assert_equal({ left: 0, footer: 1.5 }, Xlsxrb::DslHelpers.normalize_page_margins(left: 0, footer: 1.5))
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    { left: "2cm", right: -0.1, top: Float::NAN, bottom: Float::INFINITY, header: :a, footer: 1r }.each do |side, value|
      assert_raise(ArgumentError.new("Invalid #{side}: #{value.inspect} (expected a number of at least 0.0)")) do
        Xlsxrb::DslHelpers.normalize_page_margins(side => value)
      end
    end
  end

  # --- normalize_table_options ---

  test "normalize_table_options takes a style name as style_info" do
    helpers = Xlsxrb::DslHelpers
    normalize = ->(**keywords) { helpers.normalize_table_options("A1:B2", columns: %w[A B], **keywords).except(:ref, :columns) }
    ["TableStyleLight1", :TableStyleLight1].each { |name| assert_equal({ style_info: { name: "TableStyleLight1" } }, normalize.call(style_info: name)) }
    # A style that is not a name is kept as it is given.
    [{ name: "TableStyleLight1", show_row_stripes: false }, Xlsxrb::Elements::TableStyleInfo.new(name: "TableStyleLight1"), false].each do |given|
      assert_equal({ style_info: given, totals_row_count: 1 }, normalize.call(style_info: given, totals_row_count: 1))
    end
    assert_equal({}, normalize.call(style_info: nil))
    assert_equal({ style_info: { name: "S" } }, normalize.call(style_info: { "name" => "S" }))
    { style: ":style_info", show_row_stripes: "style_info: { show_row_stripes: }" }.each do |old, replacement|
      assert_raise(ArgumentError.new("unknown keyword: #{old.inspect} for table; use #{replacement}")) { normalize.call(old => nil) }
    end
  end

  test "normalize_table_options builds canonical hash" do
    tbl = Xlsxrb::DslHelpers.normalize_table_options(
      "A1:C10",
      columns: %w[ID Name Price],
      name: "Products",
      display_name: "ProductsTable",
      style_info: "TableStyleMedium2",
      auto_filter: false
    )
    assert_equal("A1:C10", tbl[:ref])
    assert_equal(%w[ID Name Price], tbl[:columns])
    assert_equal("Products", tbl[:name])
    assert_equal("ProductsTable", tbl[:display_name])
    assert_equal({ name: "TableStyleMedium2" }, tbl[:style_info])
    assert_equal(false, tbl[:auto_filter])

    # Minimal table options without optional keys
    min_tbl = Xlsxrb::DslHelpers.normalize_table_options("B2:D5", columns: %w[X Y])
    assert_equal("B2:D5", min_tbl[:ref])
    assert_equal(%w[X Y], min_tbl[:columns])
    refute(min_tbl.key?(:name))
    refute(min_tbl.key?(:display_name))
    refute(min_tbl.key?(:style_info))

    # Symbol columns and totals_row_count
    sym_tbl = Xlsxrb::DslHelpers.normalize_table_options(
      "A1:C10",
      columns: [:id, { name: :total, totals_row_function: :sum }, "status"],
      totals_row_count: 1,
      auto_filter: false
    )
    assert_equal("A1:C10", sym_tbl[:ref])
    assert_equal("id", sym_tbl[:columns][0])
    assert_equal({ name: "total", totals_row_function: :sum }, sym_tbl[:columns][1])
    assert_equal("status", sym_tbl[:columns][2])
    assert_equal(1, sym_tbl[:totals_row_count])
    assert_equal(false, sym_tbl[:auto_filter])

    # The removed totals_row: option is an unknown keyword
    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_table_options("A1:B2", columns: %w[A B], totals_row: false) }

    # totals_row_count integer
    tr_cnt = Xlsxrb::DslHelpers.normalize_table_options("A1:B2", columns: %w[A B], totals_row_count: 2)
    assert_equal(2, tr_cnt[:totals_row_count])

    # Single column not in array
    single_col_tbl = Xlsxrb::DslHelpers.normalize_table_options("A1:A2", columns: "OnlyCol")
    assert_equal(["OnlyCol"], single_col_tbl[:columns])

    # totals_row_function rejects strings and non-canonical symbols
    assert_raise(ArgumentError) do
      Xlsxrb::DslHelpers.normalize_table_options("A1:A2", columns: [{ name: "C", totals_row_function: "unknownFn" }])
    end
    assert_raise(ArgumentError) do
      Xlsxrb::DslHelpers.normalize_table_options("A1:A2", columns: [{ name: "D", totals_row_function: :custom_unknown }])
    end

    # Column function accepts all canonical symbols
    Xlsxrb::Elements::Enums.symbols_for(:totals_row_function).each do |sym|
      col_tbl = Xlsxrb::DslHelpers.normalize_table_options("A1:A5", columns: [{ name: "Col", totals_row_function: sym }])
      assert_equal(sym, col_tbl[:columns].first[:totals_row_function])
    end

    # Calculated column formulas and totals row formulas aliases
    calc_tbl1 = Xlsxrb::DslHelpers.normalize_table_options(
      "A1:B5",
      columns: [
        { name: "C1", formula: "[@Qty]*[@Price]" },
        { name: "C2", calculated_column_formula: "[@Qty]*0.1" },
        { name: "C3", calculated_column_formula: "[@Qty]+1" }
      ]
    )
    assert_equal("[@Qty]*[@Price]", calc_tbl1[:columns][0][:calculated_column_formula])
    assert_equal("[@Qty]*0.1", calc_tbl1[:columns][1][:calculated_column_formula])
    assert_equal("[@Qty]+1", calc_tbl1[:columns][2][:calculated_column_formula])

    tot_tbl1 = Xlsxrb::DslHelpers.normalize_table_options(
      "A1:B5",
      columns: [
        { name: "T1", totals_row_formula: "SUM([T1])" },
        { name: "T2", totals_row_formula: "SUBTOTAL(109,[T2])", totals_row_function: :sum }
      ]
    )
    assert_equal("SUM([T1])", tot_tbl1[:columns][0][:totals_row_formula])
    assert_equal(:custom, tot_tbl1[:columns][0][:totals_row_function])
    assert_equal("SUBTOTAL(109,[T2])", tot_tbl1[:columns][1][:totals_row_formula])
    assert_equal(:sum, tot_tbl1[:columns][1][:totals_row_function])
  end

  test "normalize_table_options converts names, formulas, and totals row counts to their canonical types" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    hash_subclass = Class.new(Hash)
    assert_equal(
      {
        ref: "A1:D3",
        columns: [
          "id",
          { name: "total", totals_row_formula: "SUM([total])", calculated_column_formula: "[@a]*2", totals_row_function: :custom },
          { name: "x", calculated_column_formula: "[@b]" },
          { totals_row_function: :sum }
        ],
        name: "Sales",
        display_name: "SalesTable",
        style_info: { name: "TableStyleLight1" }
      },
      Xlsxrb::DslHelpers.normalize_table_options(
        "A1:D3",
        columns: [
          :id,
          hash_subclass[{ name: :total, formula: :"[@a]*2", totals_row_formula: :"SUM([total])" }],
          { name: "x", calculated_column_formula: "[@b]", formula: "[@b]" },
          { totals_row_function: :sum }
        ],
        name: :Sales,
        display_name: :SalesTable,
        style_info: "TableStyleLight1"
      )
    )

    array_subclass = Class.new(Array)
    assert_equal({ ref: "A1:B2", columns: %w[a b] }, Xlsxrb::DslHelpers.normalize_table_options("A1:B2", columns: array_subclass[:a, :b]))
    [0, 3].each do |count|
      assert_equal({ ref: "A1:B2", columns: %w[a b], totals_row_count: count }, Xlsxrb::DslHelpers.normalize_table_options("A1:B2", columns: %w[a b], totals_row_count: count))
    end
    {
      -> { Xlsxrb::DslHelpers.normalize_table_options("A0", columns: %w[a]) } => 'Invalid table range: "A0"',
      -> { Xlsxrb::DslHelpers.normalize_table_options("A1:B2", columns: %w[a], bogus: 1) } => "unknown keyword: :bogus for table",
      -> { Xlsxrb::DslHelpers.normalize_table_options("A1:B2", columns: [{ name: "a", bogus: 1 }]) } => "unknown keyword: :bogus for table column",
      -> { Xlsxrb::DslHelpers.normalize_table_options("A1:B2", columns: %w[a], totals_row_count: "3") } => 'table totals_row_count: takes an Integer in 0..4294967295, got "3"',
      -> { Xlsxrb::DslHelpers.normalize_table_options("A1:B2", columns: [{ name: "a", totals_row_function: "sum" }]) } =>
        "Invalid totals_row_function: \"sum\" (expected a canonical Symbol such as :none, :sum, :min, :max, :average, :count, :count_numbers, :standard_deviation, :variance, :custom); did you mean :sum?"
    }.each do |call, message|
      assert_raise_message(message) { call.call }
    end
  end

  test "normalize_sparkline_colors! converts each present sparkline color in place and leaves other keys alone" do
    keys = %i[color_series color_negative color_axis color_markers color_first color_last color_high color_low]
    hexes = %w[FF0000 00FF00 0000FF #112233 445566 778899 AABBCC DDEEFF]
    opts = keys.zip(hexes).to_h.merge(other: "123456")
    assert_same(opts, Xlsxrb::DslHelpers.normalize_sparkline_colors!(opts))
    expected = keys.zip(%w[FFFF0000 FF00FF00 FF0000FF FF112233 FF445566 FF778899 FFAABBCC FFDDEEFF]).to_h { |key, rgb| [key, Xlsxrb::Elements::Color.new(rgb: rgb)] }
    assert_equal(expected.merge(other: "123456"), opts)

    assert_equal({ show_markers: true }, Xlsxrb::DslHelpers.normalize_sparkline_colors!({ show_markers: true }))
    assert_equal({ color_series: nil }, Xlsxrb::DslHelpers.normalize_sparkline_colors!({ color_series: nil }))
  end

  test "normalize_sheet_properties_options adds tab_color only when it is given" do
    assert_equal({ fit_to_page: true }, Xlsxrb::DslHelpers.normalize_sheet_properties_options(fit_to_page: true))
    assert_equal({ tab_color: Xlsxrb::Elements::Color.new(rgb: "FF112233") }, Xlsxrb::DslHelpers.normalize_sheet_properties_options(tab_color: "112233"))
  end

  test "normalize_sheet_properties_options takes a cell or a range, and texts that XML can hold" do
    given = ->(**properties) { Xlsxrb::DslHelpers.normalize_sheet_properties_options(properties) }
    assert_equal([{ sync_ref: "A1" }, { sync_ref: "A1:B2" }], [given.call(sync_ref: "$A$1"), given.call(sync_ref: "a1:b2")])
    assert_raise(ArgumentError.new('sheet_properties sync_ref: "zz!" is no cell or range of a sheet')) { given.call(sync_ref: "zz!") }
    assert_raise(ArgumentError.new('The text "a\u0001" has U+0001, which XML cannot hold; leave it out')) { given.call(code_name: "a\u0001") }
  end

  test "free_table_name gives the first number that is free, and takes it" do
    taken = { "table2" => true, "table3" => true }
    assert_equal(%w[Table1 Table4 Table5], [1, 1, 5].map { |number| Xlsxrb::DslHelpers.free_table_name(number, taken) })
    assert_equal((1..5).map { |number| "table#{number}" }, taken.keys.sort)
    assert_equal([true], taken.values.uniq)
  end

  test "check_cell_text_encoding! raises for bytes that are no characters, with the first 60 of them" do
    message = "Cell text \"\\xFF#{"a" * 59}\" has bytes that are no characters in UTF-8"
    assert_raise(ArgumentError.new(message)) { Xlsxrb::DslHelpers.check_cell_text_encoding!("\xFF#{"a" * 80}") }
    ["\u3042".encode("UTF-16LE"), "\u3042".b, "a"].each { |text| assert_nil(Xlsxrb::DslHelpers.check_cell_text_encoding!(text)) }
  end

  test "taken_table_names has the names of the tables and the defined names as Excel compares them" do
    tables = [{ name: "Sales", display_name: "Umsatz" }, { name: nil, display_name: :Costs }, {}]
    assert_equal({ "sales" => true, "umsatz" => true, "costs" => true, "rate" => true }, Xlsxrb::DslHelpers.taken_table_names(tables, [{ name: :Rate }, {}]))
  end

  test "normalize_sheet_properties_options rejects values that do not match the declared types before it reads colors" do
    assert_raise(ArgumentError.new('Invalid fit_to_page: "yes" (expected true or false)')) do
      Xlsxrb::DslHelpers.normalize_sheet_properties_options(fit_to_page: "yes", tab_color: "not a color")
    end
    assert_raise(ArgumentError.new("Invalid code_name: 1 (expected a String)")) { Xlsxrb::DslHelpers.normalize_sheet_properties_options(code_name: 1) }
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    assert_raise_message(/unknown keyword: "fit_to_page"/) { Xlsxrb::DslHelpers.normalize_sheet_properties_options("fit_to_page" => true) }
  end

  test "validate_print_area! accepts comma-separated ranges with spaces and dollar signs and names the context in errors" do
    spaced = " $A$1:$B$2 ,C3 "
    assert_same(spaced, Xlsxrb::DslHelpers.validate_print_area!(spaced))
    string_subclass = Class.new(String)
    assert_equal("A1:B2", Xlsxrb::DslHelpers.validate_print_area!(string_subclass.new("A1:B2")))
    many = Array.new(170) { |i| "A#{i + 1}" }.join(",")
    assert_same(many, Xlsxrb::DslHelpers.validate_print_area!(many))

    {
      [5, "print_area"] => "Invalid print_area range: 5",
      ["", "print_area"] => 'Invalid print_area range: ""',
      ["A1:B2,", "print_area"] => 'Invalid print_area range: "A1:B2,"',
      ["A1, B0", "page"] => 'Invalid page range: "B0"',
      ["", "page"] => 'Invalid page range: ""',
      [nil, "page"] => "Invalid page range: nil"
    }.each do |(range, context), message|
      call = context == "print_area" ? -> { Xlsxrb::DslHelpers.validate_print_area!(range) } : -> { Xlsxrb::DslHelpers.validate_print_area!(range, context: context) }
      assert_raise(ArgumentError.new(message)) { call.call }
    end
  end

  test "ranges_overlap? matches a cell-by-cell intersection for every pair of rectangles on a 3x3 grid" do
    rects = [0, 1, 2].repeated_permutation(4).select { |r1, c1, r2, c2| r1 <= r2 && c1 <= c2 }
    cells = rects.to_h { |r1, c1, r2, c2| [[r1, c1, r2, c2], (r1..r2).to_a.product((c1..c2).to_a)] }
    rects.product(rects).each do |first, second|
      assert_equal(cells[first].intersect?(cells[second]), Xlsxrb::DslHelpers.ranges_overlap?(first, second), "#{first.inspect} vs #{second.inspect}")
    end
  end

  # --- normalize_data_validation ---

  test "normalize_data_validation handles list array and message newlines" do
    res = Xlsxrb::DslHelpers.normalize_data_validation("A1:A10", list: %w[Active Inactive], prompt: "Line1\nLine2", error: "Err1\r\nErr2")
    assert_equal(1, res.size)
    dv = res.first
    assert_equal("A1:A10", dv[:sqref])
    assert_equal(:list, dv[:type])
    assert_equal('"Active,Inactive"', dv[:formula1])
    assert_equal("Line1\nLine2", dv[:prompt])
    assert_equal("Err1\nErr2", dv[:error])
    assert_equal(true, dv[:show_input_message])
    assert_equal(true, dv[:show_error_message])
  end

  test "normalize_data_validation gives the items of a list as a formula, and messages with the line breaks of a file" do
    given = ->(**opts) { Xlsxrb::DslHelpers.normalize_data_validation("A1", **opts).first }
    assert_equal({ type: :list, formula1: '"a""b"",c,1"', show_error_message: true, sqref: "A1" }, given.call(list: ['a"b"', "c", 1], formula1: nil))
    assert_equal("\"\u3042,\u00e9\"", given.call(list: ["\u3042".encode("Shift_JIS"), "\u00e9"])[:formula1])
    assert_equal("x\ny\nz\nw", given.call(list: ["a"], prompt: "x_X000A_y\r\nz\rw")[:prompt])
    assert_equal([false, true, true], [false, nil, true].map { |shown| given.call(list: ["a"], show_error_message: shown)[:show_error_message] })
  end

  test "normalize_data_validation says what it cannot take, and where" do
    given = ->(*args, **opts, &block) { assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_data_validation(*args, **opts, &block) }.message }
    %i[formula1 formula2].each do |key|
      assert_equal("\"2024-01-01\" in #{key}: of a data validation is no date or time but a calculation; give a Date or a Time", given.call("A1", type: :date, formula1: 1, formula2: 2, key => "2024-01-01"))
    end
    twice = 'keyword :sqref for data validation is not written to the file; use the first argument, "A1", or sqref: alone'
    assert_equal([twice, twice], [given.call("A1", sqref: "B1", list: ["a"]), given.call("A1", sqref: "B1") { |rule| rule.type(:list) }])
    assert_match(/\AThe data validation on A1 C1 is of type :whole and has no formula1:/, given.call("A1 C1", type: :whole))
    assert_match(/data validation rows/, given.call(columns: 0, rows: "x"))
    assert_match(/data validation except_rows/, given.call(columns: 0, except_rows: "x"))
  end

  test "panes_of names the panes that the frozen or the split rows and columns make" do
    panes = { [nil, nil] => %w[topLeft], [1, nil] => %w[topLeft bottomLeft], [nil, 1] => %w[topLeft topRight], [1, 2] => %w[topLeft bottomLeft topRight bottomRight], [0, 0] => %w[topLeft], ["1", 2] => %w[topLeft topRight] }
    panes.each do |(rows, columns), names|
      freeze = { row: rows, column: columns }.compact
      split = { y_split: rows, x_split: columns }.compact
      assert_equal([names, names], [Xlsxrb::DslHelpers.panes_of(freeze, nil), Xlsxrb::DslHelpers.panes_of(nil, split)], "#{rows} #{columns}")
    end
    assert_equal(%w[topLeft bottomLeft], Xlsxrb::DslHelpers.panes_of({ row: 1 }, { x_split: 100 }))
  end

  test "given_sort_state leaves out what is nil, and says what a condition cannot hold" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    conditions = [{ ref: "A1:A2" }]
    held = { ref: "A1:B2", conditions: conditions }
    assert_equal([held, held], [Xlsxrb::DslHelpers.given_sort_state("A1:B2", conditions, { ref: nil, conditions: nil }), Xlsxrb::DslHelpers.given_sort_state("A1:B2", nil, { ref: nil, conditions: conditions, sort_method: nil })])
    error = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.given_sort_state("A1:B2", [{ ref: "A1:A2", descending: 1 }], {}) }
    assert_equal("sort_state conditions descending: takes true or false, got 1", error.message)
  end

  test "drawing_size! takes a size that a drawing can have, and nil" do
    most = 27_273_042_316_900
    assert_equal([nil, 0, 5, most], [nil, 0, 5, most].map { |size| Xlsxrb::DslHelpers.drawing_size!(:image, :width_emu, size) })
    [-1, most + 1, 1.5, "5"].each do |size|
      error = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.drawing_size!(:image, :width_emu, size) }
      assert_equal("Invalid image width_emu: #{size.inspect} (expected non-negative Integer)", error.message)
    end
  end

  test "row_runs takes rows and ranges of rows, and says what is neither" do
    assert_equal([[1..2, 4, 6..7], [3], [0..1], []], [[1..2, 4, 6..7], 3, 0..1, nil].map { |rows| Xlsxrb::DslHelpers.row_runs(rows, "c rows") })
    {
      "x" => 'c rows takes the 0-based index of a row, a Range of them, or an Array of both, got "x"',
      [1, nil] => "c rows takes the 0-based index of a row, a Range of them, or an Array of both, got nil",
      (-1..2) => "c rows: takes the 0-based index of a row, or a Range of them, got -1..2"
    }.each { |rows, message| assert_equal(message, assert_raise(ArgumentError) { Xlsxrb::DslHelpers.row_runs(rows, "c rows") }.message) }
  end

  test "normalize_table_column holds texts of its own, and says what a column cannot hold" do
    name = +"a"
    [name, { name: name }].each do |column|
      held = Xlsxrb::DslHelpers.normalize_table_column(column)
      assert_equal(column, held)
      assert_not_same(name, held.is_a?(Hash) ? held[:name] : held)
    end
    {
      [1] => "table column name: takes a String or a Symbol or a finite number, got [1]", { name: [1] } => "table column name: takes a String or a Symbol or a finite number, got [1]",
      { totals_row_label: 1 } => "table column totals_row_label: takes a String or a Symbol, got 1"
    }.each { |column, message| assert_equal(message, assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_table_column(column) }.message) }
  end

  test "written_options takes the keywords of a part, and leaves what is no Hash" do
    options = ->(given) { Xlsxrb::DslHelpers.written_options(given, Xlsxrb::Elements::TableStyleInfo, "table style_info") }
    assert_equal([{ name: "a" }, "a", nil, false], [{ "name" => "a" }, "a", nil, false].map(&options))
    assert_equal("keyword :bogus for table style_info is not written to the file", assert_raise(ArgumentError) { options.call({ "bogus" => 1 }) }.message)
  end

  test "place_drawing! gives a drawing its size or its end, and says what it does not write" do
    corner = { from_column: 0, from_row: 0 }
    size = { width_emu: 10, height_emu: 20 }
    finish = { to_column: 5, to_row: 6 }
    place = ->(options) { Xlsxrb::DslHelpers.place_drawing!(:image, { **corner, **options }) }
    assert_equal({ **corner, **size }, place.call({ **size, to_column_offset: 0, to_row_offset: 0, edit_as: :one_cell }))
    with_end = { **size, **finish, to_column_offset: 1, to_row_offset: 2, edit_as: :absolute }
    assert_equal({ **corner, **with_end }, place.call(with_end))
    beside = "of image is not written for a drawing with width_emu: and height_emu: and without to_column: and to_row:"
    pair = "image width_emu and height_emu must both be provided together"
    {
      { width_emu: 10 } => pair, { height_emu: 0 } => pair, { **size, width_emu: "x" } => 'Invalid image width_emu: "x" (expected non-negative Integer)',
      { **size, to_column_offset: 5 } => "to_column_offset: 5 #{beside}", { **size, to_row_offset: 5 } => "to_row_offset: 5 #{beside}", { **size, edit_as: :two_cell } => "edit_as: :two_cell #{beside}"
    }.each { |options, message| assert_equal(message, assert_raise(ArgumentError) { place.call(options) }.message) }
  end

  test "an ignored error names an error, and its range once" do
    assert_nothing_raised { [{}, { sqref: "A1" }].each { |range| Xlsxrb::DslHelpers.check_ignored_error("A1", { number_stored_as_text: true, **range }) } }
    none = "ignored_error on A1 names no error to ignore, such as number_stored_as_text: true"
    {
      {} => none, { sqref: "A1" } => none, { number_stored_as_text: false } => none,
      { number_stored_as_text: true, sqref: "B1" } => "keyword :sqref for ignored_error is not written to the file; use the first argument"
    }.each { |flags, message| assert_equal(message, assert_raise(ArgumentError) { Xlsxrb::DslHelpers.check_ignored_error("A1", flags) }.message) }
  end

  test "normalize_data_validation respects explicit show_message false" do
    res = Xlsxrb::DslHelpers.normalize_data_validation("A1", prompt: "Hello", show_input_message: false)
    assert_equal(false, res.first[:show_input_message])
  end

  test "normalize_data_validation handles coordinates and except_rows and deletes columns keys" do
    res = Xlsxrb::DslHelpers.normalize_data_validation(columns: 0, rows: 1..4, except_rows: 2, list: %w[Yes No])
    assert_equal(1, res.size)
    assert_equal("A2 A4:A5", res.first[:sqref])
    assert_nil(res.first[:columns])
    assert_nil(res.first[:rows])
  end

  test "normalize_data_validation and normalize_conditional_format reject rows past the last Excel row" do
    assert_raise_message(/\ARow index 1048576 is out of range/) do
      Xlsxrb::DslHelpers.normalize_data_validation(columns: 0, rows: 1..Xlsxrb::MAX_ROW, list: %w[Yes No])
    end
    assert_raise_message(/\ARow index 1048576 is out of range/) do
      Xlsxrb::DslHelpers.normalize_conditional_format(columns: 0, rows: 1..Xlsxrb::MAX_ROW, type: :cell_is, operator: :greater_than, formulas: "0")
    end
    res = Xlsxrb::DslHelpers.normalize_data_validation(columns: 0, rows: 1...Xlsxrb::MAX_ROW, list: %w[Yes No])
    assert_equal("A2:A1048576", res.first[:sqref])
  end

  test "normalize_data_validation passes hide_drop_down, error, and prompt through without warnings" do
    out_empty_err = capture_warnings do
      dvs = Xlsxrb::DslHelpers.normalize_data_validation("A1:A5", list: %w[A B])
      assert_equal(false, dvs.first.key?(:hide_drop_down))
      assert_equal(false, dvs.first.key?(:error))
      assert_equal(false, dvs.first.key?(:prompt))
    end
    assert_equal("", out_empty_err)

    out_clean_err = capture_warnings do
      dvs = Xlsxrb::DslHelpers.normalize_data_validation("A1:A5", list: %w[A B], hide_drop_down: true, error: "Bad", prompt: "Pick")
      assert_equal(true, dvs.first[:hide_drop_down])
      assert_equal("Bad", dvs.first[:error])
      assert_equal("Pick", dvs.first[:prompt])
    end
    assert_equal("", out_clean_err)
  end

  # --- extract_dxf_from_rule! ---

  test "extract_dxf_from_rule! extracts font and fill styles from rule" do
    rule = {
      type: :cell_is,
      font_color: "FF0000",
      bold: true,
      italic: false,
      underline: :single,
      font_size: 12,
      font_name: "Arial",
      fill_color: "FFFF00",
      formula: "100"
    }
    dxf = Xlsxrb::DslHelpers.extract_dxf_from_rule!(rule)
    assert_equal(
      { color: Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), bold: true, italic: false, underline: :single, size: 12, name: "Arial" },
      dxf[:font]
    )
    yellow = Xlsxrb::Elements::Color.new(rgb: "FFFFFF00")
    assert_equal({ pattern_type: :solid, foreground_color: yellow, background_color: yellow }, dxf[:fill])
    assert_equal({ type: :cell_is, formula: "100" }, rule)

    # Allows boolean true/false on underline and validates font/fill enums
    assert_equal({ font: { underline: true } }, Xlsxrb::DslHelpers.extract_dxf_from_rule!({ underline: true }))
    assert_equal({ font: { underline: false } }, Xlsxrb::DslHelpers.extract_dxf_from_rule!({ underline: false }))
    assert_equal({ fill: { pattern_type: :none } }, Xlsxrb::DslHelpers.extract_dxf_from_rule!({ fill: { pattern_type: :none } }))
    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.extract_dxf_from_rule!({ underline: "single" }) }
    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.extract_dxf_from_rule!({ fill: { pattern_type: "solid" } }) }

    # With font_size and font_name keys
    rule_fs = { font_size: 14, font_name: "Calibri" }
    dxf_fs = Xlsxrb::DslHelpers.extract_dxf_from_rule!(rule_fs)
    assert_equal({ size: 14, name: "Calibri" }, dxf_fs[:font])

    # Empty when no font or fill
    empty_rule = { type: :cell_is, formula: "50" }
    assert_nil(Xlsxrb::DslHelpers.extract_dxf_from_rule!(empty_rule))
  end

  # --- normalize_conditional_format ---

  test "normalize_conditional_format with sqref and symbol options" do
    rules = Xlsxrb::DslHelpers.normalize_conditional_format(
      "A1:A10",
      type: :cell_is,
      operator: :greater_than,
      formulas: 100
    )
    assert_equal(1, rules.size)
    assert_equal("A1:A10", rules.first[:sqref])
    assert_equal(:cell_is, rules.first[:type])
    assert_equal(:greater_than, rules.first[:operator])
    assert_equal(["100"], rules.first[:formulas])
  end

  test "normalize_conditional_format with coordinate targeting" do
    rules = Xlsxrb::DslHelpers.normalize_conditional_format(
      columns: 0..1,
      rows: 1..9,
      type: :cell_is,
      operator: :less_than,
      formulas: 50
    )
    assert_equal(1, rules.size)
    assert_equal("A2:B10", rules.first[:sqref])
    assert_equal(:cell_is, rules.first[:type])
    assert_equal(:less_than, rules.first[:operator])

    # with except_rows
    rules_exc = Xlsxrb::DslHelpers.normalize_conditional_format(
      columns: 2,
      rows: 0..4,
      except_rows: 2,
      type: :expression,
      formulas: "C1>0"
    )
    assert_equal("C1:C2 C4:C5", rules_exc.first[:sqref])
  end

  test "normalize_conditional_format auto-completes 2-color and 3-color scales" do
    # 2-color scale
    rules2 = Xlsxrb::DslHelpers.normalize_conditional_format(
      "B1:B20",
      type: :color_scale,
      color_scale: { colors: %w[FFFFFF 5B9BD5] }
    )
    cs2 = rules2.first[:color_scale]
    assert_equal([Xlsxrb::Elements::Color.new(rgb: "FFFFFFFF"), Xlsxrb::Elements::Color.new(rgb: "FF5B9BD5")], cs2[:colors])
    assert_equal([{ type: :min }, { type: :max }], cs2[:thresholds])

    # 3-color scale
    rules3 = Xlsxrb::DslHelpers.normalize_conditional_format(
      "B1:B20",
      color_scale: { colors: %w[F8696B FFEB84 63BE7B] }
    )
    cs3 = rules3.first[:color_scale]
    assert_equal(
      [
        Xlsxrb::Elements::Color.new(rgb: "FFF8696B"),
        Xlsxrb::Elements::Color.new(rgb: "FFFFEB84"),
        Xlsxrb::Elements::Color.new(rgb: "FF63BE7B")
      ],
      cs3[:colors]
    )
    assert_equal([{ type: :min }, { type: :percent, value: "50" }, { type: :max }], cs3[:thresholds])
  end

  test "normalize_conditional_format auto-completes icon_set with 3, 4, 5 icons" do
    rules3 = Xlsxrb::DslHelpers.normalize_conditional_format("A1:A5", type: :icon_set, icon_set: { icon_style: :three_arrows })
    is3 = rules3.first[:icon_set]
    assert_equal(:three_arrows, is3[:icon_style])
    assert_equal(3, is3[:thresholds].size)

    rules4 = Xlsxrb::DslHelpers.normalize_conditional_format("A1:A5", type: :icon_set, icon_set: { icon_style: :four_rating })
    is4 = rules4.first[:icon_set]
    assert_equal(:four_rating, is4[:icon_style])
    assert_equal(4, is4[:thresholds].size)
    assert_equal(%w[0 25 50 75], is4[:thresholds].map { |c| c[:value] })

    rules5 = Xlsxrb::DslHelpers.normalize_conditional_format("A1:A5", type: :icon_set, icon_set: { icon_style: :five_quarters })
    is5 = rules5.first[:icon_set]
    assert_equal(:five_quarters, is5[:icon_style])
    assert_equal(5, is5[:thresholds].size)
    assert_equal(%w[0 20 40 60 80], is5[:thresholds].map { |c| c[:value] })
  end

  test "normalize_conditional_format with block form" do
    rules = Xlsxrb::DslHelpers.normalize_conditional_format("C1:C10") do |cf|
      cf.type = :cell_is
      cf.operator = :greater_than
      cf.formulas = 100
      cf.bold = true
      cf.fill_color = "FF0000"
      cf.above_average = true
      cf.equal_average = true
      cf.standard_deviation = 2
      cf.rank = 5
      cf.percent = true
      cf.bottom = true
      cf.text = "urgent"
      cf.time_period = :this_month
    end
    assert_equal(1, rules.size)
    assert_equal("C1:C10", rules.first[:sqref])
    assert_equal(:cell_is, rules.first[:type])
    assert_equal(:greater_than, rules.first[:operator])
    assert_equal(["100"], rules.first[:formulas])
    assert_equal(true, rules.first[:bold])
    assert_equal("FF0000", rules.first[:fill_color])
    assert_equal(true, rules.first[:above_average])
    assert_equal(true, rules.first[:equal_average])
    assert_equal(2, rules.first[:standard_deviation])
    assert_equal(5, rules.first[:rank])
    assert_equal(true, rules.first[:percent])
    assert_equal(true, rules.first[:bottom])
    assert_equal("urgent", rules.first[:text])
    assert_equal(:this_month, rules.first[:time_period])
  end

  test "normalize_conditional_format infers type and validates time_period and style enums" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    # Time period inference and canonical symbol preservation
    rules_tp = Xlsxrb::DslHelpers.normalize_conditional_format("D1:D10", time_period: :last7_days)
    assert_equal(:time_period, rules_tp.first[:type])
    assert_equal(:last7_days, rules_tp.first[:time_period])

    # Validates nested font/fill/dxf hashes in conditional formatting
    given = {
      type: :cell_is, operator: :equal, formulas: "0", font: { underline: :double },
      differential_format: { font: { scheme: :minor }, fill: { pattern_type: :solid }, protection: { locked: false } }
    }
    cf_dxf = Xlsxrb::DslHelpers.normalize_conditional_format("D1:D10", **given)
    assert_equal("fill: of a conditional format is given with another one in differential_format:; give one of them",
                 rejection { Xlsxrb::DslHelpers.normalize_conditional_format("D1:D10", **given, fill: { pattern_type: :none }) })
    assert_equal(:minor, cf_dxf.first[:differential_format][:font][:scheme])
    assert_raise(ArgumentError) do
      Xlsxrb::DslHelpers.normalize_conditional_format("D1:D10", time_period: :last_7_days)
    end
    assert_match(/\Aconditional_format font: Invalid underline: "double"/, rejection { Xlsxrb::DslHelpers.normalize_conditional_format("D1:D10", type: :cell_is, operator: :equal, formulas: 1, differential_format: { font: { underline: "double" } }) })

    # Rank inference -> top10
    rules_top = Xlsxrb::DslHelpers.normalize_conditional_format("E1:E10", rank: 10, percent: true)
    assert_equal(:top10, rules_top.first[:type])
    assert_equal(10, rules_top.first[:rank])
    assert_equal(true, rules_top.first[:percent])

    # Above average inference
    rules_avg = Xlsxrb::DslHelpers.normalize_conditional_format("F1:F10", above_average: false, equal_average: true)
    assert_equal(:above_average, rules_avg.first[:type])
    assert_equal(false, rules_avg.first[:above_average])
    assert_equal(true, rules_avg.first[:equal_average])

    # Text inference
    rules_txt = Xlsxrb::DslHelpers.normalize_conditional_format("G1:G10", text: "error")
    assert_equal(:contains_text, rules_txt.first[:type])
    assert_equal("error", rules_txt.first[:text])

    # Error rule types
    rules_err = Xlsxrb::DslHelpers.normalize_conditional_format("H1:H10", type: :contains_errors)
    assert_equal(:contains_errors, rules_err.first[:type])
  end

  test "normalize_conditional_format makes the formula of a rule on texts, blanks, or errors" do
    rule = lambda do |sqref = "A2:A5", **options|
      Xlsxrb::DslHelpers.normalize_conditional_format(sqref, **options)[0].slice(:type, :operator, :formulas).values
    end
    {
      contains_text: [:contains_text, 'NOT(ISERROR(SEARCH("x",A2)))'], not_contains_text: [:not_contains, 'ISERROR(SEARCH("x",A2))'],
      begins_with: [:begins_with, 'LEFT(A2,LEN("x"))="x"'], ends_with: [:ends_with, 'RIGHT(A2,LEN("x"))="x"']
    }.each do |type, (operator, formula)|
      expected = [type, operator, [formula]]
      assert_equal(expected, rule.call(type: type, text: "x"))
      assert_equal(expected, rule.call(type: type, text: :x, operator: nil, formulas: []))
      # The operator names the rule where there is no type:.
      assert_equal(expected, rule.call(text: "x", operator: operator))
      [{}, { text: "" }, { text: "a" * 256 }, { text: "\u{1F600}" * 128 }].each do |given|
        assert_equal("The conditional format on A2:A5 is of type #{type.inspect} and has no text: of 1 to 255 characters", rejection { rule.call(type: type, **given) })
      end
      assert_equal([type, ["TRUE"]], rule.call(type: type, text: "x", formulas: "TRUE"))
    end
    {
      contains_blanks: "LEN(TRIM(A2))=0", not_contains_blanks: "LEN(TRIM(A2))>0", contains_errors: "ISERROR(A2)", not_contains_errors: "NOT(ISERROR(A2))"
    }.each { |type, formula| assert_equal([type, [formula]], rule.call(type: type)) }
    assert_equal([:contains_text, :between, ['NOT(ISERROR(SEARCH("x",A2)))']], rule.call(type: :contains_text, text: "x", operator: :between))
    assert_equal(%i[cell_is equal], rule.call(type: :cell_is, operator: :equal, formulas: 1, text: "x").first(2))

    formula = ->(text) { rule.call(type: :contains_text, text: text)[2] }
    assert_equal(['NOT(ISERROR(SEARCH("5",A2)))'], formula.call(5))
    assert_equal(['NOT(ISERROR(SEARCH("a""b""",A2)))'], formula.call('a"b"'))
    assert_equal(["NOT(ISERROR(SEARCH(\"100%<cell>s\u65E5\",A2)))"], formula.call("100%<cell>s\u65E5".encode("UTF-16LE")))
    assert_equal(["NOT(ISERROR(SEARCH(\"#{"a" * 255}\",A2)))"], formula.call("a" * 255))
  end

  test "sheet_format_attributes has a default row height, which a given one replaces with custom_height" do
    format = Xlsxrb::DslHelpers.method(:sheet_format_attributes)
    {
      [{}, nil] => {}, [{}, {}] => {}, [{}, { default_row_height: nil }] => {}, [{}, { zero_height: true }] => { default_row_height: 15.0, zero_height: true },
      [{}, { "default_row_height" => 30 }] => { default_row_height: 30, custom_height: true }, [{}, { default_row_height: 30, custom_height: false }] => { default_row_height: 30, custom_height: false },
      [{}, Xlsxrb::Elements::SheetFormat.new(default_row_height: 20)] => { default_row_height: 20.0 },
      [{ default_row_height: 15.0, default_column_width: 9 }, { default_row_height: 30 }] => { default_row_height: 30, custom_height: true, default_column_width: 9 },
      [{ default_row_height: 30, custom_height: true }, { default_column_width: 9 }] => { default_row_height: 30, custom_height: true, default_column_width: 9 },
      [{ default_row_height: 30, custom_height: false }, { default_row_height: 31 }] => { default_row_height: 31, custom_height: false }
    }.each { |(held, given), expected| assert_equal(expected, format.call(held, given), [held, given].inspect) }
    assert_raise(ArgumentError) { format.call({}, { bogus: 1 }) }
    assert_raise(ArgumentError) { format.call({}, { default_row_height: "1" }) }
  end

  test "given_sort_state returns what a call gives, and nil for a call that reads" do
    state = ->(*given, **opts) { Xlsxrb::DslHelpers.given_sort_state(given[0], given[1], opts) }
    assert_equal([nil, nil], [state.call, state.call(nil, nil, case_sensitive: false, sort_method: nil)])
    assert_equal({ ref: "A1:B3", conditions: [] }, state.call("a1:b3", nil, case_sensitive: false))
    assert_equal({ ref: "A1:B3", conditions: [{ ref: "A1:A3" }], case_sensitive: true, sort_method: :stroke }, state.call(nil, nil, ref: "A1:B3", conditions: [{ ref: "A1:A3" }], case_sensitive: true, sort_method: :stroke))
    assert_equal({ ref: "A1:B3", conditions: [{ ref: "A1:A3" }] }, state.call("A1:B3", [{ ref: "A1:A3" }]))
    assert_equal({ ref: "A1:B3", conditions: [] }, state.call("A1:B3", nil, ref: "A1:B3"))
    assert_equal("sort_state is given the range A1:B3 and ref: A1:B9; give one of them", rejection { state.call("A1:B3", nil, ref: "A1:B9") })
    none = "sort_state has no ref:, the range that is sorted, and Excel does not open a file without it"
    assert_equal([none, none], [rejection { state.call(nil, [{ ref: "A1:A3" }]) }, rejection { state.call(nil, nil, case_sensitive: true) }])
    assert_raise(ArgumentError) { state.call("A1:B3", nil, sort_method: :zzz) }
    twice = ArgumentError.new("sort_state takes its conditions as the second argument or as conditions:, not both")
    assert_raise(twice) { state.call("A1:B3", [{ ref: "A1:A3" }], conditions: [{ ref: "A1:A3" }]) }
    assert_raise(ArgumentError) { state.call(nil, nil, zzz: nil) }
  end

  test "heading_pair? takes a name and a number" do
    pair = ->(entry) { Xlsxrb::DslHelpers.heading_pair?(entry) }
    [["a", 0], [:a, 1]].each { |entry| assert_true(pair.call(entry), entry.inspect) }
    [["a"], ["a", 1, 2], %w[a 1], ["a", -1], [1, 1], ["a", nil], "ab", nil, { a: 1 }, 1].each { |entry| assert_false(pair.call(entry), entry.inspect) }
  end

  test "placed_drawing gives a drawing an end after its start" do
    place = ->(kind, **options) { Xlsxrb::DslHelpers.placed_drawing(kind, options).values_at(:from_column, :from_row, :to_column, :to_row) }
    assert_equal([[0, 0, 10, 15], [0, 0, 5, 10], [0, 0, 5, 5]], %i[chart image shape].map { |kind| place.call(kind) })
    assert_equal([[9, 14, 10, 15], [10, 15, 20, 30], [40, 50, 50, 65]], [[9, 14], [10, 15], [40, 50]].map { |column, row| place.call(:chart, from_column: column, from_row: row) })
    assert_equal([[0, 9, 5, 10], [0, 10, 5, 20], [5, 0, 10, 10]], [{ from_row: 9 }, { from_row: 10 }, { from_column: 5 }].map { |options| place.call(:image, **options) })
    assert_equal([7, 8, 2, 3], place.call(:shape, from_column: 7, from_row: 8, to_column: 2, to_row: 3))
    assert_equal([0, 0, 5, 5], place.call(:shape, from_column: nil, from_row: nil, to_column: nil, to_row: nil))
    assert_equal([16_383, 1_048_575, 16_383, 1_048_575], place.call(:chart, from_column: 16_383, from_row: 1_048_575))
    assert_equal(["x", false, 5, 5], place.call(:shape, from_column: "x", from_row: false))
    assert_equal({ name: "n", from_column: 0, from_row: 0, to_column: 5, to_row: 5 }, Xlsxrb::DslHelpers.placed_drawing(:shape, { name: "n" }))
  end

  test "chart_cell_value returns the serial of a date and the value of a formula" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    value = ->(given, date1904 = nil) { Xlsxrb::DslHelpers.chart_cell_value(given, date1904: date1904) }
    formula = ->(cached) { Xlsxrb::Elements::Formula.new(expression: "A1", cached_value: cached) }
    assert_equal([1, "a", true, 45_292, 45_292.5, 45_292.5, 43_830, 43_830.5], [value.call(1), value.call("a"), value.call(true), value.call(Date.new(2024, 1, 1)), value.call(Time.utc(2024, 1, 1, 12)), value.call(DateTime.new(2024, 1, 1, 12)), value.call(Date.new(2024, 1, 1), true), value.call(Time.utc(2024, 1, 1, 12), true)])
    # A time of another library, which says that it is a Time, can have no to_date.
    zoned = Class.new(Data.define(:year, :month, :day, :hour, :min, :sec)) { def is_a?(kind) = kind == Time || super }
    assert_equal(45_292.5, value.call(zoned.new(2024, 1, 1, 12, 0, 0)))
    assert_equal([2, 45_292, nil], [value.call(formula.call(2)), value.call(formula.call(Date.new(2024, 1, 1))), value.call(formula.call(nil))])
  end

  test "table_filter_ref leaves out the totals rows" do
    assert_equal(%w[A1:B20 A1:B20 A1:B19 A1:B18], [nil, 0, 1, 2].map { |totals| Xlsxrb::DslHelpers.table_filter_ref("A1:B20", totals) })
  end

  test "check_option_types raises for a value of another type" do
    given = { totals_row_count: 2, header_row_count: nil, other: Object }
    assert_same(given, Xlsxrb::DslHelpers.check_option_types(:table, given))
    {
      [:cell_style, { outline_level: 8, hidden: true }] => "cell_style outline_level: takes an Integer in 0..7, got 8",
      [:comment, { author: "a", visible: 1 }] => "comment visible: takes true or false, got 1",
      [:table, { totals_row_count: "2" }] => 'table totals_row_count: takes an Integer in 0..4294967295, got "2"',
      [:image, { line_width: "2" }] => 'image line_width: takes a finite number, got "2"',
      [:shape, { line_width: true }] => "shape line_width: takes a finite number, got true"
    }.each { |(method, options), message| assert_equal(message, rejection { Xlsxrb::DslHelpers.check_option_types(method, options) }) }
    assert_raise(KeyError) { Xlsxrb::DslHelpers.check_option_types(:unknown, {}) }
  end

  test "check_characters looks for characters that XML cannot hold in the Hashes, Arrays, and value objects of a value too" do
    check = ->(value) { rejection { Xlsxrb::DslHelpers.check_characters(value) } }
    message = 'The text "a\u0001b" has U+0001, which XML cannot hold; leave it out'
    text = "a\u0001b"
    part = Xlsxrb::Elements::PivotTableStyleInfo.new(name: text)
    [text, [1, text], { a: text }, { a: [nil, { b: text }] }, part, { a: [part] }].each { |value| assert_equal(message, check.call(value)) }
    assert_equal([nil] * 5, [nil, :a, 1.5, ["ab", { a: "b" }], [text.b]].map { |value| check.call(value) })
  end

  test "check_option_types raises for characters that XML cannot hold, except where they are written as in cells" do
    check = ->(method, options) { rejection { Xlsxrb::DslHelpers.check_option_types(method, options) } }
    assert_equal('The text "a\u0001b" has U+0001, which XML cannot hold; leave it out', check.call(:hyperlink, { url: "http://e", tooltip: "a\u0001b" }))
    assert_equal('The text "a\u0001b" has U+0001, which XML cannot hold; leave it out', check.call(:hyperlink, { tooltip: "a\u0001b".encode("UTF-16LE") }))
    assert_equal([nil, nil], [[:comment, { text: "a\u0001b" }], [:rich_text, { name: "a\u0001b" }]].map { |method, options| check.call(method, options) })
    # Text that is not valid is told of when it is written, and binary data is no text.
    assert_equal([nil, nil], ["a\xFFb\u0001", "a\u0001b".b].map { |text| check.call(:hyperlink, { tooltip: text }) })
  end

  test "default_font_options checks the keywords and the values of a default font" do
    helpers = Xlsxrb::DslHelpers
    given = { "name" => "Arial", size: 12, color: "FF0000" }
    assert_equal({ name: "Arial", size: 12, color: "FF0000" }, helpers.default_font_options(given, name: nil))
    {
      [{}, { name: 1 }] => "default_font name: takes a String or a Symbol, got 1",
      [{}, { size: 0 }] => "default_font size: takes a number in 1.0..409.0, got 0",
      [{ size: "x" }, { size: 12 }] => 'default_font size: takes a number in 1.0..409.0, got "x"',
      [{ color: true }, {}] => "default_font color: takes a color, got true",
      [{ sz: 9 }, {}] => "unknown keyword: :sz for default_font; use :size",
      [{ zz: 1 }, {}] => "unknown keyword: :zz for default_font"
    }.each { |(options, arguments), message| assert_equal(message, rejection { helpers.default_font_options(options, **arguments) }) }
    assert_raise(ArgumentError) { helpers.default_font_options({ scheme: :zz }) }
    assert_equal([true, true, true, false, false], [nil, "FF0000", { theme: 1 }, "zz", 1].map { |color| helpers.color?(color) })
  end

  test "given_default_font returns what the method default_font takes" do
    helpers = Xlsxrb::DslHelpers
    [nil, "Arial", :Arial].each { |font| assert_equal(font, helpers.given_default_font(font)) }
    assert_equal({ name: "Arial", bold: true }, helpers.given_default_font(Xlsxrb::Elements::Font.new(name: "Arial", bold: true)))
    assert_equal({ name: "Arial" }, helpers.given_default_font({ "name" => "Arial" }))
    {
      { zz: 1, "size" => 9 } => "keyword :zz for default_font is not written to the file",
      { "size" => true } => "default_font size: takes a number in 1.0..409.0, got true",
      5 => "default_font: takes a name, a Hash, or a font, got 5"
    }.each { |given, message| assert_equal(message, rejection { helpers.given_default_font(given) }) }
  end

  test "check_sheet_index! and workbook_view_keywords take a sheet by its index or its name" do
    helpers = Xlsxrb::DslHelpers
    [nil, 0, 3, "S", :S].each { |sheet| assert_nil(helpers.check_sheet_index!("x", sheet)) }
    [-1, 1.0, true, false, [0]].each do |sheet|
      assert_raise(ArgumentError.new("x y: takes the 0-based index of a sheet, or its name, got #{sheet.inspect}")) { helpers.check_sheet_index!("x y", sheet) }
      %i[active_sheet_index first_sheet_index].each do |key|
        assert_raise(ArgumentError.new("workbook_view #{key}: takes the 0-based index of a sheet, or its name, got #{sheet.inspect}")) { helpers.workbook_view_keywords({ key => sheet }) }
      end
    end
    given = { active_sheet_index: "S", first_sheet_index: 1, tab_ratio: 500 }
    assert_equal(given, helpers.workbook_view_keywords(given.transform_keys(&:to_s)))
    assert_raise(ArgumentError) { helpers.workbook_view_keywords({ bogus: 1 }) }
  end

  test "a conditional format without what its type needs raises" do
    problem = ->(**options) { rejection { Xlsxrb::DslHelpers.normalize_conditional_format("A2:A5", **options) }&.delete_prefix("The conditional format on A2:A5 ") }
    needs = ->(operator, needed, count) { "has the operator #{operator.inspect}, which needs #{needed} in formulas:, and has #{count}" }
    text = ->(type) { "is of type #{type.inspect} and has no text: of 1 to 255 characters" }
    rank = "is of type :top10 and has no rank: of 1 or more"
    scale = ->(colors, cfvo) { "gives #{colors} in colors: and #{cfvo} in thresholds: of color_scale:, which takes 2 or 3 of both" }
    bar = ->(cfvo) { "gives #{cfvo} in thresholds: of data_bar:, which takes 2" }
    icons = ->(cfvo, count) { "gives #{cfvo} in thresholds: of icon_set:, which takes one for each of its #{count} icons" }
    limits = ->(count) { [{ type: :min }] * count }
    reds = ->(count) { %w[FF0000] * count }
    {
      { type: :cell_is, operator: :between, formulas: 1 } => needs.call(:between, 2, 1), { type: :cell_is, operator: :not_between } => needs.call(:not_between, 2, 0),
      { type: :cell_is, operator: :equal } => needs.call(:equal, 1, 0), { type: :expression } => "is of type :expression and has no formulas:",
      { type: :time_period } => "is of type :time_period and has no time_period:", { type: :time_period, time_period: nil } => "is of type :time_period and has no time_period:",
      { type: :contains_text } => text.call(:contains_text), { type: :not_contains_text, text: "" } => text.call(:not_contains_text),
      { type: :begins_with, text: "a" * 256 } => text.call(:begins_with), { type: :ends_with, operator: :ends_with } => text.call(:ends_with),
      { type: :top10 } => rank, { rank: 0 } => rank,
      { color_scale: { colors: reds.call(1) }, type: :color_scale } => scale.call(1, 3), { color_scale: { colors: reds.call(4) }, type: :color_scale } => scale.call(4, 3), { color_scale: { thresholds: limits.call(3), colors: reds.call(2) }, type: :color_scale } => scale.call(2, 3),
      { color_scale: { thresholds: limits.call(1), colors: reds.call(1) }, type: :color_scale } => scale.call(1, 1), { color_scale: { thresholds: limits.call(2) }, type: :color_scale } => scale.call(0, 2),
      { color_scale: { thresholds: limits.call(4), colors: reds.call(4) }, type: :color_scale } => scale.call(4, 4),
      { data_bar: { thresholds: limits.call(1) }, type: :data_bar } => bar.call(1), { data_bar: { thresholds: limits.call(3) }, type: :data_bar } => bar.call(3),
      { icon_set: { thresholds: limits.call(2) }, type: :icon_set } => icons.call(2, 3), { icon_set: { icon_style: :five_arrows, thresholds: limits.call(3) }, type: :icon_set } => icons.call(3, 5)
    }.each { |options, expected| assert_equal(expected, problem.call(**options), options.inspect) }
    [
      {}, { priority: 1 }, { type: :cell_is, operator: nil }, { type: :cell_is, formulas: 1 }, { type: :cell_is, operator: :between, formulas: [1, 2] }, { type: :cell_is, operator: :less_than, formulas: 1 }, { type: :expression, formulas: "TRUE" },
      { time_period: :today }, { type: :time_period, formulas: "TRUE" }, { text: "x" }, { type: :contains_text, formulas: "TRUE" }, { rank: 1 }, { type: :contains_blanks }, { type: :unique_values }, { type: :above_average },
      { type: :color_scale }, { type: :color_scale, color_scale: {} }, { type: :color_scale, color_scale: { colors: reds.call(2) } }, { type: :color_scale, color_scale: { thresholds: limits.call(3), colors: reds.call(3) } },
      { type: :data_bar }, { type: :data_bar, data_bar: { color: "FF0000" } }, { type: :data_bar, data_bar: { thresholds: limits.call(2) } },
      { type: :icon_set }, { type: :icon_set, icon_set: { icon_style: :four_arrows } }, { type: :icon_set, icon_set: { icon_style: :four_arrows, thresholds: limits.call(4) } }, { type: :icon_set, icon_set: { thresholds: limits.call(3) } }
    ].each { |options| assert_nil(problem.call(**options), options.inspect) }
  end

  test "a data validation without what its type needs raises" do
    problem = ->(**options) { rejection { Xlsxrb::DslHelpers.normalize_data_validation("A1", **options) }&.delete_prefix("The data validation on A1 ") }
    none = ->(type) { "is of type #{type.inspect} and has no formula1:, and Excel accepts every value" }
    second = ->(operator) { "has the operator #{operator.inspect}, which needs formula2: next to formula1:" }
    %i[whole decimal list date time text_length custom].each { |type| assert_equal(none.call(type), problem.call(type: type)) }
    {
      { type: :whole, formula1: nil, formula2: 1 } => none.call(:whole), { type: :whole, formula1: 1, formula2: nil } => second.call(:between), { type: :date, operator: :not_between, formula1: 1 } => second.call(:not_between),
      { formula1: 1 } => "has formula1: and no type:, and Excel accepts every value", { type: :none, formula1: 1 } => "has formula1: and no type:, and Excel accepts every value",
      { list: [] } => "list: of a data validation has no item, and Excel accepts no value"
    }.each { |options, expected| assert_equal(expected, problem.call(**options), options.inspect) }
    [
      {}, { prompt: "p" }, { type: :none, formula1: nil }, { type: :whole, formula1: 1, formula2: 2 }, { type: :whole, operator: :equal, formula1: 1 }, { type: :list, formula1: "$A$1:$A$3" },
      { type: :list, operator: :between, formula1: "$A$1:$A$3" }, { type: :custom, formula1: "TRUE" }, { list: %w[a b] }
    ].each { |options| assert_nil(problem.call(**options), options.inspect) }
  end

  test "the formula of a rule on texts is that of the first row and column of its ranges" do
    cells = lambda do |sqref = nil, **options|
      Xlsxrb::DslHelpers.normalize_conditional_format(sqref, type: :contains_errors, **options).map { |rule| rule[:formulas] }
    end
    assert_equal([["ISERROR(I2)"]], cells.call("K2:K6 $I$5:I9"))
    assert_equal([["ISERROR(I2)"]], cells.call("I5:I9 K2:K6"))
    assert_equal([["ISERROR(B3)"]], cells.call("D9:B3"))
    assert_equal([["ISERROR(AA7)"]], cells.call(:AA7))
    assert_equal([["ISERROR(B4)"]], cells.call(columns: "B", rows: 3..5))
  end

  test "normalize_conditional_format raises when neither sqref nor coordinates provided" do
    assert_raises(ArgumentError) do
      Xlsxrb::DslHelpers.normalize_conditional_format(type: :cell_is)
    end
  end

  # --- rewritten helpers ---

  test "check_style_name! accepts defined and built-in names and lists the defined ones otherwise" do
    helpers = Xlsxrb::DslHelpers
    defined_names = { "title" => 1, "__date" => 2, "body" => 3 }
    ["title", :title, :default, "none", 5, nil, { bold: true }].each { |name| assert_nil(helpers.check_style_name!(name, defined_names), name.inspect) }
    assert_nil(helpers.check_style_name!(:title, ["title"]))
    {
      [:titel, defined_names] => "Undefined style :titel; did you mean :title? (defined styles: :body, :title)",
      ["zzzzzzzz", %w[title body]] => 'Undefined style "zzzzzzzz" (defined styles: :body, :title)',
      [:titel, { title: 1 }] => "Undefined style :titel; did you mean :title? (defined styles: :title)",
      [:bold, { "__date" => 2 }] => "Undefined style :bold (no styles are defined; define one with style(name, ...))"
    }.each { |args, message| assert_raise(ArgumentError.new(message)) { helpers.check_style_name!(*args) } }
  end

  test "closest_name returns a String, or nil without a close candidate or without DidYouMean" do
    helpers = Xlsxrb::DslHelpers
    assert_equal("title", helpers.closest_name(:titel, %i[body title]))
    assert_equal("title", helpers.closest_name("titel", %w[body title]))
    assert_nil(helpers.closest_name("zzzzzz", %w[body title]))

    checker = DidYouMean.send(:remove_const, :SpellChecker)
    begin
      assert_nil(helpers.closest_name("titel", %w[body title]))
    ensure
      DidYouMean.const_set(:SpellChecker, checker)
    end
  end

  test "check_merge_overlap! skips ranges it cannot read and names both overlapping ranges" do
    helpers = Xlsxrb::DslHelpers
    assert_equal("B2:C3", helpers.check_merge_overlap!("B2:C3", ["bad range", "D4:E5"]))
    assert_equal("bad range", helpers.check_merge_overlap!("bad range", ["A1:C3"]))
    assert_raise(ArgumentError.new("Overlapping merged cell ranges: C3:D4 and B2:C3")) do
      helpers.check_merge_overlap!("B2:C3", ["bad range", "F1:G2", "C3:D4"])
    end
  end

  test "check_table_defined_name_collisions! raises the first collision" do
    tables = [{ name: "First" }, { name: "Second" }]
    names = [{ name: "second" }, { name: "first" }]
    messages = Xlsxrb::DslHelpers.table_defined_name_collisions(tables, names)
    assert_equal(2, messages.size)
    assert_raise(ArgumentError.new(messages.first)) { Xlsxrb::DslHelpers.check_table_defined_name_collisions!(tables, names) }
    assert_nil(Xlsxrb::DslHelpers.check_table_defined_name_collisions!(tables, []))
  end

  test "custom property names that differ only by letter case clash" do
    helpers = Xlsxrb::DslHelpers
    # Excel ignores letter case in Latin, accented, and Cyrillic letters, and keeps width, sharp s, kana type, and accents apart.
    names = %W[k m K k \u00E9 \u00C9 \u0436 \u0416 a \uFF41 \u00DF SS \u3042 \u30A2 e]
    assert_equal([%w[k K], %W[\u00E9 \u00C9], %W[\u0436 \u0416]], helpers.custom_property_name_clashes(names))
    assert_equal([], helpers.custom_property_name_clashes(%w[k k m]))
    assert_nil(helpers.check_custom_property_name!("k", { "m" => "m", "k" => "k" }))
    assert_raise(ArgumentError.new('custom property name "K" differs from "k" only by letter case')) { helpers.check_custom_property_name!("K", { "m" => "m", "k" => "k" }) }
    assert_raise(ArgumentError.new('custom property name "k" differs from "K" only by letter case')) { helpers.check_custom_property_name!("k", { "k" => "K" }) }
  end

  test "names that Excel does not accept are rejected when built and when streamed" do
    table = lambda do |name|
      lambda do |w|
        w.sheet("A") do |s|
          s.row(%w[k v])
          s.table("A1:B2", name: name, columns: %w[k v])
        end
      end
    end
    defined = lambda do |name|
      lambda do |w|
        w.defined_name(name, "A!$A$1")
        w.sheet("A") { |s| s.row([1]) }
      end
    end
    scoped = ->(name) { ->(w) { w.sheet("A") { |s| s.defined_name(name, "A!$A$1", scope: :sheet) } } }
    {
      "a-b" => 'must not contain "-"', "?a" => 'must not start with "?"', "true" => "is reserved by Excel", "RC" => "is reserved by Excel",
      "R2D2" => 'must not start with "R2", which Excel reads as a row or a column', "n" * 256 => nil
    }.each do |name, reason|
      { "table name" => table, "defined name" => defined }.each do |context, add|
        message = reason ? "#{context} #{name.inspect} #{reason}" : "#{context} must be at most 255 characters, counted in UTF-16 code units (got 256)"
        assert_raise(ArgumentError.new(message)) { Xlsxrb.build(&add.call(name)) }
        assert_raise(ArgumentError.new(message)) { Xlsxrb.write(StringIO.new, &add.call(name)) }

        relaxed = Xlsxrb.build(strict_excel_mode: false, &add.call(name))
        assert_include(relaxed.errors.map(&:message), message)
        relaxed_stream = StringIO.new
        Xlsxrb.write(relaxed_stream, strict_excel_mode: false, &add.call(name))
        assert_true(relaxed_stream.string.start_with?("PK"))
      end
      assert_raise(ArgumentError) { Xlsxrb.build(&scoped.call(name)) }
      assert_raise(ArgumentError) { Xlsxrb.write(StringIO.new, &scoped.call(name)) }
    end
    accepted = Xlsxrb.build do |w|
      w.defined_name("a?.b", "A!$A$1")
      w.defined_name("R1", "A!$A$1")
      w.sheet("A") do |s|
        s.row(%w[k v])
        s.table("A1:B2", name: "Rate\\2024", columns: %w[k v])
      end
    end
    assert_equal([], accepted.errors)
  end

  test "custom properties whose names differ only by letter case are rejected when built and when streamed" do
    clashing = lambda do |w|
      w.custom_property("Owner", "a")
      w.custom_property("OWNER", "b")
      w.sheet("A") { |s| s.row([1]) }
    end
    message = 'custom property name "OWNER" differs from "Owner" only by letter case'
    assert_raise(ArgumentError.new(message)) { Xlsxrb.build(&clashing) }
    assert_raise(ArgumentError.new(message)) { Xlsxrb.write(StringIO.new, &clashing) }

    relaxed = Xlsxrb.build(strict_excel_mode: false, &clashing)
    assert_false(relaxed.valid?)
    assert_equal(['custom property names differ only by letter case: "Owner", "OWNER"'], relaxed.errors.map(&:message))
    relaxed_stream = StringIO.new
    Xlsxrb.write(relaxed_stream, strict_excel_mode: false, &clashing)
    assert_equal(%w[Owner OWNER], Xlsxrb.load(StringIO.new(relaxed_stream.string)).custom_properties.keys)
  end

  test "detect_image_format reads only the bytes that identify a format" do
    detect = ->(data) { Xlsxrb::DslHelpers.detect_image_format(data) }
    assert_equal([nil, "bmp", "bmp"], [11, 12, 13].map { |padding| detect.call("BM#{"\x00" * padding}".b) })
    assert_equal("webp", detect.call("RIFF\x10\x00\x00\x00WEBPVP8 more".b))
    assert_nil(detect.call("RIFX\x10\x00\x00\x00WEBPVP8 more".b))
    assert_equal("emf", detect.call("\x01\x00\x00\x00#{"\x00" * 36} EMF and more".b))
    assert_nil(detect.call("\x02\x00\x00\x00#{"\x00" * 36} EMF and more".b))
    assert_nil(detect.call("abc<svg/>"))
    assert_nil(detect.call("abc<?xml <svg/>"))
    assert_equal("svg", detect.call("\uFEFF<svg><text>\u3042</text></svg>"))
  end

  test "read_image_bytes reads Strings, Pathnames, and IO objects as binary" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    helpers = Xlsxrb::DslHelpers
    path = Class.new(Pathname) do
      define_method(:binread) { "\u3042" }
      define_method(:read) { raise "text mode" }
    end.new("x")
    reader = Struct.new(:read)
    ["\u3042", Class.new(String).new("\u3042"), path, reader.new("\u3042"), StringIO.new("\u3042")].each do |input|
      assert_equal("\u3042".b, helpers.read_image_bytes(input), input.class.inspect)
      assert_equal(Encoding::BINARY, helpers.read_image_bytes(input.is_a?(StringIO) ? StringIO.new("x") : input).encoding)
    end
    ["", nil, 1, reader.new(nil), reader.new(""), reader.new(:sym)].each do |input|
      assert_raise(ArgumentError.new("logo data must be a non-empty binary String, Pathname, or readable IO"), input.inspect) do
        helpers.read_image_bytes(input, context: "logo")
      end
    end
  end

  test "normalize_drawing_color! names the context and the reason in errors" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    helpers = Xlsxrb::DslHelpers
    alpha = '(give the alpha in percent beside the color, as { rgb: "FF0000", alpha: 50 })'
    format = "(expected #RGB, 6-digit RGB, or FF-prefixed 8-digit ARGB hex String or named color Symbol)"
    clear = Xlsxrb::Elements::Color.new(rgb: "00112233")
    theme = Xlsxrb::Elements::Color.new(theme: 1)
    {
      :nope => ":nope", "80112233" => "\"80112233\" #{alpha}", "#80112233" => "\"#80112233\" #{alpha}",
      clear => "#{clear.inspect} #{alpha}", theme => "#{theme.inspect} (DrawingML srgbClr requires rgb)",
      { theme: 1 } => "{theme: 1}", { rgb: :nope } => ":nope", 12 => "12"
    }.each { |color, reason| assert_raise(ArgumentError.new("Invalid box color: #{reason}")) { helpers.normalize_drawing_color!(color, context: "box") } }
    ["#ab", "#abcd", "abc", "12345", "1234567", "123456789", "x123456", "123456x", "#fffx", "x#fff", "112233\n", "xFF112233", "#fff\n", ""].each do |color|
      assert_raise(ArgumentError.new("Invalid drawing color: #{color.inspect} #{format}")) { helpers.normalize_drawing_color!(color) }
    end
    { "#a1f" => "AA11FF", "aabbcc" => "AABBCC", "#aabbcc" => "AABBCC", "ffaabbcc" => "AABBCC", "#FFaabbcc" => "AABBCC" }.each do |color, expected|
      assert_equal(expected, helpers.normalize_drawing_color!(color))
    end
    scheme = { scheme: :accent1, rgb: "nope" }
    assert_same(scheme, helpers.normalize_drawing_color!(scheme))
    assert_nil(helpers.normalize_drawing_color!({ rgb: nil }))
  end

  test "normalize_conditional_format takes the names that a style takes for a font and a fill" do
    rule = ->(**opts) { Xlsxrb::DslHelpers.normalize_conditional_format("A1", type: :expression, formulas: "A1>0", **opts).first }
    stored = { pattern_type: :dark_gray, foreground_color: "FF0000", background_color: "00FF00" }
    quiet = capture_warnings do
      assert_equal(stored, rule.call(fill: stored)[:fill])
      assert_equal([nil, :expression], rule.call(fill: nil).values_at(:fill, :type))
      # The targets are not options of the rule.
      assert_equal([{ sqref: "A1:A1048576", type: :unique_values }], Xlsxrb::DslHelpers.normalize_conditional_format(columns: 0, type: :unique_values))
    end
    assert_equal("", quiet)
    dxf = { font: { bold: true }, fill: stored, protection: { locked: false } }
    assert_equal(dxf, rule.call(differential_format: dxf)[:differential_format])

    removed = {
      font: { sz: :size, vert_align: :vertical_align },
      fill: { pattern: :pattern_type, fg_color: :foreground_color, bg_color: :background_color, color: :foreground_color, fill_color: :foreground_color }
    }
    removed.each do |part, names|
      names.each do |old, new|
        [[{ part => { old => nil } }, part], [{ differential_format: { part.to_s => { old.to_s => nil } } }, "differential_format #{part}"]].each do |given, context|
          assert_raise(ArgumentError.new("unknown keyword: #{old.inspect} for conditional_format #{context}; use #{new.inspect}")) { rule.call(**given) }
        end
      end
    end
    assert_raise(ArgumentError.new("unknown keyword: :num_fmt for conditional_format differential_format; use :number_format")) { rule.call(differential_format: { num_fmt: { format_code: "0" } }) }
    error = ArgumentError.new("unknown keyword: :num_fmt_id for conditional_format differential_format number_format; use :number_format_id")
    assert_raise(error) { rule.call(differential_format: { number_format: { num_fmt_id: 2 } }) }
  end

  test "reject_removed_keywords raises for a removed name in a Hash and in each Hash of an Array" do
    changes = { removed: { a: :b, c: "x: { d: }" }, nested: { list: { removed: { e: :f } } } }
    reject = ->(value) { Xlsxrb::DslHelpers.reject_removed_keywords(value, changes, "ctx") }
    [{ b: 1, list: [{ f: 1 }, 2] }, [{ b: 1 }], nil, 1, { list: nil }].each { |value| assert_same(value, reject.call(value)) }
    assert_raise(ArgumentError.new("unknown keyword: :a for ctx; use :b")) { reject.call([{ b: 1 }, { a: nil }]) }
    assert_raise(ArgumentError.new("unknown keyword: :c for ctx; use x: { d: }")) { reject.call({ c: 1 }) }
    assert_raise(ArgumentError.new("unknown keyword: :e for ctx list; use :f")) { reject.call({ list: [{ f: 1 }, { e: 1 }] }) }
    assert_equal({ a: 1 }, Xlsxrb::DslHelpers.reject_removed_keywords({ a: 1 }, {}, "ctx"))
  end

  test "differential_fill gives a solid fill its color as the background color" do
    fill = ->(value) { Xlsxrb::DslHelpers.differential_fill({ font: { bold: true }, fill: value }) }
    [
      [{ pattern_type: :solid, foreground_color: "a" }, "a"], [{ foreground_color: "a" }, "a"], [{ foreground_color: "a", background_color: nil }, "a"]
    ].each { |given, color| assert_equal({ font: { bold: true }, fill: { **given, pattern_type: :solid, background_color: color } }, fill.call(given)) }
    [{ foreground_color: "a", background_color: "b" }, { pattern_type: :gray125, foreground_color: "a" }, { pattern_type: :dark_grid, foreground_color: "a" }, { pattern_type: :solid }, { pattern_type: :solid, foreground_color: nil }, {}, nil].each do |given|
      assert_equal({ font: { bold: true }, fill: given }, fill.call(given))
    end
    assert_equal({ font: 1 }, Xlsxrb::DslHelpers.differential_fill({ font: 1 }))

    elements = Xlsxrb::Elements
    given = elements::DifferentialFormat.new(font: { bold: true }, fill: { pattern_type: :solid, foreground_color: "FF0000" })
    both = Xlsxrb::DslHelpers.differential_fill(given)
    assert_equal(elements::DifferentialFormat.new(font: { bold: true }, fill: { pattern_type: :solid, foreground_color: "FF0000", background_color: "FF0000" }), both)
    assert_same(both, Xlsxrb::DslHelpers.differential_fill(both))
    assert_nil(given.fill.background_color)
    border = { border: { left: { style: :thin } } }
    assert_equal(both.with(**border), Xlsxrb::DslHelpers.normalize_conditional_format("A1", type: :expression, formulas: "TRUE", differential_format: given.with(**border))[0][:differential_format])
  end

  test "extract_dxf_from_rule! merges the short options into font and fill and removes them from the rule" do
    helpers = Xlsxrb::DslHelpers
    red = Xlsxrb::Elements::Color.new(rgb: "FFFF0000")
    given_font = { name: "Arial", size: 9, color: :blue }
    rule = { type: :cell_is, font: given_font, font_color: :red, bold: nil, fill: { pattern_type: :none, background_color: :red, foreground_color: :red }, differential_format_id: 1 }
    assert_equal(
      { font: { name: "Arial", size: 9, color: red, bold: nil }, fill: { pattern_type: :none, background_color: red, foreground_color: red } },
      helpers.extract_dxf_from_rule!(rule)
    )
    assert_equal({ type: :cell_is, differential_format_id: 1 }, rule)
    assert_equal({ name: "Arial", size: 9, color: :blue }, given_font)
    assert_equal({ fill: { pattern_type: :solid, foreground_color: red, background_color: red } }, helpers.extract_dxf_from_rule!({ fill: { pattern_type: :none }, fill_color: :red }))
    assert_equal({ fill: { pattern_type: :solid, foreground_color: nil } }, helpers.extract_dxf_from_rule!({ fill_color: nil }))
    assert_nil(helpers.extract_dxf_from_rule!({ font: nil, fill: {} }))
    assert_raise(ArgumentError) { helpers.extract_dxf_from_rule!({ font: { scheme: "minor" } }) }
  end

  test "dxf_keywords gives a differential format as the keywords of Elements::DifferentialFormat" do
    keywords = ->(dxf) { Xlsxrb::DslHelpers.dxf_keywords(dxf) }
    number_format = { number_format_id: 164, format_code: "0.00" }
    given = { number_format: number_format, font: { size: 12, vertical_align: :subscript, superscript: true, bold: true }, fill: { foreground_color: :red } }
    expected = { number_format: number_format, font: { size: 12, vertical_align: :subscript, bold: true }, fill: { foreground_color: :red } }
    assert_equal(expected, keywords.call(given))
    assert_true(given[:font][:superscript])
    assert_equal({ font: { vertical_align: :superscript } }, keywords.call({ font: { superscript: true, subscript: false } }))
    assert_raise(ArgumentError.new("superscript: and subscript: are given together, and a text has one of them")) { keywords.call({ font: { superscript: true, subscript: true } }) }
    assert_equal({ font: { vertical_align: :subscript } }, keywords.call({ font: { subscript: true } }))
    assert_equal({ font: { bold: true } }, keywords.call({ font: { bold: true, superscript: false } }))

    # A part that is not a Hash, and the other parts, are passed on.
    font = Xlsxrb::Elements::Font.new(bold: true)
    fill = Xlsxrb::Elements::Fill.new(pattern_type: :solid)
    assert_equal({ font: font, fill: fill, border: { left: { style: :thin } }, alignment: nil }, keywords.call({ font: font, fill: fill, border: { left: { style: :thin } }, alignment: nil }))
    assert_equal({}, keywords.call({}))
    assert_equal({ font: nil, fill: nil }, keywords.call({ font: nil, fill: nil }))
    assert_equal({ font: {}, fill: {} }, keywords.call({ font: {}, fill: {} }))
  end

  test "a data validation shows an error for other values unless it has no type or is told not to" do
    shown = ->(**opts) { Xlsxrb::DslHelpers.normalize_data_validation("A1", **opts).first[:show_error_message] }
    rule = { type: :whole, formula1: "1", formula2: "9" }
    assert_equal([true, true, true, true], [shown.call(**rule), shown.call(**rule, show_error_message: nil), shown.call(**rule, show_error_message: true), shown.call(list: %w[a])])
    assert_equal([false, nil, nil], [shown.call(**rule, show_error_message: false), shown.call(prompt: "a"), shown.call(type: :none, prompt: "a")])
    assert_equal([true, true], [shown.call(error: "a"), shown.call(error_title: "a")])
    asked = lambda do |**opts, &block|
      builder = Xlsxrb::DataValidationBuilder.new("A1", **opts)
      block&.call(builder)
      builder.show_error_message?
    end
    assert_equal([true, false, false, true], [asked.call(**rule), asked.call(prompt: "a"), asked.call(**rule) { |b| b.show_error_message = false }, asked.call { |b| b.error = "a" }])
  end

  test "normalize_data_validation fills in list, message, and target options" do
    dv = ->(*args, **opts) { Xlsxrb::DslHelpers.normalize_data_validation(*args, **opts) }
    assert_equal([{ type: :list, formula1: '"a,b"', show_error_message: true, sqref: "A1" }], dv.call("A1", list: %w[a b]))
    assert_equal([{ type: :custom, formula1: "X", show_error_message: true, sqref: "B2" }], dv.call("B2", sqref: "B2", list: nil, type: :custom, formula1: "X"))
    assert_equal('keyword :sqref for data validation is not written to the file; use the first argument, "A1", or sqref: alone', rejection { dv.call("A1", sqref: "B2") })
    %i[columns rows except_rows].each do |key|
      assert_equal("keyword #{key.inspect} for data validation is not written to the file; use either the range A1 or columns:, rows:, and except_rows:", rejection { dv.call("A1", key => 1) })
    end
    %i[prompt prompt_title].each do |key|
      assert_equal([{ key => "a\nb\nc\nd", show_input_message: true, sqref: "A1" }], dv.call("A1", key => "a\r\nb\rc\nd"))
      assert_equal([{ key => "a", show_input_message: false, sqref: "A1" }], dv.call("A1", key => "a", show_input_message: false))
    end
    %i[error error_title].each do |key|
      assert_equal([{ key => "a\nb\nc\nd", show_error_message: true, sqref: "A1" }], dv.call("A1", key => "a\r\nb\rc\nd"))
      assert_equal([{ key => "a", show_error_message: true, sqref: "A1" }], dv.call("A1", key => "a", show_error_message: nil))
    end
    assert_equal([{ prompt: nil, error: nil, sqref: "A1" }], dv.call("A1", prompt: nil, error: nil))
    assert_equal([{ prompt: "5", show_input_message: true, sqref: "A1" }], dv.call("A1", prompt: :"5"))
    assert_equal(["A1 B2"], dv.call("A1 B2").map { |rule| rule[:sqref] })
    assert_equal(["A1:XFD1048576"], dv.call(columns: nil).map { |rule| rule[:sqref] })
    assert_equal(["A3:XFD3"], dv.call(rows: 2).map { |rule| rule[:sqref] })
    assert_equal(["B1:B2 B4:B1048576"], dv.call(columns: 1, except_rows: 2).map { |rule| rule[:sqref] })
    assert_raise(ArgumentError.new("Invalid data validation sqref: \"\"")) { dv.call("") }
    assert_raise(ArgumentError.new("data validation sqref or coordinates (columns/rows) must be provided")) { dv.call(type: :whole) }
    assert_raise(ArgumentError.new("data validation sqref or coordinates (columns/rows) must be provided")) { dv.call(rows: 1, except_rows: 1) }
    assert_raise(ArgumentError.new("conditional format sqref or coordinates (columns/rows) must be provided")) { Xlsxrb::DslHelpers.normalize_conditional_format(rank: 1) }
    assert_raise(ArgumentError) { dv.call("A1", operator: "equal") }

    block = Xlsxrb::DslHelpers.normalize_data_validation("C1", type: :custom) { |builder| builder.formula1 = "1" }
    assert_equal([[:custom, "1", "C1"]], block.map { |rule| rule.values_at(:type, :formula1, :sqref) })
  end

  test "rules split a sqref that has more ranges than Excel accepts" do
    limit = Xlsxrb::MAX_REFS_PER_VALIDATION
    refs = ["A1"] * (limit + 1)
    assert_equal([limit, 1], Xlsxrb::DslHelpers.normalize_conditional_format(refs.join(" "), rank: 1).map { |rule| rule[:sqref].split.size })
  end

  test "normalize_conditional_format infers the type and converts formulas and dxf ids" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    cf = ->(**opts) { Xlsxrb::DslHelpers.normalize_conditional_format("A1", **opts).first.except(:sqref) }
    {
      { time_period: :today, rank: 1 } => :time_period, { rank: 1, above_average: true } => :top10,
      { above_average: false, text: "x" } => :above_average, { equal_average: false } => :above_average,
      { text: "x" } => :contains_text, { rank: 1, type: :cell_is, operator: :equal, formulas: ["1"] } => :cell_is,
      { text: "x", formulas: ["1"] } => :contains_text, { formulas: ["1"] } => :expression, { formulas: ["1"], operator: :equal } => :cell_is
    }.each { |given, type| assert_equal({ **given, type: type }, cf.call(**given).slice(*given.keys, :type)) }
    assert_equal({ standard_deviation: 1, type: :above_average }, cf.call(standard_deviation: 1))
    assert_equal([{ type: :expression, formulas: ["1"] }, { type: :data_bar }], [cf.call(formulas: "1"), cf.call(type: :data_bar)])
    assert_equal("keyword :formulas for a conditional_format of type :data_bar is not written to the file", rejection { cf.call(type: :data_bar, formulas: "1") })
    assert_equal({}, cf.call)
    assert_equal({ stop_if_true: true }, cf.call(stop_if_true: true))
    assert_equal([%w[1 2], %w[9], %w[9], nil], [[1, 2], 9, "=9", nil].map { |given| cf.call(formulas: given)[:formulas] })
    assert_equal([{ differential_format_id: 3 }, { differential_format_id: nil }], [cf.call(differential_format_id: 3), cf.call(differential_format_id: nil)])
    [
      { type: "cellIs" }, { operator: "equal" }, { time_period: "today" }, { underline: "single" }, { font: { underline: "single" } },
      { fill: { pattern: "solid" } }, { differential_format: { font: { underline: "single" } } }, { differential_format: { fill: { pattern: "solid" } } }
    ].each { |given| assert_raise(ArgumentError, given.inspect) { cf.call(**given) } }
    dxf = Xlsxrb::Elements::DifferentialFormat.new(font: { bold: true }, protection: { locked: false })
    assert_equal({ differential_format: dxf }, cf.call(differential_format: dxf))
  end

  test "normalize_conditional_format takes a value by one keyword, and rejects differential_format: with nothing but a font and a fill" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    helpers = Xlsxrb::DslHelpers
    cf = ->(**opts) { helpers.normalize_conditional_format("A1", **opts).first.except(:sqref) }
    assert_equal({ font: { bold: true }, fill: { pattern_type: :solid } }, cf.call(font: { bold: true }, fill: { pattern_type: :solid }))
    {
      { std_dev: 1 } => ":std_dev for conditional_format; use :standard_deviation", { formula: "1" } => ":formula for conditional_format; use :formulas",
      { colors: [:red] } => ":colors for conditional_format; use color_scale: { colors: }", { color: :red } => ":color for conditional_format; use data_bar: { color: }",
      { icon_style: :three_flags } => ":icon_style for conditional_format; use icon_set: { icon_style: }", { "formula" => "1" } => ":formula for conditional_format; use :formulas",
      { icon_set: { icon_set: :three_flags } } => ":icon_set for icon_set; use :icon_style", { icon_set: { "cfvo" => [] } } => ":cfvo for icon_set; use :thresholds",
      { color_scale: { cfvo: [] } } => ":cfvo for color_scale; use :thresholds", { data_bar: { cfvo: [] } } => ":cfvo for data_bar; use :thresholds",
      { color_scale: { thresholds: [{ type: :number, val: 1 }] } } => ":val for color_scale thresholds; use :value",
      { data_bar: { thresholds: [{ type: :min }, { "gte" => false }] } } => ":gte for data_bar thresholds; use :greater_than_or_equal"
    }.each { |given, message| assert_raise(ArgumentError.new("unknown keyword: #{message}")) { helpers.normalize_conditional_format("A1", **given.transform_keys(&:to_sym)) } }

    font = { bold: true }
    format = Xlsxrb::Elements::DifferentialFormat.new(font: font, fill: { pattern_type: :solid })
    refused = ArgumentError.new("differential_format: of conditional_format takes a format with a border:, a number_format:, an alignment:, or a protection:; for a font and a fill alone, use font: and fill:")
    [{ font: font }, { "fill" => nil, font: font, border: nil }, {}, { fill: { pattern_type: :solid } }, { "font" => font }, { "fill" => { pattern_type: :solid } }, format].each do |dxf|
      assert_raise(refused, dxf.inspect) { cf.call(differential_format: dxf) }
      assert_raise(refused, dxf.inspect) { helpers.normalize_conditional_format("A1") { |rule| rule.differential_format = dxf } }
    end
    # No other keyword takes a border, a number format, an alignment, or a protection.
    others = { border: { left: { style: :thin } }, number_format: { number_format_id: 164, format_code: "0.00" }, alignment: { horizontal: :center }, protection: { locked: false } }
    quiet = capture_warnings do
      others.each { |part, value| assert_equal({ font: font, part => value }, cf.call(differential_format: { font: font, part => value })[:differential_format]) }
      assert_equal({ border: {} }, cf.call(differential_format: { "border" => {} })[:differential_format])
      others.each { |part, value| assert_equal(format.with(part => value), cf.call(differential_format: format.with(part => value))[:differential_format]) }
      assert_equal([nil, false], [cf.call(differential_format: nil)[:differential_format], cf.call(differential_format: false)[:differential_format]])
    end
    assert_equal("", quiet)
    # A misspelled keyword is answered with a keyword that is taken.
    assert_raise(ArgumentError.new("unknown keyword: :formule for conditional_format; did you mean :formulas?")) { cf.call(formule: 1) }
    assert_raise(ArgumentError.new("unknown keyword: :icon_styl for icon_set; did you mean :icon_style?")) { cf.call(icon_set: { icon_styl: 1 }) }
  end

  test "normalize_conditional_format completes color scales, data bars, and icon sets" do
    cf = ->(**opts) { Xlsxrb::DslHelpers.normalize_conditional_format("A1", **opts).first.except(:sqref) }
    red = Xlsxrb::Elements::Color.new(rgb: "FFFF0000")
    own = [{ type: :number, value: 1 }, { type: nil, value: nil }, { greater_than_or_equal: true }]
    own_out = [{ type: :number, value: "1" }, {}, {}]
    first_two = [own.first(2), own_out.first(2)]
    five = [own + own.first(2), own_out + own_out.first(2)]
    two = [{ type: :min }, { type: :max }]
    three = [{ type: :min }, { type: :percent, value: "50" }, { type: :max }]
    {
      { type: :color_scale } => {},
      { type: :color_scale, color_scale: { colors: [:red, "FF0000"] } } => { color_scale: { colors: [red, red], thresholds: two } },
      { color_scale: { colors: %i[red red red] } } => { color_scale: { colors: [red, red, red], thresholds: three } },
      { color_scale: { "colors" => %i[red red red] } } => { color_scale: { colors: [red, red, red], thresholds: three } },
      { color_scale: { thresholds: own, colors: %i[red red red] } } => { color_scale: { thresholds: own_out, colors: [red, red, red] } },
      { data_bar: { "color" => :red, thresholds: first_two[0] } } => { data_bar: { color: red, thresholds: first_two[1] } },
      { data_bar: { show_value: false } } => { data_bar: { show_value: false } },
      { type: :icon_set } => {},
      { icon_set: { thresholds: own } } => { icon_set: { thresholds: own_out } },
      { icon_set: { reverse: true, icon_style: :three_flags } } => { icon_set: { reverse: true, icon_style: :three_flags, thresholds: %w[0 33 67].map { |val| { type: :percent, value: val } } } },
      { icon_set: { icon_style: :five_arrows, thresholds: five[0] } } => { icon_set: { icon_style: :five_arrows, thresholds: five[1] } },
      { icon_set: { "icon_style" => nil, reverse: true } } => { icon_set: { icon_style: nil, reverse: true } }
    }.each do |given, expected|
      # The type is that of the scale, the bar, or the icons when it is not given.
      type = given[:type] || given.compact.keys.first
      assert_equal({ type: type, **expected }.compact, cf.call(**given), given.inspect)
    end
    assert_equal([{ type: :number, value: 1 }, { type: nil, value: nil }, { greater_than_or_equal: true }], own)

    {
      { color_scale: { zzz: 1 } } => "unknown keyword: :zzz for color_scale",
      { data_bar: { zzz: 1 } } => "unknown keyword: :zzz for data_bar",
      { icon_set: { zzz: 1 } } => "unknown keyword: :zzz for icon_set",
      { zzzzzz: 1 } => "unknown keyword: :zzzzzz for conditional_format"
    }.each { |given, message| assert_raise(ArgumentError.new(message)) { cf.call(**given) } }
    error = assert_raise(ArgumentError) { cf.call(type: :icon_set, icon_set: { icon_style: "3Flags" }) }
    assert_match(/\AInvalid icon_style: "3Flags" /, error.message)
    error = assert_raise(ArgumentError) { cf.call(data_bar: { thresholds: [{ type: "num" }] }) }
    assert_match(/\AInvalid type: "num" /, error.message)
  end

  test "option_group! returns a Hash, nil, and what converts to a Hash, takes false as nil, and raises for another value" do
    [nil, {}, { bold: true }, Xlsxrb::Elements::Font.new(bold: true)].each { |value| assert_same(value, Xlsxrb::DslHelpers.option_group!(:font, value)) }
    assert_nil(Xlsxrb::DslHelpers.option_group!(:font, false))
    [[:border, :thin, "{ top: :thin }, or border_all: :thin"], [:protection, true, "{ locked: false }, or locked: false"], [:differential_format, "x", "{ border: { top: { style: :thin } } }"]].each do |group, value, form|
      assert_raise(ArgumentError.new("Invalid #{group}: #{value.inspect} (expected a Hash such as #{form})")) { Xlsxrb::DslHelpers.option_group!(group, value) }
    end
  end

  test "conditional_format_part! returns a Hash, nil, and false and raises for another value" do
    helpers = Xlsxrb::DslHelpers
    form = -> { flunk("the form is asked for only in an error") }
    [{}, { thresholds: [] }, Class.new(Hash).new].each { |part| assert_same(part, helpers.conditional_format_part!(:icon_set, part, &form)) }
    assert_nil(helpers.conditional_format_part!(:icon_set, nil, &form))
    assert_false(helpers.conditional_format_part!(:icon_set, false, &form))
    ["x", :x, 5, [], true].each do |bad|
      assert_raise(ArgumentError.new("Invalid color_scale: #{bad.inspect} (expected a Hash such as { a: 1 })")) do
        helpers.conditional_format_part!(:color_scale, bad) { "{ a: 1 }" }
      end
    end
  end

  test "icon_style_like returns the icon style a value names or comes close to" do
    {
      :four_arrows => :four_arrows, "four_arrows" => :four_arrows, "4Arrows" => :four_arrows, :"4Arrows" => :four_arrows,
      "3ArrowsGray" => :three_arrows_gray, "four_arrow" => :four_arrows, :five_ratin => :five_rating,
      "zzz" => :three_arrows, 5 => :three_arrows, nil => :three_arrows, [] => :three_arrows
    }.each { |value, style| assert_equal(style, Xlsxrb::DslHelpers.icon_style_like(value), value.inspect) }
  end

  test "normalize_conditional_format raises for a color_scale, data_bar, or icon_set that is not a Hash" do
    cf = ->(**opts) { Xlsxrb::DslHelpers.normalize_conditional_format("A1:A9", **opts).first.except(:sqref) }
    icons = "(expected a Hash such as { icon_style: %<style>s })"
    bar = '(expected a Hash such as { color: "5A8DD4" }, or type: :data_bar alone for the bar of the defaults)'
    {
      { type: :data_bar, data_bar: true } => "Invalid data_bar: true #{bar}",
      { data_bar: "x" } => "Invalid data_bar: \"x\" #{bar}",
      { type: :data_bar, data_bar: [] } => "Invalid data_bar: [] #{bar}",
      { color_scale: "x" } => 'Invalid color_scale: "x" (expected a Hash such as { colors: ["F8696B", "63BE7B"] })',
      { type: :color_scale, color_scale: :x } => 'Invalid color_scale: :x (expected a Hash such as { colors: ["F8696B", "63BE7B"] })',
      { type: :icon_set, icon_set: "3Arrows" } => "Invalid icon_set: \"3Arrows\" #{format(icons, style: ":three_arrows")}",
      { type: :icon_set, icon_set: :four_arrows } => "Invalid icon_set: :four_arrows #{format(icons, style: ":four_arrows")}",
      { icon_set: :four_arrows } => "Invalid icon_set: :four_arrows #{format(icons, style: ":four_arrows")}",
      { icon_set: 5 } => "Invalid icon_set: 5 #{format(icons, style: ":three_arrows")}"
    }.each { |given, message| assert_raise(ArgumentError.new(message), given.inspect) { cf.call(**given) } }

    # The Hashes the messages show are taken.
    red = Xlsxrb::Elements::Color.new(rgb: "FFF8696B")
    green = Xlsxrb::Elements::Color.new(rgb: "FF63BE7B")
    four = %w[0 25 50 75].map { |val| { type: :percent, value: val } }
    {
      { color_scale: { colors: %w[F8696B 63BE7B] } } => { type: :color_scale, color_scale: { colors: [red, green], thresholds: [{ type: :min }, { type: :max }] } },
      { type: :icon_set, icon_set: { icon_style: :four_arrows } } => { type: :icon_set, icon_set: { icon_style: :four_arrows, thresholds: four } },
      { type: :data_bar, data_bar: { color: "5A8DD4" } } => { type: :data_bar, data_bar: { color: Xlsxrb::Elements::Color.new(rgb: "FF5A8DD4") } },
      { type: :data_bar } => { type: :data_bar },
      # nil and false stand for a part that is not given.
      { type: :data_bar, data_bar: nil } => { type: :data_bar },
      { type: :data_bar, data_bar: false } => { type: :data_bar },
      { type: :color_scale, color_scale: false } => { type: :color_scale },
      { type: :icon_set, icon_set: false } => { type: :icon_set },
      # A value object is taken like the Hash of its keywords.
      { icon_set: Xlsxrb::Elements::IconSet.new(icon_style: :four_arrows, thresholds: four) } => { type: :icon_set, icon_set: { icon_style: :four_arrows, thresholds: four } },
      { data_bar: { thresholds: [Xlsxrb::Elements::ConditionalFormatThreshold.new(type: :min), { type: :max }] } } => { type: :data_bar, data_bar: { thresholds: [{ type: :min }, { type: :max }] } }
    }.each { |given, expected| assert_equal(expected, cf.call(**given), given.inspect) }
  end

  test "held_hyperlinks returns the links as a sheet holds them, each with its reference" do
    link = Xlsxrb::Elements::Hyperlink
    links = [
      { cell: "A1", url: "https://example.com", display: "d", tooltip: "t", location: "S!A1" },
      { cell: "B2", location: "S!B2" },
      { cell: "C3:D4", url: "https://example.net", other: 1 }
    ]
    assert_equal(
      [
        link.new(url: "https://example.com", display: "d", tooltip: "t", location: "S!A1", ref: "A1"),
        link.new(location: "S!B2", ref: "B2"), link.new(url: "https://example.net", ref: "C3:D4")
      ],
      Xlsxrb::DslHelpers.held_hyperlinks(links)
    )
    assert_equal([], Xlsxrb::DslHelpers.held_hyperlinks([]))
  end

  test "hyperlinks_by_ref returns the links that have a reference by it, the last one of a cell" do
    links = [%w[A1 u1], %w[B2:C3 u2], ["A1", "u3"], [nil, "u4"]].map { |ref, url| Xlsxrb::Elements::Hyperlink.new(ref: ref, url: url) }
    by_ref = Xlsxrb::DslHelpers.hyperlinks_by_ref(links)
    assert_equal([{ "A1" => links[2], "B2:C3" => links[1] }, true], [by_ref, by_ref.frozen?])
  end

  test "this_row_references writes each short reference to the row of a formula in the form a file holds" do
    expand = ->(formula) { Xlsxrb::DslHelpers.this_row_references(formula, "Sales") }
    {
      "[@Qty]*[@Price]" => "Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]",
      "[@[Unit Price]]+1" => "Sales[[#This Row],[Unit Price]]+1",
      "SUM([@[Q1]:[Q4]])" => "SUM(Sales[[#This Row],[Q1]:[Q4]])",
      "COUNTA([@])" => "COUNTA(Sales[#This Row])",
      "Other[@Qty]+Other_2.x[@[A b]]" => "Other[[#This Row],[Qty]]+Other_2.x[[#This Row],[A b]]",
      "\u8868[@\u6570\u91CF]*2" => "\u8868[[#This Row],[\u6570\u91CF]]*2",
      "\\t[@a]+_t[@a]" => "\\t[[#This Row],[a]]+_t[[#This Row],[a]]",
      "[@['[x']]]&[@a]" => "Sales[[#This Row],['[x']]]&Sales[[#This Row],[a]]",
      "[@[a]:['#b]]" => "Sales[[#This Row],[a]:['#b]]",
      "IF([@a]=\"[@a] \"\"q\"\" [@b]\",'It''s [@x]'!A1,[@b])" => "IF(Sales[[#This Row],[a]]=\"[@a] \"\"q\"\" [@b]\",'It''s [@x]'!A1,Sales[[#This Row],[b]])",
      "2*[@a]" => "2*Sales[[#This Row],[a]]",
      "1.5[@a]" => "1.5Sales[[#This Row],[a]]",
      "Sales[[#This Row],[Qty]]*Sales[Qty]+[Qty]+A1" => "Sales[[#This Row],[Qty]]*Sales[Qty]+[Qty]+A1",
      "[@a" => "[@a", "[@[a]" => "[@[a]", "[@[a]:[b]" => "[@[a]:[b]", "[@a]]" => "Sales[[#This Row],[a]]]", "\"[@a]" => "\"Sales[[#This Row],[a]]",
      "" => ""
    }.each { |formula, expected| assert_equal(expected, expand.call(formula), formula) }
    [nil, 5, :"[@a]"].each { |value| assert_same(value, expand.call(value)) }
    assert_equal("Sales[[#This Row],[a]]", expand.call(Class.new(String).new("[@a]")))
    formula = "A1+B1"
    assert_equal(formula, expand.call(formula))
  end

  test "formula_text removes one leading = from a String or a Symbol and writes a number and a flag as a formula has them" do
    text = ->(formula) { Xlsxrb::DslHelpers.formula_text(formula) }
    assert_equal("A1>5", text.call("=A1>5"))
    assert_equal("=A1", text.call("==A1"))
    assert_equal("A1=B1", text.call("A1=B1"))
    assert_equal(" =A1", text.call(" =A1"))
    assert_equal("", text.call("="))
    assert_equal("", text.call(""))
    given = "=A1"
    assert_equal("A1", text.call(given))
    assert_equal("=A1", given)
    assert_nil(text.call(nil))
    assert_equal(["5", "1.5", "TRUE", "FALSE"], [5, 1.5, true, false].map(&text))
    assert_equal("A1", text.call(:"=A1"))
  end

  test "formula_text and formula_string write a date and a time as the functions that give them" do
    helpers = Xlsxrb::DslHelpers
    time = Time.new(2024, 1, 31, 9, 30, 5.5, "+09:00")
    { Date.new(2024, 1, 31) => "DATE(2024,1,31)", Date.new(1900, 1, 1) => "DATE(1900,1,1)", Date.new(9999, 12, 31) => "DATE(9999,12,31)",
      time => "DATE(2024,1,31)+TIME(9,30,5)", DateTime.new(2024, 2, 1, 0, 0, 0) => "DATE(2024,2,1)+TIME(0,0,0)" }.each do |value, formula|
      assert_equal([formula, formula], [helpers.formula_text(value), helpers.formula_string(value)])
    end
    [Date.new(1899, 12, 31), Date.new(10_000, 1, 1), Time.new(1800, 1, 1)].each do |value|
      error = assert_raises(ArgumentError) { helpers.formula_text(value) }
      assert_equal("#{value} is outside the dates of a formula, 1900-01-01 to 9999-12-31", error.message)
    end
    # ActiveSupport::TimeWithZone is a Time only for is_a?.
    zoned = Object.new
    zoned.define_singleton_method(:is_a?) { |klass| klass == Time || super(klass) }
    { year: 2024, month: 1, day: 31, hour: 9, min: 30, sec: 0 }.each { |name, value| zoned.define_singleton_method(name) { value } }
    assert_equal("DATE(2024,1,31)+TIME(9,30,0)", helpers.formula_text(zoned))

    assert_equal(["A1", "=A1", "A1", "5", "", "1.5"], ["=A1", "==A1", :"=A1", 5, nil, 1.5].map { |value| helpers.formula_string(value) })
  end

  test "a date is an operand of a rule, a threshold, and the value of a defined name" do
    helpers = Xlsxrb::DslHelpers
    date = Date.new(2024, 1, 31)
    time = Time.utc(2024, 1, 31, 9, 30, 0)
    cf = ->(formulas) { helpers.normalize_conditional_format("A1", type: :expression, formulas: formulas).first[:formulas] }
    assert_equal(["DATE(2024,1,31)+TIME(9,30,0)"], cf.call(time))
    assert_equal(["DATE(2024,1,31)"], cf.call(date))
    assert_equal(["DATE(2024,1,31)", "5"], cf.call([date, 5]))
    assert_equal(%w[1 2], cf.call(1..2))
    assert_not_include(helpers.normalize_conditional_format("A1", type: :duplicate_values, formulas: nil).first, :formulas)

    dv = ->(type, value) { helpers.normalize_data_validation("A1", type: type, formula1: value, formula2: value).first.values_at(:formula1, :formula2) }
    assert_equal(["DATE(2024,1,31)+TIME(9,30,0)"] * 2, dv.call(:date, time))
    assert_equal(["TIME(9,30,0)"] * 2, dv.call(:time, time))
    assert_equal(["DATE(2024,1,31)"] * 2, dv.call(:time, date))
    assert_equal(%w[0.5 5], ["0.5", 5].map { |value| dv.call(:time, value).first })
    assert_match(/\Adata_validation formula1: takes a formula, a number, a date, or true or false, got #<struct/, rejection { dv.call(:time, Struct.new(:hour).new(5)) })

    assert_equal([{ type: :number, value: "DATE(2024,1,31)" }, { type: :number, value: "5" }, { type: :min }],
                 helpers.normalize_thresholds!([{ type: :number, value: date }, { type: :number, value: 5 }, { type: :min, value: nil }], "data_bar thresholds"))
    assert_equal("DATE(2024,1,31)", helpers.normalize_defined_name_value(date))
  end

  test "the formulas of a conditional format, a data validation, and a table column lose one leading =" do
    helpers = Xlsxrb::DslHelpers
    cf = ->(**opts) { helpers.normalize_conditional_format("A1:A9", **opts).first }
    assert_equal(["A1>5"], cf.call(type: :expression, formulas: "=A1>5")[:formulas])
    assert_equal(["1", "=10", "A1"], cf.call(type: :cell_is, formulas: ["=1", "==10", :"=A1"])[:formulas])
    assert_equal(%w[1 10], cf.call(type: :cell_is, formulas: [1, "10"])[:formulas])
    scale = cf.call(type: :color_scale, color_scale: { colors: %w[FF0000 00FF00], thresholds: [{ type: :formula, value: "=MIN(A1:A9)" }, { type: :number, value: 5 }] })
    assert_equal([{ type: :formula, value: "MIN(A1:A9)" }, { type: :number, value: "5" }], scale[:color_scale][:thresholds])
    assert_equal([{ type: :formula, value: "A1" }, { type: :max }], helpers.normalize_thresholds!([{ type: :formula, value: :"=A1" }, { type: :max, value: nil }], "data_bar thresholds"))

    dv = ->(**opts) { helpers.normalize_data_validation("A1", **opts).first.except(:show_error_message) }
    assert_equal({ type: :whole, formula1: "1", formula2: "=10", sqref: "A1" }, dv.call(type: :whole, formula1: "=1", formula2: "==10"))
    assert_equal({ type: :custom, formula1: "ISNUMBER(A1)", sqref: "A1" }, dv.call(type: :custom, formula1: "=ISNUMBER(A1)"))
    assert_equal({ type: :whole, formula1: "1", formula2: nil, sqref: "A1" }, dv.call(type: :whole, operator: :equal, formula1: 1, formula2: nil).except(:operator))
    assert_equal({ type: :list, formula1: '"=a,b"', sqref: "A1" }, dv.call(list: %w[=a b]))
    assert_equal({ type: :list, formula1: "$A$1:$A$3", sqref: "A1" }, dv.call(type: :list, formula1: "=$A$1:$A$3"))
    # The other options keep a leading =.
    assert_equal({ show_input_message: true, type: :custom, prompt: "=p", error: "=e", formula1: "1", sqref: "A1" }, dv.call(type: :custom, prompt: "=p", error: "=e", formula1: "=1"))

    column = ->(spec) { helpers.normalize_table_options("A1:B2", columns: [spec])[:columns].first }
    assert_equal({ name: "c", calculated_column_formula: "[@a]*2" }, column.call({ name: "c", formula: "=[@a]*2" }))
    assert_equal({ name: "c", calculated_column_formula: "=[@a]*2" }, column.call({ name: "c", calculated_column_formula: "==[@a]*2" }))
    assert_equal({ totals_row_function: :custom, name: "c", totals_row_formula: "SUM([c])" }, column.call({ name: "c", totals_row_formula: "=SUM([c])" }))
  end

  test "normalize_thresholds! raises for a threshold without a value, and for one with what is not written" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    held = ->(entry) { Xlsxrb::DslHelpers.normalize_thresholds!([entry], "icon_set thresholds").first }
    assert_equal({ type: :number, value: "3", greater_than_or_equal: false }, held.call({ "type" => :number, "value" => 3, "greater_than_or_equal" => false }))
    %i[min max].each { |type| assert_equal({ type: type }, held.call({ type: type })) }
    assert_equal({}, held.call({}))
    {
      { type: :percent } => "icon_set thresholds of type :percent has no value:",
      { type: :max, valu: 3 } => "keyword :valu for icon_set thresholds is not written to the file",
      { type: :max, greater_than_or_equal: 1 } => "icon_set thresholds greater_than_or_equal: takes true or false, got 1",
      { type: :number, val: 3 } => "unknown keyword: :val for icon_set thresholds; use :value",
      { type: :number, "gte" => 3 } => "unknown keyword: :gte for icon_set thresholds; use :greater_than_or_equal"
    }.each { |entry, message| assert_equal(message, rejection { held.call(entry) }) }
  end

  test "own_numbers keeps the numbers that are given and gives the free ones to the others" do
    {
      [] => [], [nil, nil] => [1, 2], [5, 3] => [5, 3], [nil, 1, nil] => [2, 1, 3], [2, 2, nil, 2] => [2, 1, 3, 4], [0, -1, 1] => [3, 2, 1], [nil, 9, nil] => [1, 9, 3], [nil, nil, 1, 2] => [3, 4, 1, 2],
      ["x", 1, 2.0, nil] => [2, 1, 3, 4]
    }.each { |given, numbers| assert_equal(numbers, Xlsxrb::DslHelpers.own_numbers(given), given.inspect) }
  end

  test "normalize_table_options converts names, columns, and totals rows without changing its input" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    helpers = Xlsxrb::DslHelpers
    column = ->(spec) { helpers.normalize_table_options("A1:B2", columns: spec)[:columns] }
    assert_equal("keyword :published for table is not written to the file", rejection { helpers.normalize_table_options("A1:B2", columns: [], "published" => true) })
    assert_equal({ ref: "A1:B2", columns: [], id: 3 }, helpers.normalize_table_options("A1:B2", columns: [], "id" => 3))
    assert_equal({ ref: "A1:B2", columns: [], id: 3, header_row_count: 0, style_info: { show_last_column: true } },
                 helpers.normalize_table_options("A1:B2", columns: [], id: 3, header_row_count: 0, style_info: { show_last_column: true }))
    assert_equal({ ref: "A1:B2", columns: [], id: 3, auto_filter: false, style_info: false }, helpers.normalize_table_options("A1:B2", columns: [], id: 3, auto_filter: false, style_info: false))
    assert_equal({ ref: "A1:B2", columns: ["a"] }, helpers.normalize_table_options("A1:B2", columns: :a))
    assert_equal(
      { ref: "A1:B2", columns: [], name: "n", display_name: "d", style_info: { name: :s } },
      helpers.normalize_table_options("A1:B2", columns: [], name: :n, display_name: :d, style_info: { name: :s })
    )
    given = { "name" => nil, formula: :"1+1", totals_row_formula: :"SUM(1)" }
    assert_equal(
      [{ name: "", calculated_column_formula: "1+1", totals_row_formula: "SUM(1)", totals_row_function: :custom }],
      column.call(given)
    )
    assert_equal({ "name" => nil, formula: :"1+1", totals_row_formula: :"SUM(1)" }, given)
    assert_equal([{ calculated_column_formula: "A" }], column.call({ calculated_column_formula: "A", formula: "A" }))
    assert_equal("a table column is given calculated_column_formula: :A and formula: \"B\", which name the same", rejection { column.call({ calculated_column_formula: :A, formula: "B" }) })
    assert_equal([{ calculated_column_formula: "B" }], column.call({ calculated_column_formula: nil, formula: :B }))
    assert_equal([{ calculated_column_formula: "B" }], column.call({ formula: "B" }))
    assert_equal([{ calculated_column_formula: "FALSE" }], column.call({ formula: false }))
    assert_equal([{ id: 1 }], column.call([{ formula: nil, id: 1 }]))
    assert_equal([{ calculated_column_formula: nil }], column.call({ calculated_column_formula: nil, formula: nil }))
    assert_equal([{ totals_row_formula: "A", totals_row_function: nil }], column.call({ totals_row_formula: "A", totals_row_function: nil }))
    assert_equal([{ totals_row_formula: nil, id: 1 }], column.call([{ totals_row_formula: nil, id: 1 }]))

    assert_equal({ ref: "A1", columns: ["a"] }, helpers.normalize_table_options("A1", columns: "a", totals_row_count: nil, comment: nil))
    assert_equal({ ref: "A1", columns: ["a"], totals_row_count: 1, totals_row_shown: true }, helpers.normalize_table_options("A1", columns: "a", totals_row_shown: true))
    assert_equal(0, helpers.normalize_table_options("A1", columns: "a", totals_row_shown: true, totals_row_count: 0)[:totals_row_count])
    assert_false(helpers.normalize_table_options("A1", columns: "a", totals_row_shown: false).key?(:totals_row_count))
    [0, 3].each do |count|
      assert_equal({ ref: "A1", columns: ["a"], totals_row_count: count }, helpers.normalize_table_options("A1", columns: "a", totals_row_count: count))
    end
    assert_raise(ArgumentError.new("unknown keyword: :totals_row for table; did you mean :totals_row_shown?")) { helpers.normalize_table_options("A1", columns: "a", totals_row: true) }

    assert_raise(ArgumentError.new("unknown keyword: :zzzzzz for table")) { helpers.normalize_table_options("A1", columns: "a", zzzzzz: 1) }
    assert_raise(ArgumentError.new("unknown keyword: :zzzzzz for table column")) { column.call({ zzzzzz: 1 }) }
    assert_raise(ArgumentError.new('Invalid table range: "zz!"')) { helpers.normalize_table_options("zz!", columns: "a") }
    error = assert_raise(ArgumentError) { column.call({ totals_row_function: "sum" }) }
    assert_match(/\AInvalid totals_row_function: "sum" /, error.message)
  end

  test "image_source_rect gives a rectangle that has a side, and nil otherwise" do
    helpers = Xlsxrb::DslHelpers
    rect = Xlsxrb::Elements::SourceRect.new(top: 0)
    assert_same(rect, helpers.image_source_rect(rect))
    assert_equal(Xlsxrb::Elements::SourceRect.new(left: 5, right: 0), helpers.image_source_rect({ left: 5, right: 0 }))
    assert_nil(helpers.image_source_rect(nil))
    assert_nil(helpers.image_source_rect({}))
    assert_nil(helpers.image_source_rect({ top: nil }))
    assert_nil(helpers.image_source_rect(Xlsxrb::Elements::SourceRect.new))
    error = assert_raise(ArgumentError) { helpers.image_source_rect({ l: 1 }) }
    assert_equal("unknown keyword: :l for Xlsxrb::Elements::SourceRect", error.message)
    error = assert_raise(ArgumentError) { helpers.image_source_rect([1]) }
    assert_equal("src_rect must be an Elements::SourceRect, a Hash, or nil (got [1])", error.message)
  end

  test "the DSL takes an index into the styles under its spelled-out name" do
    helpers = Xlsxrb::DslHelpers

    # Table columns: a Hash, each Hash of an Array, and nothing else.
    quiet = capture_warnings do
      assert_equal({ name: "a", data_differential_format_id: 1, header_row_differential_format_id: 2, totals_row_differential_format_id: 3 },
                   helpers.given_table_columns({ "name" => "a", "data_differential_format_id" => 1, header_row_differential_format_id: 2, totals_row_differential_format_id: 3 }))
      column = Xlsxrb::Elements::TableColumn.new(id: 3, name: "c")
      assert_equal(["a", :b, { name: "c", data_differential_format_id: 1 }, { id: 3, name: "c" }, nil], helpers.given_table_columns(["a", :b, { "name" => "c", data_differential_format_id: 1 }, column, nil]))
      assert_equal(["a", nil, [[{ data_differential_format_id: 1 }]]], [helpers.given_table_columns("a"), helpers.given_table_columns(nil), helpers.given_table_columns([[{ data_differential_format_id: 1 }]])])
    end
    assert_equal("", quiet)
    assert_raise(ArgumentError.new("unknown keyword: :data_dxf_id for table column; use :data_differential_format_id")) { helpers.given_table_columns({ "data_dxf_id" => 1 }) }
    assert_raise(ArgumentError.new("unknown keyword: :totals_row_dxf_id for t; use :totals_row_differential_format_id")) { helpers.given_table_columns([{ totals_row_dxf_id: 1 }], "t") }

    # Pivot data fields: each Hash of the list.
    assert_equal({ data_fields: [{ field: 0, number_format_id: 2 }, "Sales", 1], name: "P" },
                 helpers.reject_removed_pivot_keywords({ data_fields: [{ "field" => 0, "number_format_id" => 2 }, "Sales", 1], name: "P" }, "pivot_table"))
    assert_equal({ style_info: { name: "S" } }, helpers.reject_removed_pivot_keywords({ style_info: { "name" => "S" } }, "pivot_table"))
    { { style_info: { "show_col_stripes" => true } } => "unknown keyword: :show_col_stripes for pivot_table style_info; use :show_column_stripes",
      { fields: [{ items: [{ x: 1 }] }] } => "unknown keyword: :x for pivot_table fields items; use :index" }.each do |given, message|
      assert_raise(ArgumentError.new(message)) { helpers.reject_removed_pivot_keywords(given, "pivot_table") }
    end
    pivot = ->(field) { helpers.normalize_pivot_table_options("S!A1:B2", row_fields: [0], data_fields: [field])[:data_fields] }
    assert_equal("", capture_warnings { assert_equal([{ name: "Sum of Field2", field: 1, subtotal: :sum, number_format_id: 2 }], pivot.call({ field: 1, number_format_id: 2 })) })
    assert_raise(ArgumentError.new("unknown keyword: :num_fmt_id for pivot_table data_fields; use :number_format_id")) { pivot.call({ field: 1, num_fmt_id: 2 }) }
    # The fields that a workbook holds are resolved without a warning, and under the names it holds them.
    assert_equal("", capture_warnings { assert_equal(2, helpers.resolve_pivot_data_field({ field: 1, number_format_id: 2 }, nil)[:number_format_id]) })
    # A misspelled keyword is answered with the spelled-out name, in a data field and in a table column.
    assert_raise(ArgumentError.new("unknown keyword: :number_format for pivot_table data_fields; did you mean :number_format_id?")) { pivot.call({ field: 1, number_format: 2 }) }
    assert_raise(ArgumentError.new("unknown keyword: :data_differential_format for table column; did you mean :data_differential_format_id?")) { helpers.normalize_table_column({ name: "a", data_differential_format: 1 }) }
    assert_equal({ name: "a", data_differential_format_id: 1 }, helpers.normalize_table_column({ name: "a", data_differential_format_id: 1 }))

    # Conditions of a sort state.
    state = { ref: "A1", conditions: [{ ref: "A1", differential_format_id: 0 }] }
    assert_equal("", capture_warnings { assert_equal(state, helpers.sort_state_options(state)) })
  end

  test "sort_state_options gives the options as a file holds them" do
    helpers = Xlsxrb::DslHelpers
    given = { ref: "A1:B9", column_sort: false, case_sensitive: nil, sort_method: :stroke,
              conditions: [{ ref: "A1:A9", descending: false }, { ref: "B1:B9", descending: true, icon_set: :three_arrows }, { ref: "A1:A9", descending: nil }] }
    copy = Marshal.load(Marshal.dump(given))
    assert_equal({ ref: "A1:B9", sort_method: :stroke, conditions: [{ ref: "A1:A9" }, { ref: "B1:B9", descending: true, icon_set: :three_arrows }, { ref: "A1:A9" }] },
                 helpers.sort_state_options(given))
    assert_equal(copy, given)
    assert_equal({ ref: "A1:B9", column_sort: true, case_sensitive: true, conditions: [{ ref: "A1", descending: true }] },
                 helpers.sort_state_options({ ref: "a1:b9", column_sort: true, case_sensitive: true, conditions: [Xlsxrb::Elements::SortCondition.new(ref: "A1", descending: true)] }))
    # A key that is not a flag keeps a value that is off, and a state without conditions gets none.
    assert_equal({ ref: "A1", sort_method: false, conditions: [] }, helpers.sort_state_options({ ref: "A1", sort_method: false }))
    [[], nil].each { |none| assert_equal({ ref: "A1", conditions: [] }, helpers.sort_state_options({ ref: "A1", conditions: none })) }
    [{}, { ref: nil }].each do |without|
      assert_raise(ArgumentError.new("sort_state has no ref:, the range that is sorted, and Excel does not open a file without it")) { helpers.sort_state_options({ **without, sort_method: :stroke }) }
    end

    error = assert_raise(ArgumentError) { helpers.sort_state_options({ conditions: [{ col_id: 0 }] }) }
    assert_equal("unknown keyword: :col_id for Xlsxrb::Elements::SortCondition; did you mean :icon_id?", error.message)
    error = assert_raise(ArgumentError) { helpers.sort_state_options({ conditions: "A1" }) }
    assert_equal('conditions must be an Array or nil (got "A1")', error.message)
    error = assert_raise(ArgumentError) { helpers.sort_state_options({ conditions: ["A1"] }) }
    assert_equal('conditions must hold Elements::SortCondition or Hash values (got "A1")', error.message)
  end

  test "reference validators name their context and skip missing references" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    helpers = Xlsxrb::DslHelpers
    text = Class.new(String)
    record = Struct.new(:ref, :sqref)
    assert_equal("B2", helpers.validate_cell_ref!(text.new("B2"), context: "x"))
    assert_equal("B2:C3", helpers.validate_cell_range!(text.new("B2:C3"), context: "x"))
    assert_equal("B2 C3:D4", helpers.validate_sqref!(text.new("B2 C3:D4"), context: "x"))
    [nil, 1, :A1, "", "A", "A0", "XFE1", "A1048577", "A1:B2"].each do |ref|
      assert_raise(ArgumentError.new("Invalid x cell reference: #{ref.inspect}")) { helpers.validate_cell_ref!(ref, context: "x") }
    end
    [nil, 1, :A1, "", "A1:", ":A1", "A1:B2:C3", "A1:XFE1", "A1:A1048577", "A:B"].each do |range|
      assert_raise(ArgumentError.new("Invalid x range: #{range.inspect}")) { helpers.validate_cell_range!(range, context: "x") }
    end
    [nil, 1, "", " "].each do |sqref|
      assert_raise(ArgumentError.new("Invalid x sqref: #{sqref.inspect}")) { helpers.validate_sqref!(sqref, context: "x") }
    end
    assert_raise(ArgumentError.new('Invalid x range: "zz!"')) { helpers.validate_sqref!("A1 zz!", context: "x") }

    [["", nil, "hyperlink url must be a non-empty String"], ["u", "", "hyperlink location must be a non-empty String"], [nil, nil, "hyperlink requires url or location:"]].each do |url, location, message|
      assert_raise(ArgumentError.new(message)) { helpers.validate_hyperlink_target!(url, location) }
    end
    [["u", nil], [nil, "l"], %w[u l]].each { |url, location| assert_nil(helpers.validate_hyperlink_target!(url, location)) }

    { "A1" => "A1", :"Data!A1:B2" => "Data!A1:B2", "'It''s!'!$a$1:$B$2" => "'It''s!'!A1:B2", text.new("Data!A1") => "Data!A1" }.each do |ref, held|
      assert_equal(held, helpers.pivot_source_ref!(ref))
    end
    [nil, 1, "!A1", "Data!", "!"].each do |ref|
      assert_raise(ArgumentError.new("Invalid pivot_table source_ref: #{ref.inspect}")) { helpers.pivot_source_ref!(ref) }
    end
    { "zz!!zz" => "zz", "Data!$A" => "$A", "$A" => "$A" }.each do |ref, range|
      assert_raise(ArgumentError.new("Invalid pivot_table source_ref range: #{range.inspect}")) { helpers.pivot_source_ref!(ref) }
    end

    [nil, "A1", { ref: "zz" }].each { |entries| assert_nothing_raised { helpers.validate_sort_state_refs!(nil, entries) } }
    helpers.validate_sort_state_refs!("A1:B2", [{ ref: "A1" }, {}, record.new(nil), record.new("B1"), 5])
    assert_raise(ArgumentError.new('Invalid sort_state range: "zz"')) { helpers.validate_sort_state_refs!("zz", nil) }
    [{ ref: "zz" }, record.new("zz")].each do |entry|
      assert_raise(ArgumentError.new('Invalid sort_state condition range: "zz"')) { helpers.validate_sort_state_refs!(nil, [{ ref: "A1" }, entry]) }
    end
    helpers.validate_sparkline_refs!([{ sqref: "A1" }, {}, record.new(nil, "B1"), 5])
    [{ sqref: "" }, record.new(nil, "")].each do |entry|
      assert_raise(ArgumentError.new('Invalid sparkline_group sqref: ""')) { helpers.validate_sparkline_refs!([{}, entry]) }
    end
  end

  test "cell_ref!, range_ref!, sqref!, and print_area! return a reference as a file holds it" do
    helpers = Xlsxrb::DslHelpers
    ["B2", "b2", "$B$2", "$b2", "B$2", :B2, :b2].each do |ref|
      assert_equal(["B2"] * 4, [helpers.cell_ref!(ref, context: "x"), helpers.range_ref!(ref, context: "x"), helpers.sqref!(ref, context: "x"), helpers.print_area!(ref)])
    end
    assert_equal(%w[A1 XFD1048576], ["$a$1", "xfd1048576"].map { |ref| helpers.cell_ref!(ref, context: "x") })
    ["A1:C3", "a1:c3", "$A$1:$C$3", :"A1:C3"].each do |ref|
      assert_equal(["A1:C3"] * 3, [helpers.range_ref!(ref, context: "x"), helpers.sqref!(ref, context: "x"), helpers.print_area!(ref)])
    end
    assert_equal(["C3:A1", "A1:A1"], ["c3:a1", "A1:$A$1"].map { |ref| helpers.range_ref!(ref, context: "x") })
    assert_equal("A1:B2 D4", helpers.sqref!("  $A$1:b2\n d4 ", context: "x"))
    assert_equal("A1:B2,D4", helpers.print_area!(" $A$1:b2 , d4 "))

    [nil, 5, "", " A1", "A0", "XFE1", "A1048577", "A1:B2", "A", "1", "$A$", "S!A1", "A1 B2"].each do |ref|
      assert_raise(ArgumentError.new("Invalid x cell reference: #{ref.inspect}")) { helpers.cell_ref!(ref, context: "x") }
    end
    [nil, 5, "", " A1", "A1:", ":A1", "A1:B2:C3", "A1:XFE1", "XFE1:A1", ["A1"]].each do |ref|
      assert_raise(ArgumentError.new("Invalid x range: #{ref.inspect}")) { helpers.range_ref!(ref, context: "x") }
    end
    [nil, 5, "", " "].each { |ref| assert_raise(ArgumentError.new("Invalid x sqref: #{ref.inspect}")) { helpers.sqref!(ref, context: "x") } }
    assert_raise(ArgumentError.new('Invalid x range: "zz"')) { helpers.sqref!("A1 zz", context: "x") }
    [nil, 5, ""].each { |ref| assert_raise(ArgumentError.new("Invalid print_area range: #{ref.inspect}")) { helpers.print_area!(ref) } }
    ["A1,", ",A1", "A1,,B2"].each { |ref| assert_raise(ArgumentError.new('Invalid print_area range: ""')) { helpers.print_area!(ref) } }
  end

  test "selection_refs, sparkline_entries, and with_references read the references of an entry" do
    helpers = Xlsxrb::DslHelpers
    assert_equal([nil, nil], helpers.selection_refs(nil, nil))
    { ["$b$2", nil] => %w[B2 B2], ["b2:c3", nil] => %w[B2 B2:C3], ["b12 c3:d4", nil] => ["B12", "B12 C3:D4"], [:B2, "a1:c3"] => %w[B2 A1:C3], [nil, "a1"] => [nil, "A1"] }.each do |given, held|
      assert_equal(held, helpers.selection_refs(*given))
    end
    assert_raise(ArgumentError.new('Invalid selection active_cell cell reference: "A1:B2"')) { helpers.selection_refs("A1:B2", "A1") }
    assert_raise(ArgumentError.new('Invalid selection range: "zz"')) { helpers.selection_refs("zz", nil) }
    assert_raise(ArgumentError.new('Invalid selection sqref: ""')) { helpers.selection_refs(nil, "") }
    { { active_cell: "a1", sqref: "$a$1:b2" } => { active_cell: "A1", sqref: "A1:B2" }, { sqref: :b2 } => { sqref: "B2" }, { active_cell: :b2 } => { active_cell: "B2" } }.each do |given, held|
      assert_equal(held, helpers.selection_attributes(given))
    end

    sparkline = Xlsxrb::Elements::Sparkline
    entries = [{ sqref: "$a$1", formula: "f" }, { formula: "f" }, sparkline.new(sqref: "b2", formula: "f"), sparkline.new(formula: "f"), "$c$3", :d4, "zz"]
    assert_equal([{ sqref: "A1", formula: "f" }, { formula: "f" }, sparkline.new(sqref: "B2", formula: "f"), sparkline.new(formula: "f"), { sqref: "C3" }, { sqref: "D4" }, { sqref: "zz" }], helpers.sparkline_entries(entries))
    assert_equal("$a$1", entries.first[:sqref])
    assert_nil(helpers.sparkline_entries(nil))
    ["A1", { sqref: "zz" }, [5], [{ sqref: "A1" }, nil]].each do |value|
      assert_raise(ArgumentError.new("sparkline_group sparklines: takes an Array of Hashes of formula: and sqref:, got #{value.inspect}")) { helpers.sparkline_entries(value) }
    end
    assert_raise(ArgumentError.new('Invalid sparkline_group range: "zz"')) { helpers.sparkline_entries([{ sqref: "zz" }]) }

    assert_equal({ ref: "A1:B2", conditions: [{ ref: "A1:A2", descending: true }] },
                 helpers.sort_state_options({ ref: "$a$1:$b$2", conditions: [{ ref: :"a1:a2", descending: true }] }))
    assert_raise(ArgumentError.new('Invalid sort_state range: "zz"')) { helpers.sort_state_options({ ref: "zz" }) }
    assert_raise(ArgumentError.new('Invalid sort_state condition range: "zz"')) { helpers.sort_state_options({ conditions: [{ ref: "zz" }] }) }
  end

  test "a value that is given and not written raises" do
    helpers = Xlsxrb::DslHelpers
    comma = ->(item) { "The item #{item} of a data validation list has a comma, at which Excel splits it into more items; write the items to cells and give their range as formula1:" }
    dv = ->(**opts) { rejection { helpers.normalize_data_validation("A1", **opts) } }
    assert_equal(comma.call('"a,b"'), dv.call(list: ["x", "a,b", "c,d"]))
    assert_equal(comma.call(':"a,b"'), dv.call(list: [1, :"a,b"]))
    assert_equal("list: of a data validation is not written next to formula1:; give one of them", dv.call(list: %w[a b], formula1: "S!$A$1"))
    assert_equal("list: of a data validation takes an Array of the items, and \"a\" is not written", dv.call(list: "a", type: :custom, formula1: "1"))
    assert_equal([nil, nil], [dv.call(list: ["a", 1, nil]), dv.call(type: :custom, list: nil, formula1: "1")])

    [[:row_break, -1], [:row_break, 5], [:column_break, 6]].each do |name, index|
      assert_equal("#{name}(#{index}) is outside a worksheet and gives no page break", rejection { helpers.check_break(name, index, 5) })
    end
    [0, 4].each { |index| assert_nil(helpers.check_break(:row_break, index, 5)) }
    ["9", nil, 9.0].each { |index| assert_equal("row_break: takes a 0-based index, got #{index.inspect}", rejection { helpers.check_break(:row_break, index, 5) }) }

    assert_equal("The comment on A1 has no text", rejection { helpers.check_comment_text("The comment on A1", nil) })
    ["", "a", false].each { |text| assert_nil(helpers.check_comment_text("x", text)) }

    none = "ignored_error on A1 names no error to ignore, such as number_stored_as_text: true"
    assert_equal([none, none], [{}, { formula: false, evaluation_error: nil }].map { |flags| rejection { helpers.check_ignored_error("A1", flags) } })
    assert_nil(helpers.check_ignored_error("A1", { formula: false, evaluation_error: true }))

    sparkline = Xlsxrb::Elements::Sparkline
    [{ sqref: "A1" }, { sqref: "A1", formula: "" }, { sqref: "A1", formula: nil }, sparkline.new(sqref: "A1")].each do |entry|
      assert_equal("The sparkline on A1 has no data range; give it as formula:", rejection { helpers.check_sparkline_parts([entry]) })
    end
    whole = { sqref: "A1", formula: "S!A1:B1" }
    [{ formula: "S!A1:B1" }, { sqref: "", formula: "S!A1:B1" }, sparkline.new(formula: "S!A1:B1")].each do |entry|
      assert_equal("The sparkline of \"S!A1:B1\" has no cell; give it as sqref:", rejection { helpers.check_sparkline_parts([whole, entry]) })
    end
    [nil, [], [whole, sparkline.new(**whole)]].each { |entries| assert_nil(rejection { helpers.check_sparkline_parts(entries) }) }
  end

  test "a sparkline has two names of parts, and raises for the others" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    parts = ->(entry) { Xlsxrb::DslHelpers.sparkline_entries([entry]).first }
    whole = { sqref: "C1", formula: "S!A1:B1" }
    assert_equal(whole, parts.call(whole))
    assert_equal(whole, parts.call({ "sqref" => :c1, "formula" => :"=S!A1:B1" }))
    assert_equal({}, parts.call({ sqref: nil, formula: nil }))
    { data_ref: :formula, f: :formula, "data" => :formula, location_ref: :sqref, location: :sqref }.each do |old, name|
      message = "unknown keyword: :#{old} for a sparkline; use #{name.inspect}"
      [{ **whole.except(name), old => "C1" }, { **whole, old => nil }].each { |entry| assert_raise(ArgumentError.new(message)) { parts.call(entry) } }
    end
    { cell: ":sqref", ref: ":sqref", range: ":formula", source: ":formula", values: ":formula" }.each do |key, name|
      assert_equal("keyword #{key.inspect} for a sparkline is not written to the file; use #{name}", rejection { parts.call({ **whole, key => 1 }) })
    end
    assert_equal("keyword :zz for a sparkline is not written to the file", rejection { parts.call({ **whole, zz: 1 }) })
    assert_equal('a sparkline formula: takes the range of the data, such as "Sheet1!A1:E1", got 5', rejection { parts.call({ sqref: "C1", formula: 5 }) })
  end

  test "a font without a text after it raises" do
    [[["a", { bold: true }, "b", { size: 9 }], { size: 9 }], [[{ txt: "a" }], { txt: "a" }]].each do |given, font|
      assert_equal("The font #{font.inspect} of a rich text has no text after it and is not written", rejection { Xlsxrb.rich_text(*given) })
    end
    assert_equal("ab", Xlsxrb.rich_text("a", { bold: true }, "b").to_s)
  end

  test "a second link of a cell, style of a name, and custom property of a name raise and leave the first" do
    helpers = Xlsxrb::DslHelpers
    links = []
    cells = {}
    first = { cell: "A1", url: "a" }
    other = { cell: "B1", url: "b" }
    [first, other].each { |link| assert_same(links, helpers.add_hyperlink(links, cells, link)) }
    assert_equal("A second hyperlink is given on A1; a cell has one", rejection { helpers.add_hyperlink(links, cells, { cell: "A1", url: "c" }) })
    assert_equal([[first, other], { "A1" => true, "B1" => true }], [links, cells])

    bold, same, italic = [{ bold: true }, { bold: true }, { italic: true }].map { |opts| Xlsxrb::StyleBuilder.new("x").tap { |style| style.font(**opts) } }
    [nil, same].each { |held| assert_nil(helpers.check_replaced_style("x", held, bold)) }
    assert_equal("A second style named \"x\" has another format; give it a name of its own", rejection { helpers.check_replaced_style("x", bold, italic) })
    assert_equal("The cell_style \"a\" has the name of \"A\", as Excel ignores the case of a name; give it a name of its own", rejection { helpers.check_cell_style_name(%w[b A], "a") })
    [[%w[b], "a"], [%w[a], "a"], [%w[NORMAL], "Normal"]].each { |names, name| assert_nil(helpers.check_cell_style_name(names, name)) }

    property = ->(name, value) { Xlsxrb::Elements::CustomProperty.new(name: name, value: value) }
    given = [property.call("a", "1"), property.call("b", "2")]
    held = {}
    given.each { |prop| helpers.add_custom_property(held, prop) }
    assert_equal("A second custom property is named \"a\"; a workbook has one of a name", rejection { helpers.add_custom_property(held, property.call("a", "3")) })
    assert_equal(%w[a b].zip(given).to_h, held)
  end

  test "normalize_merge_range names the range it rejects" do
    helpers = Xlsxrb::DslHelpers
    ["A1:B2:C3", "B2:A1", "XFE1", "ABCD1", "A1:ABCD1", "-A1", "1A", "A1\n", "$A$", "A1:", ""].each do |range|
      assert_raise(ArgumentError.new("Invalid merge range format: '#{range}'. Expected format like 'A1:B2'.")) { helpers.normalize_merge_range(range) }
    end
    { "a1:b2" => "A1:B2", "A1:XFD1048576" => "A1:XFD1048576", "ab12:ab13" => "AB12:AB13" }.each do |range, held|
      assert_equal(held, helpers.normalize_merge_range(range))
    end
    ["$A$1", "ab12:AB12"].each { |range| assert_raise(ArgumentError.new("merge(#{range.inspect}) merges a cell with no other")) { helpers.normalize_merge_range(range) } }
  end

  test "table and defined names must be words that are not cell references" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    helpers = Xlsxrb::DslHelpers
    ["Sales", "ABCD1", "XFE1", "A1048577", "A", "S1x", Class.new(String).new("Sales")].each { |name| assert_same(name, helpers.validate_table_name!(name)) }
    {
      nil => "must be a non-empty String (got nil)", "" => 'must be a non-empty String (got "")', :Sales => "must be a non-empty String (got :Sales)",
      "1st" => '"1st" must not start with a digit', "a b" => '"a b" must not contain whitespace', "a\n1" => '"a\n1" must not contain whitespace',
      "XFD1048576" => '"XFD1048576" must not resemble a cell reference', "a1" => '"a1" must not resemble a cell reference',
      "R1" => '"R1" must not resemble a cell reference', "C16384" => '"C16384" must not resemble a cell reference'
    }.each { |name, reason| assert_raise(ArgumentError.new("display name #{reason}")) { helpers.validate_table_name!(name, context: "display name") } }
    assert_raise(ArgumentError.new('table name "1st" must not start with a digit')) { helpers.validate_table_name!("1st") }
    # Excel opens a workbook whose defined name is an A1 cell reference, also one that starts as an R1C1 reference does.
    ["Rate", "A1", "x\u3042", "R1", "c16384", "RC1", "R1048576", Class.new(String).new("Rate")].each { |name| assert_same(name, helpers.validate_defined_name!(name)) }
    {
      nil => "must be a non-empty String (got nil)", "" => 'must be a non-empty String (got "")', :Rate => "must be a non-empty String (got :Rate)",
      "1st" => '"1st" must not start with a digit', "a b" => '"a b" must not contain whitespace'
    }.each { |name, reason| assert_raise(ArgumentError.new("defined name #{reason}")) { helpers.validate_defined_name!(name) } }
  end

  test "table and defined names follow the rules Excel applies when it opens a workbook" do
    helpers = Xlsxrb::DslHelpers
    validators = { "table name" => helpers.method(:validate_table_name!), "defined name" => helpers.method(:validate_defined_name!) }
    emoji = "\u{1F600}" # two UTF-16 code units
    accepted = [
      "a.b", "_x", "\\x", "\\", "_", "a?", "a.", "a\\b", "a?b", "\u58F2\u4E0A", "a\u00E9", "a\u0080b", "truex", "xtrue", "Rx", "RCx", "RC_", "RR", "CC", "CR", "R_", "C.x", "Rate", "Cost",
      "xR1C1", "R0C", "R0C1", "C0x", "RC0", "RC0x", "RC16385x", "R1048577C", "C16385x", "R1.", "R12.x", "C1.x", "RC1.x", "R1.5", "n" * 255, "#{emoji * 127}n"
    ]
    rejected = {
      "?a" => 'must not start with "?"', ".a" => 'must not start with "."', "a-b+c" => 'must not contain "-"', "a\u0001b" => 'must not contain "\u0001"',
      "a\u007Fb" => 'must not contain "\u007F"', "true" => "is reserved by Excel", "TRUE" => "is reserved by Excel", "False" => "is reserved by Excel",
      "R" => "is reserved by Excel", "c" => "is reserved by Excel", "rC" => "is reserved by Excel",
      "R1C1" => 'must not start with "R1", which Excel reads as a row or a column', "r1c1" => 'must not start with "r1", which Excel reads as a row or a column',
      "R2D2" => 'must not start with "R2", which Excel reads as a row or a column', "C1x" => 'must not start with "C1", which Excel reads as a row or a column',
      "R01C01" => 'must not start with "R01", which Excel reads as a row or a column', "R1048576C" => 'must not start with "R1048576", which Excel reads as a row or a column',
      "c16384x" => 'must not start with "c16384", which Excel reads as a row or a column', "R16385x" => 'must not start with "R16385", which Excel reads as a row or a column',
      "R1C16385" => 'must not start with "R1", which Excel reads as a row or a column', "C1R1" => 'must not start with "C1", which Excel reads as a row or a column',
      "RC1x" => 'must not start with "RC1", which Excel reads as a row or a column', "R1_" => 'must not start with "R1", which Excel reads as a row or a column',
      "R12?x" => 'must not start with "R12", which Excel reads as a row or a column', "R1\u00E9" => 'must not start with "R1", which Excel reads as a row or a column',
      "R1C1.x" => 'must not start with "R1", which Excel reads as a row or a column', "rc16384_" => 'must not start with "rc16384", which Excel reads as a row or a column'
    }
    "-!+,/():@\#$%&*=<>[]{}'\";~^|`".each_char { |char| rejected["a#{char}b"] = "must not contain #{char.inspect}" }
    validators.each do |context, validator|
      accepted.each { |name| assert_same(name, validator.call(name)) }
      rejected.each { |name, reason| assert_raise(ArgumentError.new("#{context} #{name.inspect} #{reason}")) { validator.call(name) } }
      ["n" * 256, emoji * 128].each do |name|
        assert_raise(ArgumentError.new("#{context} must be at most 255 characters, counted in UTF-16 code units (got 256)")) { validator.call(name) }
      end
    end
    assert_raise(ArgumentError.new('display name "R2D2" must not start with "R2", which Excel reads as a row or a column')) { helpers.validate_table_name!("R2D2", context: "display name") }
  end

  test "resolve_defined_name_scope explains the scopes it rejects" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    helpers = Xlsxrb::DslHelpers
    assert_nil(helpers.resolve_defined_name_scope(nil, current_sheet: "S"))
    assert_nil(helpers.resolve_defined_name_scope(:workbook, current_sheet: "S"))
    assert_equal("S", helpers.resolve_defined_name_scope(Class.new(String).new("S")))
    [0, 3].each { |index| assert_equal(index, helpers.resolve_defined_name_scope(index, current_sheet: "S")) }
    assert_raise(ArgumentError.new("scope: :sheet is only valid on a worksheet; pass a sheet name String or :workbook")) { helpers.resolve_defined_name_scope(:sheet) }
    ["", :other, -1, 1.5].each do |scope|
      assert_raise(ArgumentError.new("Invalid defined_name scope: #{scope.inspect} (expected :workbook, :sheet, a sheet name String, or the index of a sheet)")) { helpers.resolve_defined_name_scope(scope) }
    end
  end

  test "pivot options validate their references and resolve every field" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    helpers = Xlsxrb::DslHelpers
    pivot = ->(source = "A1:B2", **opts) { helpers.normalize_pivot_table_options(source, row_fields: [0], data_fields: [1], **opts) }
    base = {
      source_ref: "A1:B2", row_fields: [0], data_fields: [{ field: 1, name: "Sum of Field2", subtotal: :sum }], column_fields: [],
      destination: nil, name: nil, field_names: nil, items: nil
    }
    assert_equal(base, pivot.call)
    assert_equal([base.merge(destination: "G3", name: "P", items: { 0 => [1] }), base], [pivot.call(destination: "$g$3", name: "P", items: { 0 => [1] }), pivot.call(destination: nil)])
    assert_raise(ArgumentError.new('Invalid pivot_table destination range: "zz"')) { pivot.call(destination: "zz") }
    assert_raise(ArgumentError.new("Invalid pivot_table source_ref: nil")) { pivot.call(nil) }
    assert_raise(ArgumentError.new("unknown keyword: :zzzzzz for pivot_table")) { pivot.call(zzzzzz: 1) }

    names = %w[Region Sales]
    assert_equal(1, helpers.resolve_pivot_field(:Sales, names))
    assert_equal(7, helpers.resolve_pivot_field(7, names))
    assert_raise(ArgumentError.new('pivot table field "Sales" is a name; pass field_names: to resolve it')) { helpers.resolve_pivot_field("Sales", nil) }
    assert_raise(ArgumentError.new('pivot table field :Other is not in field_names ["Region", "Sales"]')) { helpers.resolve_pivot_field(:Other, names) }
    data = ->(field, given = names) { helpers.resolve_pivot_data_field(field, given) }
    assert_equal({ field: 1, name: "Sum of Sales", subtotal: :sum }, data.call({ "field" => "Sales", subtotal: nil, name: nil }))
    assert_equal({ field: 0, name: "CountNums of Region", subtotal: :count_numbers, base_item: 1 }, data.call({ field: 0, subtotal: :count_numbers, base_item: 1 }))
    assert_equal({ field: 0, name: "Mine", subtotal: :sum }, data.call({ field: 0, name: "Mine" }, nil))
    assert_raise(ArgumentError.new('pivot table data field {name: "x"} needs field:')) { data.call({ name: "x" }) }
    assert_raise(ArgumentError.new("unknown keyword: :fld for pivot_table data_fields; use :field")) { data.call({ fld: 1 }) }
    assert_raise(ArgumentError.new("unknown keyword: :num_fmt_id for pivot_table data_fields; use :number_format_id")) { data.call({ num_fmt_id: 1 }) }
    assert_equal([{ name: "n", field: 1, subtotal: :max, base_field: 0 }] * 2,
                 [{ field: "Sales", name: "n", subtotal: :max, base_field: "Region" }, Xlsxrb::Elements::PivotDataField.new(field: 1, name: "n", subtotal: :max, base_field: 0)].map(&data))
    assert_raise(ArgumentError.new('pivot table field "Other" is not in field_names ["Region", "Sales"]')) { data.call({ field: 0, base_field: "Other" }) }
  end

  test "pivot options take the parts of a pivot table as value objects and as Hashes" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    helpers = Xlsxrb::DslHelpers
    elements = Xlsxrb::Elements
    pivot = ->(source = "S!A1:B2", **opts) { helpers.normalize_pivot_table_options(source, row_fields: [0], data_fields: [1], **opts) }
    fields = [{ sort_type: :ascending, items: [{ index: 0 }] }, {}]
    cache = { source_sheet: "S", source_ref: "A1:B2", fields: [{ name: "a", number_format_id: 1 }, { name: "b", number_format_id: 0 }], records: [[1, 2]] }
    held = pivot.call(cache: cache, fields: fields, page_fields: ["b"])
    assert_equal([cache, fields, [{ field: 1 }], %w[a b]], held.values_at(:cache, :fields, :page_fields, :field_names))
    parts = pivot.call(nil, cache: elements::PivotCache.new(**cache), fields: fields.map { |field| elements::PivotField.new(**field, show_all: true) }, page_fields: [elements::PivotPageField.new(field: 1)])
    assert_equal(["S!A1:B2", cache, [{ field: 1 }]], parts.values_at(:source_ref, :cache, :page_fields))
    assert_equal([{ show_all: true, sort_type: :ascending, items: [{ index: 0 }] }, { show_all: true }], parts.fetch(:fields))
    assert_equal([true, true], %i[cache fields].map { |key| pivot.call(key => nil).fetch(key).nil? })
    assert_equal([false, []], [pivot.call(page_fields: nil).key?(:page_fields), pivot.call(page_fields: []).fetch(:page_fields)])
    assert_equal("S!A1:B2", pivot.call(nil, source_ref: "S!A1:B2").fetch(:source_ref))
    assert_false(pivot.call(source_ref: "S!A1:B2").equal?(pivot.call))
    assert_equal([[nil, "T"], [nil, nil]], [pivot.call(nil, source_name: "T").values_at(:source_ref, :source_name), pivot.call(nil, cache: { source_name: "T" }).values_at(:source_ref, :source_name)])
    assert_equal([%w[x y], %w[p q]], [pivot.call(field_names: %w[x y]) { flunk }, helpers.normalize_pivot_table_options("S!A1:B2", row_fields: [0], data_fields: [1]) { |*| %w[p q] }].map { |given| given.fetch(:field_names) })
    utf16 = "a".encode("UTF-16LE")
    assert_equal([%w[a b], [Encoding::UTF_8, Encoding::US_ASCII]], pivot.call(field_names: [utf16, :b]).fetch(:field_names).then { |names| [names, names.map(&:encoding)] })
    page = +"b"
    held = pivot.call(field_names: %w[a b], name: page, items: { 0 => [page] }, page_fields: [{ field: 1, name: page }])
    page << "x"
    assert_equal(["b", { 0 => ["b"] }, [{ field: 1, name: "b" }]], held.values_at(:name, :items, :page_fields))
    {
      { cache: { source_type: :external } } => "pivot_table cache source_type: takes :worksheet, got :external",
      { cache: { source_ref: 5 } } => "pivot_table cache source_ref: takes a String, got 5",
      { cache: { fields: 5 } } => "pivot_table cache fields: takes an Array of Hashes, got 5",
      { cache: { fields: [{ axis: 1 }] } } => "unknown keyword: :axis for pivot_table cache fields",
      { fields: 5 } => "pivot_table fields: takes an Array of Hashes, got 5",
      { fields: [{}] } => "pivot_table fields: takes a Hash for each of the 2 fields of the source, got [{}]",
      { field_names: "ab" } => 'pivot_table field_names: takes an Array of names, got "ab"',
      { column_fields: 5 } => "pivot_table column_fields: takes an Array of fields, got 5",
      { page_fields: 5 } => "pivot_table page_fields: takes an Array of fields, got 5",
      { page_fields: [{ field: 0, item: -1 }] } => "pivot_table page_fields item: takes an Integer in 0..4294967295, got -1",
      { page_fields: [{ item: 1 }] } => "pivot table page field {item: 1} needs field:",
      { style_info: { name: 5 } } => "pivot_table style_info name: takes a String or a Symbol, got 5",
      { style_info: { show_col_headers: true } } => "unknown keyword: :show_col_headers for pivot_table style_info; use :show_column_headers"
    }.each { |options, message| assert_equal(message, rejection { pivot.call(**options) }) }
    assert_equal([{ axis: :row }, {}], pivot.call(fields: [{ "axis" => :row }, {}]).fetch(:fields))
    assert_equal("unknown keyword: :bogus for pivot_table fields", rejection { pivot.call(fields: [{ bogus: 1 }, {}]) })
    assert_equal(["Invalid pivot_table source_ref: nil"] * 2, [{ source_name: nil }, { cache: { source_name: nil } }].map { |options| rejection { pivot.call(nil, **options) } })
    list = Class.new(Array)[5, Class.new(String).new(utf16)]
    assert_equal([5, Encoding::UTF_8], pivot.call(field_names: list).fetch(:field_names).then { |names| [names[0], names[1].encoding] })
    source = +"T"
    held = pivot.call(nil, source_name: source)
    source << "x"
    assert_equal("T", held.fetch(:source_name))
    assert_equal({ source_type: :worksheet }, helpers.pivot_cache({ source_type: :worksheet }))
    assert_equal({ fields: nil }, helpers.pivot_cache({ fields: nil }))
    assert_equal({ fields: [] }, helpers.pivot_cache({ fields: [] }))
    assert_equal("unknown keyword: :show_col_stripes for pivot_table style_info; use :show_column_stripes", rejection { helpers.normalize_pivot_table_style({ show_col_stripes: true }) })
  end

  test "pivot options take the spelled-out names and reject the shortened ones" do
    omit "Passes names the signatures do not have, which RBS runtime checks reject first" if defined?(RBS::Test)

    helpers = Xlsxrb::DslHelpers
    pivot = ->(**opts) { helpers.normalize_pivot_table_options("A1:C2", row_fields: [0], data_fields: [2], field_names: %w[a b c], **opts) }
    given = { column_grand_totals: false, first_data_column: 2, column_page_count: 3, cache: { save_data: false } }
    assert_equal("", capture_warnings { assert_equal(given, pivot.call(**given, cache: { "save_data" => false }).slice(*given.keys)) })
    assert_equal({ column_fields: [1], destination: "G3" }, pivot.call(column_fields: ["b"], destination: "G3").slice(:column_fields, :destination))
    helpers::REMOVED_PIVOT_KEYWORDS.each do |old, new|
      assert_raise(ArgumentError.new("unknown keyword: #{old.inspect} for pivot_table; use #{new.is_a?(Symbol) ? new.inspect : new}")) { pivot.call(old => 1) }
    end
    assert_raise(ArgumentError.new("unknown keyword: :column_grand_total for pivot_table; did you mean :column_grand_totals?")) { pivot.call(column_grand_total: true) }
    [{ 0 => { cache_num_fmt_id: 1 } }, [{ cache_num_fmt_id: 1 }]].each do |attributes|
      assert_raise(ArgumentError.new("unknown keyword: :cache_num_fmt_id for pivot_table field_attrs; use :cache_number_format_id")) { pivot.call(field_attrs: attributes) }
    end
  end

  test "pivot_cache has Symbol keys and raises for a key that is no setting" do
    helpers = Xlsxrb::DslHelpers
    held = { save_data: false, source_ref: "S!A1:B2", record_count: 3 }
    assert_equal(held, helpers.pivot_cache(held.transform_keys(&:to_s)))
    assert_equal("keyword :saved for pivot_table cache is not written to the file", rejection { helpers.pivot_cache({ saved: 1 }) })
  end

  test "normalize_pivot_table_style takes a name or the keys that are written" do
    helpers = Xlsxrb::DslHelpers
    assert_nil(helpers.normalize_pivot_table_style(nil))
    info = Xlsxrb::Elements::PivotTableStyleInfo
    full = { name: "S", show_row_headers: true, show_column_headers: false, show_row_stripes: true, show_column_stripes: false, show_last_column: true }
    assert_equal(info.new(name: "PivotStyleLight16"), helpers.normalize_pivot_table_style("PivotStyleLight16"))
    assert_equal(info.new(**full), helpers.normalize_pivot_table_style(full))
    assert_equal(info.new(name: "S", show_last_column: false), helpers.normalize_pivot_table_style({ "name" => "S", "show_last_column" => false }))
    assert_equal(info.new, helpers.normalize_pivot_table_style({}))
    given = info.new(**full)
    assert_same(given, helpers.normalize_pivot_table_style(given))
    assert_equal("PivotStyleLight16", helpers.normalize_pivot_table_style({ name: :PivotStyleLight16 }).name)
    {
      { name: 5 } => "pivot_table style_info name: takes a String or a Symbol, got 5",
      { show_row_stripes: 1 } => "pivot_table style_info show_row_stripes: takes true or false, got 1",
      { show_colum_headers: true } => "unknown keyword: :show_colum_headers for pivot_table style_info; did you mean :show_column_headers?",
      { show_first_column: true } => "unknown keyword: :show_first_column for pivot_table style_info; did you mean :show_last_column?",
      :PivotStyleLight16 => "Invalid style_info: :PivotStyleLight16 (expected a style name String or a Hash)",
      16 => "Invalid style_info: 16 (expected a style name String or a Hash)"
    }.each do |style, message|
      assert_raise(ArgumentError.new(message)) { helpers.normalize_pivot_table_style(style) }
    end

    pivot = ->(**opts) { helpers.normalize_pivot_table_options("A1:B2", row_fields: [0], data_fields: [1], **opts) }
    assert_false(pivot.call.key?(:style_info))
    assert_equal(info.new(name: "PivotStyleLight16"), pivot.call(style_info: "PivotStyleLight16")[:style_info])
    assert_equal({ style_info: nil }, pivot.call(style_info: nil).slice(:style_info))
    assert_raise(ArgumentError.new("Invalid style_info: 16 (expected a style name String or a Hash)")) { pivot.call(style_info: 16) }
  end

  test "threaded_comment_time returns the time that a comment holds, and raises for a value that is no time" do
    helpers = Xlsxrb::DslHelpers
    fraction = Rational(2652, 100)
    [Time.utc(2026, 1, 2, 3, 4, fraction + Rational(9, 10_000)), DateTime.new(2026, 1, 2, 3, 4, fraction), "2026-01-02T03:04:26.52", "2026-01-02T03:04:26.5209"].each do |given|
      assert_equal(Time.utc(2026, 1, 2, 3, 4, fraction), helpers.threaded_comment_time(given))
    end
    assert_equal(Time.utc(2026, 1, 2), helpers.threaded_comment_time(Date.new(2026, 1, 2)))
    now = helpers.threaded_comment_time(nil)
    assert_equal([0, true, true], [now.nsec, now.utc?, (Time.now - now).between?(0, 60)])
    [false, 5, "soon"].each do |value|
      assert_equal("threaded_comment created: takes a Time, a Date, or a String in ISO 8601, got #{value.inspect}", rejection { helpers.threaded_comment_time(value) })
    end
  end

  test "sparkline_group_keywords symbolizes keys and rejects a removed and an unknown keyword" do
    helpers = Xlsxrb::DslHelpers
    given = { "manual_max" => 2, manual_min: 1, display_empty_cells_as: :gap }
    assert_equal("", capture_warnings { assert_equal({ manual_max: 2, manual_min: 1, display_empty_cells_as: :gap, max_axis_type: :custom, min_axis_type: :custom }, helpers.sparkline_group_keywords(given)) })
    assert_equal({ "manual_max" => 2, manual_min: 1, display_empty_cells_as: :gap }, given)
    { "max" => :manual_max, min: :manual_min, display_empty: :display_empty_cells_as }.each do |old, name|
      assert_raise(ArgumentError.new("unknown keyword: :#{old} for sparkline_group; use #{name.inspect}")) { helpers.sparkline_group_keywords({ name => 3, old => 2 }) }
    end
    assert_equal({ manual_max: 2, max_axis_type: :custom }, helpers.sparkline_group_keywords({ manual_max: 2 }))
    assert_equal({ manual_min: 3, min_axis_type: :custom }, helpers.sparkline_group_keywords({ manual_min: 3 }))
    # The color of the axis is for an axis that is drawn.
    assert_equal({ color_axis: "FF0000", display_x_axis: true }, helpers.sparkline_group_keywords({ "color_axis" => "FF0000" }))
    [{ color_axis: "FF0000", display_x_axis: false }, { display_x_axis: false }, { color_axis: nil }, { manual_max: nil, manual_min: nil }].each { |given| assert_equal(given, helpers.sparkline_group_keywords(given)) }
    assert_raise(ArgumentError.new("unknown keyword: :manual_maxx for sparkline_group; did you mean :manual_max?")) { helpers.sparkline_group_keywords({ manual_maxx: 1 }) }
    assert_raise(ArgumentError.new("unknown keyword: :zzzzzz for sparkline_group")) { helpers.sparkline_group_keywords({ "zzzzzz" => 1 }) }
  end

  test "reject_outside_worksheet names the reference and the last cell" do
    message = "XFE1 is outside a worksheet, whose last cell is XFD1048576 (row index 1048575, column index 16383)"
    assert_raise(ArgumentError.new(message)) { Xlsxrb::DslHelpers.reject_outside_worksheet(:XFE1) }
  end

  test "given_table_columns rejects data_formula, which calculated_column_formula replaced" do
    helpers = Xlsxrb::DslHelpers
    assert_equal({ name: "a", calculated_column_formula: "1", formula: "2" }, helpers.given_table_columns({ "name" => "a", calculated_column_formula: "1", formula: "2" }))
    assert_raise(ArgumentError.new("unknown keyword: :data_formula for table column; use :calculated_column_formula")) { helpers.given_table_columns([{ name: "a", "data_formula" => "1" }]) }
    assert_raise(ArgumentError.new("unknown keyword: :data_formula for table column; use :calculated_column_formula")) { helpers.normalize_table_column({ name: "a", data_formula: "1" }) }
  end

  test "sort_state_keywords symbolizes keys and rejects a removed and an unknown keyword" do
    helpers = Xlsxrb::DslHelpers
    given = { "ref" => "A1:B2", conditions: [] }
    assert_equal("", capture_warnings { assert_equal({ ref: "A1:B2", conditions: [] }, helpers.sort_state_keywords(given)) })
    assert_equal({ "ref" => "A1:B2", conditions: [] }, given)
    [{ "sort_conditions" => [1] }, { sort_conditions: [1], conditions: [2] }].each do |old|
      assert_raise(ArgumentError.new("unknown keyword: :sort_conditions for sort_state; use :conditions")) { helpers.sort_state_keywords(old) }
    end
    assert_raise(ArgumentError.new("unknown keyword: :condition for sort_state; did you mean :conditions?")) { helpers.sort_state_keywords({ condition: 1 }) }
    assert_raise(ArgumentError.new("unknown keyword: :zzzzzz for sort_state")) { helpers.sort_state_keywords({ "zzzzzz" => 1 }) }
  end

  test "symbol_keys gives a Symbol for a String and keeps what is no name" do
    given = { "color" => 1, size: 2, 0 => 3, nil => 4 }.freeze
    assert_equal({ color: 1, size: 2, 0 => 3, nil => 4 }, Xlsxrb::DslHelpers.symbol_keys(given))
    assert_equal({ color: 1 }, Xlsxrb::DslHelpers.symbol_keys({ Class.new(String).new("color") => 1 }))
  end

  test "a key that is no name of a keyword is rejected as an unknown one" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    assert_raise(ArgumentError.new("unknown keyword: 0 for font")) { Xlsxrb::DslHelpers.validate_allowed_keywords({ 0 => 1 }, allowed: %i[color], context: "font") }
    assert_raise(ArgumentError.new("unknown keyword: 0 for Xlsxrb::Elements::SheetView")) { Xlsxrb.build { |w| w.sheet("S") { |s| s.sheet_view = { 0 => 1 } } } }
    assert_raise(ArgumentError.new("unknown keyword: 0 for pivot_table data_fields")) { Xlsxrb::DslHelpers.normalize_pivot_table_options("A1:B2", row_fields: [0], data_fields: [{ field: 1, 0 => 1 }]) }
  end

  test "validate_allowed_keywords symbolizes keys and explains the ones it rejects" do
    check = ->(opts, **rest) { Xlsxrb::DslHelpers.validate_allowed_keywords(opts, allowed: %i[color size], context: "font", **rest) }
    given = { "color" => 1, size: 2 }
    assert_equal({ color: 1, size: 2 }, check.call(given))
    assert_equal({ "color" => 1, size: 2 }, given)
    assert_raise(ArgumentError.new("unknown keyword: :colour for font; did you mean :color?")) { check.call({ size: 1, "colour" => 1 }) }
    assert_raise(ArgumentError.new("unknown keyword: :zzzzzz for font")) { check.call({ zzzzzz: 1 }) }
    assert_raise(ArgumentError.new("unknown keyword: :colour for font; use :size")) { check.call({ colour: 1 }, aliases: { colour: :size }) }
  end

  test "validate_allowed_keywords rejects the removed keywords of the Hash and of the ones in it, and suggests what is taken" do
    changes = { removed: { num_fmt: :number_format, flat: "units: { format: }" }, nested: { units: { removed: { cust: :custom } } } }
    check = ->(opts) { Xlsxrb::DslHelpers.validate_allowed_keywords(opts, allowed: %i[number_format units title], context: "chart", changes: changes) }
    assert_equal({ number_format: "0", units: { custom: 1 }, title: "T" }, check.call({ "number_format" => "0", units: { custom: 1 }, title: "T" }))
    assert_raise(ArgumentError.new("unknown keyword: :num_fmt for chart; use :number_format")) { check.call({ "num_fmt" => "0" }) }
    assert_raise(ArgumentError.new("unknown keyword: :flat for chart; use units: { format: }")) { check.call({ flat: 1 }) }
    assert_raise(ArgumentError.new("unknown keyword: :cust for chart units; use :custom")) { check.call({ units: { cust: 1 } }) }
    assert_raise(ArgumentError.new("unknown keyword: :titel for chart; did you mean :title?")) { check.call({ titel: 1 }) }
    assert_raise(ArgumentError.new("unknown keyword: :bogus for chart")) { check.call({ bogus: 1 }) }
  end

  test "range_corners and parse_merge_bounds read one or two cells" do
    helpers = Xlsxrb::DslHelpers
    { "B3" => [[2, 1], [2, 1]], "b3:C4" => [[2, 1], [3, 2]], "C4:B3" => [[3, 2], [2, 1]], "XFD1048576" => [[1_048_575, 16_383]] * 2 }.each do |range, corners|
      assert_equal(corners, helpers.range_corners(range), range)
    end
    ["", ":", "A1:", ":A1", "A1:B2:C3", "A1:B2:", "XFE1", "A1:A1048577", "A0", nil, 5, :A1].each do |range|
      assert_nil(helpers.range_corners(range), range.inspect)
      assert_nil(helpers.parse_merge_bounds(range), range.inspect)
    end
    { "B3" => [2, 1, 2, 1], "B3:C4" => [2, 1, 3, 2], "B3:B4" => [2, 1, 3, 1], "B3:C3" => [2, 1, 2, 2] }.each { |range, bounds| assert_equal(bounds, helpers.parse_merge_bounds(range), range) }
    ["C3:B4", "B4:C3"].each { |range| assert_nil(helpers.parse_merge_bounds(range), range) }
    assert_equal([0, 0, 1, 1], helpers.parse_merge_bounds(Class.new(String).new("A1:B2")))
  end

  test "pivot_source_ref! takes a range with or without a sheet" do
    helpers = Xlsxrb::DslHelpers
    { "A1:B2" => "A1:B2", "$A$1:$B$2" => "A1:B2", "S!a1" => "S!A1", "'It''s!'!$A$1:$B$2" => "'It''s!'!A1:B2" }.each do |ref, held|
      assert_equal(held, helpers.pivot_source_ref!(ref))
    end
    { "!A1" => '"!A1"', "S!" => '"S!"', "!" => '"!"', nil => "nil", 5 => "5" }.each do |ref, shown|
      assert_raise(ArgumentError.new("Invalid pivot_table source_ref: #{shown}")) { helpers.pivot_source_ref!(ref) }
    end
    { "" => "", "S!$A$0" => "$A$0", "A1:" => "A1:" }.each do |ref, shown|
      assert_raise(ArgumentError.new("Invalid pivot_table source_ref range: #{shown.inspect}")) { helpers.pivot_source_ref!(ref) }
    end
  end

  test "validate_drawing_anchor! reports every coordinate that is not a cell of the sheet" do
    check = lambda do |**spec|
      Xlsxrb::DslHelpers.validate_drawing_anchor!(from_column: 1, from_row: 2, to_column: 3, to_row: 4, context: "image", **spec)
      nil
    rescue ArgumentError => e
      e.message
    end
    [
      {}, { to_column: nil, to_row: nil }, { to_column: 1, to_row: 2 }, { from_column: 0, from_row: 0, to_column: 0, to_row: 0 },
      { from_column: 16_383, from_row: 1_048_575, to_column: 16_383, to_row: 1_048_575 }, { from_row: 20_000, to_row: 20_000 },
      { from_column_offset: 0, from_row_offset: 5.25, to_column_offset: 2_000_000, to_row_offset: nil }
    ].each { |spec| assert_nil(check.call(**spec), spec.inspect) }
    %i[from_column from_row to_column to_row].each do |name|
      [-1, 1.5, "1", false].each { |value| assert_equal("Invalid image #{name}: #{value.inspect} (expected non-negative Integer)", check.call(name => value)) }
    end
    %i[from_column_offset from_row_offset to_column_offset to_row_offset].each do |name|
      [-1, -0.5, "1", false, Float::NAN].each { |value| assert_equal("Invalid image #{name}: #{value.inspect} (expected a non-negative number of points)", check.call(name => value)) }
      assert_equal([nil, nil], [3, 1.5].map { |value| check.call(name => value, context: "comment") })
    end
    %i[from_column from_row].each { |name| assert_equal("Invalid image #{name}: nil (expected non-negative Integer)", check.call(name => nil)) }
    [16_384, 16_385].each do |value|
      %i[from_column to_column].each { |name| assert_equal("Invalid image #{name}: #{value} exceeds Excel limit of 16384 columns", check.call(name => value)) }
    end
    [1_048_576, 1_048_577].each do |value|
      %i[from_row to_row].each { |name| assert_equal("Invalid image #{name}: #{value} exceeds Excel limit of 1048576 rows", check.call(name => value)) }
    end
    assert_equal("Invalid image anchor: to_column (0) must be >= from_column (1)", check.call(to_column: 0))
    assert_equal("Invalid image anchor: to_row (1) must be >= from_row (2)", check.call(to_row: 1))
    assert_equal("Invalid image to_row_offset: -1 (expected a non-negative number of points)", check.call(to_column_offset: nil, to_row_offset: -1))
  end

  test "normalize_drawing_color! accepts each way of writing an opaque color" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    normalize = ->(color) { Xlsxrb::DslHelpers.normalize_drawing_color!(color, context: "line") }
    rgb = ->(hex) { Xlsxrb::Elements::Color.new(rgb: hex) }
    {
      red: "FF0000", rebeccapurple: "663399", "ffff00" => "FFFF00", "#FFFFFF00" => "FFFF00", rgb.call("1a2b3c") => "1A2B3C", rgb.call("FFffff00") => "FFFF00", { rgb: "#abc" } => "AABBCC"
    }.each { |given, expected| assert_equal(expected, normalize.call(given), given.inspect) }
    assert_raise(ArgumentError.new("Invalid line color: #<Pathname:x>")) { normalize.call(Pathname("x")) }
  end

  test "images are recognized by how they start and accept each name of their format" do
    helpers = Xlsxrb::DslHelpers
    ["II*\x00", "MM\x00*", "\xD7\xCD\xC6\x9A", "\x01\x00\x09\x00", "\x02\x00\x09\x00"].each do |magic|
      assert_not_nil(helpers.detect_image_format("#{magic}data"), magic.inspect)
      assert_nil(helpers.detect_image_format("data#{magic}"), magic.inspect)
    end
    { "jpg" => "\xFF\xD8\xFF", "tiff" => "II*\x00", "png" => "\x89PNG\r\n\x1A\n" }.each do |format, bytes|
      { "jpg" => %w[jpg jpeg .JPG], "tiff" => ["tif", "tiff", :tif], "png" => ["png"] }.each do |name, extensions|
        extensions.each do |extension|
          call = -> { helpers.normalize_image_format(bytes, extension: extension).first }
          next assert_equal(extension.to_s.delete(".").downcase, call.call) if name == format

          assert_raise(ArgumentError.new("Image extension #{extension.inspect} does not match detected image format #{format.inspect}")) { call.call }
        end
      end
    end
    assert_raise(ArgumentError.new("image data must be a non-empty binary String, Pathname, or readable IO")) { helpers.read_image_bytes("") }
  end

  test "normalize_header_footer_image names the image and its position in errors" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    png = "\x89PNG\r\n\x1A\n".b
    normalize = ->(data, **opts) { Xlsxrb::DslHelpers.normalize_header_footer_image(data, **opts) }
    assert_equal({ position: :left_header, extension: "png", data: png, content_type: "image/png", width: 72.0, height: 36.0 }, normalize.call(png))
    assert_equal(:right_footer, normalize.call(png, position: :right_footer)[:position])
    assert_raise(ArgumentError.new("Invalid header_footer_image position: nil")) { normalize.call(png, position: nil) }
    error = assert_raise(ArgumentError) { normalize.call(png, position: "LH") }
    assert_match(/\AInvalid position: "LH" /, error.message)
    assert_raise(ArgumentError.new("header_footer_image data must be a non-empty binary String, Pathname, or readable IO")) { normalize.call("") }
    error = assert_raise(ArgumentError) { normalize.call("data") }
    assert_match(/\AUnrecognized header_footer_image data: /, error.message)
  end

  test "rules given with a block start from the arguments and drop the options that locate them" do
    helpers = Xlsxrb::DslHelpers
    formats = helpers.normalize_conditional_format("A1", operator: :equal, formulas: 1) do |rule|
      assert_equal(["A1", :equal, 1], [rule.sqref, rule.operator, rule.formulas])
      rule.type = :cell_is
    end
    assert_equal([{ operator: :equal, type: :cell_is, formulas: ["1"], sqref: "A1" }], formats)
    located = { columns: %w[C A], rows: 0..9, except_rows: [0] }
    assert_equal([{ type: :unique_values, sqref: "A2:A10 C2:C10" }], helpers.normalize_conditional_format(type: :unique_values, **located))

    validations = helpers.normalize_data_validation("A1", type: :whole, operator: :equal) do |rule|
      assert_equal(["A1", :whole], [rule.sqref, rule.type])
      rule.formula1 = "1"
    end
    assert_equal([["A1", :whole, "1"]], validations.map { |rule| rule.values_at(:sqref, :type, :formula1) })
    assert_equal([{ type: :custom, formula1: "TRUE", show_error_message: true, sqref: "A2:A10 C2:C10" }], helpers.normalize_data_validation(type: :custom, formula1: "TRUE", **located))
    assert_equal([{ prompt_title: nil, error_title: nil, sqref: "A1" }], helpers.normalize_data_validation("A1", prompt_title: nil, error_title: nil))
  end

  test "normalize_conditional_format builds only the visual rules that are asked for" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    normalize = ->(**opts) { Xlsxrb::DslHelpers.normalize_conditional_format("A1", **opts).first.except(:sqref) }
    assert_equal({}, normalize.call)
    assert_equal({ type: :data_bar }, normalize.call(type: :data_bar, data_bar: false))
    ["x", [1], { type: :min }].each do |cfvo|
      message = "data_bar thresholds: takes an Array of Hashes of type:, value:, greater_than_or_equal:, got #{cfvo.inspect}"
      assert_raise(ArgumentError.new(message)) { normalize.call(data_bar: { thresholds: cfvo }) }
    end
    ["x", :red, 1..2].each { |colors| assert_raise(ArgumentError.new("color_scale colors: takes an Array of 2 or 3 colors, got #{colors.inspect}")) { normalize.call(color_scale: { colors: colors }) } }
    assert_equal({ font: nil }, normalize.call(font: nil))
    assert_equal([false, nil, { thresholds: nil }], [false, nil, { thresholds: nil }].map { |bar| Xlsxrb::DslHelpers.normalize_data_bar(bar) })
    assert_nil(Xlsxrb::DslHelpers.infer_conditional_format_type({ time_period: nil, rank: nil, text: nil }))
  end

  test "enum errors name the option that holds the value" do
    helpers = Xlsxrb::DslHelpers
    error = assert_raise(ArgumentError) { helpers.validate_enum_fields!({ kind: "x" }, { kind: :data_validation_type }) }
    assert_match(/\AInvalid kind: "x" /, error.message)
    error = assert_raise(ArgumentError) { helpers.validate_font_fill_enums!({ underline: "x" }) }
    assert_match(/\AInvalid underline: "x" /, error.message)
  end

  LINE_DASHES = ":solid, :dot, :dash, :large_dash, :dash_dot, :large_dash_dot, :large_dash_dot_dot, :system_dash, :system_dot, :system_dash_dot, :system_dash_dot_dot"

  test "each_nested_enum yields the category, the value, the name, and the holder of every option the table names" do
    helpers = Xlsxrb::DslHelpers
    table = { kind: :line_dash, nested: { cap: :line_cap, deeper: { join: :line_join }.freeze }.freeze }.freeze
    seen = ->(*arguments) { [].tap { |found| helpers.each_nested_enum(*arguments) { |*yielded| found << yielded } } }

    assert_equal([[:line_dash, :dash, :kind, nil], [:line_cap, "rnd", :cap, :nested], [:line_join, nil, :join, :deeper]],
                 seen.call({ kind: :dash, other: 1, nested: { cap: "rnd", other: 2, deeper: { join: nil } } }, table))
    assert_equal([%i[line_cap flat cap nested], %i[line_cap round cap nested]], seen.call({ nested: [{ cap: :flat }, { cap: :round }] }, table))
    assert_equal([%i[line_dash dot kind series], %i[line_dash dash kind series]], seen.call([{ kind: :dot }, { kind: :dash }], table, :series))
    assert_equal([%i[line_dash dot kind series]], seen.call({ kind: :dot }, table, :series, :chart))
    assert_equal([[:line_dash, { kind: 1 }, nil, nil]], seen.call({ kind: 1 }, :line_dash))
    assert_equal([[:line_dash, 5, :dash, :holder]], seen.call(5, :line_dash, :dash, :holder))
    assert_equal([], seen.call({ kind: :dash }, nil))
    assert_equal([], seen.call(5, { kind: :line_dash }))
    assert_equal([], seen.call({ unknown: { kind: :dash } }, table))
  end

  test "validate_nested_enums! takes the canonical Symbols, and names an option of a line end with the end" do
    helpers = Xlsxrb::DslHelpers
    table = { line_dash: :line_dash, marker_symbol: :chart_marker_style, head_end: { type: :line_end_type, w: :line_end_size }.freeze }.freeze
    [{ line_dash: :system_dash, marker_symbol: :circle, head_end: { w: :small } }, { line_dash: nil }].each do |given|
      assert_same(given, helpers.validate_nested_enums!(given, table))
    end
    error = assert_raise(ArgumentError) { helpers.validate_nested_enums!({ marker_symbol: "circle" }, table) }
    assert_match(/\AInvalid marker_symbol: "circle" .*; did you mean :circle\?\z/, error.message)
    assert_raise(ArgumentError.new("Invalid head_end w: :big (expected a canonical Symbol such as :small, :medium, :large)")) do
      helpers.validate_nested_enums!({ head_end: { w: :big } }, table)
    end
    assert_match(/\AInvalid head_end type: 5 /, assert_raise(ArgumentError) { helpers.validate_nested_enums!({ head_end: { type: 5 } }, table) }.message)
    assert_raise(ArgumentError.new("Invalid line_dash: 5 (expected a canonical Symbol such as #{LINE_DASHES})")) do
      helpers.validate_nested_enums!([{ line_dash: 5 }], table, :series)
    end
    assert_raise(ArgumentError.new("Invalid line_dash: \"sysDash\" (expected a canonical Symbol such as #{LINE_DASHES}); did you mean :system_dash?")) do
      helpers.validate_nested_enums!({ line_dash: "sysDash" }, table)
    end
    assert_raise(ArgumentError.new("Invalid dash: 5 (expected a canonical Symbol such as #{LINE_DASHES})")) { helpers.validate_nested_enums!(5, :line_dash, :dash) }
  end

  test "pivot options keep what they are given and name the fields they cannot resolve" do
    helpers = Xlsxrb::DslHelpers
    options = helpers.normalize_pivot_table_options("A1:B2", row_fields: ["a"], data_fields: [1, 5], field_names: %w[a b], tag: "not a range")
    assert_equal(
      { source_ref: "A1:B2", row_fields: [0], data_fields: [{ name: "Sum of b", field: 1, subtotal: :sum }, { name: "Sum of ", field: 5, subtotal: :sum }],
        column_fields: [-2], destination: nil, name: nil, field_names: %w[a b], items: nil, tag: "not a range" }, options
    )
    assert_raise(ArgumentError.new('pivot table field "c" is not in field_names ["a", "b"]')) { helpers.resolve_pivot_field("c", %w[a b]) }
    data_field = { name: "Total" }
    assert_raise(ArgumentError.new("pivot table data field #{data_field} needs field:")) { helpers.resolve_pivot_data_field(data_field, nil) }
  end

  test "normalize_merge_range converts its argument to a String" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    assert_equal("A1:B2", Xlsxrb::DslHelpers.normalize_merge_range(:"A1:B2"))
    assert_equal("x", Xlsxrb::DslHelpers.normalize_merge_range(:x, strict_excel_mode: false))
    ["A01:B2", "A1:B2:C3", "AAAA1", "B2:A1", ""].each do |range|
      assert_raise(ArgumentError.new("Invalid merge range format: '#{range}'. Expected format like 'A1:B2'.")) { Xlsxrb::DslHelpers.normalize_merge_range(range) }
    end
  end

  test "normalize_print_titles_columns supports Symbol and Symbol/String ranges" do
    assert_equal("A:A", Xlsxrb::DslHelpers.normalize_print_titles_columns(:A))
    assert_equal("AB:AB", Xlsxrb::DslHelpers.normalize_print_titles_columns(:ab))
    assert_equal("A:C", Xlsxrb::DslHelpers.normalize_print_titles_columns(:A..:C))
    assert_equal("A:C", Xlsxrb::DslHelpers.normalize_print_titles_columns(:A...:D))
    assert_equal("A:C", Xlsxrb::DslHelpers.normalize_print_titles_columns("A".."C"))
    assert_equal("A:C", Xlsxrb::DslHelpers.normalize_print_titles_columns("A"..."D"))
    assert_equal("A:C", Xlsxrb::DslHelpers.normalize_print_titles_columns(0..2))
  end

  test "print_titles_options gives the ranges of the rows and the columns that are given" do
    options = Xlsxrb::DslHelpers.method(:print_titles_options)
    assert_equal([{}, {}], [options.call, options.call(rows: nil, columns: nil)])
    assert_equal([{ rows: "1:1" }, { columns: "A:B" }, { rows: "1:2", columns: "C:C" }], [options.call(rows: 0), options.call(columns: 0..1), options.call(rows: 0..1, columns: :c)])
    { { rows: 1_048_576 } => "print_titles rows: \"1048577:1048577\"", { columns: "XFE:XFE" } => "print_titles columns: \"XFE:XFE\"" }.each do |given, problem|
      reported = begin
        capture_warnings { options.call(**given) }
      rescue ArgumentError => e
        e.message
      end
      assert_include(reported, problem)
    end
  end

  test "normalize_print_titles_columns reads nil, one column, and column range text" do
    assert_nil(Xlsxrb::DslHelpers.normalize_print_titles_columns(nil))
    assert_equal("B:B", Xlsxrb::DslHelpers.normalize_print_titles_columns(1))
    assert_equal("B:B", Xlsxrb::DslHelpers.normalize_print_titles_columns("B"))
    assert_equal("A:C", Xlsxrb::DslHelpers.normalize_print_titles_columns("$a:$C"))
    assert_equal(%w[1:2 3:3], ["$1:$2", " 3"].map { |rows| Xlsxrb::DslHelpers.normalize_print_titles_rows(rows) })

    named = Class.new do
      def to_s = "D"
    end.new
    assert_equal("D:D", Xlsxrb::DslHelpers.normalize_print_titles_columns(named))
  end

  test "validate_strict_keywords symbolizes keys and rejects unknown keywords" do
    validated = Xlsxrb::DslHelpers.validate_strict_keywords(
      Xlsxrb::Elements::CoreProperties,
      { "creator" => "Alice", title: "Report" }
    )
    assert_equal({ creator: "Alice", title: "Report" }, validated)

    err = assert_raise(ArgumentError) do
      Xlsxrb::DslHelpers.validate_strict_keywords(Xlsxrb::Elements::CoreProperties, { creatror: "Alice" })
    end
    assert_match(/unknown keyword: :creatror for Xlsxrb::Elements::CoreProperties; did you mean :creator\?/, err.message)
  end

  test "validate_strict_keywords takes a value object and nil" do
    helpers = Xlsxrb::DslHelpers
    klass = Xlsxrb::Elements::CalculationProperties
    assert_equal({ full_calculation_on_load: true }, helpers.validate_strict_keywords(klass, klass.new(full_calculation_on_load: true)))
    assert_equal({ full_calculation_on_load: true }, helpers.validate_strict_keywords(klass, Class.new(Hash)[full_calculation_on_load: true]))
    assert_equal({}, helpers.validate_strict_keywords(klass, nil))
  end

  test "validate_strict_keywords rejects values that do not match the types the class declares" do
    helpers = Xlsxrb::DslHelpers
    assert_equal({ zoom_scale: 400, tab_selected: false }, helpers.validate_strict_keywords(Xlsxrb::Elements::SheetView, { "zoom_scale" => 400, tab_selected: false }))
    assert_raise(ArgumentError.new("Invalid zoom_scale: 401 (expected an Integer in 10..400)")) do
      helpers.validate_strict_keywords(Xlsxrb::Elements::SheetView, { "zoom_scale" => 401 })
    end
    assert_raise(ArgumentError.new("unknown keyword: :zoom for Xlsxrb::Elements::SheetView")) do
      helpers.validate_strict_keywords(Xlsxrb::Elements::SheetView, { zoom: 401, zoom_scale: 401 })
    end
    assert_equal({ creator: 1 }, helpers.validate_strict_keywords(Xlsxrb::Elements::CoreProperties, { creator: 1 }))
  end

  test "validate_allowed_keywords symbolizes keys and suggests closest keyword" do
    validated = Xlsxrb::DslHelpers.validate_allowed_keywords(
      { "summary_below" => false },
      allowed: Xlsxrb::DslHelpers::OUTLINE_PROPERTY_KEYS,
      context: "outline_properties"
    )
    assert_equal({ summary_below: false }, validated)

    err = assert_raise(ArgumentError) do
      Xlsxrb::DslHelpers.validate_allowed_keywords(
        { summary_belw: false },
        allowed: Xlsxrb::DslHelpers::OUTLINE_PROPERTY_KEYS,
        context: "outline_properties"
      )
    end
    assert_match(/unknown keyword: :summary_belw for outline_properties; did you mean :summary_below\?/, err.message)
  end

  test "normalize_app_properties maps application alias and rejects unknown keywords" do
    assert_equal({ app_name: "xlsxrb", company: "Org" }, Xlsxrb::DslHelpers.normalize_app_properties(application: "xlsxrb", company: "Org"))
    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_app_properties(unknown_app_key: "x") }
  end

  test "normalize_data_validation rejects unknown keywords" do
    err = assert_raise(ArgumentError) do
      Xlsxrb::DslHelpers.normalize_data_validation("A1:A5", type: :whole, bogus_dv_key: true)
    end
    assert_match(/unknown keyword: :bogus_dv_key for Xlsxrb::Elements::DataValidation/, err.message)
  end

  test "normalize_pivot_table_options resolves field names and validates fields" do
    normalized = Xlsxrb::DslHelpers.normalize_pivot_table_options(
      "Data!A1:C4",
      field_names: %w[Region Quarter Sales],
      row_fields: ["Region"],
      column_fields: ["Quarter"],
      data_fields: [{ field: "Sales", subtotal: :average }, "Sales", { field: 2, name: "Total" }]
    )
    assert_equal([0], normalized[:row_fields])
    assert_equal([1, -2], normalized[:column_fields])
    assert_equal(
      [
        { field: 2, name: "Average of Sales", subtotal: :average },
        { field: 2, name: "Sum of Sales", subtotal: :sum },
        { field: 2, name: "Total", subtotal: :sum }
      ],
      normalized[:data_fields]
    )
    assert_nil(normalized[:destination])

    assert_raise_message(/pivot table field "Region" is a name; pass field_names:/) do
      Xlsxrb::DslHelpers.resolve_pivot_field("Region", nil)
    end
    assert_raise_message(/pivot table field "Missing" is not in field_names/) do
      Xlsxrb::DslHelpers.resolve_pivot_field("Missing", %w[Region Sales])
    end
    assert_raise_message(/needs field:/) do
      Xlsxrb::DslHelpers.resolve_pivot_data_field({ name: "Sales" }, %w[Region Sales])
    end
    assert_raise_message(/unknown keyword: :fld for pivot_table data_fields; use :field/) do
      Xlsxrb::DslHelpers.resolve_pivot_data_field({ fld: 1 }, %w[Region Sales])
    end
    assert_raise_message(/unknown keyword: :function for pivot_table data_fields/) do
      Xlsxrb::DslHelpers.resolve_pivot_data_field({ field: "Sales", function: :sum }, %w[Region Sales])
    end
    assert_raise_message(/Invalid subtotal: :bogus/) do
      Xlsxrb::DslHelpers.resolve_pivot_data_field({ field: "Sales", subtotal: :bogus }, %w[Region Sales])
    end
    assert_raise_message(/Invalid subtotal: "sum"/) do
      Xlsxrb::DslHelpers.resolve_pivot_data_field({ field: "Sales", subtotal: "sum" }, %w[Region Sales])
    end
    assert_equal({ field: 1, name: "Sum of Field2", subtotal: :sum }, Xlsxrb::DslHelpers.resolve_pivot_data_field(1, nil))
  end

  test "detect_image_format and normalize_image_format recognize magic bytes and enforce matching ext" do
    png = "\x89PNG\r\n\x1A\n".b + ("\x00" * 8)
    jpeg = "\xFF\xD8\xFF\xE0".b + ("\x00" * 8)
    gif87 = "GIF87a".b + ("\x00" * 8)
    gif89 = "GIF89a".b + ("\x00" * 8)
    bmp = "BM".b + ("\x00" * 12)
    webp = "RIFF\x10\x00\x00\x00WEBP".b
    tiff_le = "II*\x00".b
    tiff_be = "MM\x00*".b
    wmf_aldus = "\xD7\xCD\xC6\x9A".b
    wmf_v1 = "\x01\x00\x09\x00".b
    wmf_v2 = "\x02\x00\x09\x00".b
    emf = "\x01\x00\x00\x00".b + ("\x00" * 36) + " EMF".b
    svg = '<svg xmlns="http://www.w3.org/2000/svg"></svg>'
    svg_bom_ws = "\xEF\xBB\xBF  \n<svg/>".b
    svg_xml = '<?xml version="1.0"?><svg/>'
    svg_at_boundary = "<?xml version=\"1.0\"?>#{" " * 487}<svg"
    svg_past_boundary = "<?xml version=\"1.0\"?>#{" " * 488}<svg"

    assert_equal("png", Xlsxrb::DslHelpers.detect_image_format(png))
    assert_equal("jpg", Xlsxrb::DslHelpers.detect_image_format(jpeg))
    assert_equal("gif", Xlsxrb::DslHelpers.detect_image_format(gif87))
    assert_equal("gif", Xlsxrb::DslHelpers.detect_image_format(gif89))
    assert_equal("bmp", Xlsxrb::DslHelpers.detect_image_format(bmp))
    assert_equal("webp", Xlsxrb::DslHelpers.detect_image_format(webp))
    assert_equal("tiff", Xlsxrb::DslHelpers.detect_image_format(tiff_le))
    assert_equal("tiff", Xlsxrb::DslHelpers.detect_image_format(tiff_be))
    assert_equal("wmf", Xlsxrb::DslHelpers.detect_image_format(wmf_aldus))
    assert_equal("wmf", Xlsxrb::DslHelpers.detect_image_format(wmf_v1))
    assert_equal("wmf", Xlsxrb::DslHelpers.detect_image_format(wmf_v2))
    assert_equal("emf", Xlsxrb::DslHelpers.detect_image_format(emf))
    assert_equal("svg", Xlsxrb::DslHelpers.detect_image_format(svg))
    assert_equal("svg", Xlsxrb::DslHelpers.detect_image_format(svg_bom_ws))
    assert_equal("svg", Xlsxrb::DslHelpers.detect_image_format(svg_xml))
    assert_equal("svg", Xlsxrb::DslHelpers.detect_image_format(svg_at_boundary))
    assert_nil(Xlsxrb::DslHelpers.detect_image_format(svg_past_boundary))

    # Boundary rejections
    assert_nil(Xlsxrb::DslHelpers.detect_image_format("BM".b + ("\x00" * 11)))
    assert_nil(Xlsxrb::DslHelpers.detect_image_format("RIFF\x10\x00\x00\x00WEB".b))
    assert_nil(Xlsxrb::DslHelpers.detect_image_format("RIFF\x10\x00\x00\x00WAVE".b))
    assert_nil(Xlsxrb::DslHelpers.detect_image_format("\x01\x00\x00\x00".b + ("\x00" * 35) + " EMF".b))
    assert_nil(Xlsxrb::DslHelpers.detect_image_format("\x01\x00\x00\x00".b + ("\x00" * 36) + " XYZ".b))
    assert_nil(Xlsxrb::DslHelpers.detect_image_format('<?xml version="1.0"?><root/>'))
    assert_nil(Xlsxrb::DslHelpers.detect_image_format("\xEF\xBB\xBF".b))
    assert_nil(Xlsxrb::DslHelpers.detect_image_format("logo.png"))

    # Auto-detection and alias handling
    assert_equal(["png", "image/png"], Xlsxrb::DslHelpers.normalize_image_format(png))
    assert_equal(["jpeg", "image/jpeg"], Xlsxrb::DslHelpers.normalize_image_format(jpeg, extension: ".JPEG"))
    assert_equal(["jpg", "image/jpeg"], Xlsxrb::DslHelpers.normalize_image_format(jpeg, extension: :jpg))
    assert_equal(["tif", "image/tiff"], Xlsxrb::DslHelpers.normalize_image_format(tiff_le, extension: "tif"))
    assert_equal(["tiff", "image/tiff"], Xlsxrb::DslHelpers.normalize_image_format(tiff_be, extension: ".tiff"))
    assert_equal(["svg", "image/svg+xml"], Xlsxrb::DslHelpers.normalize_image_format(svg))

    # Rejections
    err_non_str = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_image_format(123, context: "custom") }
    assert_equal("custom data must be a non-empty binary String, Pathname, or readable IO", err_non_str.message)
    err_empty = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_image_format("") }
    assert_equal("image data must be a non-empty binary String, Pathname, or readable IO", err_empty.message)
    err_unknown = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_image_format("logo.png", context: "logo") }
    assert_equal("Unrecognized logo data: bytes do not match a supported image format (PNG, JPEG, GIF, BMP, WebP, TIFF, EMF, WMF, SVG). " \
                 "A String is the bytes of the image, not a path; pass a Pathname or File.binread(path) to read a file", err_unknown.message)
    err_ext = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_image_format(png, extension: "xyz") }
    assert_equal('Invalid image extension: "xyz"', err_ext.message)
    err_mismatch = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_image_format(png, extension: "jpg") }
    assert_equal('Image extension "jpg" does not match detected image format "png"', err_mismatch.message)

    # Non-UTF8 binary data safely triggers unrecognized error without Encoding::CompatibilityError
    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_image_format("\xFF\xFE\x00\x01".b) }
  end

  test "normalize_header_footer_image validates bytes, position, and extension" do
    jpeg = "\xFF\xD8\xFF\xE0".b + ("\x00" * 8)
    gif = "GIF89a".b + ("\x00" * 8)
    png = "\x89PNG\r\n\x1A\n".b + ("\x00" * 8)

    res = Xlsxrb::DslHelpers.normalize_header_footer_image(jpeg, position: :left_header, extension: ".JPG")
    assert_equal(:left_header, res[:position])
    assert_equal("jpg", res[:extension])
    assert_equal(jpeg, res[:data])
    assert_equal("image/jpeg", res[:content_type])

    res2 = Xlsxrb::DslHelpers.normalize_header_footer_image(gif, position: :right_footer_first)
    assert_equal(:right_footer_first, res2[:position])
    assert_equal("gif", res2[:extension])
    assert_equal("image/gif", res2[:content_type])

    err_empty = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_header_footer_image("", position: :left_header) }
    assert_match(/header_footer_image data/, err_empty.message)
    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_header_footer_image("logo.png", position: :left_header) }
    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_header_footer_image(png, position: :unknown_slot) }
    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_header_footer_image(png, position: :left_header, extension: "jpg") }
    unless defined?(RBS::Test)
      assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_header_footer_image(png, position: nil) }
      assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_header_footer_image(png, position: "LH") }
    end
  end

  test "normalize_table_options and TableBuilder reject unknown keywords" do
    omit "Passes unknown keywords rejected by RBS::Test runtime hooks before method validation" if defined?(RBS::Test)

    assert_match(
      /unknown keyword: :bogus_tbl/,
      assert_raise(ArgumentError) do
        Xlsxrb::DslHelpers.normalize_table_options("A1:B2", columns: %w[A B], bogus_tbl: true)
      end.message
    )
    assert_match(
      /unknown keyword: :bogus_col/,
      assert_raise(ArgumentError) do
        Xlsxrb::DslHelpers.normalize_table_options("A1:B2", columns: [{ name: "A", bogus_col: 1 }])
      end.message
    )
    assert_match(
      /unknown keyword: :bogus_tbl/,
      assert_raise(ArgumentError) { Xlsxrb::TableBuilder.new("A1:B2", columns: %w[A B], bogus_tbl: true) }.message
    )

    tb = Xlsxrb::TableBuilder.new("A1:B2")
    assert_match(
      /unknown keyword: :bogus_col/,
      assert_raise(ArgumentError) { tb.column("A", bogus_col: true) }.message
    )
    assert_match(
      /unknown keyword: :bogus_col/,
      assert_raise(ArgumentError) { tb.column({ name: "A", bogus_col: true }) }.message
    )
  end

  test "normalize_conditional_format and ConditionalFormatBuilder reject unknown keywords" do
    omit "Passes unknown keywords rejected by RBS::Test runtime hooks before method validation" if defined?(RBS::Test)

    assert_match(
      /unknown keyword: :bogus_cf/,
      assert_raise(ArgumentError) do
        Xlsxrb::DslHelpers.normalize_conditional_format("A1:A5", type: :cell_is, bogus_cf: true)
      end.message
    )
    assert_match(
      /unknown keyword: :bogus_cf/,
      assert_raise(ArgumentError) { Xlsxrb::ConditionalFormatBuilder.new("A1:A5", bogus_cf: true) }.message
    )
  end

  test "TableBuilder reads the totals row from totals_row_count, and the totals_row names are removed" do
    tb = Xlsxrb::TableBuilder.new("A1:B3", columns: %w[A B], totals_row_count: 1)
    assert_equal("", capture_warnings { assert_equal(true, tb.totals_row_shown?) })
    tb.totals_row_count = 0
    assert_equal(false, tb.totals_row_shown?)
    assert_equal(false, Xlsxrb::TableBuilder.new("A1:B3", columns: %w[A B]).totals_row_shown?)

    refute_respond_to(tb, :totals_row?)
    refute_respond_to(tb, :totals_row=)
    assert_raise(ArgumentError) { Xlsxrb::TableBuilder.new("A1:B3", columns: %w[A B], totals_row: true) }
  end

  test "validate_enum_fields!, validate_font_fill_enums!, and normalize_sheet_properties_options enforce canonical Symbols" do
    fields_hash = { type: :cell_is, operator: :greater_than_or_equal, other: nil }
    assert_same(fields_hash, Xlsxrb::DslHelpers.validate_enum_fields!(fields_hash, { type: :cf_type, operator: :cf_operator, other: :time_period }))

    assert_raises(ArgumentError) do
      Xlsxrb::DslHelpers.validate_enum_fields!({ type: "cellIs" }, { type: :cf_type })
    end
    assert_raises(ArgumentError) do
      Xlsxrb::DslHelpers.validate_enum_fields!({ operator: :greaterThan }, { operator: :cf_operator })
    end

    valid_ff = {
      underline: true,
      vertical_align: :superscript,
      scheme: :minor,
      pattern_type: :solid
    }
    assert_same(valid_ff, Xlsxrb::DslHelpers.validate_font_fill_enums!(valid_ff))
    assert_equal({ underline: false }, Xlsxrb::DslHelpers.validate_font_fill_enums!({ underline: false }))
    assert_equal({ underline: :double_accounting }, Xlsxrb::DslHelpers.validate_font_fill_enums!({ underline: :double_accounting }))

    assert_raises(ArgumentError) { Xlsxrb::DslHelpers.validate_font_fill_enums!({ underline: "double" }) }
    assert_raises(ArgumentError) { Xlsxrb::DslHelpers.validate_font_fill_enums!({ vertical_align: :super }) }
    assert_raises(ArgumentError) { Xlsxrb::DslHelpers.validate_font_fill_enums!({ scheme: "minor" }) }
    assert_raises(ArgumentError) { Xlsxrb::DslHelpers.validate_font_fill_enums!({ pattern_type: "darkGray" }) }

    sp = Xlsxrb::DslHelpers.normalize_sheet_properties_options(fit_to_page: true, tab_color: "FF112233")
    assert_equal(true, sp[:fit_to_page])
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FF112233"), sp[:tab_color])
    assert_raises(ArgumentError) { Xlsxrb::DslHelpers.normalize_sheet_properties_options(state: :very_hidden) }
    assert_raises(ArgumentError) { Xlsxrb::DslHelpers.normalize_sheet_properties_options(hidden: true) }
    assert_raises(ArgumentError) { Xlsxrb::DslHelpers.normalize_sheet_properties_options(state: "veryHidden") }
    assert_raises(ArgumentError) { Xlsxrb::DslHelpers.normalize_sheet_properties_options(state: :veryHidden) }
  end

  test "normalize_tab_color normalizes valid specs to Elements::Color and rejects invalid inputs" do
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), Xlsxrb::DslHelpers.normalize_tab_color("ff0000"))
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFF1122"), Xlsxrb::DslHelpers.normalize_tab_color("#FF1122"))
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "80FF1122"), Xlsxrb::DslHelpers.normalize_tab_color("#80FF1122"))
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FF112233"), Xlsxrb::DslHelpers.normalize_tab_color("FF112233"))
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FF112233"), Xlsxrb::DslHelpers.normalize_tab_color("ff112233"))
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), Xlsxrb::DslHelpers.normalize_tab_color(:red))
    assert_equal(Xlsxrb::Elements::Color.new(theme: 1), Xlsxrb::DslHelpers.normalize_tab_color({ theme: 1 }))
    assert_nil(Xlsxrb::DslHelpers.normalize_tab_color(nil))
    ["red", ":red", "12345", "#12345", "GGGGGG", ""].each do |bad|
      assert_raises(ArgumentError, "expected #{bad.inspect} to fail") { Xlsxrb::DslHelpers.normalize_tab_color(bad) }
    end
  end

  test "resolve_defined_name_scope and normalize_defined_name_value handle scope: :sheet and column ranges" do
    assert_nil(Xlsxrb::DslHelpers.resolve_defined_name_scope(nil))
    assert_nil(Xlsxrb::DslHelpers.resolve_defined_name_scope(:workbook))
    assert_equal("S2", Xlsxrb::DslHelpers.resolve_defined_name_scope(:sheet, current_sheet: "S2"))
    assert_equal("Other", Xlsxrb::DslHelpers.resolve_defined_name_scope("Other", current_sheet: "S2"))

    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.resolve_defined_name_scope(:sheet) }
    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.resolve_defined_name_scope(:bogus, current_sheet: "S1") }
    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.resolve_defined_name_scope("", current_sheet: "S1") }
    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.resolve_defined_name_scope(1.5, current_sheet: "S1") }

    assert_equal("'S1'!$A:$B", Xlsxrb::DslHelpers.normalize_defined_name_value(sheet: "S1", columns: 0..1))
    assert_equal("'S1'!$A:$B", Xlsxrb::DslHelpers.normalize_defined_name_value(sheet: "S1", columns: 0...2))
    assert_equal("'S1'!$B:$D", Xlsxrb::DslHelpers.normalize_defined_name_value(sheet: "S1", columns: 1...4))
    assert_equal("'S1'!$A:$C", Xlsxrb::DslHelpers.normalize_defined_name_value(sheet: "S1", columns: "A".."C"))
    assert_equal("'S1'!$A$1:$B$5", Xlsxrb::DslHelpers.normalize_defined_name_value(sheet: "S1", columns: 0..1, rows: 0..4))
    assert_equal("'S1'!$A$2:$B$4", Xlsxrb::DslHelpers.normalize_defined_name_value(sheet: "S1", columns: 0..1, rows: 1...4))
    assert_equal("'S1'!$A$2:$B$2", Xlsxrb::DslHelpers.normalize_defined_name_value(sheet: "S1", columns: 0..1, rows: 1))
  end

  test "validate_cell_ref!, validate_cell_range!, validate_sqref!, and validate_hyperlink_target!" do
    assert_equal("A1", Xlsxrb::DslHelpers.validate_cell_ref!("A1", context: "test"))
    assert_equal("XFD1048576", Xlsxrb::DslHelpers.validate_cell_ref!("XFD1048576", context: "test"))
    assert_equal("a1", Xlsxrb::DslHelpers.validate_cell_ref!("a1", context: "test"))

    [nil, 0, :A1, "", "1", "A0", "not a ref", "zzz!", "XFE1", "A1048577", "A1:B2"].each do |bad|
      err = assert_raise(ArgumentError, "expected #{bad.inspect} to fail") { Xlsxrb::DslHelpers.validate_cell_ref!(bad, context: "comment") }
      assert_match(/Invalid comment cell reference/, err.message)
    end

    assert_equal("A1", Xlsxrb::DslHelpers.validate_cell_range!("A1", context: "test"))
    assert_equal("A1:B10", Xlsxrb::DslHelpers.validate_cell_range!("A1:B10", context: "test"))

    [nil, 0, :A1, "", "A1:", ":B2", "A1:B2:C3", "A1:XFE1", "A1:A1048577", "zzz!", "A1 B2"].each do |bad|
      err = assert_raise(ArgumentError, "expected #{bad.inspect} to fail") { Xlsxrb::DslHelpers.validate_cell_range!(bad, context: "table") }
      assert_match(/Invalid table range/, err.message)
    end

    assert_equal("A1", Xlsxrb::DslHelpers.validate_sqref!("A1", context: "test"))
    assert_equal("A1:B2 C3:D4", Xlsxrb::DslHelpers.validate_sqref!("A1:B2 C3:D4", context: "test"))

    [nil, 0, "", "   ", "A1 zz!", "A1:B2:C3"].each do |bad|
      assert_raise(ArgumentError, "expected #{bad.inspect} to fail") { Xlsxrb::DslHelpers.validate_sqref!(bad, context: "ignored_error") }
    end

    assert_nil(Xlsxrb::DslHelpers.validate_hyperlink_target!("https://example.com", nil))
    assert_nil(Xlsxrb::DslHelpers.validate_hyperlink_target!(nil, "Sheet2!A1"))
    assert_nil(Xlsxrb::DslHelpers.validate_hyperlink_target!("https://example.com", "Sheet2!A1"))

    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.validate_hyperlink_target!(nil, nil) }
    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.validate_hyperlink_target!("", nil) }
    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.validate_hyperlink_target!("", "Sheet2!A1") }
    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.validate_hyperlink_target!(nil, "") }
    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.validate_hyperlink_target!("https://example.com", "") }
  end

  test "parse_merge_bounds, ranges_overlap?, check_merge_overlap!, register_table_names!, and defined_name_key!" do
    assert_equal([0, 0, 0, 0], Xlsxrb::DslHelpers.parse_merge_bounds("A1"))
    assert_equal([0, 0, 1, 1], Xlsxrb::DslHelpers.parse_merge_bounds("A1:B2"))
    assert_equal([1, 2, 3, 4], Xlsxrb::DslHelpers.parse_merge_bounds("C2:E4"))
    [nil, 123, "", "A1:B2:C3", "B2:A1", "A3:B1", "XFE1:XFE2", "A1:A1048577"].each do |bad|
      assert_nil(Xlsxrb::DslHelpers.parse_merge_bounds(bad), "expected nil for #{bad.inspect}")
    end

    assert_true(Xlsxrb::DslHelpers.ranges_overlap?([0, 0, 1, 1], [1, 1, 2, 2]))
    assert_true(Xlsxrb::DslHelpers.ranges_overlap?([0, 0, 2, 2], [1, 1, 1, 1]))
    assert_false(Xlsxrb::DslHelpers.ranges_overlap?([0, 0, 1, 1], [2, 0, 3, 1]))
    assert_false(Xlsxrb::DslHelpers.ranges_overlap?([0, 0, 1, 1], [0, 2, 1, 3]))
    assert_false(Xlsxrb::DslHelpers.ranges_overlap?([2, 0, 3, 1], [0, 0, 1, 1]))
    assert_false(Xlsxrb::DslHelpers.ranges_overlap?([0, 2, 1, 3], [0, 0, 1, 1]))

    assert_equal("C1:D2", Xlsxrb::DslHelpers.check_merge_overlap!("C1:D2", ["A1:B2"]))
    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.check_merge_overlap!("B2:C3", ["A1:B2"]) }
    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.check_merge_overlap!("A1:B2", ["A1:B2"]) }
    assert_equal("bad", Xlsxrb::DslHelpers.check_merge_overlap!("bad", ["A1:B2"]))

    idx = Xlsxrb::DslHelpers::MergeRangeIndex.new
    assert_equal("bad", idx.check_and_add!("bad"))
    assert_equal("C1:D2", idx.check_and_add!("C1:D2"))
    assert_equal("A1:B2", idx.check_and_add!("A1:B2"))
    assert_equal("A5:A100", idx.check_and_add!("A5:A100")) # tall narrow bucket
    assert_equal("E1:Z1", idx.check_and_add!("E1:Z1")) # wide short bucket
    assert_equal("F10:Z100", idx.check_and_add!("F10:Z100")) # large bucket
    assert_raise(ArgumentError) { idx.check_and_add!("B2:C2") }
    assert_raise(ArgumentError) { idx.check_and_add!("A50:C50") }
    assert_raise(ArgumentError) { idx.check_and_add!("G1:G25") }
    assert_raise(ArgumentError) { idx.check_and_add!("M50:N55") }
    assert_equal("AA1:AB2", idx.check_and_add!("AA1:AB2"))
    assert_equal("A101:A200", idx.check_and_add!("A101:A200"))

    # Multi-split R-tree stress test (> 200 disjoint rectangles)
    tree = Xlsxrb::DslHelpers::MergeRangeIndex.new
    250.times do |i|
      r = (i * 20) + 1
      tree.check_and_add!("A#{r}:R#{r + 17}")
    end
    assert_raise(ArgumentError) { tree.check_and_add!("D205:F208") }
    assert_nothing_raised { tree.check_and_add!("T1:T1048576") }
    assert_raise(ArgumentError) { tree.check_and_add!("T500:U505") }
    assert_nothing_raised { tree.check_and_add!("U1:XFD1") }
    assert_raise(ArgumentError) { tree.check_and_add!("ZZ1:AAA2") }
  end

  test "normalize_drawing_color! validates and normalizes DrawingML colors" do
    assert_nil(Xlsxrb::DslHelpers.normalize_drawing_color!(nil))
    assert_equal("FF0000", Xlsxrb::DslHelpers.normalize_drawing_color!(:red))
    assert_equal("FF0000", Xlsxrb::DslHelpers.normalize_drawing_color!("#f00"))
    assert_equal("112233", Xlsxrb::DslHelpers.normalize_drawing_color!("ff112233"))
    assert_equal("AABBCC", Xlsxrb::DslHelpers.normalize_drawing_color!("aabbcc"))
    assert_equal("00FF00", Xlsxrb::DslHelpers.normalize_drawing_color!(Xlsxrb::Elements::Color.new(rgb: "FF00FF00")))
    assert_equal({ scheme: "accent1" }, Xlsxrb::DslHelpers.normalize_drawing_color!({ scheme: "accent1" }))
    assert_equal("0000FF", Xlsxrb::DslHelpers.normalize_drawing_color!({ rgb: "#00f" }))

    ["red", "nope", "GGGGGG", :not_a_color, 123, {}, Xlsxrb::Elements::Color.new(theme: 1)].each do |bad|
      assert_raise(ArgumentError, "expected ArgumentError for #{bad.inspect}") do
        Xlsxrb::DslHelpers.normalize_drawing_color!(bad, context: "shape")
      end
    end

    assert_raise(ArgumentError) do
      Xlsxrb.build { |w| w.sheet("S") { |s| s.shape(preset: :rect, fill: { color: "red" }) } }
    end
    assert_raise(ArgumentError) do
      Xlsxrb.write(StringIO.new) { |w| w.sheet("S") { |s| s.shape(preset: :rect, line: { color: "nope" }) } }
    end
    assert_raise(ArgumentError) do
      Xlsxrb.build { |w| w.sheet("S") { |s| s.chart(:bar, series: [{ values: "S!$A$1:$A$1", fill: { color: "red" } }]) } }
    end
    assert_raise(ArgumentError) do
      Xlsxrb.write(StringIO.new) { |w| w.sheet("S") { |s| s.chart(:bar, series: [{ values: "S!$A$1:$A$1", fill: { color: "red" } }]) } }
    end

    wb = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.row([1])
        s.shape(preset: :rect, fill: { color: :red }, line: { color: "#00f" })
        s.chart(:column, series: [{ values: "S!$A$1:$A$1", fill: { color: :green } }])
      end
    end
    assert_equal("FF0000", wb.sheet("S").shapes.first.fill.color.rgb)
    assert_equal("0000FF", wb.sheet("S").shapes.first.line.color.rgb)
    assert_equal("008000", wb.sheet("S").charts.first.series.first.fill.color.rgb)
  end

  test "S2 validates remaining refs, drawing anchors, and Workbook#valid?" do
    png = "\x89PNG\r\n\x1a\n".b + ("x" * 16)

    # print_area
    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.print_area = "zz!" } } }
    assert_raise(ArgumentError) { Xlsxrb.write(StringIO.new) { |w| w.sheet("S") { |s| s.print_area = "zz!" } } }
    assert_equal("A1:B2,D1:E5", Xlsxrb.build { |w| w.sheet("S") { |s| s.print_area = "A1:B2, $D$1:$E$5" } }.sheet("S").print_area)

    # selection & freeze_pane
    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.selection("zz!") } } }
    assert_raise(ArgumentError) { Xlsxrb.write(StringIO.new) { |w| w.sheet("S") { |s| s.selection("zz!") } } }
    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.freeze_pane(row: 1, column: 1, top_left_cell: "zz!") } } }
    assert_raise(ArgumentError) { Xlsxrb.write(StringIO.new) { |w| w.sheet("S") { |s| s.freeze_pane(row: 1, column: 1, top_left_cell: "zz!") } } }

    # sort_state, sparkline_group, pivot_table, array_formula
    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.sort_state("zz!", [{ ref: "zz!" }]) } } }
    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.sort_state("A1:B5", [{ ref: "zz!" }]) } } }
    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.sparkline_group(sparklines: [{ sqref: "zz!", formula: "A1:A5" }]) } } }
    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.pivot_table("zz!", row_fields: ["k"], data_fields: [{ field: "v", subtotal: :sum }], field_names: %w[k v]) } } }
    assert_raise(ArgumentError) { Xlsxrb.array_formula("SUM(A1:A2)", ref: "zz!") }

    # Drawing anchors: negative or inverted from > to
    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.shape(preset: :rect, from_column: -1) } } }
    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.shape(preset: :rect, from_row: 5, to_row: 2) } } }
    assert_raise(ArgumentError) { Xlsxrb.write(StringIO.new) { |w| w.sheet("S") { |s| s.image(png, from_column: 9, to_column: 2) } } }
    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.chart(:column, from_column: 5, to_column: 2) } } }

    # Workbook#valid? catches invalid refs and anchors on manually edited workbooks
    base = Xlsxrb.build { |w| w.sheet("S") { |s| s.row([1]) } }
    ws = base.sheet("S")
    bad_hl = base.with(sheets: [ws.with(hyperlinks: { "0" => Xlsxrb::Elements::Hyperlink.new(url: "https://example.com") })])
    assert_false(bad_hl.valid?)
    assert_include(bad_hl.errors.join("\n"), "hyperlink")

    bad_tbl = base.with(sheets: [ws.with(tables: [Xlsxrb::Elements::Table.new(id: 1, name: "SalesTable", ref: "zz!")])])
    assert_false(bad_tbl.valid?)
    assert_include(bad_tbl.errors.join("\n"), "table")

    bad_anchor = base.with(sheets: [ws.with(shapes: [Xlsxrb::Elements::Shape.new(preset: :rect, from_column: 5, to_column: 2)])])
    assert_false(bad_anchor.valid?)
    assert_include(bad_anchor.errors.join("\n"), "to_column")
  end

  test "S3 rejects duplicate or empty table column names in strict mode and Workbook#valid?" do
    assert_raise(ArgumentError) do
      Xlsxrb.build { |w| w.sheet("S") { |s| s.table("A1:B2", columns: %w[a A], name: "SalesTable") } }
    end
    assert_raise(ArgumentError) do
      Xlsxrb.write(StringIO.new) { |w| w.sheet("S") { |s| s.table("A1:B2", columns: %w[a a], name: "SalesTable") } }
    end
    assert_raise(ArgumentError) do
      Xlsxrb.build { |w| w.sheet("S") { |s| s.table("A1:B2", columns: ["a", ""], name: "SalesTable") } }
    end

    relaxed = Xlsxrb.build(strict_excel_mode: false) do |w|
      w.sheet("S") { |s| s.table("A1:B2", columns: %w[a A], name: "SalesTable") }
    end
    assert_false(relaxed.valid?)
    assert_include(relaxed.errors.join("\n"), "duplicate table column name")

    empty_col = Xlsxrb.build(strict_excel_mode: false) do |w|
      w.sheet("S") { |s| s.table("A1:B2", columns: ["a", ""], name: "SalesTable") }
    end
    assert_false(empty_col.valid?)
    assert_include(empty_col.errors.join("\n"), "table column name must be a non-empty String")

    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_merge_range("B2:A1", strict_excel_mode: true) }
    assert_equal("B2:A1", Xlsxrb::DslHelpers.normalize_merge_range("B2:A1", strict_excel_mode: false))

    names = {}
    dnames = {}
    Xlsxrb::DslHelpers.register_table_names!({ name: "Sales", display_name: "SalesDisp" }, names, dnames)
    Xlsxrb::DslHelpers.register_table_names!({}, names, dnames)
    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.register_table_names!({ name: "sales" }, names, dnames) }
    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.register_table_names!({ display_name: "salesdisp" }, names, dnames) }

    taken = [["Tax", nil], %w[Local Sheet1]].to_h { |name, scope| [Xlsxrb::DslHelpers.defined_name_key!(name, scope, {}), true] }
    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.defined_name_key!("tax", nil, taken) }
    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.defined_name_key!("local", "sheet1", taken) }
    assert_nothing_raised { Xlsxrb::DslHelpers.defined_name_key!("Tax", "Sheet1", taken) }
    assert_nothing_raised { Xlsxrb::DslHelpers.defined_name_key!("Local", "Sheet2", taken) }
  end

  test "excel_name_key folds case and decomposes canonically equivalent sequences" do
    key = Xlsxrb::DslHelpers.method(:excel_name_key)
    assert_equal("sales_1", key.call("SaLeS_1"))
    # Full case folding: German sharp s, final sigma, and the long s.
    assert_equal("strasse", key.call("STRA\u00DFE"))
    assert_equal("strasse", key.call("Stra\u1E9Ee"))
    assert_equal("\u03C3s", key.call("\u03C2\u017F"))
    # Canonically equivalent sequences give one key: composed accents, the Kelvin and Angstrom signs,
    # Hangul syllables with and without a final consonant, and marks in either order.
    assert_equal("e\u0301ka\u030A", key.call("\u00E9\u212A\u212B"))
    assert_equal("\u1112\u1161\u11AB\u1100\u1161\u1100\u1173\u11AF", key.call("\uD55C\uAC00\uAE00"))
    assert_equal("e\u0323\u0302a\u0323\u0302", key.call("e\u0302\u0323a\u0302\u0323"))
    assert_equal("x\u093C\u0323\u0302\u0300\u0301", key.call("x\u0302\u0323\u0300\u093C\u0301"))
    # A mark of class 0 (U+0903) starts a new run, so marks are not moved across it.
    assert_equal("a\u0323\u0302\u0903\u0323\u0302", key.call("a\u0302\u0323\u0903\u0302\u0323"))
    # A character that folds to a composed one is decomposed after folding.
    assert_equal(key.call("\u03B9\u0308\u0301"), key.call("\u0390"))
    # The iota subscript is not the letter iota.
    assert_equal("\u03B1\u0313\0", key.call("\u1F88"))
    assert_equal("\u03B1\u0313\u03B9", key.call("\u1F08\u0399"))
    # Accents, the dotless i, and the dotted capital I stay distinct.
    assert_equal(%W[e e\u0301 \u0131 i\u0307], %W[e \u00E9 \u0131 \u0130].map(&key))
    names = %W[\u00DF \uFF41 \u30A2 A]
    snapshot = names.map(&:dup)
    names.each(&key)
    assert_equal(snapshot, names)
  end

  test "excel_name_key replaces compatibility characters except those Excel keeps distinct" do
    key = Xlsxrb::DslHelpers.method(:excel_name_key)
    # Full-width and half-width forms, circled and superscript digits, letterlike symbols, and squared kana.
    assert_equal("ab\u304B\u3099xy", key.call("\uFF21\uFF42\uFF76\uFF9Ex\uFF39"))
    assert_equal("\u306F\u309A", key.call("\uFF8A\uFF9F"))
    assert_equal("1220iiitm...(a)", key.call("\u2460\u00B2\u2473\u2162\u2122\u2026\u249C"))
    assert_equal(%W[\u304D\u308D \u304D\u3099\u304B\u3099 \u00B0c], %W[\u3314 \u3310 \u2103].map(&key))
    assert_equal(key.call("\u03A5"), key.call("\u03D2"))
    assert_equal("\u03C5\u0301", key.call("\u03D3"))
    # Characters made of Han, squared words with a prolonged sound mark, spacing accents,
    # high hamza letters, and four single characters keep their own identity.
    kept = %W[\u3231 \u337B \u3280 \u2F00 \u334D \u00A8 \u00B4 \uFFE3 \u0675 \uFBDD \u1D4C \u2D6F \u309F \u30FF]
    assert_equal(kept, kept.map(&key))
    # Format characters, Hangul fillers, and variation selectors are ignored.
    assert_equal("ab", key.call("\u200Ba\u00AD\u034F\u3164\uFFA0\uFE00\uFE0Fb\uFEFF"))
  end

  test "excel_name_key reads the digits of every script as ASCII digits" do
    key = Xlsxrb::DslHelpers.method(:excel_name_key)
    assert_equal("0123456789", key.call([*0x0660..0x0669].pack("U*")))
    assert_equal("059", key.call("\u0966\u096B\u096F"))
    # Two sets of digits that adjoin are read separately.
    assert_equal("0909", key.call("\u{116D0}\u{116D9}\u{116DA}\u{116E3}"))
    # Digits added in Unicode 16 and 17 are read by every Ruby, also by one with an older Unicode version.
    assert_equal("050505", key.call("\u{10D40}\u{10D45}\u{1CCF0}\u{1CCF5}\u{11DE0}\u{11DE5}"))
    assert_equal("0019191919", key.call("\u3007\u24FF\u24F5\u24FD\u2776\u277E\u2780\u2788\u278A\u2792"))
  end

  test "excel_name_key folds kana type and size and expands repetition marks" do
    key = Xlsxrb::DslHelpers.method(:excel_name_key)
    # Katakana becomes hiragana and small kana ordinary kana across the whole range.
    assert_equal("\u3042\u3046\u3099\u3051\u3093", key.call("\u30A1\u30F4\u30F6\u30F3"))
    assert_equal("\u308F\u3099\u30FB", key.call("\u30F7\u30FB"))
    assert_equal("\u3042\u3044\u3046\u3048\u304A\u3064\u3084\u3086\u3088\u308F\u304B\u3051", key.call("\u3041\u3043\u3045\u3047\u3049\u3063\u3083\u3085\u3087\u308E\u3095\u3096"))
    assert_equal("\u304F\u3057\u3059\u3068\u306C\u306F\u3072\u3075\u3078\u307B\u3080\u3089\u308A\u308B\u308C\u308D", key.call([*0x31F0..0x31FF].pack("U*")))
    assert_equal("\u304B\u3099", key.call("\u30AC"))

    # A prolonged sound mark repeats the vowel of the kana before it, once.
    same = {
      "\u304B\u30FC" => "\u304B\u3042", "\u30AD\u30FC" => "\u304D\u3044", "\u30E5\u30FC" => "\u3086\u3046",
      "\u30D9\u30FC" => "\u3079\u3048", "\u30DD\u30FC" => "\u307D\u304A", "\u30B5\u30FC\u30D0\u30FC" => "\u3055\u3042\u3070\u3042",
      # An iteration mark repeats the kana without its dakuten; a voiced one adds the dakuten.
      "\u304B\u309D" => "\u304B\u304B", "\u30AB\u30FD" => "\u304B\u304B", "\u304B\u309E" => "\u304B\u304C",
      "\u304E\u309D" => "\u304E\u304D", "\u304E\u309E" => "\u304E\u304E", "\u3074\u309D" => "\u3074\u3072", "\u30D1\u30FE" => "\u3071\u3070",
      # Ga repeats with its dakuten.
      "\u304C\u309D" => "\u304C\u304C", "\u30AC\u30FD" => "\u304C\u304C",
      "\u304B\u304D\u309D" => "\u304B\u304D\u304D", "\u30FD" => "\u309D", "\u30F3\uFF70" => "\u3093\u30FC"
    }
    assert_equal(same.values.map(&key), same.keys.map(&key))
    unexpanded = {
      # Only the first of several marks is expanded.
      "\u304B\u30FC\u30FC" => "\u304B\u3042\u30FC", "\u304C\u30FC\u30FC" => "\u304B\u3099\u3042\u30FC", "\u304B\u309D\u309D" => "\u304B\u304B\u309D",
      "\u3042\u309D\u30FC" => "\u3042\u3042\u30FC",
      # A voiced iteration mark after ga.
      "\u304C\u309E" => "\u304B\u3099\u309D\u3099", "\u30AC\u30FE" => "\u304B\u3099\u309D\u3099",
      # An iteration mark after the other kana type, and marks after a kana without a vowel or another character.
      "\u304B\u30FD" => "\u304B\u309D", "\u30AB\u309D" => "\u304B\u309D", "\u30F3\u30FC" => "\u3093\u30FC", "\u4E00\u30FC" => "\u4E00\u30FC", "x\u309D" => "x\u309D"
    }
    assert_equal(unexpanded.values, unexpanded.keys.map(&key))
  end

  test "validate_table_columns! treats column names as Excel does" do
    assert_raise_message("duplicate table column name: #{"\u3042\u3044".inspect}") do
      Xlsxrb::DslHelpers.validate_table_columns!(%W[\uFF71\uFF72 \u3042\u3044])
    end
    assert_raise_message("duplicate table column name: \"SS\"") { Xlsxrb::DslHelpers.validate_table_columns!(%W[\u00DF SS]) }
    assert_nothing_raised { Xlsxrb::DslHelpers.validate_table_columns!(%W[\u30AB \u30AC e \u00E9]) }
  end

  test "validate_table_columns! reads names from Strings, Hashes, and column elements" do
    validate = Xlsxrb::DslHelpers.method(:validate_table_columns!)
    column = Xlsxrb::Elements::TableColumn.new(name: "Name", id: 1)
    options = Class.new(Hash).new.merge!(name: "Name")
    ["name", :name, { name: "NAME" }, { name: :Name }, options, column].each do |duplicate|
      assert_raise_message(/\Aduplicate table column name: "name"\z/i) { validate.call([column, duplicate]) }
    end
    assert_raise_message('duplicate table column name: "1"') { validate.call([1, { name: 1 }]) }
    [nil, "", {}, { name: nil }, { name: "" }].each do |empty|
      assert_raise_message("table column name must be a non-empty String") { validate.call(["A", empty]) }
    end
    assert_raise_message('duplicate table column name: "A"') { validate.call(Class.new(Array).new(%w[A A])) }
    assert_equal([nil, nil], [validate.call(nil), validate.call("A")])
  end

  test "validate_table_column_count! compares the columns with the width of the range" do
    validate = Xlsxrb::DslHelpers.method(:validate_table_column_count!)
    assert_raise_message('table columns count (2) does not match range "B1:D9" width (3)') { validate.call("B1:D9", %w[A B]) }
    assert_raise_message('table columns count (1) does not match range "B1:D9" width (3)') { validate.call("B1:D9", Class.new(Array).new(["A"])) }
    assert_nil(validate.call("B1:D9", %w[A B C]))
    # Columns that are not an Array, and ranges that cannot be parsed, are reported by other checks.
    assert_equal([nil, nil, nil], [validate.call("B1:D9", nil), validate.call("B1:D9", "A"), validate.call("?", ["A"])])
  end

  test "register_table_names! records the names that are Strings" do
    names = {}
    display_names = {}
    text = Class.new(String)
    register = ->(table) { Xlsxrb::DslHelpers.register_table_names!(table, names, display_names) }
    register.call({ name: :Symbol, display_name: 5 })
    assert_equal([{}, {}], [names, display_names])
    register.call({ name: text.new("Sales"), display_name: text.new("Shown") })
    assert_equal([{ "sales" => true }, { "shown" => true }], [names, display_names])
    assert_raise_message('Duplicate table name: "SALES"') { register.call({ name: "SALES" }) }
    assert_raise_message('Duplicate table display name: "SHOWN"') { register.call({ display_name: "SHOWN" }) }
  end

  test "defined_name_key! tells names by their scope and without letter case" do
    check = Xlsxrb::DslHelpers.method(:defined_name_key!)
    assert_equal([%w[tax data], ["tax", nil]], [check.call("Tax", "Data", {}), check.call(:TAX, nil, {})])
    taken = { %w[tax data] => true }
    assert_raise_message('Duplicate defined name "Tax" in scope "DATA"') { check.call("Tax", "DATA", taken) }
    assert_raise_message('Duplicate defined name :tax in scope "data"') { check.call(:tax, "data", taken) }
    assert_equal([["tax", nil], %w[tax other], %w[rate data]], [check.call("tax", nil, taken), check.call("tax", "other", taken), check.call("rate", "data", taken)])
    assert_raise_message('Duplicate defined name "tax"') { check.call("tax", nil, { ["tax", nil] => true }) }
  end

  test "table_defined_name_collisions compares every table name with every defined name" do
    collisions = Xlsxrb::DslHelpers.method(:table_defined_name_collisions)
    text = Class.new(String)
    options = Class.new(Hash)
    defined_names = [{}, { name: :Symbol }, { name: "" }, options.new.merge!(name: text.new("Tax")), Xlsxrb::Elements::DefinedName.new(name: "Rate", value: "1"), { name: "TAX" }]
    tables = [
      { name: "", display_name: "tax" }, { name: 5, display_name: text.new("rate") }, options.new.merge!(name: "Tax"),
      Xlsxrb::Elements::Table.new(id: 1, name: "Free", display_name: "Rate", ref: "A1:B2")
    ]
    assert_equal(
      [
        'table display_name "tax" collides with defined name "Tax"',
        'table display_name "rate" collides with defined name "Rate"',
        'table name "Tax" collides with defined name "Tax"',
        'table display_name "Rate" collides with defined name "Rate"'
      ],
      collisions.call(tables, defined_names)
    )
    assert_equal([[], [], []], [collisions.call([], defined_names), collisions.call(tables, []), collisions.call(tables, [{ name: "Other" }])])
  end

  test "table and defined name duplicate checks treat names as Excel does" do
    names = {}
    dnames = {}
    Xlsxrb::DslHelpers.register_table_names!({ name: "Sales\u30A2", display_name: "Stra\u00DFe" }, names, dnames)
    assert_raise_message("Duplicate table name: #{"sales\u3042".inspect}") { Xlsxrb::DslHelpers.register_table_names!({ name: "sales\u3042" }, names, dnames) }
    assert_raise_message("Duplicate table display name: #{"\uFF33TRASSE".inspect}") { Xlsxrb::DslHelpers.register_table_names!({ display_name: "\uFF33TRASSE" }, names, dnames) }
    assert_nothing_raised { Xlsxrb::DslHelpers.register_table_names!({ name: "Sales\u30AC", display_name: "Stra\u00DF\u00E9" }, names, dnames) }

    key = Xlsxrb::DslHelpers.method(:defined_name_key!)
    taken = { key.call("Tax\u30A2", nil, {}) => true }
    assert_raise_message("Duplicate defined name #{"TAX\u3042".inspect}") { key.call("TAX\u3042", nil, taken) }
    assert_nothing_raised { key.call("Tax\u30AC", nil, taken) }
    # Neither scope is written as its key, so both sides must be folded to match.
    scoped = { key.call("Rate", "\u30B7\u30FC\u30C8", {}) => true }
    assert_raise_message("Duplicate defined name \"rate\" in scope #{"\uFF7C\uFF70\uFF84".inspect}") { key.call("rate", "\uFF7C\uFF70\uFF84", scoped) }
    assert_nothing_raised { key.call("rate", "\u30B8\u30FC\u30C8", scoped) }
    assert_nothing_raised { key.call("rate", nil, scoped) }

    assert_equal(
      ["table name #{"\uFF34ax\u30A2".inspect} collides with defined name #{"tax\u3042".inspect}"],
      Xlsxrb::DslHelpers.table_defined_name_collisions([{ name: "\uFF34ax\u30A2", display_name: "Tax\u30AC" }], [{ name: "tax\u3042" }])
    )
  end

  test "T2 image accepts width_emu and height_emu and round-trips in build and stream modes" do
    png = "\x89PNG\r\n\x1a\n".b + ("x" * 16)
    built = Xlsxrb.build do |w|
      w.sheet("S") { |s| s.image(png, width_emu: 952_500, height_emu: 476_250) }
    end
    streamed = StringIO.new
    Xlsxrb.write(streamed) do |w|
      w.sheet("S") { |s| s.image(png, width_emu: 952_500, height_emu: 476_250) }
    end

    { built: Xlsxrb.write(built), streamed: streamed.string }.each do |mode, bytes|
      loaded_img = Xlsxrb.load(StringIO.new(bytes)).sheet("S").images.first
      assert_equal(952_500, loaded_img.width_emu, mode.to_s)
      assert_equal(476_250, loaded_img.height_emu, mode.to_s)
    end
    assert_equal(952_500, built.sheet("S").images.first.width_emu)
    assert_equal(476_250, built.sheet("S").images.first.height_emu)

    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.image(png, width_emu: -1) } } }
    assert_raise(ArgumentError) { Xlsxrb.write(StringIO.new) { |w| w.sheet("S") { |s| s.image(png, height_emu: "10") } } }
  end

  test "T3 ChartBuilder#legend and legend= hint :position for :pos" do
    cb = Xlsxrb::ChartBuilder.new
    err1 = assert_raise(ArgumentError) { cb.legend = { pos: :top } }
    assert_match(/use :position/, err1.message)
    err2 = assert_raise(ArgumentError) { cb.legend(pos: :top) }
    assert_match(/use :position/, err2.message)
  end

  test "T4 enforces 4-hex-digit legacy_password_hash in build, stream, and Workbook#valid?" do
    %w[zzzz CC3D1].each do |bad|
      assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.sheet_protection(legacy_password_hash: bad) } } }
      assert_raise(ArgumentError) { Xlsxrb.write(StringIO.new) { |w| w.sheet("S") { |s| s.sheet_protection(legacy_password_hash: bad) } } }
      assert_raise(ArgumentError) do
        Xlsxrb.build do |w|
          w.workbook_protection(legacy_password_hash: bad)
          w.sheet("S")
        end
      end
      assert_raise(ArgumentError) do
        Xlsxrb.build do |w|
          w.workbook_protection(legacy_revisions_password_hash: bad)
          w.sheet("S")
        end
      end
    end

    %w[CC3D cafe].each do |good|
      wb = Xlsxrb.build { |w| w.sheet("S") { |s| s.sheet_protection(legacy_password_hash: good) } }
      assert_true(wb.valid?)
    end

    base = Xlsxrb.build { |w| w.sheet("S") { |s| s.row([1]) } }
    ws = base.sheet("S")
    bad_sp = base.with(sheets: [ws.with(sheet_protection: Xlsxrb::Elements::SheetProtection.new(legacy_password_hash: "zzzz"))])
    assert_false(bad_sp.valid?)
    assert_include(bad_sp.errors.join("\n"), "4-character hexadecimal")

    bad_wp = base.with(workbook_protection: Xlsxrb::Elements::WorkbookProtection.new(legacy_password_hash: "CC3D1"))
    assert_false(bad_wp.valid?)
    assert_include(bad_wp.errors.join("\n"), "4-character hexadecimal")

    bad_pr = base.with(sheets: [ws.with(protected_ranges: [Xlsxrb::Elements::ProtectedRange.new(name: "R1", sqref: "A1:B2", legacy_password_hash: "CC3")])])
    assert_false(bad_pr.valid?)
    assert_include(bad_pr.errors.join("\n"), "4-character hexadecimal")

    raw_bytes = Xlsxrb.write do |w|
      w.sheet("S") { |s| s.row([1]) }
    end
    reader = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(raw_bytes))
    patched_buf = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(patched_buf) do |zw|
      reader.entry_names.each do |name|
        content = reader.read_entry(name)
        case name
        when "xl/workbook.xml"
          content = content.sub("</workbook>", '<workbookProtection workbookPassword="CC3D1" revisionsPassword="ab"/></workbook>')
        when "xl/worksheets/sheet1.xml"
          content = content.sub("</worksheet>", '<sheetProtection password="123" sheet="1"/><protectedRanges><protectedRange name="R1" sqref="A1:B2" password="zzzz"/></protectedRanges></worksheet>')
        end
        zw.add_entry(name, content)
      end
    end
    patched_bytes = patched_buf.string

    loaded = Xlsxrb.load(StringIO.new(patched_bytes))
    assert_equal("CC3D1", loaded.workbook_protection.legacy_password_hash)
    assert_equal("ab", loaded.workbook_protection.legacy_revisions_password_hash)
    assert_equal("123", loaded.sheet("S").sheet_protection.legacy_password_hash)
    assert_equal("zzzz", loaded.sheet("S").protected_ranges.first.legacy_password_hash)

    assert_false(loaded.valid?)
    err_lines = loaded.errors.map(&:to_s).select { |e| e.include?("4-character hexadecimal string") }
    assert_equal(4, err_lines.size)

    Xlsxrb.read(StringIO.new(patched_bytes)) do |ss|
      assert_equal("123", ss.sheet_protection.legacy_password_hash)
      assert_equal("zzzz", ss.protected_ranges.first.legacy_password_hash)
    end
  end

  test "A2-A6 validates table name and defined name syntax in strict mode, valid?, and ExcelRules" do
    ["1x", "x y", "1 x", "A1", "T1", "T2", "Q1", "FY2025"].each do |bad_tbl_name|
      assert_raise(ArgumentError, bad_tbl_name) { Xlsxrb.build { |w| w.sheet("S") { |s| s.table("A1:B2", columns: %w[a b], name: bad_tbl_name) } } }
      assert_raise(ArgumentError, bad_tbl_name) { Xlsxrb.write(StringIO.new) { |w| w.sheet("S") { |s| s.table("A1:B2", columns: %w[a b], name: bad_tbl_name) } } }
      relaxed = Xlsxrb.build(strict_excel_mode: false) { |w| w.sheet("S") { |s| s.table("A1:B2", columns: %w[a b], name: bad_tbl_name) } }
      assert_false(relaxed.valid?, bad_tbl_name)
    end

    ["1x", "x y", "1 x"].each do |bad_dn|
      assert_raise(ArgumentError, bad_dn) do
        Xlsxrb.build do |w|
          w.sheet("S")
          w.defined_name(bad_dn, "S!$A$1")
        end
      end
      assert_raise(ArgumentError, bad_dn) do
        Xlsxrb.write(StringIO.new) do |w|
          w.sheet("S")
          w.defined_name(bad_dn, "S!$A$1")
        end
      end
      relaxed = Xlsxrb.build(strict_excel_mode: false) do |w|
        w.sheet("S")
        w.defined_name(bad_dn, "S!$A$1")
      end
      assert_false(relaxed.valid?, bad_dn)
    end

    # Cell-reference-shaped defined name "A1" is accepted (verified on Excel 16.118).
    wb_ok = Xlsxrb.build do |w|
      w.sheet("S") { |s| s.row([1]) }
      w.defined_name("A1", "S!$A$1")
    end
    assert_true(wb_ok.valid?)
  end

  test "A1, A8, A9 reject overlapping tables, table-merge intersections, and mismatched column counts" do
    # A9: column count mismatch
    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.table("A1:B3", name: "Sales", columns: %w[a b c]) } } }
    assert_raise(ArgumentError) { Xlsxrb.write(StringIO.new) { |w| w.sheet("S") { |s| s.table("A1:B3", name: "Sales", columns: %w[a]) } } }
    relaxed_col = Xlsxrb.build(strict_excel_mode: false) { |w| w.sheet("S") { |s| s.table("A1:B3", name: "Sales", columns: %w[a]) } }
    assert_false(relaxed_col.valid?)

    # A1: overlapping and nested tables; adjacent tables remain allowed
    assert_raise(ArgumentError) do
      Xlsxrb.build do |w|
        w.sheet("S") do |s|
          s.table("A1:B3", name: "LeftTable", columns: %w[a b])
          s.table("B1:C3", name: "RightTable", columns: %w[c d])
        end
      end
    end
    assert_raise(ArgumentError) do
      Xlsxrb.write(StringIO.new) do |w|
        w.sheet("S") do |s|
          s.table("A1:D4", name: "OuterTable", columns: %w[a b c d])
          s.table("B2:C3", name: "InnerTable", columns: %w[x y])
        end
      end
    end
    wb_adj = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.row(%w[a b c d])
        s.table("A1:B3", name: "LeftTable", columns: %w[a b])
        s.table("C1:D3", name: "RightTable", columns: %w[c d])
      end
    end
    assert_true(wb_adj.valid?)

    # A8: table intersecting merge in both orders (build and stream)
    assert_raise(ArgumentError) do
      Xlsxrb.build do |w|
        w.sheet("S") do |s|
          s.table("A1:B3", name: "Sales", columns: %w[a b])
          s.merge("A2:B2")
        end
      end
    end
    assert_raise(ArgumentError) do
      Xlsxrb.write(StringIO.new) do |w|
        w.sheet("S") do |s|
          s.merge("B3:C3")
          s.table("A1:B3", name: "Sales", columns: %w[a b])
        end
      end
    end
    relaxed_tm = Xlsxrb.build(strict_excel_mode: false) do |w|
      w.sheet("S") do |s|
        s.table("A1:B3", name: "Sales", columns: %w[a b])
        s.merge("B3:C3")
      end
    end
    assert_false(relaxed_tm.valid?)
    assert_include(relaxed_tm.errors.join("\n"), "overlaps merged cell range")
  end

  test "A7 rejects case-insensitive collisions between table names and defined names" do
    # Workbook-scoped collision (build)
    assert_raise(ArgumentError) do
      Xlsxrb.build do |w|
        w.sheet("A") do |s|
          s.row(%w[k v])
          s.table("A1:B2", name: "Sales", columns: %w[k v])
        end
        w.defined_name("sales", "A!$A$1")
      end
    end

    # Sheet-scoped collision (build)
    assert_raise(ArgumentError) do
      Xlsxrb.build do |w|
        w.sheet("A") do |s|
          s.row(%w[k v])
          s.table("A1:B2", name: "Sales", columns: %w[k v])
          s.defined_name("SALES", "A!$A$1", scope: :sheet)
        end
      end
    end

    # Streaming collision (workbook-scoped and sheet-scoped)
    assert_raise(ArgumentError) do
      Xlsxrb.write(StringIO.new) do |w|
        w.defined_name("sales", "A!$A$1")
        w.sheet("A") do |s|
          s.row(%w[k v])
          s.table("A1:B2", name: "Sales", columns: %w[k v])
        end
      end
    end
    assert_raise(ArgumentError) do
      Xlsxrb.write(StringIO.new) do |w|
        w.sheet("A") do |s|
          s.row(%w[k v])
          s.table("A1:B2", name: "Sales", columns: %w[k v])
          s.defined_name("Sales", "A!$A$1", scope: :sheet)
        end
      end
    end

    # display_name collision and Workbook#valid? / ExcelRules
    relaxed = Xlsxrb.build(strict_excel_mode: false) do |w|
      w.sheet("A") do |s|
        s.row(%w[k v])
        s.table("A1:B2", name: "TblData", display_name: "Revenue", columns: %w[k v])
      end
      w.defined_name("revenue", "A!$A$1")
    end
    assert_false(relaxed.valid?)
    assert_include(relaxed.errors.join("\n"), "collides with defined name")

    bytes = Xlsxrb.write(relaxed)
    require_relative "../support/excel_rules" unless defined?(ExcelRules)
    violations = ExcelRules.check(bytes)
    assert_true(violations.any? { |v| v.rule == :defined_name_integrity && v.message.include?("collides with table name") })
  end

  test "B1 validates split_pane, shared_formula, comment anchors, upper bounds, and Workbook#valid? checks" do
    assert_raise(ArgumentError) { Xlsxrb.shared_formula("A1+1", shared_index: 0, ref: "zz!") }

    [->(w) { w.sheet("S") { |s| s.split_pane(x_split: 1, y_split: 1, top_left_cell: "zz!") } },
     ->(w) { w.sheet("S") { |s| s.split_pane = { x_split: 1, top_left_cell: "zz!" } } },
     ->(w) { w.sheet("S") { |s| s.comment("A1", "x", from_column: -1, from_row: 0, to_column: 1, to_row: 1) } },
     ->(w) { w.sheet("S") { |s| s.comment("A1", "x", from_column: 5, from_row: 0, to_column: 2, to_row: 1) } },
     ->(w) { w.sheet("S") { |s| s.comment("A1", "x", from_column: 0, from_row: 0, to_column: 16_384, to_row: 1) } },
     ->(w) { w.sheet("S") { |s| s.shape(preset: :rect, from_column: 16_384, to_column: 16_390, from_row: 0, to_row: 2) } },
     ->(w) { w.sheet("S") { |s| s.shape(preset: :rect, from_column: 0, to_column: 2, from_row: 0, to_row: 1_048_576) } },
     ->(w) { w.sheet("S") { |s| s.chart(:column, from_column: 16_384, from_row: 0) } }].each do |fn|
      assert_raise(ArgumentError) { Xlsxrb.build(&fn) }
      assert_raise(ArgumentError) { Xlsxrb.write(StringIO.new, &fn) }
    end

    base = Xlsxrb.build { |w| w.sheet("S") { |s| s.row([1]) } }
    ws = base.sheet(0)

    ws_split = ws.with(split_pane: Xlsxrb::Elements::SplitPane.new(x_split: 1, top_left_cell: "zz!"))
    assert_false(base.with(sheets: [ws_split]).valid?)

    ws_sel = ws.with(selection: Xlsxrb::Elements::Selection.new(active_cell: "zz!", sqref: "bad!"))
    sel_errs = base.with(sheets: [ws_sel]).errors.join("\n")
    assert_include(sel_errs, "selection active_cell")
    assert_include(sel_errs, "selection sqref")

    ws_cm = ws.with(comments: [Xlsxrb::Elements::Comment.new(ref: "zz!", text: "hi", from_column: -1, from_row: 0, to_column: 1, to_row: 1)])
    cm_errs = base.with(sheets: [ws_cm]).errors.join("\n")
    assert_include(cm_errs, "comment")

    bad_formula = Xlsxrb::Elements::Formula.new(expression: "1", type: :array, ref: "zz!", data_table_ref1: "bad!", data_table_ref2: "nope!")
    bad_cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: bad_formula, formula: bad_formula)
    ws_formula = ws.with(rows: [Xlsxrb::Elements::Row.new(index: 0, cells: [bad_cell])])
    f_errs = base.with(sheets: [ws_formula]).errors.join("\n")
    assert_include(f_errs, "formula ref")
    assert_include(f_errs, "formula data_table_ref1")
    assert_include(f_errs, "formula data_table_ref2")
  end

  test "B4 aligns DrawingML color parsing with SpreadsheetML and rejects non-FF alpha" do
    assert_equal("FF0000", Xlsxrb::DslHelpers.normalize_drawing_color!("#F00"))
    assert_equal("FF0000", Xlsxrb::DslHelpers.normalize_drawing_color!("FFFF0000"))
    assert_equal("FF0000", Xlsxrb::DslHelpers.normalize_drawing_color!("#ffFF0000"))
    assert_equal("FF0000", Xlsxrb::DslHelpers.normalize_drawing_color!(Xlsxrb::Elements::Color.new(rgb: "FFFF0000")))

    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_drawing_color!("F00") }
    err = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_drawing_color!("80FF0000") }
    assert_include(err.message, "give the alpha in percent")
    err_obj = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_drawing_color!(Xlsxrb::Elements::Color.new(rgb: "80FF0000")) }
    assert_include(err_obj.message, "give the alpha in percent")

    ["F00", "80FF0000", Xlsxrb::Elements::Color.new(rgb: "80FF0000")].each do |bad|
      assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.shape(preset: :rect, fill_color: bad) } } }
      assert_raise(ArgumentError) { Xlsxrb.write(StringIO.new) { |w| w.sheet("S") { |s| s.shape(preset: :rect, line_color: bad) } } }
    end
  end

  test "B5 requires image width_emu and height_emu to be provided together" do
    minimal_png = "\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x06\x00\x00\x00\x1f\x15c4\x00\x00\x00\x00IEND\xaeB`\x82".b

    [{ width_emu: 100 }, { height_emu: 200 }].each do |opts|
      assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.image(minimal_png, **opts) } } }
      assert_raise(ArgumentError) { Xlsxrb.write(StringIO.new) { |w| w.sheet("S") { |s| s.image(minimal_png, **opts) } } }
    end

    wb = Xlsxrb.build { |w| w.sheet("S") { |s| s.image(minimal_png, width_emu: 100, height_emu: 200) } }
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(wb)))
    assert_equal(100, loaded.sheet(0).images.first.width_emu)
    assert_equal(200, loaded.sheet(0).images.first.height_emu)
  end

  test "run_font_options turns superscript: and subscript: into vertical_align: and leaves other options as given" do
    helpers = Xlsxrb::DslHelpers
    plain = { bold: true, vertical_align: :baseline }
    assert_same(plain, helpers.run_font_options(plain))
    assert_equal({ bold: true, vertical_align: :superscript }, helpers.run_font_options({ bold: true, superscript: true }))
    assert_equal({ vertical_align: :subscript }, helpers.run_font_options({ subscript: true }))
    # false and nil set nothing, and the keys are still taken out.
    assert_equal({ bold: true }, helpers.run_font_options({ bold: true, superscript: false }))
    assert_equal({}, helpers.run_font_options({ subscript: nil }))
    # vertical_align wins over either, and the two are not given together.
    %i[superscript subscript].each { |key| assert_equal({ vertical_align: :baseline }, helpers.run_font_options({ vertical_align: :baseline, key => true })) }
    assert_equal("superscript: and subscript: are given together, and a text has one of them", rejection { helpers.run_font_options({ subscript: true, superscript: true }) })
    given = { superscript: true }
    helpers.run_font_options(given)
    assert_equal({ superscript: true }, given)
  end

  test "B7 rejects nil custom_property values in build and streaming modes" do
    unless defined?(RBS::Test)
      assert_raise(ArgumentError) do
        Xlsxrb.build do |w|
          w.sheet("S")
          w.custom_property("k", nil)
        end
      end
      assert_raise(ArgumentError) do
        Xlsxrb.write(StringIO.new) do |w|
          w.sheet("S")
          w.custom_property("k", nil)
        end
      end
    end
    assert_nil(Xlsxrb::Elements::CustomProperty.new.value)
  end

  test "B8 resolves defined_name scope case-insensitively and rejects unknown CF sub-hash keys" do
    wb = Xlsxrb.build do |w|
      w.sheet("Data") { |s| s.row([1]) }
      w.defined_name("N1", "Data!$A$1", scope: "data")
    end
    assert_equal(0, wb.defined_names.first.local_sheet_id)
    assert_true(wb.valid?)

    io = StringIO.new
    Xlsxrb.write(io) do |w|
      w.defined_name("N1", "Data!$A$1", scope: "data")
      w.sheet("Data") { |s| s.row([1]) }
    end
    loaded = Xlsxrb.load(StringIO.new(io.string))
    assert_equal(0, loaded.defined_names.first.local_sheet_id)

    ws = Xlsxrb::Elements::Worksheet.new(name: "Data")
    wb_ci = Xlsxrb::Elements::Workbook.new(sheets: [ws], defined_names: [{ name: "N1", value: "Data!$A$1", local_sheet_name: "data" }])
    assert_true(wb_ci.valid?)

    assert_raise(ArgumentError) do
      Xlsxrb.build { |w| w.sheet("S") { |s| s.conditional_format("A1:A2", type: :data_bar, data_bar: { bogus: 1 }) } }
    end
    assert_raise(ArgumentError) do
      Xlsxrb.write(StringIO.new) { |w| w.sheet("S") { |s| s.conditional_format("A1:A2", type: :color_scale, color_scale: { colours: %w[FF0000 00FF00] }) } }
    end
    assert_raise(ArgumentError) do
      Xlsxrb.build { |w| w.sheet("S") { |s| s.conditional_format("A1:A2", type: :icon_set, icon_set: { unknown: true }) } }
    end
  end
end

# Each class below names the methods it covers, so a mutation of one of them runs only that class.

class DslHelpersNormalizeColumnIndicesTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.normalize_column_indices"

  test "normalize_column_indices handles single, array, and range arguments" do
    # Single value
    assert_equal([0], Xlsxrb::DslHelpers.normalize_column_indices(0))
    assert_equal([0], Xlsxrb::DslHelpers.normalize_column_indices("A"))
    assert_equal([1], Xlsxrb::DslHelpers.normalize_column_indices(:B))

    # Range
    assert_equal([1, 2, 3], Xlsxrb::DslHelpers.normalize_column_indices(1..3))
    assert_equal([0, 1, 2], Xlsxrb::DslHelpers.normalize_column_indices("A".."C"))

    # Array
    assert_equal([0, 2, 4], Xlsxrb::DslHelpers.normalize_column_indices([0, "C", :E]))
  end

  test "normalize_column_indices raises for a range without columns" do
    assert_equal('The range "C".."A" of columns is empty, and nothing is written for it', rejection { Xlsxrb::DslHelpers.normalize_column_indices("C".."A") })
    assert_equal([2], Xlsxrb::DslHelpers.normalize_column_indices(2..2))
  end
end

class DslHelpersAbsoluteRangeTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.absolute_range"

  test "absolute_range converts range and single cell to absolute references" do
    assert_equal("$A$1:$B$2", Xlsxrb::DslHelpers.absolute_range("A1:B2"))
    assert_equal("$A$1", Xlsxrb::DslHelpers.absolute_range("A1"))
    assert_equal("$AA$10:$ZZ$99", Xlsxrb::DslHelpers.absolute_range("AA10:ZZ99"))

    # Idempotent on already absolute references
    assert_equal("$A$1:$B$2", Xlsxrb::DslHelpers.absolute_range("$A$1:$B$2"))
    assert_equal("$A$1", Xlsxrb::DslHelpers.absolute_range("$A$1"))
    assert_equal("$A$1", Xlsxrb::DslHelpers.absolute_range("$A1"))
    assert_equal("$A$1", Xlsxrb::DslHelpers.absolute_range("A$1"))
  end
end

class DslHelpersPrintAreaFormulaTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.print_area_formula"
  cover "Xlsxrb::DslHelpers.reference_areas"

  test "print_area_formula names the sheet before every area" do
    assert_equal("'S'!$A$1:$B$2", Xlsxrb::DslHelpers.print_area_formula("S", "A1:B2"))
    assert_equal("'It''s, 1'!$A$1:$B$2,'It''s, 1'!$D$1:$E$2,'It''s, 1'!$G$1", Xlsxrb::DslHelpers.print_area_formula("It's, 1", "A1:B2, $D$1:E2 ,G1"))
  end

  test "reference_areas removes the sheet names and the markers of an absolute reference" do
    {
      "'S'!$A$1:$B$2" => ["A1:B2"],
      "S!$A$1:$B$2, S!$D$1" => ["A1:B2", "D1"],
      "$A$1:$B$2 ,$D$1" => ["A1:B2", "D1"],
      "'It''s, 1!'!$A$1:$B$2,'It''s, 1!'!$D$1" => ["A1:B2", "D1"],
      "'S'!$1:$2,'S'!$A:$B" => ["1:2", "A:B"],
      "'S!$A$1" => ["A1"],
      "Data!$A$1, $B$2" => %w[A1 B2],
      "" => []
    }.each { |formula, areas| assert_equal(areas, Xlsxrb::DslHelpers.reference_areas(formula), formula) }
  end
end

class DslHelpersSheetNameTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.sheet_name"

  test "sheet_name returns a String for a String and a Symbol" do
    string_subclass = Class.new(String)
    assert_nil(Xlsxrb::DslHelpers.sheet_name(nil))
    assert_equal("Data", Xlsxrb::DslHelpers.sheet_name("Data"))
    assert_equal("Data", Xlsxrb::DslHelpers.sheet_name(string_subclass.new("Data")))
    assert_equal("Data", Xlsxrb::DslHelpers.sheet_name(:Data))
    ["日本".encode("Shift_JIS"), "日本".encode("Shift_JIS").to_sym, "日本".b].each { |name| assert_equal("日本", Xlsxrb::DslHelpers.sheet_name(name)) }

    error = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.sheet_name(1) }
    assert_equal("sheet name must be a String or a Symbol (got 1)", error.message)
  end
end

class DslHelpersPaneAttributesTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.setting_attributes"
  cover "Xlsxrb::DslHelpers.freeze_pane_attributes"
  cover "Xlsxrb::DslHelpers.split_pane_attributes"
  cover "Xlsxrb::DslHelpers.selection_attributes"

  test "setting_attributes takes a Hash or a value object and rejects unknown keys and other types" do
    attributes = ->(spec) { Xlsxrb::DslHelpers.setting_attributes(Xlsxrb::Elements::SplitPane, spec, "split_pane=") }
    assert_equal({ x_split: 1 }, attributes.call({ "x_split" => 1 }))
    assert_equal({ y_split: 2, state: :split }, attributes.call(Xlsxrb::Elements::SplitPane.new(y_split: 2, state: :split)))
    assert_equal({ x_split: 3 }, attributes.call(Struct.new(:x_split).new(3)))

    error = assert_raise(ArgumentError) { attributes.call({ xsplit: 1 }) }
    assert_equal("unknown keyword: :xsplit for Xlsxrb::Elements::SplitPane; did you mean :x_split?", error.message)
    error = assert_raise(ArgumentError) { attributes.call(5) }
    assert_equal("split_pane= takes a Hash or an instance of Xlsxrb::Elements::SplitPane (got 5)", error.message)
    error = assert_raise(ArgumentError) { attributes.call([]) }
    assert_equal("split_pane= takes a Hash or an instance of Xlsxrb::Elements::SplitPane (got [])", error.message)
  end

  test "freeze_pane_attributes raises for a negative row and for a pane that freezes nothing" do
    assert_equal("row: -1 of a freeze_pane freezes no row", rejection { Xlsxrb::DslHelpers.freeze_pane_attributes(row: -1) })
    [{}, { row: 0 }, { column: 0 }, { row: 0, column: "A" }].each { |given| assert_equal("freeze_pane without a row: or a column: above 0 freezes nothing", rejection { Xlsxrb::DslHelpers.freeze_pane_attributes(**given) }) }
    [{ row: 1 }, { column: 1 }].each { |given| assert_nil(rejection { Xlsxrb::DslHelpers.freeze_pane_attributes(**given) }) }
  end

  test "freeze_pane_attributes derives the first visible cell and the active pane" do
    {
      { row: 1 } => [1, 0, "A2", :bottom_left],
      { column: 2 } => [0, 2, "C1", :top_right],
      { row: 1, column: "B" } => [1, 1, "B2", :bottom_right],
      { row: 1, top_left_cell: "A9", active_pane: :top_left } => [1, 0, "A9", :top_left]
    }.each do |given, expected|
      assert_equal(%i[row column top_left_cell active_pane].zip(expected).to_h, Xlsxrb::DslHelpers.freeze_pane_attributes(**given), given.inspect)
    end
    error = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.freeze_pane_attributes(row: 1, top_left_cell: "zz!") }
    assert_equal('Invalid freeze_pane top_left_cell cell reference: "zz!"', error.message)
    error = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.freeze_pane_attributes(row: 1, active_pane: :middle) }
    assert_match(/active_pane/, error.message)
  end

  test "the row of a freeze pane and the splits of a split pane are numbers" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    helpers = Xlsxrb::DslHelpers
    ["1", 1.0, true].each { |row| assert_raise(ArgumentError.new("freeze_pane row: takes a number of rows, an Integer, got #{row.inspect}")) { helpers.freeze_pane_attributes(row: row) } }
    assert_equal([0, 0], [nil, false].map { |row| helpers.freeze_pane_attributes(row: row, column: 1)[:row] })
    %i[x_split y_split].each do |key|
      ["9", true, -1].each { |split| assert_raise(ArgumentError.new("split_pane #{key}: takes a number of at least 0.0, got #{split.inspect}")) { helpers.split_pane_attributes(key => split) } }
      assert_equal([1.5, 0], [1.5, nil].map { |split| helpers.split_pane_attributes(key => split)[key] })
    end
  end

  test "split_pane_attributes fills in the offsets and the state" do
    assert_equal({ x_split: 0, y_split: 0, top_left_cell: nil, state: :split }, Xlsxrb::DslHelpers.split_pane_attributes)
    assert_equal({ x_split: 10, y_split: 20, top_left_cell: "B2", state: :frozen_split, active_pane: :top_right },
                 Xlsxrb::DslHelpers.split_pane_attributes(x_split: 10, y_split: 20, top_left_cell: "B2", state: :frozen_split, active_pane: :top_right))
    error = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.split_pane_attributes(top_left_cell: "zz!") }
    assert_equal('Invalid split_pane top_left_cell cell reference: "zz!"', error.message)
    assert_match(/active_pane/, assert_raise(ArgumentError) { Xlsxrb::DslHelpers.split_pane_attributes(active_pane: :middle) }.message)
    assert_match(/state/, assert_raise(ArgumentError) { Xlsxrb::DslHelpers.split_pane_attributes(state: :open) }.message)
  end

  test "selection_attributes checks the references and the pane" do
    assert_equal({ active_cell: "A1", sqref: "A1:B2", pane: :top_left }, Xlsxrb::DslHelpers.selection_attributes({ "active_cell" => "A1", sqref: "A1:B2", pane: :top_left }))
    error = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.selection_attributes({ active_cell: "zz!" }) }
    assert_equal('Invalid selection active_cell cell reference: "zz!"', error.message)
    assert_equal('Invalid selection range: "zz!"', rejection { Xlsxrb::DslHelpers.selection_attributes({ active_cell: "A1", sqref: "zz!" }) })
    { { active_cell: "a1", sqref: "$a$1:b2" } => { active_cell: "A1", sqref: "A1:B2" }, { sqref: "b2" } => { sqref: "B2" }, { active_cell: "b2" } => { active_cell: "B2" } }.each do |given, held|
      assert_equal(held, Xlsxrb::DslHelpers.selection_attributes(given))
    end
    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.selection_attributes({ pane: :middle }) }
    error = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.selection_attributes(5) }
    assert_equal("selection= takes a Hash or an instance of Xlsxrb::Elements::Selection (got 5)", error.message)
  end
end

class UtilsUtf8TextTest < Test::Unit::TestCase
  cover "Xlsxrb::Ooxml::Utils.utf8_text"

  test "utf8_text converts text to UTF-8 and takes binary text as UTF-8" do
    ["日本", "abc".encode("US-ASCII")].each { |text| assert_same(text, Xlsxrb::Ooxml::Utils.utf8_text(text)) }

    binary = "日本".b
    assert_equal("日本", Xlsxrb::Ooxml::Utils.utf8_text(binary))
    assert_equal(Encoding::BINARY, binary.encoding)

    %w[Shift_JIS EUC-JP UTF-16LE].each do |encoding|
      converted = Xlsxrb::Ooxml::Utils.utf8_text("日本".encode(encoding))
      assert_equal("日本", converted, encoding)
      assert_equal(Encoding::UTF_8, converted.encoding, encoding)
    end
    assert_raise(Encoding::InvalidByteSequenceError) { Xlsxrb::Ooxml::Utils.utf8_text("\x81".dup.force_encoding("Shift_JIS")) }
  end
end

class DslHelpersRelativeReferenceTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.relative_reference"

  test "relative_reference removes the markers of an absolute cell reference" do
    {
      "$A$1" => "A1", "$A1" => "A1", "A$1" => "A1", "A1" => "A1", "$AA$10" => "AA10", "$a$1" => "a1", "$xfd$1048576" => "xfd1048576",
      :"$B$2" => "B2", :B2 => "B2", :"b$2" => "b2", "$A$01" => "A01"
    }.each { |given, expected| assert_equal(expected, Xlsxrb::DslHelpers.relative_reference(given), given.inspect) }
  end

  test "relative_reference returns what is not a cell reference as it is" do
    [
      "$$A1", "A$$1", "$A$1$", "$A$", "$1", "$", "", "A", "1", "$A$1:$B$2", "S!$A$1", " $A$1", "$A$1 ", "$A $1",
      "$A$1\n", "\n$A$1", "x\n$A$1", "$A$1\nx", "$A-1", "$A$1a", "$\u00C4$1", "$A$\uFF11", :"$A$", :"$$A1"
    ].each do |given|
      result = Xlsxrb::DslHelpers.relative_reference(given)

      assert_equal(given.to_s.b, result, given.inspect)
      assert_equal(Encoding::BINARY, result.encoding)
    end
  end

  test "relative_reference returns nil for a value that is neither a String nor a Symbol" do
    [nil, 5, ["$A$1"], { ref: "$A$1" }, 1.5, true].each { |given| assert_nil(Xlsxrb::DslHelpers.relative_reference(given), given.inspect) }
  end

  test "relative_reference leaves the reference it is given unchanged" do
    given = "$A$1"

    assert_equal("A1", Xlsxrb::DslHelpers.relative_reference(given.freeze))
    assert_equal("$A$1", given)
  end
end

class DslHelpersReferenceCoordinatesTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.reference_coordinates"

  test "reference_coordinates reads a cell reference with and without the markers of an absolute one" do
    {
      "A1" => [0, 0], "xfd1048576" => [1_048_575, 16_383], "$B$2" => [1, 1], "$B2" => [1, 1], "B$2" => [1, 1],
      :C3 => [2, 2], :"$c$3" => [2, 2], "ZZZ9" => [8, 18_277]
    }.each { |given, expected| assert_equal(expected, Xlsxrb::DslHelpers.reference_coordinates(given), given.inspect) }
  end

  test "reference_coordinates returns nil for what is not a cell reference, in any encoding" do
    ["", "A", "1", "A0", "$$A1", "A1:B2", "S!A1", " A1", "A1\n", "\u00C41", "A\uFF11", "A1".encode("UTF-16LE"), "$A$1".encode("UTF-32BE"),
     "\xFFA1", nil, 5, 1.5, ["A1"], { ref: "A1" }].each do |given|
      assert_nil(Xlsxrb::DslHelpers.reference_coordinates(given), given.inspect)
    end
  end

  test "a reference without markers is read without the substitution" do
    omit "the runtime checks of the signatures allocate objects of their own" if defined?(RBS::Test)
    { Xlsxrb.method(:parse_ref) => "A1", Xlsxrb.method(:parse_range) => "A1:B2" }.each do |method, reference|
      method.call(reference)
      before = GC.stat(:total_allocated_objects)
      100.times { method.call(reference) }
      objects = (GC.stat(:total_allocated_objects) - before) / 100.0
      # They took 9 and 25 when each reference went through the substitution.
      assert_operator(objects, :<, reference.include?(":") ? 18 : 6, "#{method.name}: #{objects}")
    end
  end
end

class DslHelpersRelativeColumnTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.relative_column"

  test "relative_column removes the marker of an absolute reference before column letters" do
    { "$A" => "A", "$a" => "a", "$AA" => "AA", "$xfd" => "xfd", :"$B" => "B", :"$bc" => "bc" }.each do |given, expected|
      assert_equal(expected, Xlsxrb::DslHelpers.relative_column(given), given.inspect)
    end
  end

  test "relative_column returns what is not column letters after one marker as it is" do
    [
      "A", "", "$", "$$A", "$A$", "A$", "$1", "$A1", "$A$1", " $A", "$A ", "$A\n", "\n$A", "x\n$A", "$A\nx", "$-3", "$\u00C4", "\xFF", "$\xFF",
      :A, :"$", :"$$A", :"$A$", :"$A$1", 0, 5, -1, nil, 1.5, ["$A"], true
    ].each do |given|
      assert_same(given, Xlsxrb::DslHelpers.relative_column(given), given.inspect)
    end
  end

  test "relative_column leaves the column it is given unchanged" do
    given = "$A"

    assert_equal("A", Xlsxrb::DslHelpers.relative_column(given.freeze))
    assert_equal("$A", given)
  end
end

class DslHelpersCheckRowValuesTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.check_row_values!"

  test "check_row_values! passes values that have every reader and raises for the others" do
    helpers = Xlsxrb::DslHelpers
    assert_equal(%i[each_with_index size []], helpers::BUILT_ROW_READERS)
    assert_equal(%i[length []], helpers::STREAMED_ROW_READERS)

    row = Struct.new(:a).new(1)
    [helpers::BUILT_ROW_READERS, helpers::STREAMED_ROW_READERS, []].each do |readers|
      assert_nil(helpers.check_row_values!(row, readers))
      assert_nil(helpers.check_row_values!([1], readers))
    end

    # A text has both readers of a streamed row and is rejected all the same. A Range has one of the two.
    {
      nil => [helpers::BUILT_ROW_READERS, helpers::STREAMED_ROW_READERS, %i[size], %i[to_s size], %i[size to_s]],
      "ab" => [helpers::BUILT_ROW_READERS, helpers::STREAMED_ROW_READERS],
      ab: [helpers::BUILT_ROW_READERS, helpers::STREAMED_ROW_READERS],
      (1..2) => [helpers::BUILT_ROW_READERS, helpers::STREAMED_ROW_READERS],
      5 => [helpers::BUILT_ROW_READERS, helpers::STREAMED_ROW_READERS]
    }.each do |values, lists|
      lists.each do |readers|
        assert_raise(ArgumentError.new("row expects an Array or a Hash of cell values, got #{values.inspect}")) do
          helpers.check_row_values!(values, readers)
        end
      end
    end
  end
end

class DslHelpersNormalizeRowValuesTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.normalize_row_values"
  cover "Xlsxrb::DslHelpers.hash_column"

  test "normalize_row_values returns array as-is without allocations" do
    arr = [1, "two", 3.0]
    assert_same(arr, Xlsxrb::DslHelpers.normalize_row_values(arr))
    assert_nil(Xlsxrb::DslHelpers.normalize_row_values(nil))
  end

  test "normalize_row_values raises for a second key of a column, unless the first gives nothing" do
    normalize = Xlsxrb::DslHelpers.method(:normalize_row_values)
    assert_equal([2, 3], normalize.call({ "A" => nil, 1 => 3, 0 => 2 }))
    assert_raise(ArgumentError.new("row has two keys for column A; give each column once")) { normalize.call({ "A" => 1, 0 => 2 }) }
    assert_raise(ArgumentError.new("row has two keys for column B; give each column once")) { normalize.call({ "B" => false, 1 => 3 }) }
  end

  test "normalize_row_values converts column-keyed hash to sparse array" do
    assert_equal([], Xlsxrb::DslHelpers.normalize_row_values({}))
    assert_equal([10, nil, 30], Xlsxrb::DslHelpers.normalize_row_values({ "A" => 10, "C" => 30 }))
    assert_equal(["x", nil, "y"], Xlsxrb::DslHelpers.normalize_row_values({ 0 => "x", 2 => "y" }))
    assert_equal([42], Xlsxrb::DslHelpers.normalize_row_values({ A: 42 }))
    # An index over the limit is counted by the caller, which allows it with strict_excel_mode: false.
    assert_equal(16_385, Xlsxrb::DslHelpers.normalize_row_values({ 16_384 => 1 }).size)
    assert_equal(16_384, Xlsxrb::DslHelpers.normalize_row_values({ XFD: 1 }).size)
    %w[XFE name].each do |word|
      message = "the keys of a row given as a Hash are columns, such as \"A\" or 0, and #{word.inspect} is none; give the values of a record as an Array"
      assert_raise(ArgumentError.new(message)) { Xlsxrb::DslHelpers.normalize_row_values({ word => 1 }) }
    end

    # Hash subclass support
    subclass_hash = Class.new(Hash).new
    subclass_hash["B"] = 99
    assert_equal([nil, 99], Xlsxrb::DslHelpers.normalize_row_values(subclass_hash))
  end
end

class DslHelpersNormalizeRowStylesTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.normalize_row_styles"
  cover "Xlsxrb::DslHelpers.check_column_style!"

  test "normalize_row_styles returns non-hash values as-is without allocations" do
    arr = %i[s1 s2]
    assert_same(arr, Xlsxrb::DslHelpers.normalize_row_styles(arr))
    assert_nil(Xlsxrb::DslHelpers.normalize_row_styles(nil))
    assert_equal(:bold, Xlsxrb::DslHelpers.normalize_row_styles(:bold))
  end

  test "normalize_row_styles raises for a second key of a column, unless the first is a range or gives nothing" do
    normalize = Xlsxrb::DslHelpers.method(:normalize_row_styles)
    assert_equal(%i[y z v], normalize.call({ 0..2 => :w, "B" => nil, 0 => :y, 1 => :z, [2] => :v }))
    assert_raise(ArgumentError.new("cell_styles has two keys for column A; give each column once")) { normalize.call({ "A" => :x, 0 => :y }) }
  end

  test "normalize_row_styles accepts each kind of style in a hash" do
    assert_equal([nil, :x], Xlsxrb::DslHelpers.normalize_row_styles({ b: :x }))
    assert_equal([nil], Xlsxrb::DslHelpers.normalize_row_styles({ "A" => nil }))
    assert_equal(["s"], Xlsxrb::DslHelpers.normalize_row_styles({ "A" => "s" }))
    assert_equal([:s], Xlsxrb::DslHelpers.normalize_row_styles({ "A" => :s }))
    assert_equal([1], Xlsxrb::DslHelpers.normalize_row_styles({ "A" => 1 }))
    assert_equal([{ bold: true }], Xlsxrb::DslHelpers.normalize_row_styles({ "A" => { bold: true } }))

    # String and Hash subclass support
    name = Class.new(String).new("s")
    inline = Class.new(Hash).new.merge!(bold: true)
    assert_equal([name, inline], Xlsxrb::DslHelpers.normalize_row_styles({ "A" => name, "B" => inline }))
  end

  test "normalize_row_styles rejects a hash that reads like an inline style" do
    hint = "a Hash given to cell_styles maps columns to styles; " \
           "pass inline styles in an Array, as in cell_styles: [{ bold: true }], " \
           "or style the whole row with row_style: { bold: true }"

    error = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_row_styles({ bold: true }) }
    assert_equal(":bold is a style option, but #{hint}", error.message)
    error = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_row_styles({ "A" => :s, font_size: 12 }) }
    assert_equal(":font_size is a style option, but #{hint}", error.message)

    error = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_row_styles({ b: true }) }
    assert_equal("true for column :b is not a style; #{hint}", error.message)
    error = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_row_styles({ "B" => false }) }
    assert_equal("false for column \"B\" is not a style; #{hint}", error.message)
    error = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_row_styles({ (0..1) => 1.5 }) }
    assert_equal("1.5 for column 0..1 is not a style; #{hint}", error.message)
    error = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_row_styles({ "A" => 1/3r }) }
    assert_equal("(1/3) for column \"A\" is not a style; #{hint}", error.message)
  end

  test "normalize_row_styles converts hash with ranges and arrays to sparse array" do
    assert_equal([], Xlsxrb::DslHelpers.normalize_row_styles({}))
    assert_equal([:header], Xlsxrb::DslHelpers.normalize_row_styles({ "A" => :header }))
    assert_equal([:s1, :s1, :s1, nil, :s2], Xlsxrb::DslHelpers.normalize_row_styles({ 0..2 => :s1, 4 => :s2 }))
    assert_equal([nil, :s3, nil, :s3], Xlsxrb::DslHelpers.normalize_row_styles({ [1, 3] => :s3 }))

    # Column letter array / range requiring column_index conversion
    assert_equal([nil, :s_b, nil, :s_b], Xlsxrb::DslHelpers.normalize_row_styles({ %w[B D] => :s_b }))
    assert_equal(%i[s_ab s_ab], Xlsxrb::DslHelpers.normalize_row_styles({ ("A".."B") => :s_ab }))

    # Hash, Range, and Array subclass support
    subclass_hash = Class.new(Hash).new
    subclass_hash["A"] = :h1
    assert_equal([:h1], Xlsxrb::DslHelpers.normalize_row_styles(subclass_hash))

    subclass_range = Class.new(Range).new(0, 1)
    assert_equal(%i[r1 r1], Xlsxrb::DslHelpers.normalize_row_styles({ subclass_range => :r1 }))

    subclass_array = Class.new(Array).new
    subclass_array << 0
    assert_equal([:a1], Xlsxrb::DslHelpers.normalize_row_styles({ subclass_array => :a1 }))
  end
end

class DslHelpersValidateRowBoundsTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.validate_row_bounds!"

  test "validate_row_bounds! validates limits under strict mode" do
    # Valid boundaries
    assert_nil(Xlsxrb::DslHelpers.validate_row_bounds!(0, 20.0))
    assert_nil(Xlsxrb::DslHelpers.validate_row_bounds!(0, 20.0, strict_excel_mode: true))
    assert_nil(Xlsxrb::DslHelpers.validate_row_bounds!(1_048_575, 409, strict_excel_mode: true))
    assert_nil(Xlsxrb::DslHelpers.validate_row_bounds!(1_048_575, 0, strict_excel_mode: true))
    assert_nil(Xlsxrb::DslHelpers.validate_row_bounds!(0, nil, strict_excel_mode: true))

    # Row index exceeds Excel limit (boundary and strictly greater, with and without default param)
    err = assert_raises(ArgumentError) do
      Xlsxrb::DslHelpers.validate_row_bounds!(1_048_576, 20.0)
    end
    assert_equal("Row index 1048576 exceeds Excel limit of 1,048,576 rows", err.message)

    err = assert_raises(ArgumentError) do
      Xlsxrb::DslHelpers.validate_row_bounds!(1_048_577, 20.0, strict_excel_mode: true)
    end
    assert_equal("Row index 1048577 exceeds Excel limit of 1,048,576 rows", err.message)

    # Row height negative
    err = assert_raises(ArgumentError) do
      Xlsxrb::DslHelpers.validate_row_bounds!(0, -0.1, strict_excel_mode: true)
    end
    assert_equal("Row height -0.1 must be between 0 and 409.5 points (Excel limitation)", err.message)

    # The largest height of Excel, and one above it
    assert_nil(Xlsxrb::DslHelpers.validate_row_bounds!(0, 409.5, strict_excel_mode: true))
    err = assert_raises(ArgumentError) do
      Xlsxrb::DslHelpers.validate_row_bounds!(0, 409.6, strict_excel_mode: true)
    end
    assert_equal("Row height 409.6 must be between 0 and 409.5 points (Excel limitation)", err.message)

    # Lenient mode bypasses all checks
    assert_nil(Xlsxrb::DslHelpers.validate_row_bounds!(2_000_000, 1000, strict_excel_mode: false))
    assert_nil(Xlsxrb::DslHelpers.validate_row_bounds!(2_000_000, -10, strict_excel_mode: false))
  end
end

class DslHelpersCompressRunsTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.compress_runs"

  test "compress_runs compresses integers and ranges into minimal disjoint runs" do
    assert_equal([], Xlsxrb::DslHelpers.compress_runs(nil))
    assert_equal([], Xlsxrb::DslHelpers.compress_runs([]))
    assert_equal([[5, 5]], Xlsxrb::DslHelpers.compress_runs(5))
    assert_equal([[2, 10]], Xlsxrb::DslHelpers.compress_runs(2..10))
    assert_equal([[2, 9]], Xlsxrb::DslHelpers.compress_runs(2...10))
    assert_equal([], Xlsxrb::DslHelpers.compress_runs(10..2))
    assert_equal([[3, 3]], Xlsxrb::DslHelpers.compress_runs(3..3))

    assert_equal([[1, 3], [5, 6], [8, 8]], Xlsxrb::DslHelpers.compress_runs([1, 2, 3, 5, 6, 8]))
    assert_equal([[1, 5], [8, 10]], Xlsxrb::DslHelpers.compress_runs([8..10, 1..3, 3..5]))
    # Contained interval (e <= merged.last[1]) and non-integer element
    assert_equal([[1, 10]], Xlsxrb::DslHelpers.compress_runs([1..10, 3..5, 2...4, "ignored"]))

    # Subclass support for Array and Range
    subclass_range = Class.new(Range).new(1, 3)
    subclass_array = Class.new(Array).new([1, 2, 5])
    assert_equal([[1, 3]], Xlsxrb::DslHelpers.compress_runs(subclass_range))
    assert_equal([[1, 3]], Xlsxrb::DslHelpers.compress_runs([subclass_range]))
    assert_equal([[1, 2], [5, 5]], Xlsxrb::DslHelpers.compress_runs(subclass_array))
  end
end

class DslHelpersComplementRunsTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.complement_runs"

  test "complement_runs computes intervals not in excluded" do
    assert_equal([[4, 4], [7, 8], [10, 10]], Xlsxrb::DslHelpers.complement_runs([2, 3, 5, 6, 9, 11], 2, 11))
    assert_equal([[3, 5]], Xlsxrb::DslHelpers.complement_runs([2], 2, 5))
    assert_equal([[1, 4]], Xlsxrb::DslHelpers.complement_runs([5], 1, 5))
    assert_equal([[5, 5]], Xlsxrb::DslHelpers.complement_runs([1..4], 1, 5))
    assert_equal([[6, 10]], Xlsxrb::DslHelpers.complement_runs([1..5], 5, 10))
    assert_equal([[1, 4]], Xlsxrb::DslHelpers.complement_runs([5..10], 1, 5))
    assert_equal([[1, 5]], Xlsxrb::DslHelpers.complement_runs([6, 8], 1, 5))
    assert_equal([[5, 10]], Xlsxrb::DslHelpers.complement_runs([1, 2], 5, 10))
    assert_equal([[1, 10]], Xlsxrb::DslHelpers.complement_runs([], 1, 10))
    assert_equal([[1, 10]], Xlsxrb::DslHelpers.complement_runs(nil, 1, 10))
    assert_equal([], Xlsxrb::DslHelpers.complement_runs(1..10, 1, 10))
    assert_equal([[1, 2], [5, 6]], Xlsxrb::DslHelpers.complement_runs([3..4], 1, 6))
    assert_equal([[1, 10]], Xlsxrb::DslHelpers.complement_runs([15..20, -5..0], 1, 10))
  end
end

class DslHelpersAreaRefTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.area_ref"

  test "area_ref formats single cell and rectangular range" do
    assert_equal("A1", Xlsxrb::DslHelpers.area_ref([0, 0], [0, 0]))
    assert_equal("A1:A5", Xlsxrb::DslHelpers.area_ref([0, 0], [0, 4]))
    assert_equal("A1:C1", Xlsxrb::DslHelpers.area_ref([0, 2], [0, 0]))
    assert_equal("B2:C5", Xlsxrb::DslHelpers.area_ref([1, 2], [1, 4]))
  end
end

class DslHelpersChunkedSqrefsTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.chunked_sqrefs"
  cover "Xlsxrb::DslHelpers.validate_runs!"

  test "chunked_sqrefs chunks references by limit" do
    assert_equal([], Xlsxrb::DslHelpers.chunked_sqrefs([], []))
    col_runs = [[0, 0], [2, 2]]
    row_runs = [[1, 2], [4, 5]]
    # 2 cols * 2 rows = 4 areas: A2:A3, A5:A6, C2:C3, C5:C6
    assert_equal(["A2:A3 A5:A6 C2:C3 C5:C6"], Xlsxrb::DslHelpers.chunked_sqrefs(col_runs, row_runs))
    assert_equal(["A2:A3 A5:A6", "C2:C3 C5:C6"], Xlsxrb::DslHelpers.chunked_sqrefs(col_runs, row_runs, 2))
  end

  test "chunked_sqrefs accepts the first and last Excel row and column" do
    last_row = Xlsxrb::MAX_ROW - 1
    last_col = Xlsxrb::MAX_COLUMN - 1
    assert_equal(["A1:XFD1048576"], Xlsxrb::DslHelpers.chunked_sqrefs([[0, last_col]], [[0, last_row]]))
  end

  test "chunked_sqrefs rejects rows and columns outside the Excel grid" do
    error = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.chunked_sqrefs([[0, 0]], [[2, Xlsxrb::MAX_ROW]]) }
    assert_equal("Row index 1048576 is out of range: rows are 0-based and must be between 0 and 1048575", error.message)

    error = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.chunked_sqrefs([[0, 0]], [[-1, 3]]) }
    assert_equal("Row index -1 is out of range: rows are 0-based and must be between 0 and 1048575", error.message)

    error = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.chunked_sqrefs([[0, Xlsxrb::MAX_COLUMN]], [[0, 0]]) }
    assert_equal("Column index 16384 is out of range: columns are 0-based and must be between 0 and 16383", error.message)

    error = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.chunked_sqrefs([[0, 0], [5, 5]], [[0, 0], [3, Xlsxrb::MAX_ROW]]) }
    assert_match(/\ARow index 1048576 /, error.message)
  end
end

class DslHelpersDateStyleVariantTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.date_style_variant"

  test "date_style_variant gives styled Date and Time values a style with the default format" do
    plain = Xlsxrb::StyleBuilder.new("hl")
    formatted = Xlsxrb::StyleBuilder.new("money")
    formatted.number_format = "#,##0"

    assert_equal(%w[hl__xlsxrb_date yyyy-mm-dd], Xlsxrb::DslHelpers.date_style_variant(Date.new(2026, 1, 2), "hl", plain))
    assert_equal(["hl__xlsxrb_time", "yyyy-mm-dd hh:mm:ss"], Xlsxrb::DslHelpers.date_style_variant(DateTime.new(2026, 1, 2), "hl", plain))
    assert_equal(["hl__xlsxrb_time", "yyyy-mm-dd hh:mm:ss"], Xlsxrb::DslHelpers.date_style_variant(Time.utc(2026, 1, 2), "hl", plain))
    assert_equal(%w[hl__xlsxrb_date yyyy-mm-dd], Xlsxrb::DslHelpers.date_style_variant(Class.new(Date).new(2026, 1, 2), "hl", plain))
    assert_equal(["hl__xlsxrb_time", "yyyy-mm-dd hh:mm:ss"], Xlsxrb::DslHelpers.date_style_variant(Class.new(DateTime).new(2026, 1, 2), "hl", plain))
    # ActiveSupport::TimeWithZone is a Time only for is_a?.
    zoned = Object.new
    zoned.define_singleton_method(:is_a?) { |klass| klass == Time || super(klass) }
    assert_equal(["hl__xlsxrb_time", "yyyy-mm-dd hh:mm:ss"], Xlsxrb::DslHelpers.date_style_variant(zoned, "hl", plain))
    assert_nil(Xlsxrb::DslHelpers.date_style_variant(Date.new(2026, 1, 2), "money", formatted))
    assert_nil(Xlsxrb::DslHelpers.date_style_variant(Date.new(2026, 1, 2), "missing", nil))
    assert_nil(Xlsxrb::DslHelpers.date_style_variant(46_024, "hl", plain))
    assert_nil(Xlsxrb::DslHelpers.date_style_variant("2026-01-02", "hl", plain))
  end
end

class DslHelpersQuoteSheetNameTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.quote_sheet_name"

  test "quote_sheet_name wraps and escapes single quotes" do
    assert_equal("'Sheet1'", Xlsxrb::DslHelpers.quote_sheet_name("Sheet1"))
    assert_equal("'Sheet1'", Xlsxrb::DslHelpers.quote_sheet_name(:Sheet1))
    assert_equal("'O''Connor'", Xlsxrb::DslHelpers.quote_sheet_name("O'Connor"))
    assert_equal("'O''Connor''s Pub'", Xlsxrb::DslHelpers.quote_sheet_name("O'Connor's Pub"))
  end
end

class DslHelpersFormatAbsoluteReferenceTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.format_absolute_reference"

  test "format_absolute_reference converts valid coordinates and rejects non-coordinates" do
    assert_equal("$A$1", Xlsxrb::DslHelpers.format_absolute_reference("a1"))
    assert_equal("$A$1:$B$2", Xlsxrb::DslHelpers.format_absolute_reference("a1:b2"))
    assert_equal("$XFD$1:$XFD$1048576", Xlsxrb::DslHelpers.format_absolute_reference("xfd1:xfd1048576"))
    assert_equal("$XFD$1048576", Xlsxrb::DslHelpers.format_absolute_reference("$xfd$1048576"))
    assert_equal("$A:$B", Xlsxrb::DslHelpers.format_absolute_reference("a:b"))
    assert_equal("$XFD:$XFD", Xlsxrb::DslHelpers.format_absolute_reference("$xfd:$xfd"))
    assert_equal("$1:$10", Xlsxrb::DslHelpers.format_absolute_reference("1:10"))
    assert_equal("$10:$20", Xlsxrb::DslHelpers.format_absolute_reference("$10:$20"))

    assert_nil(Xlsxrb::DslHelpers.format_absolute_reference("ABCD1"))
    assert_nil(Xlsxrb::DslHelpers.format_absolute_reference("A1:ABCD2"))
    assert_nil(Xlsxrb::DslHelpers.format_absolute_reference("ABCD:B"))
    assert_nil(Xlsxrb::DslHelpers.format_absolute_reference("A:ABCD"))
    assert_nil(Xlsxrb::DslHelpers.format_absolute_reference("A1\nB2"))
    assert_nil(Xlsxrb::DslHelpers.format_absolute_reference("A:B\nC:D"))
    assert_nil(Xlsxrb::DslHelpers.format_absolute_reference("1:10\n2:20"))
    assert_nil(Xlsxrb::DslHelpers.format_absolute_reference("0.05"))
  end
end

class DslHelpersNormalizeDefinedNameValueTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.normalize_defined_name_value"

  test "normalize_defined_name_value auto-formats bare references and coordinates" do
    assert_equal("the value of a defined name: takes a formula, a number, true, false, or a date, got nil", rejection { Xlsxrb::DslHelpers.normalize_defined_name_value })
    assert_equal("$A$1:$A$10", Xlsxrb::DslHelpers.normalize_defined_name_value("A1:A10"))
    assert_equal("'Data'!$A$1:$A$10", Xlsxrb::DslHelpers.normalize_defined_name_value("A1:A10", sheet: "Data"))
    assert_equal("'Data'!$A$1", Xlsxrb::DslHelpers.normalize_defined_name_value("A1", sheet: "Data"))
    assert_equal("'O''Connor'!$A$1:$A$10", Xlsxrb::DslHelpers.normalize_defined_name_value(range: :"A1:A10", sheet: "O'Connor"))
    assert_equal("'Sheet1'!$A$2:$A$10", Xlsxrb::DslHelpers.normalize_defined_name_value(columns: 0, rows: 1..9, sheet: "Sheet1"))
    assert_equal("'Sheet1'!$C$2:$C$9", Xlsxrb::DslHelpers.normalize_defined_name_value(columns: "C", rows: 1...9, sheet: "Sheet1"))
    assert_equal("'Sheet1'!$2:$5", Xlsxrb::DslHelpers.normalize_defined_name_value(rows: Class.new(Range).new(1, 4), sheet: "Sheet1"))
    assert_equal("'Sheet1'!$C$5", Xlsxrb::DslHelpers.normalize_defined_name_value(columns: "C", rows: 4, sheet: "Sheet1"))
    assert_equal("'Sheet1'!$5:$5", Xlsxrb::DslHelpers.normalize_defined_name_value(rows: 4, sheet: "Sheet1"))
    assert_equal("'Sheet1'!$C:$C", Xlsxrb::DslHelpers.normalize_defined_name_value(columns: "C", sheet: "Sheet1"))
    assert_equal("'Sheet1'!$A:$B", Xlsxrb::DslHelpers.normalize_defined_name_value("A:B", sheet: "Sheet1"))
    assert_equal("'Sheet1'!$1:$10", Xlsxrb::DslHelpers.normalize_defined_name_value("1:10", sheet: "Sheet1"))

    # Leaves formulas, constants, and already-qualified references untouched
    assert_equal("0.10", Xlsxrb::DslHelpers.normalize_defined_name_value("0.10"))
    assert_equal("SUM($A$1:$A$10)", Xlsxrb::DslHelpers.normalize_defined_name_value("SUM($A$1:$A$10)"))

    # A value given as it is typed into a cell loses one leading =, and is then read as the value without it.
    assert_equal("SUM($A$1:$A$10)", Xlsxrb::DslHelpers.normalize_defined_name_value("=SUM($A$1:$A$10)"))
    assert_equal("=1", Xlsxrb::DslHelpers.normalize_defined_name_value("==1"))
    assert_equal("'S 1'!$A$1:$B$2", Xlsxrb::DslHelpers.normalize_defined_name_value("=A1:B2", sheet: "S 1"))
    assert_equal("Sheet1!$A$1", Xlsxrb::DslHelpers.normalize_defined_name_value(range: "=Sheet1!$A$1"))
    assert_equal("Sheet1!$A$1:$B$2", Xlsxrb::DslHelpers.normalize_defined_name_value("Sheet1!$A$1:$B$2"))
    assert_equal("'Other'!$A$1:$B$2", Xlsxrb::DslHelpers.normalize_defined_name_value("'Other'!$A$1:$B$2", default_sheet: "Data"))
  end

  test "normalize_defined_name_value reads ranges of letters and indexes, with or without their end" do
    value = ->(**opts) { Xlsxrb::DslHelpers.normalize_defined_name_value(**opts) }
    {
      { columns: "B".."D" } => "$B:$D", { columns: "B"..."D" } => "$B:$C", { columns: :B...:D } => "$B:$C", { columns: 2 } => "$C:$C",
      { columns: "B".."C", rows: 3 } => "$B$4:$C$4", { columns: 1...3, rows: 2...4 } => "$B$3:$C$4", { rows: 1..1 } => "$2:$2", { rows: 1...4 } => "$2:$4", { rows: 2, columns: 0 } => "$A$3",
      { range: "D4" } => "$D$4", { columns: Class.new(Range).new(1, 2) } => "$B:$C"
    }.each { |given, expected| assert_equal(expected, value.call(**given), given.inspect) }
  end

  test "normalize_defined_name_value raises for what it does not write" do
    value = Xlsxrb::DslHelpers.method(:normalize_defined_name_value)
    {
      -> { value.call("A1", range: "B2") } => "defined_name takes one of the value and range:, not both",
      -> { value.call("A1", columns: 1) } => "defined_name takes one of the value and columns: or rows:, not both",
      -> { value.call("A1", columns: 0, rows: 1) } => "defined_name takes one of the value and columns: or rows:, not both",
      -> { value.call(rows: 0, range: "D4") } => "defined_name takes one of range: and columns: or rows:, not both",
      -> { value.call(columns: 1, rows: 0, range: "D4") } => "defined_name takes one of range: and columns: or rows:, not both",
      -> { value.call("0.1", sheet: "S") } => 'defined_name sheet: "S" is not written, because 0.1 is not a range of cells without a sheet',
      -> { value.call([1]) } => "the value of a defined name: takes a formula, a number, true, false, or a date, got [1]"
    }.each { |call, message| assert_equal(message, rejection(&call)) }
    assert_equal(["$B$2", "$B:$B", "$2:$2", "0.1"], [value.call(columns: 1, rows: 1), value.call(columns: 1), value.call(rows: 1), value.call(0.1)])
  end

  test "normalize_defined_name_value rejects rows that are no indexes" do
    error = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_defined_name_value(columns: 0, rows: "1".."2") }
    assert_equal('defined_name rows: takes the 0-based index of a row, or a Range of them, got "1".."2"', error.message)
  end

  test "normalize_defined_name_value puts a range without a sheet on the default one" do
    value = Xlsxrb::DslHelpers.method(:normalize_defined_name_value)
    warnings = capture_warnings do
      assert_equal(["'D'!$A$1", "'S'!$A$1", "0.1"], [value.call("A1", default_sheet: "D"), value.call("A1", sheet: "S", default_sheet: "D"), value.call("0.1", default_sheet: "D")])
    end
    assert_equal("", warnings)
  end
end

class DslHelpersCheckCellTextLengthTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.check_cell_text_length!"

  test "check_cell_text_length! counts the characters of text in another encoding" do
    assert_nil(Xlsxrb::DslHelpers.check_cell_text_length!(("表" * 32_767).b))
    assert_nil(Xlsxrb::DslHelpers.check_cell_text_length!(("表" * 32_767).encode(Encoding::UTF_16LE)))
    error = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.check_cell_text_length!(("表" * 32_768).b) }
    assert_match(/length 32768 exceeds/, error.message)
  end

  test "check_cell_text_length! counts UTF-16 code units against 32,767" do
    emoji = [0x1F600].pack("U")
    [
      "x" * 32_767,
      [0x3042].pack("U") * 20_000, # 60,000 bytes
      emoji * 16_383, # 32,766 code units
      "a#{emoji * 16_383}" # 32,767 code units
    ].each { |text| assert_nil(Xlsxrb::DslHelpers.check_cell_text_length!(text)) }

    { "x" * 32_768 => 32_768, emoji * 16_384 => 32_768, "ab#{emoji * 16_383}" => 32_768, emoji * 20_000 => 40_000 }.each do |text, length|
      error = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.check_cell_text_length!(text) }
      assert_equal("Cell text length #{length} exceeds Excel limit of 32,767 characters, counted in UTF-16 code units as Excel does", error.message)
    end
  end
end

class DslHelpersTruncateCellTextTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.truncate_cell_text"

  test "truncate_cell_text keeps the whole characters that fit in 32,767 UTF-16 code units" do
    truncate = Xlsxrb::DslHelpers.method(:truncate_cell_text)
    emoji = [0x1F600].pack("U")
    hiragana = [0x3042].pack("U")

    ["", "x", hiragana * 10_922, "x" * 32_767].each { |within_bytes| assert_same(within_bytes, truncate.call(within_bytes)) }

    fits = hiragana * 20_000 # 60,000 bytes
    assert_equal(fits, truncate.call(fits))
    assert_not_same(fits, truncate.call(fits))

    assert_equal("x" * 32_767, truncate.call("x" * 32_768))
    assert_equal(hiragana * 32_767, truncate.call(hiragana * 40_000))
    assert_equal(emoji * 16_383, truncate.call(emoji * 16_384)) # the cut falls inside an emoji
    assert_equal("a#{emoji * 16_383}", truncate.call("a#{emoji * 16_384}"))

    sjis = truncate.call((hiragana * 40_000).encode(Encoding::Windows_31J))
    assert_equal([Encoding::UTF_8, hiragana * 32_767], [sjis.encoding, sjis])
  end

  test "truncate_cell_text takes an instance of a subclass of String" do
    assert_equal("x" * 32_767, Xlsxrb::DslHelpers.truncate_cell_text(Class.new(String).new("x" * 32_768)))
  end

  test "truncate_cell_text rejects what is no String" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    [nil, false, 5, :text].each do |value|
      error = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.truncate_cell_text(value) }
      assert_equal("truncate_cell_text takes a String, got #{value.inspect}", error.message)
    end
  end
end

class DslHelpersSanitizeSheetNameTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.sanitize_sheet_name"

  test "sanitize_sheet_name keeps a name within 31 UTF-16 code units without splitting a character" do
    emoji = [0x1F600].pack("U")
    assert_equal(emoji * 15, Xlsxrb::DslHelpers.sanitize_sheet_name(emoji * 16))
    assert_equal(emoji * 15, Xlsxrb::DslHelpers.sanitize_sheet_name(emoji * 40))
    assert_equal("a#{emoji * 15}", Xlsxrb::DslHelpers.sanitize_sheet_name("a#{emoji * 15}"))
    assert_equal("a#{emoji * 15}", Xlsxrb::DslHelpers.sanitize_sheet_name("a#{emoji * 16}"))
    assert_equal([0x3042].pack("U") * 31, Xlsxrb::DslHelpers.sanitize_sheet_name([0x3042].pack("U") * 40))
    # An apostrophe left at the end by the cut is replaced, as for other names.
    assert_equal("#{"x" * 28}__", Xlsxrb::DslHelpers.sanitize_sheet_name("#{"x" * 28}''#{emoji}"))
  end

  test "sanitize_sheet_name replaces bytes that are no characters" do
    assert_equal("a_b", Xlsxrb::DslHelpers.sanitize_sheet_name("a\xFFb"))
    assert_equal("ab", Xlsxrb::DslHelpers.sanitize_sheet_name("a\xFFb", replace_char: ""))
    assert_equal("\u8868", Xlsxrb::DslHelpers.sanitize_sheet_name("\u8868".b))
  end

  test "sanitize_sheet_name with nil, empty string, or whitespace defaults to 'Sheet'" do
    assert_equal("Sheet", Xlsxrb::DslHelpers.sanitize_sheet_name(nil))
    assert_equal("Sheet", Xlsxrb::DslHelpers.sanitize_sheet_name(""))
    assert_equal("Sheet", Xlsxrb::DslHelpers.sanitize_sheet_name("   "))
    assert_equal("Sales", Xlsxrb::DslHelpers.sanitize_sheet_name("  Sales  "))
  end

  test "sanitize_sheet_name replaces forbidden characters and control characters" do
    assert_equal("Data_1__2026_10_24__", Xlsxrb::DslHelpers.sanitize_sheet_name("Data[1]:2026/10/24*?"))
    assert_equal("Back_slash", Xlsxrb::DslHelpers.sanitize_sheet_name('Back\slash'))
    assert_equal("Ctrl_char", Xlsxrb::DslHelpers.sanitize_sheet_name("Ctrl\x00char"))
    assert_equal("Ctrl_char", Xlsxrb::DslHelpers.sanitize_sheet_name("Ctrl\x08char"))
    assert_equal("Ctrl_char", Xlsxrb::DslHelpers.sanitize_sheet_name("Ctrl\x1Fchar"))
  end

  test "sanitize_sheet_name replaces leading and trailing apostrophes but keeps inner apostrophes" do
    assert_equal("_Sales_", Xlsxrb::DslHelpers.sanitize_sheet_name("'Sales'"))
    assert_equal("__Sales__", Xlsxrb::DslHelpers.sanitize_sheet_name("''Sales''"))
    assert_equal("John's Sales", Xlsxrb::DslHelpers.sanitize_sheet_name("John's Sales"))
    assert_equal("_", Xlsxrb::DslHelpers.sanitize_sheet_name("'"))
    assert_equal("__", Xlsxrb::DslHelpers.sanitize_sheet_name("''"))
  end

  test "sanitize_sheet_name truncates to 31 chars without premature truncation" do
    long_name = "A" * 50
    assert_equal("A" * 31, Xlsxrb::DslHelpers.sanitize_sheet_name(long_name))

    # Replaces trailing apostrophe if 31-char truncation leaves one at the end
    trunc_apostrophe = "#{"A" * 30}'DEF"
    assert_equal("#{"A" * 30}_", Xlsxrb::DslHelpers.sanitize_sheet_name(trunc_apostrophe))
    trunc_multi_apostrophe = "#{"A" * 29}''DEF"
    assert_equal("#{"A" * 29}__", Xlsxrb::DslHelpers.sanitize_sheet_name(trunc_multi_apostrophe))
  end

  test "sanitize_sheet_name avoids reserved name History by appending replace_char" do
    assert_equal("History_", Xlsxrb::DslHelpers.sanitize_sheet_name("History"))
    assert_equal("history_", Xlsxrb::DslHelpers.sanitize_sheet_name("history"))
    assert_equal("HISTORY_", Xlsxrb::DslHelpers.sanitize_sheet_name("HISTORY"))
    assert_equal("History-", Xlsxrb::DslHelpers.sanitize_sheet_name("History", replace_char: "-"))
  end

  test "sanitize_sheet_name supports custom replace_char" do
    assert_equal("Sales-2026", Xlsxrb::DslHelpers.sanitize_sheet_name("Sales:2026", replace_char: "-"))
    assert_equal("-Sales", Xlsxrb::DslHelpers.sanitize_sheet_name("'Sales", replace_char: "-"))
    assert_equal("--Sales", Xlsxrb::DslHelpers.sanitize_sheet_name("''Sales", replace_char: "-"))
  end

  test "sanitize_sheet_name strips trailing whitespace exposed after UTF-16 truncation and preserves idempotence" do
    assert_equal("A" * 30, Xlsxrb::DslHelpers.sanitize_sheet_name("#{"A" * 30} B"))
    assert_equal("#{"A" * 29}_", Xlsxrb::DslHelpers.sanitize_sheet_name("#{"A" * 29}' B"))
    assert_equal("History_", Xlsxrb::DslHelpers.sanitize_sheet_name("History#{" " * 25}X"))
    assert_equal("Sales", Xlsxrb::DslHelpers.sanitize_sheet_name("Sales\v"))

    pbt_counterexample = "!\u00A0\u00A0\u{10000}\uE000\u00A0 \u00A0 \u00A0\u{10000}\u00A0 \u00A0\u{10000}\u{10000}\u00A0 \uE000\u{10000}\u{10000}\u00A0\uE000  \u00A0"
    sanitized = Xlsxrb::DslHelpers.sanitize_sheet_name(pbt_counterexample)
    assert_equal(sanitized, Xlsxrb::DslHelpers.sanitize_sheet_name(sanitized))
    assert_equal(sanitized.rstrip, sanitized)
  end

  test "sanitize_sheet_name drops invalid characters for an empty replace_char and raises for an invalid one" do
    clean_err = capture_warnings do
      assert_equal("History_", Xlsxrb::DslHelpers.sanitize_sheet_name("History", replace_char: ""))
      assert_equal("Sheet", Xlsxrb::DslHelpers.sanitize_sheet_name("???", replace_char: ""))
      assert_equal("Sheet", Xlsxrb::DslHelpers.sanitize_sheet_name("'''", replace_char: ""))
      assert_equal("Sheet", Xlsxrb::DslHelpers.sanitize_sheet_name("'#{" " * 35}A", replace_char: ""))
      assert_equal("Sales2026", Xlsxrb::DslHelpers.sanitize_sheet_name("Sales:2026", replace_char: ""))
      assert_equal("Sales_2026", Xlsxrb::DslHelpers.sanitize_sheet_name("Sales:2026", replace_char: "_"))
      assert_equal("Sales\u3042", Xlsxrb::DslHelpers.sanitize_sheet_name("Sales:", replace_char: "\u3042"))
    end
    assert_equal("", clean_err)

    facade_error = assert_raise(ArgumentError) { Xlsxrb.sanitize_sheet_name("Sales:2026", replace_char: ":") }
    assert_equal('Invalid replace_char ":" in Xlsxrb.sanitize_sheet_name; pass a single character that a sheet name can hold, or ""', facade_error.message)

    [":", "'", " ", "__", "\u{1F600}"].each do |bad_char|
      error = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.sanitize_sheet_name("Sales", replace_char: bad_char) }
      assert_include(error.message, "Invalid replace_char #{bad_char.inspect} in Xlsxrb.sanitize_sheet_name")
    end

    unless defined?(RBS::Test)
      [123, nil, :_, Class.new(String).new("_")].each do |not_a_string|
        error = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.sanitize_sheet_name("Sales", replace_char: not_a_string) }
        assert_include(error.message, "Invalid replace_char #{not_a_string.inspect} in Xlsxrb.sanitize_sheet_name")
      end
    end
  end
end

class DslHelpersDrawingKeywordsTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.drawing_line"
  cover "Xlsxrb::DslHelpers.drawing_fill"
  cover "Xlsxrb::DslHelpers.drawing_color"
  cover "Xlsxrb::DslHelpers.held_drawing_color"
  cover "Xlsxrb::DslHelpers.drawing_label"
  cover "Xlsxrb::DslHelpers.key_path"
  cover "Xlsxrb::DslHelpers.drawing_hash"
  cover "Xlsxrb::DslHelpers.drawing_value"
  cover "Xlsxrb::DslHelpers.drawing_fetch"
  cover "Xlsxrb::DslHelpers.drawing_flag"
  cover "Xlsxrb::DslHelpers.drawing_list"
  cover "Xlsxrb::DslHelpers.drawing_number"
  cover "Xlsxrb::DslHelpers.drawing_enum"
  cover "Xlsxrb::DslHelpers.drawing_rgb"
  cover "Xlsxrb::DslHelpers.drawing_color_transforms"
  cover "Xlsxrb::DslHelpers.drawing_line_value"
  cover "Xlsxrb::DslHelpers.drawing_custom_dash"
  cover "Xlsxrb::DslHelpers.drawing_line_end"
  cover "Xlsxrb::DslHelpers.drawing_fill_value"
  cover "Xlsxrb::DslHelpers.drawing_gradient"
  cover "Xlsxrb::DslHelpers.drawing_gradient_value"
  cover "Xlsxrb::DslHelpers.drawing_gradient_stops"
  cover "Xlsxrb::DslHelpers.drawing_rect"
  cover "Xlsxrb::DslHelpers.drawing_pattern"
  cover "Xlsxrb::DslHelpers.drawing_subject"
  cover "Xlsxrb::DslHelpers.image_keywords"
  cover "Xlsxrb::DslHelpers.held_image_keywords"
  cover "Xlsxrb::DslHelpers.image_line"

  def helpers
    Xlsxrb::DslHelpers
  end

  test "drawing_subject names a key in front of its value with one colon" do
    assert_equal("image alpha_modulation", helpers.drawing_subject([:alpha_modulation], "image"))
    assert_equal("image line: { width: }", helpers.drawing_subject(%i[line width], "image"))
    assert_raise(ArgumentError.new("Invalid shape rotation: 5400000 (expected a number from -360 to 360, in degrees)")) { helpers.drawing_number(5_400_000, helpers::TURN, [:rotation], "shape") }
    assert_raise(ArgumentError.new("Invalid shape hidden: 1 (expected true or false)")) { helpers.drawing_flag(1, [:hidden], "shape") }
    assert_raise(ArgumentError.new("Invalid chart series: 1 (expected an Array of Hashes)")) { helpers.drawing_list(1, [:series], "chart") }
    error = assert_raise(ArgumentError) { helpers.drawing_enum(:line_cap, :butt, [:cap], "chart") }
    assert_true(error.message.start_with?("Invalid chart cap: :butt (expected"), error.message)
    error = assert_raise(ArgumentError) { helpers.drawing_color("nope", [:color], "chart") }
    assert_true(error.message.start_with?("Invalid chart color: \"nope\" (expected a 6-digit RGB String"), error.message)
  end

  test "image_line gives the line of an image as line_color and line_width" do
    assert_equal({}, helpers.image_line({}))
    assert_equal({ line_color: "FF0000" }, helpers.image_line({ color: "FF0000" }))
    assert_equal({ line_width: 19_050 }, helpers.image_line({ width: 1.5 }))
    assert_equal({ line_color: { scheme: "accent1", transforms: [{ type: "alpha", val: 50_000 }] }, line_width: 0 }, helpers.image_line({ color: { scheme: :accent1, alpha: 50 }, width: 0 }))
    line = Xlsxrb::Elements::DrawingLine.new(color: "FF0000", width: 2)
    assert_equal({ line_color: "FF0000", line_width: 25_400 }, helpers.image_line(line))
    assert_equal(%i[line_color line_width], helpers.image_line(line).keys)
    # A key that the line of an image cannot hold yet is rejected, not dropped.
    {
      { none: true } => "none", { color: "FF0000", dash: :dash } => "dash", { width: 1, custom_dash: [{ dash: 1, space: 1 }] } => "custom_dash", { cap: :round } => "cap",
      { compound: :double } => "compound", { alignment: :inset } => "alignment", { join: :miter, miter_limit: 800 } => "join", { head_end: { type: :arrow } } => "head_end",
      { tail_end: { type: :arrow } } => "tail_end"
    }.each do |value, key|
      assert_raise(ArgumentError.new("image line: { #{key}: } is not available for an image yet; its line takes color: and width:")) { helpers.image_line(value) }
    end
    assert_raise(ArgumentError.new("image line: { color: } takes alpha: and transforms: with scheme: only; with rgb: they are not available for image yet")) do
      helpers.image_line({ color: { rgb: "FF0000", alpha: 50 } })
    end
    assert_raise(ArgumentError.new("Invalid image line: { width: }: 12700 (expected a number from 0 to 1584, in points)")) { helpers.image_line({ width: 12_700 }) }
    assert_raise(ArgumentError.new("unknown keyword: :line_width for image line:; use :width")) { helpers.image_line({ line_width: 1 }) }
    assert_raise(ArgumentError.new("Invalid image line: 1 (expected a Hash)")) { helpers.image_line(1) }
  end

  test "held_image_keywords gives the nested keywords of an image in the units and tokens of DrawingML" do
    assert_equal({}, helpers.held_image_keywords({}, "image"))
    assert_equal({ title: "t", line_width: 5 }, helpers.held_image_keywords({ title: "t", line_width: 5 }, "image"))
    given = { title: "t", line: { color: "FF0000", width: 1 }, source_rect: { top: 10, left: -2.5 }, alpha_modulation: 75.5 }
    assert_equal({ title: "t", line_color: "FF0000", line_width: 12_700, src_rect: { top: 10_000, left: -2500 }, alpha_mod_fix: 75_500 }, helpers.held_image_keywords(given, "image"))
    assert_equal({ title: "t", line: { color: "FF0000", width: 1 }, source_rect: { top: 10, left: -2.5 }, alpha_modulation: 75.5 }, given)
    # A SourceRect is taken with its sides in percent, and a SourceRect only.
    rect = Xlsxrb::Elements::SourceRect.new(top: 10)
    assert_equal("", capture_warnings { assert_equal({ src_rect: { top: 10_000 } }, helpers.held_image_keywords({ source_rect: rect }, "image")) })
    assert_raise(ArgumentError) { helpers.held_image_keywords({ source_rect: Class.new(Xlsxrb::Elements::SourceRect).new(top: 10) }, "image") }
    # nil is a keyword that is not given, and an empty Hash is given.
    assert_equal({}, helpers.held_image_keywords({ line: nil, source_rect: nil, alpha_modulation: nil }, "image"))
    assert_equal({ src_rect: {} }, helpers.held_image_keywords({ line: {}, source_rect: {} }, "image"))
    assert_equal({ alpha_mod_fix: 0 }, helpers.held_image_keywords({ alpha_modulation: 0 }, "image"))
    # The ranges are those of the keywords.
    {
      { alpha_modulation: 101 } => "Invalid image alpha_modulation: 101 (expected a number from 0 to 100, in percent)",
      { alpha_modulation: -1 } => "Invalid image alpha_modulation: -1 (expected a number from 0 to 100, in percent)",
      { source_rect: { top: 101 } } => "Invalid image source_rect: { top: }: 101 (expected a number from -100 to 100, in percent)",
      { source_rect: { bottom: -101 } } => "Invalid image source_rect: { bottom: }: -101 (expected a number from -100 to 100, in percent)",
      { source_rect: { t: 1 } } => "unknown keyword: :t for image source_rect:; use :top",
      { source_rect: "A1" } => "Invalid image source_rect: \"A1\" (expected a Hash)",
      { line: { width: -1 } } => "Invalid image line: { width: }: -1 (expected a number from 0 to 1584, in points)"
    }.each { |value, message| assert_raise(ArgumentError.new(message), value.inspect) { helpers.held_image_keywords(value, "image") } }
    assert_equal({ src_rect: { top: 100_000, bottom: -100_000 }, alpha_mod_fix: 100_000 }, helpers.held_image_keywords({ source_rect: { top: 100, bottom: -100 }, alpha_modulation: 100 }, "image"))
  end

  test "image_keywords checks the keywords of image and gives them as the writer takes them" do
    quiet = capture_warnings do
      assert_equal({}, helpers.image_keywords({}))
      assert_equal({ title: "t", edit_as: :absolute, line_color: "FF0000", line_width: 12_700, src_rect: Xlsxrb::Elements::SourceRect.new(top: 10_000), alpha_mod_fix: 75_000 },
                   helpers.image_keywords({ "title" => "t", edit_as: :absolute, line: { color: :red, width: 1 }, source_rect: { top: 10 }, alpha_modulation: 75 }))
      # A rectangle without a side is no rectangle.
      assert_equal({ src_rect: nil }, helpers.image_keywords({ source_rect: {} }))
      assert_equal({ title: nil }, helpers.image_keywords({ title: nil }))
    end
    assert_equal("", quiet)
    {
      line_color: "line: { color: }", line_width: "line: { width: } in points", src_rect: "source_rect: in percent", alpha_mod_fix: "alpha_modulation: in percent"
    }.each { |old, new| assert_raise(ArgumentError.new("unknown keyword: #{old.inspect} for image; use #{new}")) { helpers.image_keywords({ old => 1 }) } }
    assert_raise(ArgumentError.new("unknown keyword: :ext for image; use :extension")) { helpers.image_keywords({ ext: "png" }) }
    assert_raise(ArgumentError.new("unknown keyword: :sorce_rect for image; did you mean :source_rect?")) { helpers.image_keywords({ sorce_rect: {} }) }
    # A removed keyword is not suggested.
    assert_raise(ArgumentError.new("unknown keyword: :alpha_mod_fx for image; did you mean :alpha_modulation?")) { helpers.image_keywords({ alpha_mod_fx: 1 }) }
    error = assert_raise(ArgumentError) { helpers.image_keywords({ edit_as: :nope }) }
    assert_true(error.message.start_with?("Invalid edit_as: :nope"), error.message)
  end

  test "key_path writes the keys of a path as they are written in a call" do
    helpers = Xlsxrb::DslHelpers
    assert_equal("line:", helpers.key_path([:line]))
    assert_equal("line: { width: }", helpers.key_path(%i[line width]))
    assert_equal("plot_area: { line: { color: } }", helpers.key_path(%i[plot_area line color]))
    assert_equal("fill: { gradient: { stops: [{ position: }] } }", helpers.key_path([:fill, :gradient, [:stops], :position]))
    assert_equal("fill: { gradient: { stops: } }", helpers.key_path([:fill, :gradient, [:stops]]))
    assert_equal("series: [{ line: }]", helpers.key_path([[:series], :line]))
    assert_equal("image line: { width: }", helpers.drawing_label(%i[line width], "image"))
  end

  test "drawing_hash returns the given keys that are not nil and raises for another value or key" do
    helpers = Xlsxrb::DslHelpers
    given = { width: 1, color: nil }
    assert_equal({ width: 1 }, helpers.drawing_hash(given, %i[width color], [:line], "image"))
    assert_equal({ width: 1, color: nil }, given)
    assert_equal({}, helpers.drawing_hash({}, %i[width], [:line], "image", { w: :width }))
    assert_equal({ width: 2 }, helpers.drawing_hash(Class.new(Hash)[width: 2], %i[width], [:line], "image"))

    error = assert_raise(ArgumentError) { helpers.drawing_hash([[:width, 1]], %i[width], %i[plot_area line], "chart") }
    assert_equal("Invalid chart plot_area: { line: } [[:width, 1]] (expected a Hash)", error.message)
    assert_raise(ArgumentError.new("Invalid image line: nil (expected a Hash)")) { helpers.drawing_hash(nil, %i[width], [:line], "image") }
    assert_raise(ArgumentError.new("unknown keyword: :w for image line:")) { helpers.drawing_hash({ w: 1 }, %i[width], [:line], "image") }
    assert_raise(ArgumentError.new("unknown keyword: :w for image line:; use :width")) { helpers.drawing_hash({ w: 1 }, %i[width], [:line], "image", { w: :width }) }
    assert_raise(ArgumentError.new("unknown keyword: :widht for image line:; did you mean :width?")) { helpers.drawing_hash({ widht: 1 }, %i[width], [:line], "image") }
  end

  test "a value object of a color, a line, or a fill is taken where its nested keyword is" do
    helpers = Xlsxrb::DslHelpers
    elements = Xlsxrb::Elements
    color = elements::DrawingColor.new(scheme: :accent1, alpha: 50, transforms: [{ type: :gray }])
    line = elements::DrawingLine.new(color: color, width: 1.5, head_end: { type: :arrow })
    pattern = elements::DrawingPattern.new(preset: :wave, foreground_color: "FF0000")
    gradient = elements::DrawingGradient.new(stops: [{ position: 0, color: "FF0000" }, { position: 100, color: color }], angle: 90)
    fill = elements::DrawingFill.new(gradient: gradient)
    [color, line, pattern, gradient, fill].each { |value| assert_equal(value.to_h, helpers.drawing_value(value)) }
    hash = { rgb: "FF0000" }
    assert_same(hash, helpers.drawing_value(hash))
    [nil, "FF0000", :red, 5].each { |value| assert_same(value, helpers.drawing_value(value)) }
    cell_color = elements::Color.new(rgb: "FF0000")
    assert_same(cell_color, helpers.drawing_value(cell_color))

    neutral_color = { scheme: "accent1", alpha: 50_000, transforms: [{ type: "gray" }] }
    assert_equal(neutral_color, helpers.drawing_color(color, %i[line color], "image"))
    assert_equal({ rgb: "FF0000" }, helpers.drawing_color(elements::DrawingColor.new(rgb: "FF0000"), %i[line color], "image"))
    assert_equal({ color: neutral_color, width: 19_050, head_end: { type: "arrow" }, width_points: 1.5 }, helpers.drawing_line(line, [:line], "image"))
    assert_equal({ color: neutral_color }, helpers.drawing_line({ color: color }, [:line], "image"))
    held_stops = [{ pos: 0, color: { rgb: "FF0000" } }, { pos: 100_000, color: neutral_color }]
    assert_equal({ gradient: { angle: 5_400_000, stops: held_stops } }, helpers.drawing_fill(fill, [:fill], "shape"))
    assert_equal({ gradient: { angle: 5_400_000, stops: held_stops } }, helpers.drawing_fill({ gradient: gradient }, [:fill], "shape"))
    assert_equal({ pattern: { preset: "wave", foreground_color: { rgb: "FF0000" } } }, helpers.drawing_fill({ pattern: pattern }, [:fill], "shape"))
    assert_equal({ width: 12_700 }, helpers.drawing_hash(elements::DrawingLine.new(width: 12_700), %i[width], [:line], "image").transform_values(&:to_i))
    assert_raise(ArgumentError.new("unknown keyword: :gradient for image line:")) { helpers.drawing_line(fill, [:line], "image") }
  end

  test "drawing_fetch returns a key a Hash has to give and raises without it" do
    helpers = Xlsxrb::DslHelpers
    assert_equal(false, helpers.drawing_fetch({ preset: false }, :preset, %i[fill pattern], "shape"))
    error = assert_raise(ArgumentError) { helpers.drawing_fetch({}, :preset, %i[fill pattern], "shape") }
    assert_equal("Missing shape fill: { pattern: { preset: } }", error.message)
  end

  test "drawing_flag takes true, false, and nil only" do
    helpers = Xlsxrb::DslHelpers
    [true, false, nil].each { |flag| assert_same(flag, helpers.drawing_flag(flag, %i[line none], "image")) }
    [0, 1, "true", :true, []].each do |value| # rubocop:disable Lint/BooleanSymbol
      error = assert_raise(ArgumentError) { helpers.drawing_flag(value, %i[line none], "image") }
      assert_equal("Invalid image line: { none: }: #{value.inspect} (expected true or false)", error.message)
    end
  end

  test "drawing_list takes an Array only" do
    helpers = Xlsxrb::DslHelpers
    list = [{ dash: 1 }]
    assert_same(list, helpers.drawing_list(list, [:line, [:custom_dash]], "shape"))
    assert_equal([1], helpers.drawing_list(Class.new(Array).new([1]), [:line, [:custom_dash]], "shape"))
    [nil, {}, "x"].each do |value|
      error = assert_raise(ArgumentError) { helpers.drawing_list(value, [:line, [:custom_dash]], "shape") }
      assert_equal("Invalid shape line: { custom_dash: }: #{value.inspect} (expected an Array of Hashes)", error.message)
    end
  end

  test "drawing_number converts points, percent, and degrees and raises outside the range" do
    helpers = Xlsxrb::DslHelpers
    path = %i[line width]
    assert_equal(12_700, helpers.drawing_number(1, helpers::LINE_WIDTH, path, "image"))
    assert_equal(19_050, helpers.drawing_number(1.5, helpers::LINE_WIDTH, path, "image"))
    assert_equal(0, helpers.drawing_number(0, helpers::LINE_WIDTH, path, "image"))
    assert_equal(20_116_800, helpers.drawing_number(1584, helpers::LINE_WIDTH, path, "image"))
    assert_equal(3175, helpers.drawing_number(0.25, helpers::LINE_WIDTH, path, "image"))
    assert_equal(6, helpers.drawing_number(0.0005, helpers::LINE_WIDTH, path, "image"))
    assert_equal(50_000, helpers.drawing_number(50, helpers::FIXED_PERCENT, path, "image"))
    assert_equal(33_333, helpers.drawing_number(33.3333, helpers::FIXED_PERCENT, path, "image"))
    assert_equal(-100_000, helpers.drawing_number(-100, helpers::SIGNED_FIXED_PERCENT, path, "image"))
    assert_equal(2_147_483_647, helpers.drawing_number(2_147_483.647, helpers::POSITIVE_PERCENT, path, "image"))
    assert_equal(-2_147_483_647, helpers.drawing_number(-2_147_483.647, helpers::ANY_PERCENT, path, "image"))
    assert_equal(10_000_000, helpers.drawing_number(10_000, helpers::MITER_LIMIT, path, "image"))
    assert_equal(2_700_000, helpers.drawing_number(45, helpers::TURN, path, "image"))
    assert_equal(16_200_000, helpers.drawing_number(-90, helpers::TURN, path, "image"))
    assert_equal(0, helpers.drawing_number(360, helpers::TURN, path, "image"))
    assert_equal(0, helpers.drawing_number(-360, helpers::TURN, path, "image"))
    assert_equal(21_599_999, helpers.drawing_number(359.99999, helpers::TURN, path, "image"))
    assert_equal(-5_400_000, helpers.drawing_number(-90, helpers::ANY_DEGREES, path, "image"))
    assert_equal(2_147_483_640, helpers.drawing_number(35_791.394, helpers::ANY_DEGREES, path, "image"))

    {
      [-0.001, helpers::LINE_WIDTH] => "0 to 1584, in points", [1584.5, helpers::LINE_WIDTH] => "0 to 1584, in points",
      ["1", helpers::LINE_WIDTH] => "0 to 1584, in points", [nil, helpers::LINE_WIDTH] => "0 to 1584, in points",
      [Float::NAN, helpers::LINE_WIDTH] => "0 to 1584, in points", [Float::INFINITY, helpers::LINE_WIDTH] => "0 to 1584, in points",
      [1r, helpers::LINE_WIDTH] => "0 to 1584, in points", [(0..1), helpers::LINE_WIDTH] => "0 to 1584, in points",
      [101, helpers::FIXED_PERCENT] => "0 to 100, in percent", [-101, helpers::SIGNED_FIXED_PERCENT] => "-100 to 100, in percent",
      [-1, helpers::POSITIVE_PERCENT] => "0 to 2147483.647, in percent", [2_147_483.648, helpers::ANY_PERCENT] => "-2147483.647 to 2147483.647, in percent",
      [10_001, helpers::MITER_LIMIT] => "0 to 10000, in percent", [361, helpers::TURN] => "-360 to 360, in degrees",
      [35_791.4, helpers::ANY_DEGREES] => "-35791.394 to 35791.394, in degrees"
    }.each do |(value, spec), expected|
      error = assert_raise(ArgumentError, value.inspect) { helpers.drawing_number(value, spec, path, "image") }
      assert_equal("Invalid image line: { width: }: #{value.inspect} (expected a number from #{expected})", error.message)
    end
  end

  test "drawing_enum returns the OOXML token of a canonical Symbol and raises for another value" do
    helpers = Xlsxrb::DslHelpers
    assert_equal("sysDash", helpers.drawing_enum(:line_dash, :system_dash, %i[line dash], "image"))
    assert_equal("rect", helpers.drawing_enum(:gradient_path, :rectangle, %i[fill gradient path], "shape"))
    assert_instance_of(String, helpers.drawing_enum(:tile_flip, :xy, %i[fill gradient flip], "shape"))
    assert_nil(helpers.drawing_enum(:line_dash, nil, %i[line dash], "image"))
    ["sysDash", :sysDash, "system_dash", 1].each do |value|
      error = assert_raise(ArgumentError, value.inspect) { helpers.drawing_enum(:line_dash, value, %i[line dash], "image") }
      assert_match(/\AInvalid image line: \{ dash: \}: #{Regexp.escape(value.inspect)} \(expected a canonical Symbol such as :solid, /, error.message)
    end
  end

  test "drawing_rgb returns the 6 digits of a color and raises for another value" do
    helpers = Xlsxrb::DslHelpers
    assert_equal("FF0000", helpers.drawing_rgb("ff0000", "image line: { color: }"))
    assert_equal("FF0000", helpers.drawing_rgb("#F00", "image line: { color: }"))
    assert_equal("FF0000", helpers.drawing_rgb(:red, "image line: { color: }"))
    assert_equal("00FF00", helpers.drawing_rgb("FF00FF00", "image line: { color: }"))
    assert_equal("0000FF", helpers.drawing_rgb(Xlsxrb::Elements::Color.new(rgb: "FF0000FF"), "image line: { color: }"))
    [nil, 12, "red", :no_such_color, "80FF0000", { rgb: "FF0000" }, Class.new(Hash)[rgb: "FF0000"], { scheme: "accent1" }, Xlsxrb::Elements::Color.new(theme: 1)].each do |value|
      error = assert_raise(ArgumentError, value.inspect) { helpers.drawing_rgb(value, "image line: { color: }") }
      assert_equal("Invalid image line: { color: }: #{value.inspect} (expected a 6-digit RGB String, \"#RGB\", a named color Symbol, or an opaque Elements::Color)", error.message)
    end
  end

  test "drawing_color returns an RGB or a scheme color with its alpha and transforms in DrawingML units" do
    helpers = Xlsxrb::DslHelpers
    path = %i[line color]
    assert_equal({ rgb: "FF0000" }, helpers.drawing_color("#f00", path, "image"))
    assert_equal({ rgb: "FF0000" }, helpers.drawing_color({ rgb: :red }, path, "image"))
    assert_equal({ rgb: "FF0000" }, helpers.drawing_color(Class.new(Hash)[rgb: :red], path, "image"))
    assert_equal({ scheme: "accent1" }, helpers.drawing_color({ scheme: :accent1 }, path, "image"))
    assert_equal({ scheme: "bg1" }, helpers.drawing_color({ scheme: :background1, alpha: nil, transforms: nil }, path, "image"))
    assert_equal({ rgb: "00FF00", alpha: 50_000 }, helpers.drawing_color({ rgb: "00ff00", alpha: 50 }, path, "image"))
    assert_equal({ scheme: "tx1", alpha: 0 }, helpers.drawing_color({ scheme: :text1, alpha: 0, transforms: [] }, path, "image"))
    assert_equal({ scheme: "tx1" }, helpers.drawing_color({ scheme: :text1, transforms: [] }, path, "image"))
    given = { scheme: :followed_hyperlink, alpha: 12.5, transforms: [{ type: :luminance_modulation, value: 75 }, { type: :gray }] }
    assert_equal({ scheme: "folHlink", alpha: 12_500, transforms: [{ type: "lumMod", val: 75_000 }, { type: "gray" }] }, helpers.drawing_color(given, path, "image"))
    assert_equal({ scheme: :followed_hyperlink, alpha: 12.5, transforms: [{ type: :luminance_modulation, value: 75 }, { type: :gray }] }, given)

    {
      nil => "Invalid image line: { color: }: nil (expected a 6-digit RGB String, \"#RGB\", a named color Symbol, or an opaque Elements::Color)",
      {} => "image line: { color: } takes one of rgb: and scheme:",
      { rgb: nil, scheme: nil } => "image line: { color: } takes one of rgb: and scheme:",
      { alpha: 50 } => "image line: { color: } takes one of rgb: and scheme:",
      { rgb: "FF0000", scheme: :accent1 } => "image line: { color: } takes one of rgb: and scheme:",
      { rgb: "nope" } => "Invalid image line: { color: }: \"nope\" (expected a 6-digit RGB String, \"#RGB\", a named color Symbol, or an opaque Elements::Color)",
      { rgb: "FF0000", theme: 1 } => "unknown keyword: :theme for image line: { color: }",
      { rgb: "FF0000", alpha: 101 } => "Invalid image line: { color: { alpha: } }: 101 (expected a number from 0 to 100, in percent)",
      { rgb: "FF0000", alpha: -1 } => "Invalid image line: { color: { alpha: } }: -1 (expected a number from 0 to 100, in percent)",
      { rgb: "FF0000", transforms: {} } => "Invalid image line: { color: { transforms: } }: {} (expected an Array of Hashes)",
      { rgb: "FF0000", transforms: [{ type: :tint, value: 101 }] } => "Invalid image line: { color: { transforms: [{ value: }] } }: 101 (expected a number from 0 to 100, in percent)"
    }.each do |value, message|
      assert_raise(ArgumentError.new(message)) { helpers.drawing_color(value, path, "image") }
    end
    error = assert_raise(ArgumentError) { helpers.drawing_color({ scheme: "accent1" }, path, "image") }
    assert_match(/\AInvalid image line: \{ color: \{ scheme: \} \}: "accent1" \(expected a canonical Symbol such as :background1, .*; did you mean :accent1\?\z/, error.message)
  end

  test "drawing_color_transforms converts each transform by its type" do
    helpers = Xlsxrb::DslHelpers
    path = [:fill, :color, [:transforms]]
    assert_equal([], helpers.drawing_color_transforms([], path, "shape"))
    given = [
      { type: :tint, value: 100 }, { type: :shade, value: 0 }, { type: :alpha, value: 40 }, { type: :alpha_offset, value: -100 },
      { type: :alpha_modulation, value: 250 }, { type: :hue_modulation, value: 150.5 }, { type: :hue, value: -90 }, { type: :hue_offset, value: -90 },
      { type: :saturation, value: -250 }, { type: :luminance_offset, value: 2_147_483.647 }, { type: :red_modulation, value: 0 },
      { type: :complement }, { type: :inverse }, { type: :gray, value: nil }, { type: :gamma }, { type: :inverse_gamma }
    ]
    expected = [
      { type: "tint", val: 100_000 }, { type: "shade", val: 0 }, { type: "alpha", val: 40_000 }, { type: "alphaOff", val: -100_000 },
      { type: "alphaMod", val: 250_000 }, { type: "hueMod", val: 150_500 }, { type: "hue", val: 16_200_000 }, { type: "hueOff", val: -5_400_000 },
      { type: "sat", val: -250_000 }, { type: "lumOff", val: 2_147_483_647 }, { type: "redMod", val: 0 },
      { type: "comp" }, { type: "inv" }, { type: "gray" }, { type: "gamma" }, { type: "invGamma" }
    ]
    assert_equal(expected, helpers.drawing_color_transforms(given, path, "shape"))

    label = "shape fill: { color: { transforms: [{ %s }] } }"
    {
      [{ type: :tint, value: 101 }] => "Invalid #{format(label, "value:")}: 101 (expected a number from 0 to 100, in percent)",
      [{ type: :shade, value: -1 }] => "Invalid #{format(label, "value:")}: -1 (expected a number from 0 to 100, in percent)",
      [{ type: :alpha, value: 100.5 }] => "Invalid #{format(label, "value:")}: 100.5 (expected a number from 0 to 100, in percent)",
      [{ type: :alpha_offset, value: 101 }] => "Invalid #{format(label, "value:")}: 101 (expected a number from -100 to 100, in percent)",
      [{ type: :alpha_modulation, value: -1 }] => "Invalid #{format(label, "value:")}: -1 (expected a number from 0 to 2147483.647, in percent)",
      [{ type: :hue_modulation, value: -1 }] => "Invalid #{format(label, "value:")}: -1 (expected a number from 0 to 2147483.647, in percent)",
      [{ type: :hue, value: 361 }] => "Invalid #{format(label, "value:")}: 361 (expected a number from -360 to 360, in degrees)",
      [{ type: :hue_offset, value: 40_000 }] => "Invalid #{format(label, "value:")}: 40000 (expected a number from -35791.394 to 35791.394, in degrees)",
      [{ type: :blue, value: 3_000_000 }] => "Invalid #{format(label, "value:")}: 3000000 (expected a number from -2147483.647 to 2147483.647, in percent)",
      [{ type: :tint, value: 1 }, { type: :tint }] => "Missing #{format(label, "value:")}",
      [{ value: 1 }] => "Missing #{format(label, "type:")}",
      [{ type: :gray, value: 0 }] => "#{format(label, "value:")} is not taken with type: :gray",
      [{ type: :inverse_gamma, value: 1 }] => "#{format(label, "value:")} is not taken with type: :inverse_gamma",
      [{ type: :tint, val: 1 }] => "unknown keyword: :val for shape fill: { color: { transforms: } }; use :value",
      [:gray] => "Invalid shape fill: { color: { transforms: } } :gray (expected a Hash)",
      :gray => "Invalid shape fill: { color: { transforms: } }: :gray (expected an Array of Hashes)"
    }.each do |value, message|
      assert_raise(ArgumentError.new(message), value.inspect) { helpers.drawing_color_transforms(value, path, "shape") }
    end
    error = assert_raise(ArgumentError) { helpers.drawing_color_transforms([{ type: :lumMod, value: 1 }], path, "shape") }
    assert_match(/\AInvalid shape fill: \{ color: \{ transforms: \[\{ type: \}\] \} \}: :lumMod \(expected a canonical Symbol such as :tint, /, error.message)
  end

  test "held_drawing_color keeps the alpha and the transforms inside a scheme color" do
    helpers = Xlsxrb::DslHelpers
    path = %i[line color]
    assert_equal("FF0000", helpers.held_drawing_color({ rgb: "FF0000" }, path, "image"))
    assert_equal("FF0000", helpers.held_drawing_color({ rgb: "FF0000", transforms: [] }, path, "image"))
    assert_equal({ scheme: "accent1" }, helpers.held_drawing_color({ scheme: "accent1" }, path, "image"))
    assert_equal({ scheme: "accent1" }, helpers.held_drawing_color({ scheme: "accent1", transforms: [] }, path, "image"))
    assert_equal({ scheme: "accent1", transforms: [{ type: "alpha", val: 0 }] }, helpers.held_drawing_color({ scheme: "accent1", alpha: 0 }, path, "image"))
    assert_equal({ scheme: "accent1", transforms: [{ type: "gray" }] }, helpers.held_drawing_color({ scheme: "accent1", transforms: [{ type: "gray" }] }, path, "image"))
    neutral = { scheme: "accent1", alpha: 50_000, transforms: [{ type: "lumMod", val: 75_000 }, { type: "gray" }] }
    assert_equal({ scheme: "accent1", transforms: [{ type: "alpha", val: 50_000 }, { type: "lumMod", val: 75_000 }, { type: "gray" }] }, helpers.held_drawing_color(neutral, path, "image"))
    assert_equal({ scheme: "accent1", alpha: 50_000, transforms: [{ type: "lumMod", val: 75_000 }, { type: "gray" }] }, neutral)

    message = "image line: { color: } takes alpha: and transforms: with scheme: only; with rgb: they are not available for image yet"
    assert_raise(ArgumentError.new(message)) { helpers.held_drawing_color({ rgb: "FF0000", alpha: 50_000 }, path, "image") }
    assert_raise(ArgumentError.new(message)) { helpers.held_drawing_color({ rgb: "FF0000", transforms: [{ type: "gray" }] }, path, "image") }
  end

  test "drawing_line converts each key of a line to the unit and the token the writers take" do
    helpers = Xlsxrb::DslHelpers
    assert_equal({}, helpers.drawing_line({}, [:line], "image"))
    assert_equal({}, helpers.drawing_line({ none: false, width: nil }, [:line], "image"))
    assert_equal({ none: true }, helpers.drawing_line({ none: true }, [:line], "image"))
    assert_equal({ none: true }, helpers.drawing_line({ none: true, width: nil }, [:line], "image"))
    assert_equal({ width: 9525, width_points: 0.75 }, helpers.drawing_line({ none: false, width: 0.75 }, [:line], "image"))
    assert_equal({ width: 0, width_points: 0 }, helpers.drawing_line({ none: nil, width: 0 }, [:line], "image"))
    given = {
      color: { scheme: :accent1, alpha: 50 }, width: 1.5, dash: :system_dash, cap: :round, compound: :double, alignment: :center,
      join: :miter, miter_limit: 800, head_end: { type: :triangle, width: :small, length: :large }, tail_end: { type: :none }
    }
    expected = {
      color: { scheme: "accent1", alpha: 50_000 }, width: 19_050, dash: "sysDash", cap: "rnd", compound: "dbl", alignment: "ctr",
      join: "miter", miter_limit: 800_000, head_end: { type: "triangle", w: "sm", len: "lg" }, tail_end: { type: "none" }, width_points: 1.5
    }
    assert_equal(expected, helpers.drawing_line(given, [:line], "shape"))
    assert_equal(1.5, given[:width])
    assert_equal({ color: { rgb: "FF0000" } }, helpers.drawing_line({ color: :red }, [:line], "shape"))
    assert_equal({ custom_dash: [{ d: 300_000, sp: 100_000 }, { d: 0, sp: 150_500 }] }, helpers.drawing_line({ custom_dash: [{ dash: 300, space: 100 }, { dash: 0, space: 150.5 }] }, [:line], "shape"))
    assert_equal({ custom_dash: [] }, helpers.drawing_line({ custom_dash: [] }, [:line], "shape"))
    assert_equal({ join: "round", head_end: {} }, helpers.drawing_line({ join: :round, head_end: {} }, [:line], "shape"))
    assert_equal({ join: "miter" }, helpers.drawing_line({ join: :miter }, [:line], "shape"))

    {
      [nil, [:line]] => "Invalid image line: nil (expected a Hash)",
      [{ none: true, color: "FF0000" }, [:line]] => "image line: takes none: true or color:, not both",
      [{ none: 1 }, [:line]] => "Invalid image line: { none: }: 1 (expected true or false)",
      [{ dash: :dash, custom_dash: [] }, [:line]] => "image line: takes dash: or custom_dash:, not both",
      [{ miter_limit: 5 }, [:line]] => "image line: takes miter_limit: with join: :miter only",
      [{ miter_limit: 5, join: :bevel }, %i[plot_area line]] => "image plot_area: { line: } takes miter_limit: with join: :miter only",
      [{ miter_limit: 10_001, join: :miter }, [:line]] => "Invalid image line: { miter_limit: }: 10001 (expected a number from 0 to 10000, in percent)",
      [{ width: 1585 }, [:line]] => "Invalid image line: { width: }: 1585 (expected a number from 0 to 1584, in points)",
      [{ width: 1 }, [[:series], :line]] => nil,
      [{ line_width: 1 }, [:line]] => "unknown keyword: :line_width for image line:; use :width",
      [{ color: 5 }, [:line]] => "Invalid image line: { color: }: 5 (expected a 6-digit RGB String, \"#RGB\", a named color Symbol, or an opaque Elements::Color)",
      [{ custom_dash: {} }, [:line]] => "Invalid image line: { custom_dash: }: {} (expected an Array of Hashes)",
      [{ custom_dash: [{ dash: 1 }] }, [:line]] => "Missing image line: { custom_dash: [{ space: }] }",
      [{ custom_dash: [{ space: 1 }] }, [:line]] => "Missing image line: { custom_dash: [{ dash: }] }",
      [{ custom_dash: [{ dash: -1, space: 1 }] }, [:line]] => "Invalid image line: { custom_dash: [{ dash: }] }: -1 (expected a number from 0 to 2147483.647, in percent)",
      [{ custom_dash: [{ dash: 1, space: "1" }] }, [:line]] => "Invalid image line: { custom_dash: [{ space: }] }: \"1\" (expected a number from 0 to 2147483.647, in percent)",
      [{ custom_dash: [{ d: 1, sp: 1 }] }, [:line]] => "unknown keyword: :d for image line: { custom_dash: }; use :dash",
      [{ custom_dash: [1] }, [:line]] => "Invalid image line: { custom_dash: } 1 (expected a Hash)",
      [{ custom_dash: [{ dahs: 1, space: 1 }] }, [:line]] => "unknown keyword: :dahs for image line: { custom_dash: }; did you mean :dash?",
      [{ head_end: { lenght: :small } }, [:line]] => "unknown keyword: :lenght for image line: { head_end: }; did you mean :length?",
      [{ head_end: :arrow }, [:line]] => "Invalid image line: { head_end: } :arrow (expected a Hash)",
      [{ tail_end: { w: :small } }, [:line]] => "unknown keyword: :w for image line: { tail_end: }; use :width",
      [{ tail_end: { len: :small } }, [:line]] => "unknown keyword: :len for image line: { tail_end: }; use :length"
    }.each do |(value, path), message|
      next assert_equal({ width: 12_700, width_points: 1 }, helpers.drawing_line(value, path, "image")) unless message

      assert_raise(ArgumentError.new(message), value.inspect) { helpers.drawing_line(value, path, "image") }
    end
    {
      { dash: "sysDash" } => "dash", { cap: :rnd } => "cap", { compound: :dbl } => "compound", { alignment: :ctr } => "alignment", { join: :mitre } => "join",
      { head_end: { type: :arow } } => "head_end: { type: }", { head_end: { width: :sm } } => "head_end: { width: }", { tail_end: { length: :lg } } => "tail_end: { length: }"
    }.each do |value, key|
      key = "#{key}:" unless key.end_with?("}")
      error = assert_raise(ArgumentError, value.inspect) { helpers.drawing_line(value, [:line], "image") }
      assert_match(/\AInvalid image line: \{ #{Regexp.escape(key)} \}: \S+ \(expected a canonical Symbol such as /, error.message)
    end
  end

  test "drawing_line names a line end size by its own values" do
    helpers = Xlsxrb::DslHelpers
    assert_equal({ tail_end: { type: "arrow", w: "med", len: "lg" } }, helpers.drawing_line({ tail_end: { type: :arrow, width: :medium, length: :large } }, [:line], "shape"))
    error = assert_raise(ArgumentError) { helpers.drawing_line({ head_end: { type: :medium } }, [:line], "shape") }
    assert_match(/\AInvalid shape line: \{ head_end: \{ type: \} \}: :medium \(expected a canonical Symbol such as :none, /, error.message)
    error = assert_raise(ArgumentError) { helpers.drawing_line({ head_end: { length: :arrow } }, [:line], "shape") }
    assert_match(/\AInvalid shape line: \{ head_end: \{ length: \} \}: :arrow \(expected a canonical Symbol such as :small, /, error.message)
  end

  test "drawing_fill takes one kind of fill and converts it to the units and tokens the writers take" do
    helpers = Xlsxrb::DslHelpers
    assert_equal({}, helpers.drawing_fill({}, [:fill], "shape"))
    assert_equal({}, helpers.drawing_fill({ none: false, color: nil }, [:fill], "shape"))
    assert_equal({ none: true }, helpers.drawing_fill({ none: true }, [:fill], "shape"))
    assert_equal({ none: true }, helpers.drawing_fill({ none: true, gradient: nil }, [:fill], "shape"))
    assert_equal({ color: { rgb: "FF0000" } }, helpers.drawing_fill({ color: :red, none: false }, [:fill], "shape"))
    assert_equal({ color: { scheme: "lt2", alpha: 25_000 } }, helpers.drawing_fill({ color: { scheme: :light2, alpha: 25 } }, [:fill], "shape"))
    given = { pattern: { preset: :percent5, foreground_color: :red, background_color: { scheme: :background1 } } }
    assert_equal({ pattern: { preset: "pct5", foreground_color: { rgb: "FF0000" }, background_color: { scheme: "bg1" } } }, helpers.drawing_fill(given, [:fill], "shape"))
    assert_equal({ pattern: { preset: "zigZag" } }, helpers.drawing_fill({ pattern: { preset: :zig_zag, foreground_color: nil } }, [:fill], "shape"))
    assert_equal({ pattern: { preset: "wave", background_color: { rgb: "0000FF" } } }, helpers.drawing_fill({ pattern: { preset: :wave, background_color: "0000FF" } }, [:fill], "shape"))

    {
      nil => "Invalid shape fill: nil (expected a Hash)",
      { none: true, color: :red } => "shape fill: takes one of color:, none:, gradient:, and pattern:, not none: and color:",
      { color: :red, pattern: { preset: :wave } } => "shape fill: takes one of color:, none:, gradient:, and pattern:, not color: and pattern:",
      { none: "yes" } => "Invalid shape fill: { none: }: \"yes\" (expected true or false)",
      { fill_color: :red } => "unknown keyword: :fill_color for shape fill:; use :color",
      { color: { rgb: 1 } } => "Invalid shape fill: { color: }: 1 (expected a 6-digit RGB String, \"#RGB\", a named color Symbol, or an opaque Elements::Color)",
      { pattern: :wave } => "Invalid shape fill: { pattern: } :wave (expected a Hash)",
      { pattern: { foreground_color: :red } } => "Missing shape fill: { pattern: { preset: } }",
      { pattern: { preset: :wave, fg_color: :red } } => "unknown keyword: :fg_color for shape fill: { pattern: }; use :foreground_color",
      { pattern: { preset: :wave, foreground_color: 1 } } => "Invalid shape fill: { pattern: { foreground_color: } }: 1 (expected a 6-digit RGB String, \"#RGB\", a named color Symbol, or an opaque Elements::Color)",
      { pattern: { preset: :wave, background_color: { scheme: :accent1, alpha: 101 } } } => "Invalid shape fill: { pattern: { background_color: { alpha: } } }: 101 (expected a number from 0 to 100, in percent)"
    }.each do |value, message|
      assert_raise(ArgumentError.new(message), value.inspect) { helpers.drawing_fill(value, [:fill], "shape") }
    end
    error = assert_raise(ArgumentError) { helpers.drawing_fill({ pattern: { preset: :pct5 } }, %i[plot_area fill], "chart") }
    assert_match(/\AInvalid chart plot_area: \{ fill: \{ pattern: \{ preset: \} \} \}: :pct5 \(expected a canonical Symbol such as :percent5, .*; did you mean :percent5\?\z/, error.message)
  end

  test "drawing_fill converts a gradient" do
    helpers = Xlsxrb::DslHelpers
    stops = [{ position: 0, color: "FF0000" }, { position: 100, color: { scheme: :accent2, alpha: 50 } }]
    held_stops = [{ pos: 0, color: { rgb: "FF0000" } }, { pos: 100_000, color: { scheme: "accent2", alpha: 50_000 } }]
    assert_equal({ gradient: { stops: held_stops } }, helpers.drawing_fill({ gradient: { stops: stops } }, [:fill], "shape"))
    given = { stops: stops, angle: -90, scaled: true, flip: :xy, rotate_with_shape: false, tile_rect: { left: 10, top: 0, right: 2.5, bottom: -5.5 } }
    expected = { angle: 16_200_000, scaled: true, flip: "xy", rot_with_shape: false, tile_rect: { l: 10_000, t: 0, r: 2500, b: -5500 }, stops: held_stops }
    assert_equal(expected, helpers.drawing_fill({ gradient: given }, [:fill], "shape")[:gradient])
    assert_equal({ path: "rect", rot_with_shape: true, tile_rect: {}, stops: held_stops }, helpers.drawing_gradient({ stops: stops, path: :rectangle, rotate_with_shape: true, tile_rect: {} }, %i[fill gradient], "shape"))
    assert_equal({ angle: 2_700_000, scaled: false, stops: held_stops }, helpers.drawing_gradient({ stops: stops, angle: 45, scaled: false, path: nil }, %i[fill gradient], "shape"))
    assert_equal({ stops: held_stops + [{ pos: 33_300, color: { rgb: "000000" } }] }, helpers.drawing_gradient({ stops: stops + [{ position: 33.3, color: :black }] }, %i[fill gradient], "shape"))

    {
      { angle: 3 } => "Missing shape fill: { gradient: { stops: } }",
      { stops: stops, angle: 3, path: :circle } => "shape fill: { gradient: } takes angle: or path:, not both",
      { stops: stops, scaled: true } => "shape fill: { gradient: } takes scaled: with angle: only",
      { stops: stops, scaled: false, path: :circle } => "shape fill: { gradient: } takes scaled: with angle: only",
      { stops: stops, angle: 361 } => "Invalid shape fill: { gradient: { angle: } }: 361 (expected a number from -360 to 360, in degrees)",
      { stops: stops, angle: 0, scaled: 1 } => "Invalid shape fill: { gradient: { scaled: } }: 1 (expected true or false)",
      { stops: stops, rotate_with_shape: 1 } => "Invalid shape fill: { gradient: { rotate_with_shape: } }: 1 (expected true or false)",
      { stops: stops, rot_with_shape: true } => "unknown keyword: :rot_with_shape for shape fill: { gradient: }; use :rotate_with_shape",
      { stops: stops, tile_rect: { l: 1 } } => "unknown keyword: :l for shape fill: { gradient: { tile_rect: } }; use :left",
      { stops: stops, tile_rect: { top: "1" } } => "Invalid shape fill: { gradient: { tile_rect: { top: } } }: \"1\" (expected a number from -2147483.647 to 2147483.647, in percent)",
      { stops: stops, tile_rect: [] } => "Invalid shape fill: { gradient: { tile_rect: } } [] (expected a Hash)",
      { stops: {} } => "Invalid shape fill: { gradient: { stops: } }: {} (expected an Array of Hashes)",
      { stops: [] } => "shape fill: { gradient: { stops: } } takes 2 or more stops, not 0",
      { stops: stops.first(1) } => "shape fill: { gradient: { stops: } } takes 2 or more stops, not 1",
      { stops: [stops[0], { position: 101, color: :red }] } => "Invalid shape fill: { gradient: { stops: [{ position: }] } }: 101 (expected a number from 0 to 100, in percent)",
      { stops: [stops[0], { color: :red }] } => "Missing shape fill: { gradient: { stops: [{ position: }] } }",
      { stops: [stops[0], { position: 1 }] } => "Missing shape fill: { gradient: { stops: [{ color: }] } }",
      { stops: [stops[0], { position: 1, color: 1 }] } => "Invalid shape fill: { gradient: { stops: [{ color: }] } }: 1 (expected a 6-digit RGB String, \"#RGB\", a named color Symbol, or an opaque Elements::Color)",
      { stops: [stops[0], { pos: 1, color: :red }] } => "unknown keyword: :pos for shape fill: { gradient: { stops: } }; use :position",
      { stops: [stops[0], :red] } => "Invalid shape fill: { gradient: { stops: } } :red (expected a Hash)"
    }.each do |value, message|
      assert_raise(ArgumentError.new(message), value.inspect) { helpers.drawing_fill({ gradient: value }, [:fill], "shape") }
    end
    error = assert_raise(ArgumentError) { helpers.drawing_gradient({ stops: stops, path: :rect }, %i[fill gradient], "shape") }
    assert_match(/\AInvalid shape fill: \{ gradient: \{ path: \} \}: :rect \(expected a canonical Symbol such as :shape, :circle, :rectangle\)/, error.message)
    error = assert_raise(ArgumentError) { helpers.drawing_gradient({ stops: stops, flip: :shape }, %i[fill gradient], "shape") }
    assert_match(/\AInvalid shape fill: \{ gradient: \{ flip: \} \}: :shape \(expected a canonical Symbol such as :none, :x, :y, :xy\)/, error.message)
  end

  test "drawing_rect converts the sides given and raises outside the range of a side" do
    helpers = Xlsxrb::DslHelpers
    assert_equal({ left: 10_000, bottom: -100_000 }, helpers.drawing_rect({ left: 10, top: nil, bottom: -100 }, helpers::SIGNED_FIXED_PERCENT, [:source_rect], "image"))
    error = assert_raise(ArgumentError) { helpers.drawing_rect({ right: 100.5 }, helpers::SIGNED_FIXED_PERCENT, [:source_rect], "image") }
    assert_equal("Invalid image source_rect: { right: }: 100.5 (expected a number from -100 to 100, in percent)", error.message)
    assert_raise(ArgumentError.new("unknown keyword: :r for image source_rect:; use :right")) { helpers.drawing_rect({ r: 1 }, helpers::ANY_PERCENT, [:source_rect], "image") }
    assert_raise(ArgumentError.new("unknown keyword: :rihgt for image source_rect:; did you mean :right?")) { helpers.drawing_rect({ rihgt: 1 }, helpers::ANY_PERCENT, [:source_rect], "image") }
  end
end

class DslHelpersShapeKeywordsTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.shape_keywords"
  cover "Xlsxrb::DslHelpers.held_shape_keywords"
  cover "Xlsxrb::DslHelpers.shape_keyword"
  cover "Xlsxrb::DslHelpers.shape_line"
  cover "Xlsxrb::DslHelpers.shape_fill"
  cover "Xlsxrb::DslHelpers.shape_color"
  cover "Xlsxrb::DslHelpers.shape_gradient"
  cover "Xlsxrb::DslHelpers.shape_pattern"
  cover "Xlsxrb::DslHelpers.shape_part"
  cover "Xlsxrb::DslHelpers.shape_field"
  cover "Xlsxrb::DslHelpers.shape_value"
  cover "Xlsxrb::DslHelpers.shape_effect_color"
  cover "Xlsxrb::DslHelpers.shape_text"
  cover "Xlsxrb::DslHelpers.shape_text_points"
  cover "Xlsxrb::DslHelpers.shape_string"
  cover "Xlsxrb::DslHelpers.shape_held_color"
  cover "Xlsxrb::DslHelpers.shape_font_line"
  cover "Xlsxrb::DslHelpers.shape_integer"
  cover "Xlsxrb::DslHelpers.shape_spacing"
  cover "Xlsxrb::DslHelpers.shape_bullet"
  cover "Xlsxrb::DslHelpers.shape_autofit"
  cover "Xlsxrb::DslHelpers.shape_paragraphs"
  cover "Xlsxrb::DslHelpers.check_shape_paragraphs"
  cover "Xlsxrb::DslHelpers.drawing_value"
  cover "Xlsxrb::DslHelpers.nested_shape_keyword"
  cover "Xlsxrb::DslHelpers.nested_shape_paragraphs"
  cover "Xlsxrb::DslHelpers.nested_shape_part"
  cover "Xlsxrb::DslHelpers.nested_shape_field"
  cover "Xlsxrb::DslHelpers.nested_shape_value"
  cover "Xlsxrb::DslHelpers.nested_shape_hash"
  cover "Xlsxrb::DslHelpers.nested_shape_list"
  cover "Xlsxrb::DslHelpers.nested_shape_held_color"
  cover "Xlsxrb::DslHelpers.nested_shape_effect_color"
  cover "Xlsxrb::DslHelpers.nested_shape_font_line"
  cover "Xlsxrb::DslHelpers.nested_shape_spacing"
  cover "Xlsxrb::DslHelpers.nested_shape_bullet"
  cover "Xlsxrb::DslHelpers.nested_shape_autofit"
  cover "Xlsxrb::DslHelpers.shape_typed_part"
  cover "Xlsxrb::DslHelpers.checked_shape"
  cover "Xlsxrb::DslHelpers.given_shape"
  cover "Xlsxrb::DslHelpers.held_shape_changes"
  cover "Xlsxrb::DslHelpers.shape_ids"
  cover "Xlsxrb::DslHelpers.written_shape"
  cover "Xlsxrb::DslHelpers.nested_shape"
  cover "Xlsxrb::DslHelpers.ooxml_shape"
  cover "Xlsxrb::DslHelpers.ooxml_shape_line"
  cover "Xlsxrb::DslHelpers.ooxml_shape_fill"
  cover "Xlsxrb::DslHelpers.ooxml_color"
  cover "Xlsxrb::DslHelpers.ooxml_shape_part"
  cover "Xlsxrb::DslHelpers.ooxml_shape_value"

  def helpers
    Xlsxrb::DslHelpers
  end

  test "nested_shape gives what a shape of a file holds under the keywords of shape" do
    red = { rgb: "FF0000", transforms: [] }
    held = {
      line: [{ line_color: "FF0000", line_alpha: 50_000, line_width: 12_700, line_dash: "dash" }, { no_line: true }, { line_color: "FF0000", line_color_transforms: [{ type: "tint", val: 40_000 }] }],
      fill: [{ fill_color: "FF0000", fill_alpha: 50_000 }, { no_fill: true }, { fill_color: "FF0000", fill_color_transforms: [{ type: "tint", val: 40_000 }] }, { gradient_fill: { stops: [{ position: 0, color: "FF0000" }] } }, { pattern_fill: { preset: "pct5" } }],
      paragraph_properties: [{ text_align: "ctr", text_level: 1 }], adjust_values: [{ adjust_values: [{ name: "adj", fmla: "val 1" }] }], no_group: [{ no_grp: true }]
    }
    parts = {
      line: [{ color: { **red, alpha: 50.0 }, width: 1.0, dash: :dash }, { none: true }, { color: { **red, transforms: [{ type: :tint, value: 40.0 }] } }],
      fill: [{ color: { **red, alpha: 50.0 } }, { none: true }, { color: { **red, transforms: [{ type: :tint, value: 40.0 }] } }, { gradient: { stops: [{ color: red }] } }, { pattern: { preset: :percent5 } }],
      paragraph_properties: [{ alignment: :center, level: 1 }], adjust_values: [[{ name: "adj", formula: "val 1" }]], no_group: [true]
    }
    held.each do |key, shapes|
      found = shapes.map { |shape| helpers.nested_shape({ name: "n", **shape }) }
      assert_equal([[key, :name]] * shapes.size, found.map { |shape| shape.keys.sort_by { |name| name == :name ? 1 : 0 } })
      assert_equal(parts.fetch(key), found.map { |shape| shape.fetch(key).then { |part| part.is_a?(Xlsxrb::Elements::MetadataRecord) ? part.to_h : part } })
    end
    assert_equal({ name: "n" }, helpers.nested_shape({ name: "n" }))
  end

  test "to_ooxml of a shape gives what the writer writes, two margins under one name" do
    shape = Xlsxrb::Elements::Shape.new(paragraph_properties: { margin_left: 1, margin_right: 2, alignment: :center }, font: { size: 10.55 }, effects: { glow: { color: "FF0000", radius: 1 } })
    given = shape.to_ooxml
    assert_equal([{ text: "", font: { size: 1055 }, align: "ctr", indent: { left: 12_700, right: 25_400 } }], given[:text_paragraphs])
    assert_equal({ glow: { color: "FF0000", rad: 12_700 } }, given.slice(:glow))
    assert_equal({ text_paragraphs: [{ font: { size: "big" } }] }, helpers.ooxml_shape({ paragraphs: [{ font: { size: "big" } }] }))
  end

  test "shape_keywords checks the names and leaves the nested keywords" do
    assert_equal({}, helpers.shape_keywords({}))
    given = { "title" => "t", line: { width: 1 }, fill: { color: :red } }
    assert_equal("", capture_warnings { assert_equal({ title: "t", line: { width: 1 }, fill: { color: :red } }, helpers.shape_keywords(given)) })
    assert_equal({ "title" => "t", line: { width: 1 }, fill: { color: :red } }, given)
    assert_raise(ArgumentError.new("unknown keyword: :lines for shape; did you mean :line?")) { helpers.shape_keywords({ lines: {} }) }
    assert_raise(ArgumentError) { helpers.shape_keywords({ edit_as: "oneCell" }) }
  end

  test "shape_keywords names what replaces each keyword of the fill and the line of a shape" do
    replacements = {
      fill_color: "fill: { color: }", fill_alpha: "fill: { color: { alpha: } } in percent", fill_color_transforms: "fill: { color: { transforms: } }",
      no_fill: "fill: { none: true }", gradient_fill: "fill: { gradient: }", pattern_fill: "fill: { pattern: }",
      line_color: "line: { color: }", line_alpha: "line: { color: { alpha: } } in percent", line_color_transforms: "line: { color: { transforms: } }",
      line_width: "line: { width: } in points", no_line: "line: { none: true }", line_dash: "line: { dash: }",
      line_custom_dash: "line: { custom_dash: }", line_cap: "line: { cap: }", line_align: "line: { alignment: }",
      line_compound: "line: { compound: }", line_join: "line: { join: }", line_miter_limit: "line: { miter_limit: } in percent",
      head_end: "line: { head_end: }", tail_end: "line: { tail_end: }",
      outer_shadow: "effects: { outer_shadow: }", inner_shadow: "effects: { inner_shadow: }", glow: "effects: { glow: }",
      soft_edge: "effects: { soft_edge: }", reflection: "effects: { reflection: }", blur: "effects: { blur: }",
      text_font: "font:", text_end_para_rpr: "end_paragraph_font:",
      text_align: "paragraph_properties: { alignment: }", text_font_align: "paragraph_properties: { font_alignment: }",
      text_def_tab_sz: "paragraph_properties: { default_tab_size: } in points", text_indent: "paragraph_properties: { margin_left:, margin_right:, indent: } in points",
      text_spacing: "paragraph_properties: { spacing: }", text_rtl: "paragraph_properties: { rtl: }", text_ea_ln_brk: "paragraph_properties: { east_asian_line_break: }",
      text_latin_ln_brk: "paragraph_properties: { latin_line_break: }", text_hanging_punct: "paragraph_properties: { hanging_punctuation: }",
      text_tab_stops: "paragraph_properties: { tab_stops: }", text_bullet: "paragraph_properties: { bullet: }", text_level: "paragraph_properties: { level: }",
      text_def_rpr: "paragraph_properties: { default_font: }",
      text_rot: "text_body: { rotation: } in degrees", text_wrap: "text_body: { wrap: }", text_anchor: "text_body: { anchor: }",
      text_anchor_ctr: "text_body: { anchor_center: }", text_vert_overflow: "text_body: { vertical_overflow: }",
      text_horz_overflow: "text_body: { horizontal_overflow: }", text_spc_first_last_para: "text_body: { spacing_first_last_paragraph: }",
      text_num_col: "text_body: { column_count: }", text_spc_col: "text_body: { column_spacing: } in points",
      text_rtl_col: "text_body: { rtl_columns: }", text_from_word_art: "text_body: { from_word_art: }", text_upright: "text_body: { upright: }",
      text_compat_ln_spc: "text_body: { compatible_line_spacing: }", text_force_aa: "text_body: { force_anti_alias: }",
      text_vertical: "text_body: { vertical: }", text_insets: "text_body: { insets: } in points", text_warp: "text_body: { warp: }",
      autofit: "text_body: { autofit: }", text_paragraphs: "paragraphs:",
      textlink: "text_link:", f_locks_text: "locks_text:", no_grp: "no_group:", no_rot: "no_rotation:"
    }
    replacements.each do |key, replacement|
      [key, key.to_s].each do |given|
        assert_raise(ArgumentError.new("unknown keyword: #{key.inspect} for shape; use #{replacement}")) { helpers.shape_keywords({ given => nil }) }
      end
    end
    others = { id: 5, text_link: "A1", locks_text: false, no_group: true, no_rotation: true, adjust_values: [{ "name" => "adj2", "formula" => "val 2" }] }
    assert_equal(others, helpers.shape_keywords(others))
  end

  test "held_shape_keywords gives the text link, the locks, and the adjust values under the names of DrawingML" do
    assert_equal(
      { title: "t", textlink: "$A$1", f_locks_text: 0, no_grp: true, no_rot: 0, adjust_values: [{ name: "adj", fmla: "val 1" }] },
      helpers.held_shape_keywords({ title: "t", text_link: "$A$1", locks_text: false, no_group: true, no_rotation: false, adjust_values: [{ name: "adj", formula: "val 1" }] }, "shape")
    )
    assert_equal({ f_locks_text: true, no_grp: 0, no_rot: true }, helpers.held_shape_keywords({ locks_text: true, no_group: false, no_rotation: true, text_link: nil }, "shape"))
    {
      { text_link: 1 } => "Invalid shape text_link: 1 (expected a String)", { locks_text: 1 } => "Invalid shape locks_text: 1 (expected true or false)",
      { no_group: "yes" } => "Invalid shape no_group: \"yes\" (expected true or false)", { no_rotation: 0 } => "Invalid shape no_rotation: 0 (expected true or false)",
      { adjust_values: [{ formula: "val 1" }] } => "Missing shape adjust_values: [{ name: }]",
      { adjust_values: [{ name: "adj", formula: 25_000 }] } => "Invalid shape adjust_values: [{ formula: }]: 25000 (expected a String)",
      { adjust_values: [{ name: :adj, formula: "val 1" }] } => "Invalid shape adjust_values: [{ name: }]: :adj (expected a String)",
      { adjust_values: [{ name: "a", fmla: "val 1" }] } => "unknown keyword: :fmla for shape adjust_values:; use :formula",
      { adjust_values: [5] } => "Invalid shape adjust_values: 5 (expected a Hash)", { adjust_values: "adj" } => "Invalid shape adjust_values: \"adj\" (expected an Array of Hashes)",
      { adjust_values: [{ name: "b", formula: "val 2", value: 1 }] } => "unknown keyword: :value for shape adjust_values:"
    }.each { |given, message| assert_raise(ArgumentError.new(message), given.inspect) { helpers.held_shape_keywords(given, "shape") } }
  end

  test "held_shape_keywords gives the nested keywords of a shape under the keys of the reader" do
    assert_equal({}, helpers.held_shape_keywords({}, "shape"))
    given = { title: "t", line: { color: "ff0000", width: 1 }, fill: { none: true } }
    assert_equal({ title: "t", line_width: 12_700, line_color: "FF0000", no_fill: true }, helpers.held_shape_keywords(given, "shape"))
    assert_equal({ title: "t", line: { color: "ff0000", width: 1 }, fill: { none: true } }, given)
    assert_equal({ title: "t" }, helpers.held_shape_keywords({ title: "t", line: {}, fill: {} }, "shape"))
    # A nested keyword that is nil is not given.
    assert_equal({ title: nil }, helpers.held_shape_keywords({ title: nil, line: nil, fill: nil }, "shape"))
    assert_raise(ArgumentError.new("Invalid Elements::Shape line: 1 (expected a Hash)")) { helpers.held_shape_keywords({ line: 1 }, "Elements::Shape") }
    assert_raise(ArgumentError.new("Invalid shape fill: 1 (expected a Hash)")) { helpers.held_shape_keywords({ fill: 1 }, "shape") }
  end

  test "shape_keyword converts the value of each nested keyword" do
    assert_equal({ line_width: 12_700 }, helpers.shape_keyword(:line, { width: 1 }, "shape"))
    assert_equal({ fill_color: "FF0000" }, helpers.shape_keyword(:fill, { color: :red }, "shape"))
    assert_raise(ArgumentError.new("Invalid chart fill: 1 (expected a Hash)")) { helpers.shape_keyword(:fill, 1, "chart") }
    assert_raise(ArgumentError.new("Invalid chart line: 1 (expected a Hash)")) { helpers.shape_keyword(:line, 1, "chart") }
  end

  test "shape_part converts the keys of a nested part and stores each under the key a shape holds" do
    fields = {
      on: %i[f_on flag], shown: %i[shown bool], kind: %i[algn enum rect_alignment], size: [:sz, :number, [(0..10), :points]],
      left: [%i[box l], :number, [(0..10), :percent]], right: [%i[box r], :number, [(0..10), :percent]],
      inner: [:in, :part, { deep: [:d, :flag, nil, true] }], spread: [nil, :part, { one: %i[first bool], two: [%i[box t], :bool] }], mark: %i[mk mark],
      color: [nil, :shape_effect_color]
    }
    assert_equal({}, helpers.shape_part({}, fields, [:part], "shape"))
    given = { on: true, shown: false, kind: :top_left, size: 1.5, left: 1, right: 2, inner: { deep: false }, spread: { one: true, two: false }, color: :red }
    held = { f_on: true, shown: false, algn: "tl", sz: 19_050, box: { l: 1000, r: 2000, t: false }, in: { d: 0 }, first: true, color: "FF0000" }
    assert_equal(held, helpers.shape_part(given, fields, [:part], "shape"))
    assert_equal(held.keys, helpers.shape_part(given, fields, [:part], "shape").keys)
    assert_equal({ f_on: 0, shown: true }, helpers.shape_part({ on: false, shown: true, kind: nil, "size" => nil }, fields, [:part], "shape"))
    assert_equal({ mk: true }, helpers.shape_part({ mark: true }, fields, [:part], "shape"))
    assert_equal({ shown: false }, helpers.shape_part({ mark: false, shown: false }, fields, [:part], "shape"))
    assert_equal({ "size" => 1 }, { "size" => 1 }.tap { |strings| assert_equal({ sz: 12_700 }, helpers.shape_part(strings, fields, [:part], "shape")) })

    assert_raise(ArgumentError.new("Invalid shape part: 5 (expected a Hash)")) { helpers.shape_part(5, fields, [:part], "shape") }
    assert_raise(ArgumentError.new("unknown keyword: :sz for chart a: { part: }; use :size")) { helpers.shape_part({ sz: 1 }, fields, %i[a part], "chart") }
    assert_raise(ArgumentError.new("unknown keyword: :l for shape part:; use :left")) { helpers.shape_part({ l: 1 }, fields, [:part], "shape") }
    assert_raise(ArgumentError.new("unknown keyword: :sizes for shape part:; did you mean :size?")) { helpers.shape_part({ sizes: 1 }, fields, [:part], "shape") }
    assert_raise(ArgumentError.new("Missing shape part: { inner: { deep: } }")) { helpers.shape_part({ inner: {} }, fields, [:part], "shape") }
    assert_raise(ArgumentError.new("Missing chart part: { inner: { deep: } }")) { helpers.shape_part({ inner: { deep: nil } }, fields, [:part], "chart") }
    assert_raise(ArgumentError.new("Invalid shape part: { on: }: 1 (expected true or false)")) { helpers.shape_part({ on: 1 }, fields, [:part], "shape") }
    assert_raise(ArgumentError.new("Invalid chart part: { shown: }: 0 (expected true or false)")) { helpers.shape_part({ shown: 0 }, fields, [:part], "chart") }
    assert_raise(ArgumentError.new("Invalid shape part: { size: }: 11 (expected a number from 0 to 10, in points)")) { helpers.shape_part({ size: 11 }, fields, [:part], "shape") }
    assert_raise(ArgumentError.new("Invalid shape part: { spread: { two: } }: 1 (expected true or false)")) { helpers.shape_part({ spread: { two: 1 } }, fields, [:part], "shape") }
    error = assert_raise(ArgumentError) { helpers.shape_part({ kind: "tl" }, fields, [:part], "chart") }
    assert_match(/\AInvalid chart part: \{ kind: \}: "tl" \(expected a canonical Symbol such as :top_left, .*; did you mean :top_left\?\z/, error.message)
  end

  test "shape_field stores a value under a key, under a key of a Hash, or as the keys it gives" do
    assert_equal({ f_on: 0 }, helpers.shape_field(%i[f_on flag], false, [:on], "shape"))
    assert_equal({ box: { l: 1000 } }, helpers.shape_field([%i[box l], :number, [(0..10), :percent]], 1, [:left], "shape"))
    assert_equal({ a: { b: { c: true } } }, helpers.shape_field([%i[a b c], :bool], true, [:left], "shape"))
    assert_equal({ color: "FF0000", alpha: 50_000 }, helpers.shape_field([nil, :shape_effect_color], { rgb: "FF0000", alpha: 50 }, [:color], "shape"))
    assert_raise(ArgumentError.new("Invalid chart a: { on: }: 1 (expected true or false)")) { helpers.shape_field(%i[f_on flag], 1, %i[a on], "chart") }
  end

  test "shape_value converts a value by its kind" do
    assert_equal(true, helpers.shape_value(:flag, nil, true, [:k], "shape"))
    assert_equal(0, helpers.shape_value(:flag, nil, false, [:k], "shape"))
    assert_equal(true, helpers.shape_value(:bool, nil, true, [:k], "shape"))
    assert_equal(false, helpers.shape_value(:bool, nil, false, [:k], "shape"))
    assert_equal(true, helpers.shape_value(:mark, nil, true, [:k], "shape"))
    assert_nil(helpers.shape_value(:mark, nil, false, [:k], "shape"))
    assert_equal(1050, helpers.shape_value(:text_points, 1..409, 10.5, [:k], "shape"))
    assert_equal("Arial", helpers.shape_value(:string, nil, "Arial", [:k], "shape"))
    assert_equal(8, helpers.shape_value(:integer, 0..8, 8, [:k], "shape"))
    assert_equal([{ rad: 12_700 }, {}], helpers.shape_value(:list, { radius: [:rad, :number, [(0..10), :points]] }, [{ radius: 1 }, {}], [:k], "shape"))
    assert_equal({ line: 1200 }, helpers.shape_value(:shape_spacing, nil, { line: 12 }, [:k], "shape"))
    assert_equal({ type: "none" }, helpers.shape_value(:shape_bullet, nil, { type: :none }, [:k], "shape"))
    assert_raise(ArgumentError.new("Invalid chart a: { k: }: 9 (expected an Integer from 0 to 8)")) { helpers.shape_value(:integer, 0..8, 9, %i[a k], "chart") }
    assert_raise(ArgumentError.new("Invalid chart a: { k: }: 5 (expected an Array of Hashes)")) { helpers.shape_value(:list, {}, 5, %i[a k], "chart") }
    assert_raise(ArgumentError.new("Missing chart a: { k: [{ radius: }] }")) { helpers.shape_value(:list, { radius: [:rad, :bool, nil, true] }, [{}], %i[a k], "chart") }
    assert_raise(ArgumentError.new("unknown keyword: :rad for chart k:; use :radius")) { helpers.shape_value(:list, { radius: %i[rad bool] }, [{ rad: 1 }], [:k], "chart") }
    assert_equal({ scheme: "accent1" }, helpers.shape_value(:shape_held_color, nil, { scheme: :accent1 }, [:k], "shape"))
    assert_raise(ArgumentError.new("Invalid chart a: { k: }: 1 (expected true or false)")) { helpers.shape_value(:mark, nil, 1, %i[a k], "chart") }
    assert_raise(ArgumentError.new("Invalid chart a: { k: }: 410 (expected a number from 1 to 409, in points)")) { helpers.shape_value(:text_points, 1..409, 410, %i[a k], "chart") }
    assert_equal("arial", helpers.shape_value(:string, nil, :arial, %i[a k], "chart"))
    assert_raise(ArgumentError.new("Invalid chart a: { k: }: 1 (expected a String)")) { helpers.shape_value(:string, nil, 1, %i[a k], "chart") }
    assert_raise(ArgumentError.new("Invalid chart a: { k: }: :\"en-US\" (expected a String)")) { helpers.shape_value(:word, nil, :"en-US", %i[a k], "chart") }
    assert_equal("ctr", helpers.shape_value(:enum, :rect_alignment, :center, [:k], "shape"))
    assert_equal("ctr", helpers.shape_value(:enum, :text_anchor, :center, [:k], "shape"))
    assert_equal("just", helpers.shape_value(:enum, :text_anchor, :justify, [:k], "shape"))
    assert_equal(2_700_000, helpers.shape_value(:number, [(0..90), :degrees], 45, [:k], "shape"))
    assert_equal({ rad: 12_700 }, helpers.shape_value(:part, { radius: [:rad, :number, [(0..10), :points]] }, { radius: 1 }, [:k], "shape"))
    assert_equal({ color: { scheme: "accent1" } }, helpers.shape_value(:shape_effect_color, nil, { scheme: :accent1 }, [:k], "shape"))
    assert_raise(ArgumentError.new("Invalid chart a: { k: }: 1 (expected true or false)")) { helpers.shape_value(:flag, nil, 1, %i[a k], "chart") }
    assert_raise(ArgumentError.new("Invalid chart a: { k: }: 1 (expected true or false)")) { helpers.shape_value(:bool, nil, 1, %i[a k], "chart") }
    assert_raise(ArgumentError.new("Invalid chart a: { k: }: 91 (expected a number from 0 to 90, in degrees)")) { helpers.shape_value(:number, [(0..90), :degrees], 91, %i[a k], "chart") }
    assert_raise(ArgumentError.new("Invalid chart a: { k: } 1 (expected a Hash)")) { helpers.shape_value(:part, {}, 1, %i[a k], "chart") }
    assert_raise(ArgumentError.new("Invalid chart a: { k: }: 1 (expected a 6-digit RGB String, \"#RGB\", a named color Symbol, or an opaque Elements::Color)")) do
      helpers.shape_value(:shape_effect_color, nil, 1, %i[a k], "chart")
    end
    assert_match(/\AInvalid chart a: \{ k: \}: :middle /, assert_raise(ArgumentError) { helpers.shape_value(:enum, :rect_alignment, :middle, %i[a k], "chart") }.message)
  end

  test "shape_effect_color gives the color of an effect with its alpha beside it" do
    assert_equal({ color: "FF0000" }, helpers.shape_effect_color("ff0000", [:color], "shape"))
    assert_equal({ color: "FF0000", alpha: 40_000 }, helpers.shape_effect_color({ rgb: :red, alpha: 40 }, [:color], "shape"))
    assert_equal({ color: { scheme: "accent1" }, alpha: 0 }, helpers.shape_effect_color({ scheme: :accent1, alpha: 0 }, [:color], "shape"))
    assert_equal(
      { color: { scheme: "accent1", transforms: [{ type: "tint", val: 10_000 }] }, alpha: 40_000 },
      helpers.shape_effect_color({ scheme: :accent1, alpha: 40, transforms: [{ type: :tint, value: 10 }] }, [:color], "shape")
    )
    assert_equal(%i[color alpha], helpers.shape_effect_color({ alpha: 40, rgb: :red }, [:color], "shape").keys)
    assert_raise(ArgumentError.new("chart glow: { color: } takes transforms: with scheme: only; with rgb: they are not available for chart yet")) do
      helpers.shape_effect_color({ rgb: "FF0000", transforms: [{ type: :gray }] }, %i[glow color], "chart")
    end
    assert_raise(ArgumentError.new("chart glow: { color: } takes one of rgb: and scheme:")) { helpers.shape_effect_color({ alpha: 1 }, %i[glow color], "chart") }
  end

  test "shape_text_points gives points in hundredths of a point" do
    assert_equal(1050, helpers.shape_text_points(10.5, 1..409, [:size], "shape"))
    assert_equal(100, helpers.shape_text_points(1, 1..409, [:size], "shape"))
    assert_equal(40_900, helpers.shape_text_points(409, 1..409, [:size], "shape"))
    assert_equal(-150, helpers.shape_text_points(-1.5, -4000..4000, [:spacing], "shape"))
    assert_equal(1235, helpers.shape_text_points(12.345, 1..409, [:size], "shape"))
    assert_raise(ArgumentError.new("Invalid chart font: { size: }: 1400 (expected a number from 1 to 409, in points)")) { helpers.shape_text_points(1400, 1..409, %i[font size], "chart") }
    assert_raise(ArgumentError.new("Invalid shape size: 0.5 (expected a number from 1 to 409, in points)")) { helpers.shape_text_points(0.5, 1..409, [:size], "shape") }
    assert_raise(ArgumentError.new("Invalid shape size: \"12\" (expected a number from 1 to 409, in points)")) { helpers.shape_text_points("12", 1..409, [:size], "shape") }
  end

  test "shape_integer gives an Integer of a range and raises for anything else" do
    assert_equal(0, helpers.shape_integer(0, 0..8, [:level], "shape"))
    assert_equal(8, helpers.shape_integer(8, 0..8, [:level], "shape"))
    assert_raise(ArgumentError.new("Invalid chart paragraph: { level: }: 9 (expected an Integer from 0 to 8)")) { helpers.shape_integer(9, 0..8, %i[paragraph level], "chart") }
    assert_raise(ArgumentError.new("Invalid shape level: -1 (expected an Integer from 0 to 8)")) { helpers.shape_integer(-1, 0..8, [:level], "shape") }
    assert_raise(ArgumentError.new("Invalid shape level: 1.0 (expected an Integer from 1 to 16)")) { helpers.shape_integer(1.0, 1..16, [:level], "shape") }
    assert_raise(ArgumentError.new("Invalid shape level: \"1\" (expected an Integer from 0 to 8)")) { helpers.shape_integer("1", 0..8, [:level], "shape") }
    assert_raise(ArgumentError.new("Invalid shape level: nil (expected an Integer from 0 to 8)")) { helpers.shape_integer(nil, 0..8, [:level], "shape") }
  end

  test "shape_spacing gives the spacing of a paragraph in points or in percent" do
    assert_equal({}, helpers.shape_spacing({}, [:spacing], "shape"))
    assert_equal({ line: 1200, before_pct: 50_000, after: 0 }, helpers.shape_spacing({ line: 12, before_percent: 50, after: 0 }, [:spacing], "shape"))
    assert_equal({ line_pct: 13_200_000, before: 158_400, after_pct: 0 }, helpers.shape_spacing({ line_percent: 13_200, before: 1584, after_percent: 0 }, [:spacing], "shape"))
    %i[line before after].each do |key|
      assert_raise(ArgumentError.new("chart paragraph: { spacing: } takes #{key}: or #{key}_percent:, not both")) do
        helpers.shape_spacing({ key => 1, "#{key}_percent": 100 }, %i[paragraph spacing], "chart")
      end
      assert_raise(ArgumentError.new("Invalid shape spacing: { #{key}: }: 1585 (expected a number from 0 to 1584, in points)")) { helpers.shape_spacing({ key => 1585 }, [:spacing], "shape") }
      assert_raise(ArgumentError.new("Invalid shape spacing: { #{key}_percent: }: 13201 (expected a number from 0 to 13200, in percent)")) do
        helpers.shape_spacing({ "#{key}_percent": 13_201 }, [:spacing], "shape")
      end
    end
    assert_raise(ArgumentError.new("unknown keyword: :line_pct for chart paragraph: { spacing: }; use :line_percent")) { helpers.shape_spacing({ line_pct: 1 }, %i[paragraph spacing], "chart") }
    assert_raise(ArgumentError.new("Invalid chart paragraph: { spacing: } 5 (expected a Hash)")) { helpers.shape_spacing(5, %i[paragraph spacing], "chart") }
  end

  test "shape_bullet gives the bullet of a paragraph and checks that its keys agree with its type" do
    assert_equal({ type: "none" }, helpers.shape_bullet({ type: :none }, [:bullet], "shape"))
    assert_equal(
      { type: "char", char: "*", color: "FF0000", size_pts: 1200, font: "Arial" },
      helpers.shape_bullet({ type: :character, character: "*", color: :red, size: 12, font_name: "Arial" }, [:bullet], "shape")
    )
    assert_equal(
      { type: "auto", auto_type: "arabicPeriod", start_at: 32_767, size_pct: 400_000, color: { scheme: "accent1" } },
      helpers.shape_bullet({ type: :auto_number, auto_type: :arabic_period, start_at: 32_767, size_percent: 400, color: { scheme: :accent1 } }, [:bullet], "shape")
    )
    assert_equal({ type: "auto", auto_type: "alphaLcParenR", size_pct: 25_000 }, helpers.shape_bullet({ type: :auto_number, auto_type: :alpha_lowercase_parenthesis_right, size_percent: 25 }, [:bullet], "shape"))
    assert_equal({ type: "none", size_pts: 100, font: "Arial" }, helpers.shape_bullet({ type: :none, size: 1, font_name: "Arial" }, [:bullet], "shape"))
    label = "chart paragraph: { bullet: }"
    {
      { character: "*" } => "Missing chart paragraph: { bullet: { type: } }",
      { type: :character } => "#{label} takes character: with type: :character, and only with it",
      { type: :none, character: "*" } => "#{label} takes character: with type: :character, and only with it",
      { type: :auto_number, auto_type: :arabic_period, character: "*" } => "#{label} takes character: with type: :character, and only with it",
      { type: :auto_number } => "#{label} takes auto_type: with type: :auto_number, and only with it",
      { type: :none, auto_type: :arabic_period } => "#{label} takes auto_type: with type: :auto_number, and only with it",
      { type: :character, character: "*", auto_type: :arabic_period } => "#{label} takes auto_type: with type: :auto_number, and only with it",
      { type: :none, start_at: 1 } => "#{label} takes start_at: with type: :auto_number only",
      { type: :character, character: "*", start_at: 1 } => "#{label} takes start_at: with type: :auto_number only",
      { type: :none, size: 12, size_percent: 100 } => "#{label} takes size: or size_percent:, not both",
      { type: :none, size_percent: 24 } => "Invalid chart paragraph: { bullet: { size_percent: } }: 24 (expected a number from 25 to 400, in percent)",
      { type: :none, size_percent: 401 } => "Invalid chart paragraph: { bullet: { size_percent: } }: 401 (expected a number from 25 to 400, in percent)",
      { type: :none, size: 4001 } => "Invalid chart paragraph: { bullet: { size: } }: 4001 (expected a number from 1 to 4000, in points)",
      { type: :none, size: 0.5 } => "Invalid chart paragraph: { bullet: { size: } }: 0.5 (expected a number from 1 to 4000, in points)",
      { type: :auto_number, auto_type: :arabic_period, start_at: 0 } => "Invalid chart paragraph: { bullet: { start_at: } }: 0 (expected an Integer from 1 to 32767)",
      { type: :auto_number, auto_type: :arabic_period, start_at: 32_768 } => "Invalid chart paragraph: { bullet: { start_at: } }: 32768 (expected an Integer from 1 to 32767)",
      { type: :character, character: 1 } => "Invalid chart paragraph: { bullet: { character: } }: 1 (expected a String)",
      { type: :none, font_name: 1 } => "Invalid chart paragraph: { bullet: { font_name: } }: 1 (expected a String)",
      { type: :none, char: "*" } => "unknown keyword: :char for #{label}; use :character",
      { type: :none, color: { rgb: "FF0000", alpha: 1 } } => "chart paragraph: { bullet: { color: } } takes alpha: and transforms: with scheme: only; with rgb: they are not available for chart yet",
      5 => "Invalid #{label} 5 (expected a Hash)"
    }.each { |given, message| assert_raise(ArgumentError.new(message), given.inspect) { helpers.shape_bullet(given, %i[paragraph bullet], "chart") } }
    assert_match(/\AInvalid shape bullet: \{ type: \}: "char" /, assert_raise(ArgumentError) { helpers.shape_bullet({ type: "char", character: "*" }, [:bullet], "shape") }.message)
    assert_match(/\AInvalid shape bullet: \{ auto_type: \}: "arabicPeriod" /, assert_raise(ArgumentError) { helpers.shape_bullet({ type: :auto_number, auto_type: "arabicPeriod" }, [:bullet], "shape") }.message)
  end

  test "held_shape_keywords stores paragraph_properties: as the text keywords of the paragraph" do
    paragraph = {
      alignment: :center, font_alignment: :baseline, default_tab_size: 72, margin_left: 27, margin_right: 0, indent: -27, rtl: false, east_asian_line_break: true,
      latin_line_break: false, hanging_punctuation: true, level: 8, spacing: { line_percent: 150, before: 6 },
      tab_stops: [{ position: 72, alignment: :decimal }, { position: -1 }], bullet: { type: :character, character: "*" }, default_font: { bold: true, size: 12 }
    }
    held = {
      text_align: "ctr", text_font_align: "base", text_def_tab_sz: 914_400, text_indent: { left: 342_900, right: 0, indent: -342_900 }, text_rtl: 0, text_ea_ln_brk: true,
      text_latin_ln_brk: 0, text_hanging_punct: true, text_level: 8, text_spacing: { line_pct: 150_000, before: 600 },
      text_tab_stops: [{ pos: 914_400, align: "dec" }, { pos: -12_700 }], text_bullet: { type: "char", char: "*" }, text_def_rpr: { bold: true, size: 1200 }
    }
    assert_equal({ text: "x", **held }, helpers.held_shape_keywords({ text: "x", paragraph_properties: paragraph }, "shape"))
    assert_equal({}, helpers.held_shape_keywords({ paragraph_properties: {} }, "shape"))
    assert_equal({ text_indent: { indent: 4032 * 12_700 } }, helpers.shape_keyword(:paragraph_properties, { indent: 4032 }, "shape"))
    assert_equal({ text_indent: { left: 4032 * 12_700, right: 12_700 } }, helpers.shape_keyword(:paragraph_properties, { margin_left: 4032, margin_right: 1 }, "shape"))
    assert_equal({ text_def_tab_sz: 169_093 * 12_700, text_tab_stops: [] }, helpers.shape_keyword(:paragraph_properties, { default_tab_size: 169_093, tab_stops: [] }, "shape"))
    assert_equal("", helpers.shape_text({ paragraph_properties: {} }))
    {
      { margin_left: -1 } => "Invalid shape paragraph_properties: { margin_left: }: -1 (expected a number from 0 to 4032, in points)",
      { margin_right: 4033 } => "Invalid shape paragraph_properties: { margin_right: }: 4033 (expected a number from 0 to 4032, in points)",
      { indent: -4033 } => "Invalid shape paragraph_properties: { indent: }: -4033 (expected a number from -4032 to 4032, in points)",
      { indent: 4033 } => "Invalid shape paragraph_properties: { indent: }: 4033 (expected a number from -4032 to 4032, in points)",
      { default_tab_size: 914_400 } => "Invalid shape paragraph_properties: { default_tab_size: }: 914400 (expected a number from -169093 to 169093, in points)",
      { default_tab_size: -169_094 } => "Invalid shape paragraph_properties: { default_tab_size: }: -169094 (expected a number from -169093 to 169093, in points)",
      { level: 9 } => "Invalid shape paragraph_properties: { level: }: 9 (expected an Integer from 0 to 8)",
      { rtl: 1 } => "Invalid shape paragraph_properties: { rtl: }: 1 (expected true or false)",
      { left: 1 } => "unknown keyword: :left for shape paragraph_properties:; use :margin_left",
      { align: :left } => "unknown keyword: :align for shape paragraph_properties:; use :alignment",
      { def_rpr: {} } => "unknown keyword: :def_rpr for shape paragraph_properties:; use :default_font",
      { spacing: { line: 1, line_percent: 1 } } => "shape paragraph_properties: { spacing: } takes line: or line_percent:, not both",
      { tab_stops: [{ alignment: :left }] } => "Missing shape paragraph_properties: { tab_stops: [{ position: }] }",
      { tab_stops: [{ position: 1, alignment: :middle }] } => nil,
      { tab_stops: { position: 1 } } => "Invalid shape paragraph_properties: { tab_stops: }: {position: 1} (expected an Array of Hashes)",
      { bullet: {} } => "Missing shape paragraph_properties: { bullet: { type: } }",
      { default_font: { size: 1200 } } => "Invalid shape paragraph_properties: { default_font: { size: } }: 1200 (expected a number from 1 to 409, in points)",
      "x" => "Invalid shape paragraph_properties: \"x\" (expected a Hash)"
    }.each do |given, message|
      error = assert_raise(ArgumentError, given.inspect) { helpers.held_shape_keywords({ paragraph_properties: given }, "shape") }
      message ? assert_equal(message, error.message) : assert_match(/\AInvalid shape paragraph_properties: \{ tab_stops: \[\{ alignment: \}\] \}: :middle /, error.message)
    end
    assert_match(/\AInvalid shape paragraph_properties: \{ alignment: \}: "ctr" /, assert_raise(ArgumentError) { helpers.held_shape_keywords({ paragraph_properties: { alignment: "ctr" } }, "shape") }.message)
    assert_match(/\AInvalid shape paragraph_properties: \{ font_alignment: \}: :middle /, assert_raise(ArgumentError) { helpers.held_shape_keywords({ paragraph_properties: { font_alignment: :middle } }, "shape") }.message)
  end

  test "shape_autofit gives the autofit of a text body as a token or as a Hash with its numbers" do
    assert_equal("none", helpers.shape_autofit(:none, [:autofit], "shape"))
    assert_equal("normal", helpers.shape_autofit(:normal, [:autofit], "shape"))
    assert_equal("shape", helpers.shape_autofit(:shape, [:autofit], "shape"))
    # A type alone is held as a loaded shape holds it, whichever form gave it.
    assert_equal("shape", helpers.shape_autofit({ type: :shape }, [:autofit], "shape"))
    assert_equal("shape", helpers.shape_autofit(Class.new(Hash)[type: :shape], [:autofit], "shape"))
    assert_equal("none", helpers.shape_autofit({ type: :none, font_scale: nil }, [:autofit], "shape"))
    assert_equal("normal", helpers.shape_autofit({ type: :normal }, [:autofit], "shape"))
    assert_equal({ type: "normal", font_scale: 90_000 }, helpers.shape_autofit({ type: :normal, font_scale: 90 }, [:autofit], "shape"))
    assert_equal({ type: "normal", font_scale: 1000, ln_spc_reduction: 13_200_000 }, helpers.shape_autofit({ type: :normal, font_scale: 1, line_spacing_reduction: 13_200 }, [:autofit], "shape"))
    assert_equal({ type: "normal", font_scale: 100_000, ln_spc_reduction: 0 }, helpers.shape_autofit({ type: :normal, font_scale: 100, line_spacing_reduction: 0 }, [:autofit], "shape"))
    message = "chart text_body: { autofit: } takes font_scale: and line_spacing_reduction: with type: :normal only"
    [{ type: :shape, font_scale: 90 }, { type: :none, line_spacing_reduction: 10 }, { type: :none, font_scale: 90, line_spacing_reduction: 10 }].each do |given|
      assert_raise(ArgumentError.new(message), given.inspect) { helpers.shape_autofit(given, %i[text_body autofit], "chart") }
    end
    {
      { font_scale: 90 } => "Missing chart text_body: { autofit: { type: } }",
      {} => "Missing chart text_body: { autofit: { type: } }",
      { type: :normal, font_scale: 0.5 } => "Invalid chart text_body: { autofit: { font_scale: } }: 0.5 (expected a number from 1 to 100, in percent)",
      { type: :normal, font_scale: 101 } => "Invalid chart text_body: { autofit: { font_scale: } }: 101 (expected a number from 1 to 100, in percent)",
      { type: :normal, line_spacing_reduction: -1 } => "Invalid chart text_body: { autofit: { line_spacing_reduction: } }: -1 (expected a number from 0 to 13200, in percent)",
      { type: :normal, ln_spc_reduction: 1 } => "unknown keyword: :ln_spc_reduction for chart text_body: { autofit: }; use :line_spacing_reduction",
      "shape" => "Invalid chart text_body: { autofit: }: \"shape\" (expected a canonical Symbol such as :none, :normal, :shape); did you mean :shape?",
      true => "Invalid chart text_body: { autofit: }: true (expected a canonical Symbol such as :none, :normal, :shape)"
    }.each { |given, text| assert_raise(ArgumentError.new(text), given.inspect) { helpers.shape_autofit(given, %i[text_body autofit], "chart") } }
  end

  test "held_shape_keywords stores text_body: as the text keywords of the body" do
    body = {
      rotation: -90, wrap: :none, anchor: :center, anchor_center: true, vertical_overflow: :ellipsis, horizontal_overflow: :clip, spacing_first_last_paragraph: false,
      column_count: 16, column_spacing: 18, rtl_columns: false, from_word_art: true, upright: false, compatible_line_spacing: true, force_anti_alias: false,
      vertical: :east_asian_vertical, insets: { left: 7.2, top: 3.6, right: -1, bottom: 0 }, warp: { preset: :text_arch_up }, autofit: { type: :normal, font_scale: 90 }
    }
    held = {
      text_rot: -5_400_000, text_wrap: "none", text_anchor: "ctr", text_anchor_ctr: true, text_vert_overflow: "ellipsis", text_horz_overflow: "clip", text_spc_first_last_para: 0,
      text_num_col: 16, text_spc_col: 228_600, text_rtl_col: 0, text_from_word_art: true, text_upright: 0, text_compat_ln_spc: true, text_force_aa: 0,
      text_vertical: "eaVert", text_insets: { left: 91_440, top: 45_720, right: -12_700, bottom: 0 }, text_warp: { preset: "textArchUp" }, autofit: { type: "normal", font_scale: 90_000 }
    }
    assert_equal({ text: "x", **held }, helpers.held_shape_keywords({ text: "x", text_body: body }, "shape"))
    assert_equal({ autofit: "shape", text_num_col: 1, text_spc_col: 0 }, helpers.held_shape_keywords({ text_body: { autofit: :shape, column_count: 1, column_spacing: 0 } }, "shape"))
    assert_equal({ text_spc_col: 169_093 * 12_700, text_rot: 21_600_000, text_insets: {} }, helpers.held_shape_keywords({ text_body: { column_spacing: 169_093, rotation: 360, insets: {} } }, "shape"))
    assert_equal({}, helpers.held_shape_keywords({ text_body: {} }, "shape"))
    assert_equal("", helpers.shape_text({ text_body: {} }))
    {
      { column_count: 0 } => "Invalid shape text_body: { column_count: }: 0 (expected an Integer from 1 to 16)",
      { column_count: 17 } => "Invalid shape text_body: { column_count: }: 17 (expected an Integer from 1 to 16)",
      { column_spacing: -1 } => "Invalid shape text_body: { column_spacing: }: -1 (expected a number from 0 to 169093, in points)",
      { column_spacing: 228_600 } => "Invalid shape text_body: { column_spacing: }: 228600 (expected a number from 0 to 169093, in points)",
      { rotation: "abc" } => "Invalid shape text_body: { rotation: }: \"abc\" (expected a number from -35791.394 to 35791.394, in degrees)",
      { rotation: 5_400_000 } => "Invalid shape text_body: { rotation: }: 5400000 (expected a number from -35791.394 to 35791.394, in degrees)",
      { upright: 1 } => "Invalid shape text_body: { upright: }: 1 (expected true or false)",
      { warp: {} } => "Missing shape text_body: { warp: { preset: } }",
      { insets: { left: 169_094 } } => "Invalid shape text_body: { insets: { left: } }: 169094 (expected a number from -169093 to 169093, in points)",
      { insets: { start: 1 } } => "unknown keyword: :start for shape text_body: { insets: }",
      { insets: 5 } => "Invalid shape text_body: { insets: } 5 (expected a Hash)",
      { text_wrap: :none } => "unknown keyword: :text_wrap for shape text_body:; use :wrap",
      { text_num_col: 1 } => "unknown keyword: :text_num_col for shape text_body:; use :column_count",
      { autofit: { type: :shape, font_scale: 90 } } => "shape text_body: { autofit: } takes font_scale: and line_spacing_reduction: with type: :normal only",
      [] => "Invalid shape text_body: [] (expected a Hash)"
    }.each { |given, message| assert_raise(ArgumentError.new(message), given.inspect) { helpers.held_shape_keywords({ text_body: given }, "shape") } }
    { wrap: "none", anchor: :middle, vertical_overflow: :hidden, horizontal_overflow: :ellipsis, vertical: "eaVert" }.each do |key, value|
      error = assert_raise(ArgumentError) { helpers.held_shape_keywords({ text_body: { key => value } }, "shape") }
      assert_match(/\AInvalid shape text_body: \{ #{key}: \}: #{Regexp.escape(value.inspect)} \(expected a canonical Symbol such as /, error.message)
    end
    assert_match(/\AInvalid shape text_body: \{ warp: \{ preset: \} \}: "textArchUp" /, assert_raise(ArgumentError) { helpers.held_shape_keywords({ text_body: { warp: { preset: "textArchUp" } } }, "shape") }.message)
  end

  test "shape_paragraphs gives the paragraphs of a shape with the keys of each paragraph beside its text" do
    paragraphs = [
      { text: "Title", font: { bold: true, size: 14 }, paragraph_properties: { alignment: :center, margin_left: 18, spacing: { after: 6 } }, end_paragraph_font: { size: 14 } },
      { runs: [{ text: "plain " }, { text: "red", font: { color: :red } }], paragraph_properties: { bullet: { type: :none }, rtl: false } }, { text: "" }, {}
    ]
    held = [
      { text: "Title", font: { bold: true, size: 1400 }, align: "ctr", indent: { left: 228_600 }, spacing: { after: 600 }, end_para_rpr: { size: 1400 } },
      { runs: [{ text: "plain " }, { text: "red", font: { color: "FF0000" } }], bullet: { type: "none" }, rtl: 0 }, { text: "" }, {}
    ]
    assert_equal(held, helpers.shape_paragraphs(paragraphs, [:paragraphs], "shape"))
    assert_equal([{ runs: [] }], helpers.shape_paragraphs([{ runs: [] }], [:paragraphs], "shape"))
    assert_equal([{ font: {} }], helpers.shape_paragraphs([{ font: {}, paragraph_properties: {} }], [:paragraphs], "shape"))
    {
      [{ text: "a" }, { text: "a", runs: [{ text: "b" }] }] => "chart paragraphs: takes runs:, or text: and font:, in a paragraph, not both",
      [{ font: {}, runs: [{ text: "b" }] }] => "chart paragraphs: takes runs:, or text: and font:, in a paragraph, not both",
      [{ runs: [{ font: {} }] }] => "Missing chart paragraphs: [{ runs: [{ text: }] }]",
      [{ runs: ["a"] }] => "Invalid chart paragraphs: [{ runs: }] \"a\" (expected a Hash)",
      [{ runs: "a" }] => "Invalid chart paragraphs: [{ runs: }]: \"a\" (expected an Array of Hashes)",
      [{ runs: [{ text: 1 }] }] => "Invalid chart paragraphs: [{ runs: [{ text: }] }]: 1 (expected a String)",
      [{ runs: [{ text: "a", font: { size: 1400 } }] }] => "Invalid chart paragraphs: [{ runs: [{ font: { size: } }] }]: 1400 (expected a number from 1 to 409, in points)",
      ["a"] => "Invalid chart paragraphs: \"a\" (expected a Hash)",
      "a" => "Invalid chart paragraphs: \"a\" (expected an Array of Hashes)",
      [{ text: 5 }] => "Invalid chart paragraphs: [{ text: }]: 5 (expected a String)",
      [{ align: "l" }] => "unknown keyword: :align for chart paragraphs:",
      [{ end_para_rpr: {} }] => "unknown keyword: :end_para_rpr for chart paragraphs:; use :end_paragraph_font",
      [{ paragraph_properties: { level: 9 } }] => "Invalid chart paragraphs: [{ paragraph_properties: { level: } }]: 9 (expected an Integer from 0 to 8)",
      [{ font: { bold: 1 } }] => "Invalid chart paragraphs: [{ font: { bold: } }]: 1 (expected true or false)",
      [{ end_paragraph_font: { kern: 1 } }] => "unknown keyword: :kern for chart paragraphs: [{ end_paragraph_font: }]; use :kerning"
    }.each { |given, message| assert_raise(ArgumentError.new(message), given.inspect) { helpers.shape_paragraphs(given, [:paragraphs], "chart") } }
  end

  test "check_shape_paragraphs raises for a keyword of the one paragraph beside paragraphs:" do
    assert_nil(helpers.check_shape_paragraphs({ text: "x", font: {}, paragraph_properties: {}, end_paragraph_font: {} }, "shape"))
    assert_nil(helpers.check_shape_paragraphs({ paragraphs: nil, text: "x", font: {} }, "shape"))
    assert_nil(helpers.check_shape_paragraphs({ paragraphs: [], text: nil, font: nil, paragraph_properties: nil, end_paragraph_font: nil, text_body: {}, title: "t" }, "shape"))
    { text: "", font: {}, paragraph_properties: {}, end_paragraph_font: {} }.each do |key, value|
      assert_raise(ArgumentError.new("chart takes :paragraphs or #{key.inspect}, not both")) { helpers.check_shape_paragraphs({ paragraphs: [], key => value }, "chart") }
    end
    assert_raise(ArgumentError.new("shape takes :paragraphs or :text, not both")) { helpers.check_shape_paragraphs({ paragraphs: false, end_paragraph_font: {}, text: false }, "shape") }
  end

  test "held_shape_keywords stores paragraphs: as text_paragraphs" do
    assert_equal(
      { text: nil, text_paragraphs: [{ text: "a", align: "r" }, { runs: [{ text: "b" }] }] },
      helpers.held_shape_keywords({ text: nil, paragraphs: [{ text: "a", paragraph_properties: { alignment: :right } }, { runs: [{ text: "b" }] }] }, "shape")
    )
    assert_equal({ text_paragraphs: [{}], text_wrap: "none" }, helpers.held_shape_keywords({ paragraphs: [{}], text_body: { wrap: :none } }, "shape"))
    assert_nil(helpers.shape_text({ text: nil, paragraphs: [{}], text_body: {} }))
    assert_equal({}, helpers.held_shape_keywords({ paragraphs: nil }, "shape"))
    assert_equal([{}, { text: "x" }, ""], [helpers.held_shape_keywords({ paragraphs: [] }, "shape"), helpers.held_shape_keywords({ text: "x", paragraphs: [] }, "shape"), helpers.shape_text({ paragraphs: [], font: {} })])
    assert_raise(ArgumentError.new("shape takes :paragraphs or :text, not both")) { helpers.held_shape_keywords({ text: "x", paragraphs: [{}] }, "shape") }
    assert_raise(ArgumentError.new("Elements::Shape takes :paragraphs or :font, not both")) { helpers.held_shape_keywords({ font: {}, paragraphs: [{}] }, "Elements::Shape") }
  end

  test "shape_string gives a String and raises for anything else" do
    assert_equal("Arial", helpers.shape_string("Arial", [:name], "shape"))
    name = Class.new(String).new("Arial")
    assert_same(name, helpers.shape_string(name, [:name], "shape"))
    assert_raise(ArgumentError.new("Invalid chart font: { name: }: :arial (expected a String)")) { helpers.shape_string(:arial, %i[font name], "chart") }
    assert_raise(ArgumentError.new("Invalid shape name: nil (expected a String)")) { helpers.shape_string(nil, [:name], "shape") }
  end

  test "shape_held_color gives a color of the text as a shape holds it" do
    assert_equal("FF0000", helpers.shape_held_color(:red, [:color], "shape"))
    assert_equal({ scheme: "accent1", transforms: [{ type: "alpha", val: 50_000 }] }, helpers.shape_held_color({ scheme: :accent1, alpha: 50 }, [:color], "shape"))
    assert_raise(ArgumentError.new("chart font: { color: } takes alpha: and transforms: with scheme: only; with rgb: they are not available for chart yet")) do
      helpers.shape_held_color({ rgb: "FF0000", alpha: 50 }, %i[font color], "chart")
    end
    assert_raise(ArgumentError.new("Invalid chart font: { color: }: \"nope\" (expected a 6-digit RGB String, \"#RGB\", a named color Symbol, or an opaque Elements::Color)")) do
      helpers.shape_held_color("nope", %i[font color], "chart")
    end
  end

  test "shape_font_line gives the line of a font as the keys the font of a shape holds" do
    assert_equal({}, helpers.shape_font_line({}, %i[font line], "shape"))
    assert_equal(
      { line_width: 9525, line_dash: "sysDash", line_cap: "rnd", line_join: "miter", line_miter_limit: 800_000, line_color: { scheme: "accent1", transforms: [{ type: "alpha", val: 50_000 }] } },
      helpers.shape_font_line({ color: { scheme: :accent1, alpha: 50 }, width: 0.75, dash: :system_dash, cap: :round, join: :miter, miter_limit: 800 }, %i[font line], "shape")
    )
    assert_equal({ line_color: "FF0000" }, helpers.shape_font_line({ color: :red }, %i[font line], "shape"))
    assert_equal({ line_width: 12_700 }, helpers.shape_font_line(Xlsxrb::Elements::DrawingLine.new(width: 1), %i[font line], "shape"))
    {
      { compound: :double } => "chart font: { line: { compound: } }", { none: true } => "chart font: { line: { none: } }", { alignment: :inset, width: 1 } => "chart font: { line: { alignment: } }",
      { custom_dash: [{ dash: 1, space: 1 }] } => "chart font: { line: { custom_dash: } }", { head_end: {} } => "chart font: { line: { head_end: } }", { color: :red, tail_end: {} } => "chart font: { line: { tail_end: } }"
    }.each do |line, label|
      message = "#{label} is not available for the font of a shape yet; its line takes color:, width:, dash:, cap:, join:, and miter_limit:"
      assert_raise(ArgumentError.new(message), line.inspect) { helpers.shape_font_line(line, %i[font line], "chart") }
    end
    assert_raise(ArgumentError.new("Invalid chart font: { line: { width: } }: 12700 (expected a number from 0 to 1584, in points)")) { helpers.shape_font_line({ width: 12_700 }, %i[font line], "chart") }
    assert_raise(ArgumentError.new("chart font: { line: { color: } } takes alpha: and transforms: with scheme: only; with rgb: they are not available for chart yet")) do
      helpers.shape_font_line({ color: { rgb: "FF0000", alpha: 50 } }, %i[font line], "chart")
    end
  end

  test "shape_text gives a shape that takes a nested keyword of its text an empty text" do
    assert_nil(helpers.shape_text({ title: "t" }))
    assert_nil(helpers.shape_text({ font: nil, end_paragraph_font: nil }))
    assert_nil(helpers.shape_text({ font: false }))
    assert_equal("", helpers.shape_text({ font: {} }))
    assert_equal("", helpers.shape_text({ end_paragraph_font: {}, text: nil, paragraphs: nil }))
    assert_equal("x", helpers.shape_text({ font: {}, text: "x" }))
    assert_equal("x", helpers.shape_text({ text: "x" }))
  end

  test "checked_shape gives every keyword it is given in the form that a file gives" do
    red = drawing_color(rgb: "FF0000")
    assert_equal({}, helpers.checked_shape({}, "shape"))
    given = { title: "t", name: nil, line: { color: :red, width: 1 }, fill: {}, text_link: "=A1", font: { bold: true }, effects: nil, paragraphs: nil, adjust_values: [] }
    held = helpers.checked_shape(given, "shape")
    assert_equal(given.keys, held.keys)
    assert_equal(
      { title: "t", line: Xlsxrb::Elements::DrawingLine.new(color: red, width: 1), text_link: "A1", font: { bold: true } }, held.compact
    )
    assert_raise(ArgumentError.new("Invalid Elements::Shape line: 1 (expected a Hash)")) { helpers.checked_shape({ line: 1 }, "Elements::Shape") }
  end

  test "given_shape gives the attributes of the shape that a builder makes" do
    assert_equal({ text: nil, title: "t" }, helpers.given_shape({ text: nil, title: "t" }, "shape"))
    assert_equal({ text: "x", font: { bold: true } }, helpers.given_shape({ text: "x", font: { bold: true } }, "shape"))
    assert_equal({ text: "", font: { bold: true } }, helpers.given_shape({ text: nil, font: { bold: true } }, "shape"))
    assert_equal({ text: nil, paragraphs: [{ text: "a" }] }, helpers.given_shape({ paragraphs: [{ text: "a" }] }, "shape"))
    # What is off or empty is not written, so a shape does not hold it.
    off = { hidden: false, published: false, macro: "", text_link: "", adjust_values: [] }
    assert_equal({ locks_text: false }, helpers.given_shape({ **off, locks_text: false }, "shape").compact)
    assert_equal({ hidden: true, macro: "M" }, helpers.given_shape({ hidden: true, macro: "M" }, "shape").compact)
    assert_raise(ArgumentError.new("Invalid shape line: 1 (expected a Hash)")) { helpers.given_shape({ line: 1 }, "shape") }
    [-1, 4_294_967_296, "5", 1.5].each { |id| assert_raise(ArgumentError, id.inspect) { helpers.given_shape({ id: id }, "shape") } }
  end

  test "shape_ids keeps the numbers that are given once and fills in the first free ones" do
    assert_equal([], helpers.shape_ids([], 3))
    assert_equal([2, 3], helpers.shape_ids([nil, nil], 0))
    assert_equal([4, 5], helpers.shape_ids([nil, nil], 2))
    # The other objects take the first free numbers.
    assert_equal([2, 3, 6], helpers.shape_ids([2, 3, nil], 2))
    assert_equal([5, 3, 4, 2, 6], helpers.shape_ids([5, nil, nil, 2, 5], 0))
    assert_equal([0, 1, 2], helpers.shape_ids([0, 1, nil], 0))
  end

  test "ooxml_shape gives the attributes of a shape in the units and tokens of DrawingML" do
    elements = Xlsxrb::Elements
    color = { scheme: :accent1, alpha: 40, transforms: [{ type: :tint, value: 10 }, { type: :gray }] }
    held_color = { scheme: "accent1", transforms: [{ type: "alpha", val: 40_000 }, { type: "tint", val: 10_000 }, { type: "gray" }] }
    apart = [{ scheme: "accent1" }, 40_000, [{ type: "tint", val: 10_000 }, { type: "gray" }]]
    assert_equal({}, helpers.ooxml_shape({}))
    line = { color: color, width: 1.5, dash: :system_dash, custom_dash: [{ dash: 300, space: 100 }], cap: :round, head_end: { type: :triangle, width: :small } }
    assert_equal(
      { title: "t", line_color: apart[0], line_alpha: apart[1], line_color_transforms: apart[2], line_width: 19_050, line_dash: "sysDash",
        line_custom_dash: [{ d: 300_000, sp: 100_000 }], line_cap: "rnd", head_end: { type: "triangle", w: "sm" },
        fill_color: apart[0], fill_alpha: apart[1], fill_color_transforms: apart[2], adjust_values: [{ name: "adj", fmla: "val 1" }], textlink: "A1", f_locks_text: 0, no_grp: true },
      helpers.ooxml_shape({ title: "t", name: nil, line: elements::DrawingLine.new(**line), fill: elements::DrawingFill.new(color: color),
                            adjust_values: [{ name: "adj", formula: "val 1" }], text_link: "A1", locks_text: false, no_group: true })
    )
    assert_equal({ no_line: true, no_fill: true }, helpers.ooxml_shape({ line: elements::DrawingLine.new(none: true), fill: elements::DrawingFill.new(none: true) }))
    assert_equal({ line_width: 0 }, helpers.ooxml_shape({ line: elements::DrawingLine.new(width: 0) }))
    gradient = { stops: [{ position: 0, color: "FF0000" }, { position: 100, color: color }], angle: 90, scaled: true, tile_rect: { left: 10 } }
    assert_equal(
      { gradient_fill: { stops: [{ pos: 0, color: "FF0000" }, { pos: 100_000, color: held_color }], angle: 5_400_000, scaled: true, tile_rect: { l: 10_000 } } },
      helpers.ooxml_shape({ fill: elements::DrawingFill.new(gradient: gradient) })
    )
    assert_equal({ pattern_fill: { preset: "pct5", foreground_color: "FF0000" } },
                 helpers.ooxml_shape({ fill: elements::DrawingFill.new(pattern: { preset: :percent5, foreground_color: "FF0000" }) }))
    # The text is written from its paragraphs.
    entry = elements::DrawingTextParagraph.new(text: "x", font: { size: 9, line: { color: "FF0000", width: 1 }, effects: { glow: { radius: 1, color: color } } }, paragraph_properties: { margin_left: 1, level: 2 })
    assert_equal(
      { text_wrap: "none", text_insets: { left: 12_700 },
        text_paragraphs: [{ text: "x", font: { size: 900, line_color: "FF0000", line_width: 12_700, glow: { rad: 12_700, color: { scheme: "accent1", transforms: apart[2] }, alpha: 40_000 } },
                            indent: { left: 12_700 }, level: 2 }] },
      helpers.ooxml_shape({ text: "x", font: entry.font, paragraph_properties: entry.paragraph_properties, paragraphs: [entry], text_body: elements::DrawingTextBody.new(wrap: :none, insets: { left: 1 }) })
    )
    # What a file held and is not known is written back.
    unknown = loaded_object(elements::DrawingLine, dash: :sys_dash)
    assert_raise(ArgumentError) { helpers.ooxml_shape({ line: unknown }) }
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    assert_equal({ line_dash: "futureDash", line_width: "wide" }, helpers.ooxml_shape({ line: loaded_object(elements::DrawingLine, dash: "futureDash", width: "wide") }))
  end

  test "ooxml_shape gives back what nested_shape has read" do
    held = helpers.held_shape_keywords(
      { title: "t", line: { color: { scheme: :accent1, alpha: 5 }, join: :miter, miter_limit: 800, tail_end: { length: :large } }, fill: { color: { rgb: "FF0000", alpha: 5 } },
        effects: { outer_shadow: { color: { rgb: "000000", alpha: 40 }, distance: 3 }, blur: {} },
        text_body: { autofit: { type: :normal, font_scale: 90 }, warp: { preset: :text_plain } },
        paragraphs: [{ text: "a", font: every_font_key, paragraph_properties: { bullet: { type: :character, character: "*", size: 9 }, spacing: { line: 12, after_percent: 5 } } }, { runs: [{ text: "b" }] }],
        text_link: "A1", locks_text: false, no_rotation: true }, "shape"
    )
    shape = Xlsxrb::Elements::Shape.from_ooxml(held)
    assert_equal(shape, Xlsxrb::Elements::Shape.from_ooxml(shape.to_ooxml))
    # A paragraph with one run is one with a text.
    assert_equal({ **held, text_paragraphs: [held[:text_paragraphs][0], { text: "b" }] }, shape.to_ooxml)
  end

  test "held_shape_keywords gives font: and end_paragraph_font: under the keys of the reader" do
    font = {
      bold: true, italic: false, size: 10.5, underline: :wavy_double, strike: :single_strike, baseline: -30, spacing: -1.5, kerning: 12, capitals: :small, language: "en-US",
      alternative_language: "ja-JP", no_proof: true, normalize_height: false, kumimoji: true, dirty: false, smart_tag_clean: false, error: true, bookmark: "b",
      color: { scheme: :accent1, alpha: 50 }, highlight: :yellow, name: "Arial", east_asian_font: "Meiryo", complex_script_font: "Tahoma", symbol_font: "Symbol",
      underline_line_follows_text: true, underline_fill_follows_text: false, line: { color: "FF0000", width: 0.75 }, effects: { glow: { radius: 2, color: :red }, blur: {} }
    }
    held = {
      bold: true, italic: 0, size: 1050, underline: "wavyDbl", strike: "sngStrike", baseline: -30_000, spacing: -150, kern: 1200, cap: "small", lang: "en-US",
      alt_lang: "ja-JP", no_proof: true, normalize_h: 0, kumimoji: true, dirty: 0, smt_clean: 0, err: true, bmk: "b",
      color: { scheme: "accent1", transforms: [{ type: "alpha", val: 50_000 }] }, highlight: "FFFF00", name: "Arial", ea_font: "Meiryo", cs_font: "Tahoma", sym_font: "Symbol",
      u_ln_tx: true, line_width: 9525, line_color: "FF0000", glow: { rad: 25_400, color: "FF0000" }, blur: {}
    }
    assert_equal({ text: "x", text_font: held, text_end_para_rpr: { size: 1200 } }, helpers.held_shape_keywords({ text: "x", font: font, end_paragraph_font: { size: 12 } }, "shape"))
    assert_equal({ text_font: {} }, helpers.held_shape_keywords({ font: {} }, "shape"))
    assert_equal({ text_end_para_rpr: { bold: true } }, helpers.held_shape_keywords({ end_paragraph_font: { bold: true } }, "shape"))
    assert_equal({ text_font: { bold: 0 } }, helpers.held_shape_keywords({ font: { bold: false } }, "shape"))
    assert_equal({}, helpers.held_shape_keywords({ font: nil, end_paragraph_font: nil }, "shape"))
    {
      { size: 1400 } => "Invalid shape font: { size: }: 1400 (expected a number from 1 to 409, in points)",
      { size: 0 } => "Invalid shape font: { size: }: 0 (expected a number from 1 to 409, in points)",
      { spacing: 4001 } => "Invalid shape font: { spacing: }: 4001 (expected a number from -4000 to 4000, in points)",
      { spacing: -4001 } => "Invalid shape font: { spacing: }: -4001 (expected a number from -4000 to 4000, in points)",
      { kerning: -1 } => "Invalid shape font: { kerning: }: -1 (expected a number from 0 to 4000, in points)",
      { kerning: 4001 } => "Invalid shape font: { kerning: }: 4001 (expected a number from 0 to 4000, in points)",
      { bold: 1 } => "Invalid shape font: { bold: }: 1 (expected true or false)",
      { underline_fill_follows_text: "yes" } => "Invalid shape font: { underline_fill_follows_text: }: \"yes\" (expected true or false)",
      { name: 1 } => "Invalid shape font: { name: }: 1 (expected a String)",
      { kern: 1 } => "unknown keyword: :kern for shape font:; use :kerning",
      { ea_font: "x" } => "unknown keyword: :ea_font for shape font:; use :east_asian_font",
      { line_color: "FF0000" } => "unknown keyword: :line_color for shape font:",
      { glow: {} } => "unknown keyword: :glow for shape font:",
      { highlight: { rgb: "FF0000", alpha: 50 } } => "shape font: { highlight: } takes alpha: and transforms: with scheme: only; with rgb: they are not available for shape yet",
      { line: { compound: :double } } => "shape font: { line: { compound: } } is not available for the font of a shape yet; its line takes color:, width:, dash:, cap:, join:, and miter_limit:",
      { effects: { glow: {} } } => "Missing shape font: { effects: { glow: { color: } } }",
      5 => "Invalid shape font: 5 (expected a Hash)"
    }.each { |given, message| assert_raise(ArgumentError.new(message), given.inspect) { helpers.held_shape_keywords({ font: given }, "shape") } }
    assert_raise(ArgumentError.new("Invalid shape end_paragraph_font: { size: }: 1400 (expected a number from 1 to 409, in points)")) { helpers.held_shape_keywords({ end_paragraph_font: { size: 1400 } }, "shape") }
    assert_match(/\AInvalid shape font: \{ underline: \}: true \(expected a canonical Symbol such as :none, /, assert_raise(ArgumentError) { helpers.held_shape_keywords({ font: { underline: true } }, "shape") }.message)
    assert_match(/\AInvalid shape font: \{ capitals: \}: "small" /, assert_raise(ArgumentError) { helpers.held_shape_keywords({ font: { capitals: "small" } }, "shape") }.message)
    assert_match(/\AInvalid shape font: \{ strike: \}: :single /, assert_raise(ArgumentError) { helpers.held_shape_keywords({ font: { strike: :single } }, "shape") }.message)
  end

  test "held_shape_keywords stores effects: as the six keywords of the effects" do
    effects = {
      outer_shadow: { blur_radius: 4, distance: 3, direction: -45, alignment: :top_left, rotate_with_shape: false, color: { rgb: "000000", alpha: 40 } },
      inner_shadow: { blur_radius: 1, distance: 2, direction: 360, color: { scheme: :accent1 } },
      glow: { radius: 5, color: "FFC000" }, soft_edge: { radius: 2 },
      reflection: { blur_radius: 0.5, start_alpha: 50, end_alpha: 0, distance: 1, direction: 90, fade_direction: -90, scale_x: 100, scale_y: -100, skew_x: -10, skew_y: 89.9999,
                    alignment: :bottom, rotate_with_shape: true },
      blur: { radius: 1, grow: false }
    }
    held = {
      outer_shadow: { blur_rad: 50_800, dist: 38_100, dir: 18_900_000, algn: "tl", rot_with_shape: false, color: "000000", alpha: 40_000 },
      inner_shadow: { blur_rad: 12_700, dist: 25_400, dir: 0, color: { scheme: "accent1" } },
      glow: { rad: 63_500, color: "FFC000" }, soft_edge: { rad: 25_400 },
      reflection: { blur_rad: 6350, st_a: 50_000, end_a: 0, dist: 12_700, dir: 5_400_000, fade_dir: 16_200_000, sx: 100_000, sy: -100_000, kx: -600_000, ky: 5_399_994,
                    algn: "b", rot_with_shape: true },
      blur: { rad: 12_700, grow: false }
    }
    assert_equal({ title: "t", **held }, helpers.held_shape_keywords({ title: "t", effects: effects }, "shape"))
    assert_equal({}, helpers.held_shape_keywords({ effects: {} }, "shape"))
    assert_equal({ reflection: {}, blur: {} }, helpers.held_shape_keywords({ effects: { reflection: {}, blur: {} } }, "shape"))
    assert_equal({ glow: { color: "FF0000" } }, helpers.shape_keyword(:effects, { glow: { color: :red } }, "shape"))
    {
      { glow: { radius: 1 } } => "Missing shape effects: { glow: { color: } }",
      { outer_shadow: {} } => "Missing shape effects: { outer_shadow: { color: } }",
      { inner_shadow: { distance: 1 } } => "Missing shape effects: { inner_shadow: { color: } }",
      { soft_edge: {} } => "Missing shape effects: { soft_edge: { radius: } }",
      { inner_shadow: { color: :red, alignment: :top } } => "unknown keyword: :alignment for shape effects: { inner_shadow: }",
      { outer_shadow: { color: :red, blur_rad: 1 } } => "unknown keyword: :blur_rad for shape effects: { outer_shadow: }; use :blur_radius",
      { reflection: { st_a: 1 } } => "unknown keyword: :st_a for shape effects: { reflection: }; use :start_alpha",
      { shadow: {} } => "unknown keyword: :shadow for shape effects:",
      { glow: 5 } => "Invalid shape effects: { glow: } 5 (expected a Hash)",
      { blur: { radius: 12_700 } } => "Invalid shape effects: { blur: { radius: } }: 12700 (expected a number from 0 to 1584, in points)",
      { reflection: { skew_y: 90 } } => "Invalid shape effects: { reflection: { skew_y: } }: 90 (expected a number from -89.9999 to 89.9999, in degrees)",
      { reflection: { skew_x: Float::NAN } } => "Invalid shape effects: { reflection: { skew_x: } }: NaN (expected a number from -89.9999 to 89.9999, in degrees)",
      { reflection: { skew_x: -90 } } => "Invalid shape effects: { reflection: { skew_x: } }: -90 (expected a number from -89.9999 to 89.9999, in degrees)",
      { reflection: { start_alpha: 101 } } => "Invalid shape effects: { reflection: { start_alpha: } }: 101 (expected a number from 0 to 100, in percent)",
      { reflection: { end_alpha: -1 } } => "Invalid shape effects: { reflection: { end_alpha: } }: -1 (expected a number from 0 to 100, in percent)",
      { reflection: { fade_direction: 361 } } => "Invalid shape effects: { reflection: { fade_direction: } }: 361 (expected a number from -360 to 360, in degrees)",
      { reflection: { rotate_with_shape: 1 } } => "Invalid shape effects: { reflection: { rotate_with_shape: } }: 1 (expected true or false)",
      { glow: { color: { rgb: "FF0000", transforms: [{ type: :gray }] } } } => "shape effects: { glow: { color: } } takes transforms: with scheme: only; with rgb: they are not available for shape yet"
    }.each { |given, message| assert_raise(ArgumentError.new(message)) { helpers.held_shape_keywords({ effects: given }, "shape") } }
    assert_match(/\AInvalid shape effects: \{ reflection: \{ alignment: \} \}: "b" /, assert_raise(ArgumentError) { helpers.held_shape_keywords({ effects: { reflection: { alignment: "b" } } }, "shape") }.message)
  end

  test "shape_line gives the line of a shape as the keywords a shape holds" do
    assert_equal({}, helpers.shape_line({}, "shape"))
    assert_equal({ no_line: true }, helpers.shape_line({ none: true }, "shape"))
    assert_equal({}, helpers.shape_line({ none: false }, "shape"))
    line = {
      color: { rgb: "ff0000", alpha: 50, transforms: [{ type: :tint, value: 10 }] }, width: 1.5, dash: :system_dash, cap: :round, compound: :thick_thin,
      alignment: :inset, join: :miter, miter_limit: 800, head_end: { type: :triangle, width: :small }, tail_end: { length: :large }
    }
    held = {
      line_width: 19_050, line_dash: "sysDash", line_cap: "rnd", line_compound: "thickThin", line_align: "in", line_join: "miter", line_miter_limit: 800_000,
      head_end: { type: "triangle", w: "sm" }, tail_end: { len: "lg" }, line_color: "FF0000", line_alpha: 50_000, line_color_transforms: [{ type: "tint", val: 10_000 }]
    }
    assert_equal(held, helpers.shape_line(line, "shape"))
    assert_equal(held, helpers.shape_line(Xlsxrb::Elements::DrawingLine.new(**line), "shape"))
    assert_equal({ line_custom_dash: [{ d: 300_000, sp: 100_000 }] }, helpers.shape_line({ custom_dash: [{ dash: 300, space: 100 }] }, "shape"))
    assert_equal({ line_color: { scheme: "accent1" } }, helpers.shape_line({ color: { scheme: :accent1 } }, "shape"))
    assert_raise(ArgumentError.new("Invalid Elements::Shape line: { width: }: 12700 (expected a number from 0 to 1584, in points)")) { helpers.shape_line({ width: 12_700 }, "Elements::Shape") }
    assert_equal({ no_line: true, line_width: 12_700, line_dash: "dot" }, helpers.shape_line({ none: true, width: 1, dash: :dot }, "shape"))
    assert_raise(ArgumentError.new("shape line: takes none: true or color:, not both")) { helpers.shape_line({ none: true, color: "FF0000", width: 1 }, "shape") }
  end

  test "shape_fill gives the fill of a shape as the keywords a shape holds" do
    assert_equal({}, helpers.shape_fill({}, "shape"))
    assert_equal({ no_fill: true }, helpers.shape_fill({ none: true }, "shape"))
    assert_equal({}, helpers.shape_fill({ none: false }, "shape"))
    assert_equal({ fill_color: "FF0000" }, helpers.shape_fill({ color: :red }, "shape"))
    color = { scheme: :accent1, alpha: 50, transforms: [{ type: :luminance_modulation, value: 75 }, { type: :gray }] }
    assert_equal(
      { fill_color: { scheme: "accent1" }, fill_alpha: 50_000, fill_color_transforms: [{ type: "lumMod", val: 75_000 }, { type: "gray" }] },
      helpers.shape_fill({ color: color }, "shape")
    )
    assert_equal({ fill_color: "00FF00", fill_alpha: 0 }, helpers.shape_fill(Xlsxrb::Elements::DrawingFill.new(color: { rgb: "00FF00", alpha: 0 }), "shape"))
    gradient = { stops: [{ position: 0, color: "ff0000" }, { position: 100, color: color }], angle: -90, scaled: false, flip: :xy, rotate_with_shape: true, tile_rect: { left: 10 } }
    held = {
      angle: 16_200_000, scaled: false, flip: "xy", rot_with_shape: true, tile_rect: { l: 10_000 },
      stops: [{ pos: 0, color: "FF0000" }, { pos: 100_000, color: { scheme: "accent1", transforms: [{ type: "alpha", val: 50_000 }, { type: "lumMod", val: 75_000 }, { type: "gray" }] } }]
    }
    assert_equal({ gradient_fill: held }, helpers.shape_fill({ gradient: gradient }, "shape"))
    assert_equal(
      { pattern_fill: { preset: "pct5", foreground_color: "FF0000", background_color: { scheme: "bg1" } } },
      helpers.shape_fill({ pattern: { preset: :percent5, foreground_color: :red, background_color: { scheme: :background1 } } }, "shape")
    )
    assert_equal({ pattern_fill: { preset: "wave" } }, helpers.shape_fill({ pattern: { preset: :wave } }, "shape"))
    assert_raise(ArgumentError.new("shape fill: takes one of color:, none:, gradient:, and pattern:, not none: and color:")) { helpers.shape_fill({ none: true, color: "FF0000" }, "shape") }
    unavailable = "takes alpha: and transforms: with scheme: only; with rgb: they are not available for shape yet"
    assert_raise(ArgumentError.new("shape fill: { gradient: { stops: [{ color: }] } } #{unavailable}")) do
      helpers.shape_fill({ gradient: { stops: [{ position: 0, color: "FF0000" }, { position: 100, color: { rgb: "0000FF", alpha: 50 } }] } }, "shape")
    end
    assert_raise(ArgumentError.new("shape fill: { pattern: { foreground_color: } } #{unavailable}")) do
      helpers.shape_fill({ pattern: { preset: :wave, foreground_color: { rgb: "0000FF", alpha: 50 } } }, "shape")
    end
    assert_raise(ArgumentError.new("chart fill: { pattern: { background_color: } } takes alpha: and transforms: with scheme: only; with rgb: they are not available for chart yet")) do
      helpers.shape_fill({ pattern: { preset: :wave, background_color: { rgb: "0000FF", transforms: [{ type: :gray }] } } }, "chart")
    end
  end

  test "shape_color gives a color under the names a shape holds it, its alpha, and its transforms" do
    names = %i[c a t]
    assert_equal({ c: "FF0000" }, helpers.shape_color({ rgb: "FF0000" }, names))
    assert_equal({ c: { scheme: "accent1" } }, helpers.shape_color({ scheme: "accent1" }, names))
    assert_equal({ c: "FF0000", a: 0, t: [{ type: "gray" }] }, helpers.shape_color({ rgb: "FF0000", alpha: 0, transforms: [{ type: "gray" }] }, names))
    assert_equal({ c: { scheme: "accent1" }, t: [{ type: "gray" }] }, helpers.shape_color({ scheme: "accent1", transforms: [{ type: "gray" }] }, names))
    assert_equal(%i[c a t], helpers.shape_color({ transforms: [], alpha: 1, scheme: "accent1" }, names).keys)
  end

  def drawing_color(...)
    Xlsxrb::Elements::DrawingColor.new(...)
  end

  # A font with each of its keys, as a nested keyword takes it and with its colors and its line as value objects.
  def every_font_key
    {
      bold: true, italic: false, size: 10.5, underline: :wavy_double, strike: :single_strike, baseline: -25.0, spacing: 1.5, kerning: 12.0,
      capitals: :small, language: "en-US", alternative_language: "ja-JP", no_proof: false, normalize_height: true, kumimoji: true, dirty: false,
      smart_tag_clean: false, error: true, bookmark: "mark", color: drawing_color(scheme: :accent1, alpha: 50), highlight: drawing_color(rgb: "FFFF00"),
      name: "Arial", east_asian_font: "Meiryo", complex_script_font: "Tahoma", symbol_font: "Wingdings", underline_line_follows_text: true,
      underline_fill_follows_text: true,
      line: Xlsxrb::Elements::DrawingLine.new(color: "00FF00", width: 1, dash: :dash, cap: :round, join: :miter, miter_limit: 800),
      effects: { glow: { radius: 1.0, color: drawing_color(rgb: "FF0000", alpha: 40) } }
    }
  end

  test "nested_shape_keyword gives back the nested keyword that a shape was given" do
    given = {
      effects: {
        outer_shadow: { blur_radius: 4.0, distance: 3.0, direction: 45.0, alignment: :top_left, rotate_with_shape: false, color: drawing_color(rgb: "000000", alpha: 40) },
        inner_shadow: { blur_radius: 1.0, distance: 2.0, direction: 90.0, color: drawing_color(scheme: :accent1, transforms: [{ type: :tint, value: 10 }]) },
        glow: { radius: 5.0, color: drawing_color(rgb: "FFC000") }, soft_edge: { radius: 2.0 },
        reflection: {
          blur_radius: 1.0, start_alpha: 50.0, end_alpha: 1.0, distance: 2.0, direction: 90.0, fade_direction: 45.0, scale_x: 100.0, scale_y: -100.0,
          skew_x: 5.0, skew_y: -5.0, alignment: :bottom_left, rotate_with_shape: true
        },
        blur: { radius: 3.0, grow: false }
      },
      text_body: {
        rotation: 45.0, wrap: :none, anchor: :center, anchor_center: true, vertical_overflow: :ellipsis, horizontal_overflow: :clip,
        spacing_first_last_paragraph: false, column_count: 2, column_spacing: 7.2, rtl_columns: true, from_word_art: false, upright: true,
        compatible_line_spacing: false, force_anti_alias: true, vertical: :vertical270, insets: { left: 1.0, top: 2.0, right: 3.0, bottom: 4.0 },
        warp: { preset: :text_arch_up }, autofit: { type: :normal, font_scale: 90.0, line_spacing_reduction: 10.0 }
      },
      text_link: "Sheet1!$A$1", locks_text: false, no_group: true, no_rotation: false
    }
    given.each do |key, value|
      held = helpers.held_shape_keywords({ key => value }, "shape")
      assert_equal(value, helpers.nested_shape_keyword(key, held), key)
      assert_nil(helpers.nested_shape_keyword(key, {}))
    end
    assert_nil(helpers.nested_shape_keyword(:effects, { text_insets: { left: 1 }, no_grp: true }))
    # An effect without a key is written, and so is it read.
    assert_equal({ reflection: {}, blur: {} }, helpers.nested_shape_keyword(:effects, { reflection: {}, blur: {}, glow: nil, soft_edge: false }))
  end

  test "nested_shape_paragraphs gives the paragraphs of the text of a shape as entries of paragraphs:" do
    paragraph = {
      alignment: :center, font_alignment: :top, default_tab_size: 36.0, margin_left: 10.0, margin_right: 5.0, indent: -5.0,
      spacing: { line_percent: 150.0, before: 6.0, after_percent: 50.0 }, rtl: false, east_asian_line_break: true, latin_line_break: false,
      hanging_punctuation: true, tab_stops: [{ position: 72.0, alignment: :right }, { position: 144.0 }],
      bullet: { type: :auto_number, auto_type: :arabic_period, start_at: 3, color: drawing_color(rgb: "FF0000"), size_percent: 80.0, font_name: "Arial" },
      level: 2, default_font: every_font_key
    }
    given = { font: every_font_key, paragraph_properties: paragraph, end_paragraph_font: { size: 7.0 } }
    assert_equal([], helpers.nested_shape_paragraphs([]))

    entries = [
      { text: "one", **given },
      { runs: [{ text: "plain " }, { text: "bold", font: { bold: true } }], paragraph_properties: { level: 1 }, end_paragraph_font: { italic: true } }
    ]
    held = helpers.held_shape_keywords({ paragraphs: entries }, "shape")
    assert_equal(entries, helpers.nested_shape_paragraphs(held.fetch(:text_paragraphs)))
    # The reader gives a paragraph its text and a font beside its runs.
    loaded = [{ text: "one two", font: { bold: true }, runs: [{ text: "one " }, { text: "two", font: { bold: true } }] }, { text: nil, align: "r" }]
    assert_equal(
      [{ runs: [{ text: "one " }, { text: "two", font: { bold: true } }] }, { paragraph_properties: { alignment: :right } }],
      helpers.nested_shape_paragraphs(loaded)
    )
    assert_equal([{ text: "x" }], helpers.nested_shape_paragraphs([{ text: "x", runs: nil }]))
    run = Data.define(:text, :font).new(text: "x", font: { size: 900 })
    assert_equal([{ runs: [{ text: "x", font: { size: 9.0 } }] }], helpers.nested_shape_paragraphs([{ runs: [run] }]))
  end

  test "nested_shape_value reads each kind of value a shape holds" do
    {
      flag: { true => true, false => false, 0 => false, 1 => true }, bool: { true => true, false => false, 1 => true }, mark: { true => true, false => nil, 1 => true },
      text_points: { 1050 => 10.5, 900 => 9.0, "9pt" => "9pt" }, string: { "a" => "a" }, integer: { 2 => 2 }
    }.each do |kind, values|
      values.each do |held, nested|
        value = helpers.nested_shape_value(kind, nil, held)
        nested.nil? ? assert_nil(value) : assert_equal(nested, value, "#{kind} #{held}")
        assert_instance_of(nested.class, value)
      end
    end
    assert_equal(:center, helpers.nested_shape_value(:enum, :text_anchor, "ctr"))
    assert_equal("newAnchor", helpers.nested_shape_value(:enum, :text_anchor, "newAnchor"))
    assert_equal(1.5, helpers.nested_shape_value(:number, [nil, :points], 19_050))
    assert_equal(1.5, helpers.nested_shape_value(:number, [nil, :percent], 1500))
    fields = { size: %i[sz text_points] }
    assert_equal({ size: 9.0 }, helpers.nested_shape_value(:part, fields, { sz: 900, other: 1 }))
    assert_nil(helpers.nested_shape_value(:part, fields, { other: 1 }))
    assert_nil(helpers.nested_shape_value(:part, fields, false))
    assert_equal([{ size: 9.0 }, {}], helpers.nested_shape_value(:list, fields, [{ sz: 900 }, {}]))
    assert_nil(helpers.nested_shape_value(:list, fields, []))
    assert_nil(helpers.nested_shape_value(:list, fields, false))
    assert_nil(helpers.nested_shape_value(:shape_bullet, nil, false))
    assert_nil(helpers.nested_shape_field([%i[indent left], :integer], {}))
    assert_nil(helpers.nested_shape_field([%i[indent left], :integer], { indent: false }))
    assert_equal(3, helpers.nested_shape_field([%i[indent left], :integer], { indent: { left: 3 } }))
  end

  test "a part a shape holds is read as the writer writes it" do
    # Points take the place of percent.
    assert_equal({ line: 12.0, before: 6.0, after: 3.0 }, helpers.nested_shape_spacing({ line: 1200, line_pct: 1, before: 600, before_pct: 1, after: 300, after_pct: 1 }))
    assert_equal({ line_percent: 1.0, before_percent: 2.0, after_percent: 3.0 }, helpers.nested_shape_spacing({ line_pct: 1000, before_pct: 2000, after_pct: 3000 }))
    assert_nil(helpers.nested_shape_spacing({}))

    # A key that belongs to another type is not written, and neither is an unknown type.
    every = { char: "*", auto_type: "arabicPeriod", start_at: 3, size_pts: 900 }
    {
      "none" => { type: :none }, "char" => { type: :character, character: "*" }, "auto" => { type: :auto_number, auto_type: :arabic_period, start_at: 3 },
      "other" => {}, nil => {}, :char => {}
    }.each { |type, own| assert_equal({ **own, size: 9.0 }, helpers.nested_shape_bullet({ **every, type: type }), type.inspect) }
    assert_nil(helpers.nested_shape_bullet({ type: "other", char: "*" }))

    scaled = { font_scale: 90_000, ln_spc_reduction: 10_000 }
    {
      "none" => { type: :none }, "shape" => { type: :shape }, "normal" => { type: :normal, font_scale: 90.0, line_spacing_reduction: 10.0 }, "other" => nil, :none => nil
    }.each do |type, own|
      autofit = helpers.nested_shape_autofit({ **scaled, type: type })
      own ? assert_equal(own, autofit) : assert_nil(autofit)
      alone = helpers.nested_shape_autofit(type)
      own ? assert_equal(own.slice(:type), alone) : assert_nil(alone)
    end
    assert_nil(helpers.nested_shape_autofit({ font_scale: 90_000 }))
    assert_equal({ type: :none }, helpers.nested_shape_autofit(Class.new(Hash)[type: "none"]))
    # A limit without a miter join is not written.
    assert_nil(helpers.nested_shape_font_line({ line_miter_limit: 800_000, color: "FF0000" }))
    assert_nil(helpers.nested_shape_effect_color({ alpha: 1000 }))
  end

  test "a value object of the effects or the text of a shape is taken where its nested keyword is" do
    elements = Xlsxrb::Elements
    effects = elements::DrawingEffects.new(
      outer_shadow: { color: "000000", distance: 3 }, inner_shadow: { color: "000000" }, glow: { radius: 5, color: { scheme: :accent1, alpha: 40 } },
      soft_edge: { radius: 2 }, reflection: { start_alpha: 50 }, blur: { radius: 1 }
    )
    font = elements::DrawingFont.new(bold: true, size: 9, line: { width: 1 }, effects: effects)
    bullet = elements::DrawingBullet.new(type: :character, character: "*")
    paragraph = elements::DrawingParagraph.new(alignment: :center, spacing: { line: 12 }, tab_stops: [{ position: 72 }], bullet: bullet, default_font: font)
    body = elements::DrawingTextBody.new(wrap: :none, insets: { left: 1 }, warp: { preset: :text_plain }, autofit: { type: :normal, font_scale: 90 })
    run = elements::DrawingTextRun.new(text: "run", font: font)
    entry = elements::DrawingTextParagraph.new(runs: [run], paragraph_properties: paragraph, end_paragraph_font: font)
    nested = [effects.outer_shadow, effects.inner_shadow, effects.glow, effects.soft_edge, effects.reflection, effects.blur, paragraph.spacing, paragraph.tab_stops.first, body.insets, body.warp, body.autofit]
    [effects, font, bullet, paragraph, body, run, entry, *nested].each do |value|
      assert_equal(value.to_h, helpers.drawing_value(value), value.class.name)
      assert_equal("", capture_warnings { assert_instance_of(Hash, helpers.drawing_value(value), value.class.name) })
    end

    { effects: effects, font: font, end_paragraph_font: font, paragraph_properties: paragraph, text_body: body }.each do |key, value|
      assert_equal(helpers.held_shape_keywords({ key => value.to_h }, "shape"), helpers.held_shape_keywords({ key => value }, "shape"), key)
    end
    assert_equal(helpers.held_shape_keywords({ paragraphs: [entry.to_h] }, "shape"), helpers.held_shape_keywords({ paragraphs: [entry] }, "shape"))
    parts = { outer_shadow: effects.outer_shadow, glow: effects.glow }
    assert_equal(helpers.held_shape_keywords({ effects: parts.transform_values(&:to_h) }, "shape"), helpers.held_shape_keywords({ effects: parts }, "shape"))
    assert_equal(helpers.shape_autofit(body.autofit.to_h, [:autofit], "shape"), helpers.shape_autofit(body.autofit, [:autofit], "shape"))
  end
end

class DslHelpersChartKeywordsTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.chart_members"
  cover "Xlsxrb::DslHelpers.chart_part"
  cover "Xlsxrb::DslHelpers.removed_chart_keyword"
  cover "Xlsxrb::DslHelpers.checked_chart_part"
  cover "Xlsxrb::DslHelpers.chart_line"
  cover "Xlsxrb::DslHelpers.chart_fill"
  cover "Xlsxrb::DslHelpers.chart_font"
  cover "Xlsxrb::DslHelpers.check_chart_markers"
  cover "Xlsxrb::DslHelpers.chart_series_list"
  cover "Xlsxrb::DslHelpers.chart_value_form"
  cover "Xlsxrb::DslHelpers.chart_keyword_form"
  cover "Xlsxrb::DslHelpers.unavailable_chart_key"
  cover "Xlsxrb::DslHelpers.chart_context"
  cover "Xlsxrb::DslHelpers.check_chart_keywords"
  cover "Xlsxrb::DslHelpers.check_clustered_lines"
  cover "Xlsxrb::DslHelpers.stacked_chart"
  cover "Xlsxrb::DslHelpers.check_pivot_field_list!"
  cover "Xlsxrb::DslHelpers.chart_short_form"
  cover "Xlsxrb::DslHelpers.chart_value"
  cover "Xlsxrb::DslHelpers.chart_enum_value"
  cover "Xlsxrb::DslHelpers.chart_number_format"
  cover "Xlsxrb::DslHelpers.chart_part_member"
  cover "Xlsxrb::DslHelpers.chart_part_list"
  cover "Xlsxrb::DslHelpers.check_chart_object"
  cover "Xlsxrb::DslHelpers.check_chart_drawing"
  cover "Xlsxrb::DslHelpers.reject_chart_keyword"
  cover "Xlsxrb::DslHelpers.removed_drawing_keyword"
  cover "Xlsxrb::DslHelpers.removed_flat_keyword"

  def helpers
    Xlsxrb::DslHelpers
  end

  # Returns the messages of the deprecation warnings that the block gives.
  def unwritten(key, context, hint = "")
    "keyword #{key.inspect} for #{context} is not written to the file#{hint}"
  end

  def each_part_of_a_chart(&) = ChartSamples.each_part(&)

  def parts = ChartSamples::PARTS

  def members(kind, given, path = [], **)
    helpers.chart_members(kind, given, path, **)
  end

  test "chart_members gives the values and the parts of a part by the attribute that holds each" do
    held = members(:chart, { type: :line, title: "T", legend: false, style: nil, gap_width: 5, split_position: 1, series: { values: :A1, name: "x", trendlines: { type: :linear } }, value_axis: { min: 0, number_format: "0.0" } })
    assert_equal(%i[type title legend gap_width split_position series value_axis], held.keys)
    assert_equal([:line, false, 5, 1.0], held.values_at(:type, :legend, :gap_width, :split_position))
    assert_instance_of(Float, held[:split_position])
    assert_equal(Xlsxrb::Elements::ChartTitle.new(text: "T"), held[:title])
    assert_equal([Xlsxrb::Elements::ChartSeries.new(values: "A1", name: "x", trendlines: [Xlsxrb::Elements::ChartTrendline.new(type: :linear)])], held[:series])
    assert_true(held[:series].frozen?)
    assert_equal(Xlsxrb::Elements::ChartAxis.new(min: 0.0, number_format: { format_code: "0.0" }), held[:value_axis])
    assert_equal({}, members(:chart, {}))
    assert_raise(KeyError) { members(:bogus, {}) }
  end

  test "chart_members raises for a keyword that a part does not have, at every part of a chart" do
    each_part_of_a_chart do |kind, path, place|
      context = helpers.chart_context(path)
      message = path.empty? ? "unknown keyword: :zzz for chart" : unwritten(:zzz, context)
      next if %i[font title_font].include?(kind)

      assert_equal(message, rejection { members(:chart, place.call({ zzz: 1 })) }, context)
      assert_equal(message, rejection { members(:chart, place.call({ "zzz" => 1 })) }, context) unless path.empty?
    end
    {
      { gap_widht: 1 } => "unknown keyword: :gap_widht for chart; did you mean :gap_width?", { view3d: {} } => "unknown keyword: :view3d for chart; use :view_3d",
      { title_line_color: "FF0000" } => "unknown keyword: :title_line_color for chart; use title: { line: { color: } }",
      { title: { fill_color: "00FF00" } } => "unknown keyword: :fill_color for chart title; use fill: { color: }",
      { series: [{ marker_size: 5 }] } => "unknown keyword: :marker_size for chart series; use marker: { size: }",
      { series: [{ marker_line_width: 5 }] } => "unknown keyword: :marker_line_width for chart series; use marker: { line: { width: } }",
      { series: [{ line_miter_limit: 5 }] } => "unknown keyword: :line_miter_limit for chart series; use line: { miter_limit: }, which takes percent",
      { value_axis: { display_units: { label: { line_dash: :dash } } } } => "unknown keyword: :line_dash for chart value_axis display_units label; use line: { dash: }",
      { high_low_lines: { fill: {} } } => "chart high_low_lines: { fill: } is not a keyword of that part, which has no fill",
      { series_axis: { cross_between: :between } } => unwritten(:cross_between, "chart series_axis")
    }.each { |given, message| assert_equal(message, rejection { members(:chart, given) }) }
    assert_equal("unknown keyword: :zzz for a setter", rejection { members(:title, { zzz: 1 }, [:title], setter: "a setter") })
  end

  # What a part of the kind holds of a keyword as a Hash, :none for nothing, or the message of the ArgumentError that it raises.
  def held_of(kind, key, value)
    held = members(kind, { key => value }, kind == :chart ? [] : [kind], strict: true)
    if held.key?(key)
      held[key].then { |part| part.is_a?(Xlsxrb::Elements::MetadataRecord) ? part.to_h : part }
    else
      :none
    end
  rescue ArgumentError => e
    e.message
  end

  test "removed_chart_keyword names the keyword of a part of a chart to use instead" do
    {
      %i[legend pos] => ":position", %i[series axis] => "secondary_axis: true", %i[chart_space style] => "style: as a keyword of chart", %i[legend bogus] => nil,
      %i[legend line_width] => "line: { width: }", %i[axis line_width] => "line: { width: }, which takes points", %i[axis line_dash] => "line: { dash: }",
      %i[series marker_size] => "marker: { size: }", %i[series marker_line_width] => "marker: { line: { width: } }", %i[legend marker_size] => nil
    }.each { |(kind, key), replacement| assert_equal([replacement], [Xlsxrb::DslHelpers.removed_chart_keyword(kind, key)], "#{kind} #{key}") }
  end

  test "a part of a chart is an object of its kind, with the line and the fill that it says" do
    color = { rgb: "FF0000", transforms: [] }
    assert_equal([{ color: color }, { width: 1.0 }, { none: true }], [[:fill, { none: false, color: "FF0000" }], [:line, { "none" => false, color: nil, width: 1 }], [:line, { none: true }]].map { |key, value| held_of(:plot_area, key, value) })
    assert_equal([nil, nil], [{ none: false }, { color: nil }].map { |value| members(:plot_area, { fill: value }, [:plot_area], strict: true)[:fill] })
    settings = members(:print_settings, { page_setup: { orientation: :landscape }, page_margins: { left: 1 }, header_footer: { odd_header: "a" } }, [:print_settings], strict: true)
    assert_equal({ page_setup: Xlsxrb::Elements::PageSetup, page_margins: Xlsxrb::Elements::PageMargins, header_footer: Xlsxrb::Elements::HeaderFooter }, settings.transform_values(&:class))
    assert_equal([:landscape, 1.0, "a"], [settings[:page_setup].orientation, settings[:page_margins].left, settings[:header_footer].odd_header])
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    {
      { fill: { color: "x y" } } => 'Invalid chart plot_area: { fill: { color: } }: "x y" (expected a 6-digit RGB String, "#RGB", a named color Symbol, or an opaque Elements::Color)', { fill: { bogus: 1 } } => "unknown keyword: :bogus for chart plot_area: { fill: }",
      { fill: 1 } => "chart plot_area fill: takes a Hash, got 1"
    }.each { |given, message| assert_equal(message, assert_raise(ArgumentError) { members(:plot_area, given, [:plot_area], strict: true) }.message) }
  end

  test "a part of a chart takes false, true, and a text where these say what it is" do
    all = { show_horizontal_border: true, show_vertical_border: true, show_outline: true, show_keys: true }
    {
      %i[chart title] => { "T" => { text: "T" }, T: { text: "T" }, false => :none, 1 => "a String, a Symbol, or a Hash" }, %i[value_axis title] => { "T" => { text: "T" }, false => :none, 1 => "a String, a Symbol, or a Hash" },
      %i[value_axis display_units] => { thousands: { built_in_unit: :thousands }, false => :none, 1 => "a Symbol or a Hash" }, %i[chart data_labels] => { false => :none, true => "a Hash" }, %i[series data_labels] => { false => false, true => "a Hash" },
      %i[chart data_table] => { true => all, false => :none, 1 => "a Hash" }, %i[chart secondary_value_axis] => { true => {}, false => :none, 1 => "true, false, or a Hash" },
      %i[chart category_axis] => { true => "a Hash", false => "a Hash" }, %i[chart value_axis] => { true => "a Hash", false => "a Hash" }, %i[chart series_axis] => { false => "a Hash" },
      %i[chart high_low_lines] => { true => {}, false => :none, 1 => "true, false, or a Hash" }, %i[chart up_down_bars] => { true => {}, false => :none, 1 => "true, false, or a Hash" }, %i[value_axis major_gridlines] => { true => {}, false => :none },
      %i[chart plot_area] => { false => "a Hash" }, %i[chart chart_space] => { false => "a Hash" }, %i[plot_area layout] => { false => "a Hash" }, %i[title layout] => { false => "a Hash" }, %i[chart view_3d] => { false => :none, true => "a Hash" }, %i[series marker] => { false => :none }
    }.each do |(kind, key), forms|
      forms.each do |given, held|
        held = "chart #{"#{kind} " unless kind == :chart}#{key}: takes #{held}, got #{given.inspect}" if held.is_a?(String)
        assert_equal(held, held_of(kind, key, given), [kind, key, given].inspect)
      end
    end
    assert_equal({ legend: false }, members(:chart, { legend: false }))
    assert_equal("chart series: takes a Hash, or an Array of them for more than one series, got false", held_of(:chart, :series, false))
    assert_equal("legend must be an Elements::ChartLegend, a Hash, false, or nil (got true)", held_of(:chart, :legend, true))
  end

  test "a value of a part of a chart is held in the form that a file gives back" do
    control = 'The text "\u0001" has U+0001, which XML cannot hold; leave it out'
    {
      %i[value_axis number_format] => { "0" => { format_code: "0" }, { format_code: "0", source_linked: false } => { format_code: "0", source_linked: false }, { format_code: "0", source_linked: nil } => { format_code: "0" }, "\u0001" => control },
      %i[category_axis label_rotation] => { 45 => 45.0 }, %i[view_3d perspective] => { 15 => 15.0, 22.5 => 22.5 }, %i[value_axis min] => { 1 => 1.0 }, %i[chart from_column_offset] => { 2 => 2.0 }, %i[title_font size] => { 12 => 12.0 }, %i[category_axis type] => { date: :date }, %i[chart from_column] => { 3 => 3 }, %i[font color] => { red: :red },
      %i[series name] => { S: "S", "\u0001" => control }, %i[series category_ref_type] => { number: :number, num: "chart series category_ref_type: takes :number, or nil for texts, got :num" }, %i[chart name] => { "N" => "N" }, %i[chart gap_width] => { 5 => 5 }, %i[chart type] => { line: :line }
    }.each { |(kind, key), forms| forms.each { |given, held| assert_equal([held], [held_of(kind, key, given)], [kind, key, given].inspect) } }
    context = "chart value_axis number_format"
    { 1 => "#{context}: takes a String or a Hash, got 1", { x: 1 } => "unknown keyword: :x for #{context}", { source_linked: 1 } => "#{context} source_linked: takes true or false, got 1" }.each { |given, message| assert_equal(message, held_of(:value_axis, :number_format, given)) }
    [held_of(:value_axis, :number_format, "0"), held_of(:value_axis, :number_format, { format_code: +"0" })].each { |format| assert_true(format.frozen? && format[:format_code].frozen?) }

    given = Xlsxrb::Elements::ChartNumberFormat.new(format_code: "0", source_linked: true)
    assert_same(given, members(:value_axis, { number_format: given })[:number_format])
    assert_equal([control], [held_of(:value_axis, :number_format, Xlsxrb::Elements::ChartNumberFormat.new(format_code: "\u0001"))])

    # A caller can change its text later.
    texts = Array.new(3) { +"0" }
    held = [members(:value_axis, { number_format: texts[0] })[:number_format].format_code, members(:value_axis, { number_format: { format_code: texts[1] } })[:number_format].format_code, members(:series, { name: texts[2] })[:name]]
    texts.each { |text| text << "x" }
    assert_equal(%w[0 0 0], held)
  end

  test "a flat keyword of a chart names the keyword of its title, an axis, or an area that replaces it" do
    points = ", which takes points"
    {
      cat_axis_title_font: "category_axis: { title: { font: } }", sec_val_axis_title_text: "secondary_value_axis: { title: { text: } }", cat_axis_title_line_width: "category_axis: { title: { line: { width: } } }",
      val_axis_num_fmt: "value_axis: { number_format: }", cat_axis_rotation: "category_axis: { label_rotation: }", val_axis_scaling_min: "value_axis: { min: }", val_axis_scaling_max: "value_axis: { max: }", val_axis_no_line: "value_axis: { line: { none: true } }",
      cat_axis_line_width: "category_axis: { line: { width: } }#{points}", plot_area_line_width: "plot_area: { line: { width: } }#{points}", chart_line_width: "chart_space: { line: { width: } }", title_line_width: "title: { line: { width: } }",
      plot_area_fill: "plot_area: { fill: { color: } }", chart_fill_color: "chart_space: { fill: { color: } }", title_overlay: "title: { overlay: }",
      title_bogus: nil, val_axis_bogus: nil, ser_axis_title_text: nil, bogus: nil
    }.each { |name, replacement| assert_equal([replacement], [helpers.removed_chart_keyword(:chart, name)], name.to_s) }
  end

  test "each flat keyword of a line or a fill names the key of line: or fill: that replaces it" do
    names = { fill_color: "fill: { color: }", no_fill: "fill: { none: true }", line_color: "line: { color: }", line_width: "line: { width: }", line_dash: "line: { dash: }", no_line: "line: { none: true }" }
    each_part_of_a_chart do |kind, path, place|
      next if path.empty?

      names.each do |old, replacement|
        part, key = replacement.scan(/\w+/).map(&:to_sym)
        next unless parts.fetch(kind)[part]&.include?(key)

        replacement += ", which takes points" if old == :line_width && %i[category_axis value_axis plot_area wall].include?(kind)
        message = "unknown keyword: #{old.inspect} for #{helpers.chart_context(path)}; use #{replacement}"
        assert_equal(message, rejection { members(:chart, place.call({ old => 1 })) })
      end
    end
  end

  test "an enumeration value of any part is a Symbol in chart, and also a name of the file format for a value object" do
    count = 0
    each_part_of_a_chart do |kind, path, place|
      parts.fetch(kind).fetch(:values).each do |key, type|
        next unless type.is_a?(Hash)

        count += 1
        ["bad", :bad_value, 5].each do |bad|
          error = rejection { members(:chart, place.call({ key => bad }), strict: true) }
          assert_true(error&.start_with?("Invalid #{key}: #{bad.inspect} "), "#{path} #{key}: #{error}")
        end
        canonical = Xlsxrb::Elements::Enums.symbols_for(type.fetch(:enum)).last
        [canonical, Xlsxrb::Elements::Enums.to_xml(type.fetch(:enum), canonical)].each { |name| assert_equal(canonical, members(kind, { key => name }, path)[key], "#{path} #{key}") }
        assert_equal("#{helpers.chart_context(path)} #{key}: takes a Symbol, got 5", rejection { members(kind, { key => 5 }, path) })
        assert_equal("from_a_later_excel", members(kind, { key => "from_a_later_excel" }, path)[key])
      end
    end
    assert_equal(94, count)
    assert_equal(:nowhere, members(:legend, { position: :nowhere })[:position]&.to_sym)
    assert_true(rejection { members(:marker, { symbol: :nowhere }) }.start_with?("Invalid symbol: :nowhere "))
  end

  test "chart_part takes the value object, a Hash, and the short forms of a part" do
    elements = Xlsxrb::Elements
    part = ->(kind, value, path = [kind]) { helpers.chart_part(kind, value, path) }
    title = elements::ChartTitle.new(text: "T")
    assert_same(title, part.call(:title, title))
    [["T", title], [:T, title], [{ "text" => "T" }, title], [false, nil], [nil, nil]].each { |given, held| assert_equal(held, part.call(:title, given)) }
    assert_equal(elements::ChartDisplayUnits.new(built_in_unit: :thousands), part.call(:display_units, :thousands))
    assert_equal(false, part.call(:legend, false))
    assert_nil(part.call(:legend, nil))
    assert_equal(elements::ChartDataTable.new(show_horizontal_border: true, show_vertical_border: true, show_outline: true, show_keys: true), part.call(:data_table, true))
    [[:rule, elements::ChartLines], [:up_down_bars, elements::ChartUpDownBars]].each do |kind, klass|
      [[true, klass.new], [{}, klass.new], [false, nil]].each { |given, held| assert_equal(held, part.call(kind, given)) }
    end
    assert_equal(elements::ChartAxis.new, part.call(:value_axis, true, [:secondary_value_axis]))
    # The labels of the chart are off for a series with false, and a chart with false has none.
    assert_nil(part.call(:data_labels, false, [:data_labels]))
    assert_equal(false, part.call(:data_labels, false, [[:series], :data_labels]))
    assert_equal(elements::DrawingFont.new(size: 9.0), part.call(:font, { size: 9 }, %i[legend font]))
    assert_nil(part.call(:font, {}, %i[legend font]))
    {
      [:title, 1] => "a String, a Symbol, or a Hash", [:display_units, 1] => "a Symbol or a Hash", [:rule, 1] => "true, false, or a Hash", [:up_down_bars, "x"] => "true, false, or a Hash",
      [:value_axis, true] => "a Hash", [:value_axis, false] => "a Hash", [:plot_area, true] => "a Hash", [:plot_area, false] => "a Hash", [:layout, []] => "a Hash", %i[marker circle] => "a Hash", [:font, "Arial"] => "a Hash"
    }.each { |(kind, value), form| assert_equal("chart #{kind}: takes #{form}, got #{value.inspect}", rejection { part.call(kind, value) }) }
    assert_equal("chart secondary_value_axis: takes true, false, or a Hash, got 1", rejection { part.call(:value_axis, 1, [:secondary_value_axis]) })
    assert_equal("legend must be an Elements::ChartLegend, a Hash, false, or nil (got :none)", rejection { part.call(:legend, :none) })
    assert_raise(KeyError) { part.call(:bogus, {}) }
  end

  test "retyped_chart returns what bars and columns have as a new type" do
    retyped = Xlsxrb::DslHelpers.method(:retyped_chart)
    bars = { type: :bar, bar_direction: :bar, grouping: :stacked }
    %i[column column3d].each { |type| assert_equal({ bar_direction: :column }, retyped.call({ type: type }, bars)) }
    line = { type: :line, grouping: :standard }
    %i[bar column bar3d column3d].each { |type| assert_equal({ grouping: nil }, retyped.call({ type: type }, line)) }
    assert_equal({ bar_direction: :column, grouping: nil }, retyped.call({ type: :column }, { **line, bar_direction: :bar }))
    [[{ type: :bar }, bars], [{ type: :line }, line], [{}, bars], [{ type: :column }, { type: :bar }], [{ type: :column }, { type: :line, grouping: :stacked }],
     [{ type: :column3d }, { type: :bar3d, grouping: :standard }]].each { |changes, held| assert_equal({}, retyped.call(changes, held)) }
  end

  test "a value object is rejected where the part of a chart does not take what it holds" do
    axis = Xlsxrb::Elements::ChartAxis
    {
      { series_axis: axis.new(display_units: :thousands) } => unwritten(:display_units, "chart series_axis"),
      { value_axis: axis.new(type: :date) } => unwritten(:type, "chart value_axis"),
      { value_axis: { title: Xlsxrb::Elements::ChartTitle.new(text: "T", overlay: true) } } => unwritten(:overlay, "chart value_axis title"),
      { series_axis: axis.new(line: { color: "FF0000" }) } => "chart series_axis: { line: } is not available for that part yet",
      { legend: { font: Xlsxrb::Elements::DrawingFont.new(underline: :single) } } => unwritten(:underline, "chart legend font")
    }.each { |given, message| assert_equal(message, rejection { members(:chart, given) }) }
    held = axis.new(title: "T", min: 1)
    assert_same(held, members(:chart, { value_axis: held })[:value_axis])
  end

  test "checked_chart_part returns the part it was given, and raises under the name of the setter or of the part" do
    part = { label_rotation: 1 }
    assert_equal(part, helpers.checked_chart_part(:value_axis, part, [:value_axis], "ChartBuilder#value_axis"))
    assert_equal(part, helpers.checked_chart_part(:value_axis, { "label_rotation" => 1 }, [:value_axis], "ChartBuilder#value_axis"))
    assert_equal("T", helpers.checked_chart_part(:title, "T", [:title], "ChartBuilder#title"))
    {
      [:value_axis, { bogus: 2 }, [:value_axis]] => "unknown keyword: :bogus for a setter", [:title, { fill_color: 1 }, [:title]] => "unknown keyword: :fill_color for a setter; use fill: { color: }",
      [:value_axis, { line_width: 1 }, [:value_axis]] => "unknown keyword: :line_width for a setter; use line: { width: }, which takes points",
      [:value_axis, { num_fmt: 1 }, [:value_axis]] => "unknown keyword: :num_fmt for a setter; use :number_format",
      [:trendline, { fill: {} }, [[:series], :trendlines]] => "chart series: [{ trendlines: { fill: } }] is not a keyword of that part, which has no fill",
      [:title, { font: 1 }, [:title]] => "chart title font: takes a Hash, got 1"
    }.each { |(kind, value, path), message| assert_equal(message, rejection { helpers.checked_chart_part(kind, value, path, "a setter") }) }
    assert_true(rejection { helpers.checked_chart_part(:value_axis, { position: "l" }, [:value_axis], "a setter") }.start_with?('Invalid position: "l" '))
  end

  test "the line of any part of a chart is a DrawingLine with the keys that the part writes" do
    elements = Xlsxrb::Elements
    given = { color: "#f00", width: 1.5, dash: :system_dash, cap: :round, join: :miter, miter_limit: 800 }
    each_part_of_a_chart do |kind, path, place|
      keys = parts.fetch(kind)[:line]
      next unless keys

      line = members(kind, { line: given.slice(*keys) }, path)[:line]
      if keys.empty?
        assert_nil(line)
      else
        assert_equal(elements::DrawingLine.new(**given.slice(*keys), color: { rgb: "FF0000" }), line, path.inspect)
        assert_equal(elements::DrawingLine.new(none: true), members(kind, { line: { none: true } }, path)[:line])
      end
      assert_equal({}, members(kind, { line: {} }, path))
      refused = (elements::DrawingLine.new(**given).to_h.keys - keys).first
      if refused
        taken = "; that part takes #{keys.map { |key| "#{key}:" }.join(", ")}" unless keys.empty?
        assert_equal("#{helpers.drawing_label([*path, :line, refused], "chart")} is not available for that part yet#{taken}", rejection { members(:chart, place.call({ line: given.slice(refused) })) })
      end
      ["sysDash", 5].each { |dash| assert_not_nil(rejection { members(:chart, place.call({ line: { dash: dash } })) }) }
    end
    line = elements::DrawingLine.new(width: 2)
    assert_same(line, helpers.chart_line(line, %i[width], [:title]))
    assert_equal("chart title: { line: { color: } } takes alpha: and transforms: with scheme: only; with rgb: they are not available for chart yet",
                 rejection { members(:title, { line: { color: { rgb: "FF0000", alpha: 50 } } }, [:title]) })
    assert_equal(elements::DrawingColor.new(scheme: :accent1, alpha: 50), members(:title, { line: { color: { scheme: :accent1, alpha: 50 } } }, [:title])[:line].color)
  end

  test "the fill of any part of a chart is a DrawingFill of one color or none" do
    elements = Xlsxrb::Elements
    each_part_of_a_chart do |kind, path, place|
      keys = parts.fetch(kind)[:fill]
      next if keys.nil? || keys.empty?

      assert_equal(elements::DrawingFill.new(color: "0000FF"), members(kind, { fill: { color: :blue } }, path)[:fill], path.inspect)
      assert_equal(elements::DrawingFill.new(none: true), members(kind, { fill: { none: true } }, path)[:fill])
      assert_equal({}, members(kind, { fill: {} }, path))
      context = helpers.chart_context(path)
      ["FF0000", :red, { scheme: :accent1 }].each do |color|
        assert_equal("#{context} fill: takes a Hash, got #{color.inspect}; use fill: { color: }", rejection { members(:chart, place.call({ fill: color })) })
      end
      [true, false, 1, []].each { |value| assert_equal("#{context} fill: takes a Hash, got #{value.inspect}", rejection { members(:chart, place.call({ fill: value })) }) }
    end
    fill = elements::DrawingFill.new(color: "FF0000")
    assert_same(fill, helpers.chart_fill(fill, %i[color none], [:title]))
    gradient = { stops: [{ position: 0, color: "FF0000" }, { position: 100, color: "00FF00" }] }
    assert_equal("chart title: { fill: { gradient: } } is not available for that part yet; that part takes color:, none:", rejection { members(:title, { fill: { gradient: gradient } }, [:title]) })
  end

  test "the color of a font of any part of a chart is normalized" do
    each_part_of_a_chart do |kind, path, place|
      next unless %i[font title_font].include?(kind)

      font = helpers.chart_part(kind, { "name" => "Arial", size: 12, bold: true, italic: false, color: :red }, path)
      assert_equal(Xlsxrb::Elements::DrawingFont.new(name: "Arial", size: 12.0, bold: true, italic: false, color: "FF0000"), font, path.inspect)
      assert_not_nil(rejection { members(:chart, place.call({ color: :nope })) })
      assert_equal(unwritten(:underline, helpers.chart_context(path)), rejection { members(:chart, place.call({ underline: :single })) })
    end
    assert_equal("chart title font size: takes a number from 1 to 409, in points, got 0.5", rejection { members(:title, { font: { size: 0.5 } }, [:title]) })
  end

  test "unavailable_chart_key names the key and the keys that the part takes" do
    assert_equal("chart title: { line: { cap: } } is not available for that part yet; that part takes color:, dash:", helpers.unavailable_chart_key(%i[title line cap], %i[color dash]))
    assert_equal("chart fill: { none: } is not available for that part yet; that part takes color:", helpers.unavailable_chart_key(%i[fill none], %i[color]))
    assert_equal("chart series_axis: { line: { color: } } is not available for that part yet", helpers.unavailable_chart_key(%i[series_axis line color], []))
  end

  test "check_chart_markers raises for a marker of a series whose type has none" do
    series = ->(**keywords) { [Xlsxrb::Elements::ChartSeries.new(values: "A1", **keywords)] }
    marked = { marker: { symbol: :circle } }
    %i[line line3d scatter radar stock].each { |type| assert_nil(rejection { helpers.check_chart_markers(series.call(**marked), type) }) }
    assert_nil(rejection { helpers.check_chart_markers(series.call(type: :line, **marked), :column) })
    [nil, series.call, series.call(marker: {}), series.call(data_points: [{ index: 0, **marked }])].each { |list| assert_nil(rejection { helpers.check_chart_markers(list, :bar) }) }
    { [{}, nil] => :bar, [{}, :column] => :column, [{ type: :area }, :line] => :area }.each do |(keywords, type), shown|
      assert_equal(unwritten(:marker, "a series of type #{shown.inspect}"), rejection { helpers.check_chart_markers(series.call(**keywords, **marked), type) })
    end
  end

  test "chart_series_list takes one series without an Array" do
    list = [{ values: "S!$A$1" }]
    [list.first, list, list.each].each { |value| assert_equal(list, helpers.chart_series_list(value)) }
    assert_equal([], helpers.chart_series_list(nil))
    series = Xlsxrb::Elements::ChartSeries.new(values: "A1")
    [series, [series]].each { |value| assert_equal([series], helpers.chart_series_list(value)) }
    [5, 1..2, [list.first, nil], { values: 1 }.each, "S!$A$1"].each do |value|
      assert_equal("chart series: takes a Hash, or an Array of them for more than one series, got #{value.inspect}", rejection { helpers.chart_series_list(value) })
    end
  end

  test "a keyword that takes a list of parts takes one part where one is usual" do
    ChartSamples::LISTS.except(:series).each do |key, list|
      kind = { trendlines: :series, error_bars: :series, data_points: :series, labels: :data_labels, entries: :legend }.fetch(key, :chart)
      form = list == :or_one ? "a Hash or an Array of Hashes" : "an Array of Hashes"
      bad = list == :or_one ? [1, true, "x", [1], [{}, nil]] : [1, true, false, {}, [1]]
      bad.each { |value| assert_equal("chart #{key}: takes #{form}, got #{value.inspect}", rejection { members(kind, { key => value }) }) }
      assert_equal([], members(kind, { key => [] })[key])
      assert_equal(1, members(kind, { key => [{}] })[key].size)
      next unless list == :or_one

      assert_equal({}, members(kind, { key => false }))
      assert_equal(members(kind, { key => [{}] }), members(kind, { key => {} }))
    end
  end

  test "a series takes the range of its cells as a text only" do
    %i[categories values bubble_sizes].product([[1, 2], 1, true, "A1".."A3"]).each do |key, value|
      assert_equal("chart series #{key}: takes the range of the cells, such as \"Sheet1!$A$1:$A$3\", got #{value.inspect}", rejection { members(:series, { key => value }, [[:series]]) })
    end
    [2024, "a".."b"].each { |name| assert_equal("chart series name: takes a String, such as \"Sheet1!$B$1\", got #{name.inspect}", rejection { members(:series, { name: name }, [[:series]]) }) }
    assert_equal({ values: "A1", name: "A1" }, members(:series, { values: :A1, name: :A1, categories: nil }))
  end

  test "chart_value_form knows the types of the values of a chart part" do
    index = "an Integer in 0..4294967295"
    {
      %i[chart gap_width] => [index, [0, 50], [-1, 1.5, "x", true]], %i[chart smooth] => ["true or false", [true, false], [1, "x"]],
      %i[chart custom_split] => ["an Array of Integers of at least 0", [[], [0, 3]], [[-1], [0, "x"], [1.5]]],
      %i[value_axis min] => ["a finite number", [-1, 0.5], ["x", Float::NAN, true, 1r]], %i[category_axis label_offset] => [index, [0], [-1]],
      %i[category_axis type] => [":date", [:date], ["date", true]], %i[up_down_bars gap_width] => ["an Integer in 0..500", [0, 500], [501]],
      %i[value_axis label_rotation] => ["a number from -360 to 360, in degrees", [-360, 0.5, 360], [-361, 361, "x"]], %i[view_3d perspective] => ["a number of at least 0, in degrees", [0, 22.5, 121], [-1, "x", true, Float::NAN, Float::INFINITY]], %i[title_font size] => ["a number from 1 to 409, in points", [1, 409], [0, 410, "x"]],
      %i[series category_ref_type] => [":number, or nil for texts", [:number], [:num, :str, false, :bogus, 1]], %i[series values_cache] => ["an Array of the numbers of the cells", [[], ["1", nil, 2]], ["1", [:a], [{}]]],
      %i[series name_cache] => ["an Array of the texts of the cells", [[], ["1", nil, 2]], ["1", [:a], [{}]]],
      %i[data_point index] => [index, [0], ["x"]],
      # Checked elsewhere, or no value.
      %i[chart type] => [nil, [5], []], %i[value_axis number_format] => [nil, [5], []], %i[series name] => [nil, [5], []], %i[value_axis title] => [nil, [5], []], %i[value_axis bogus] => [nil, [1], []]
    }.each do |(kind, key), (expected, good, bad)|
      good.each { |value| assert_nil(helpers.chart_keyword_form(kind, key, value), "#{key} #{value.inspect}") }
      bad.each { |value| assert_equal(expected, helpers.chart_keyword_form(kind, key, value), "#{key} #{value.inspect}") }
    end
    assert_equal("an Array of the indexes of data points", helpers.chart_value_form(:indexes, 5))
    {
      { gap_width: "x", smooth: nil } => 'gap_width: takes an Integer in 0..4294967295, got "x"', { series: [{ order: 1 }, { marker: { size: 5.5 } }] } => "series marker size: takes an Integer in 0..4294967295, got 5.5",
      { value_axis: { min: "abc" } } => 'value_axis min: takes a finite number, got "abc"', { value_axis: { display_units: { custom_unit: "k" } } } => 'value_axis display_units custom_unit: takes a finite number, got "k"',
      { value_axis: { number_format: 1 } } => "value_axis number_format: takes a String or a Hash, got 1"
    }.each { |chart, message| assert_equal("chart #{message}", rejection { members(:chart, chart) }) }
  end

  test "every typed keyword of a pivot table is one that is taken" do
    pivot = helpers.const_get(:PIVOT_VALUE_TYPES)
    assert_equal([], pivot[:pivot_table].keys - helpers::PIVOT_TABLE_KEYS)
    assert_equal([], pivot[:data_fields].keys - helpers::PIVOT_DATA_FIELD_KEYS)
    assert_equal([], pivot[:style_info].keys - helpers.const_get(:PIVOT_TABLE_STYLE_KEYS))
    assert_equal(helpers.const_get(:PIVOT_CACHE_SETTINGS).sort - %i[refreshed_by], pivot[:cache].keys.sort)
  end

  test "chart_context names what takes a part by the keywords that lead to it" do
    assert_equal("chart", helpers.chart_context([]))
    assert_equal("chart title", helpers.chart_context([:title]))
    assert_equal("chart series trendlines label", helpers.chart_context([[:series], [:trendlines], :label]))
  end

  test "reject_unwritten_keyword names the keyword, what takes it, and the keyword that is written when there is one" do
    assert_equal("keyword :bogus for chart title is not written to the file", rejection { helpers.reject_unwritten_keyword(:bogus, nil, "chart title") })
    assert_equal('keyword "value" for chart series error_bars is not written to the file; use :val', rejection { helpers.reject_unwritten_keyword("value", ":val", "chart series error_bars") })
  end

  test "named_colors resolves the names of colors in the parts of a format, and nothing else" do
    part = { color: :red, "color" => :blue, foreground_color: "00FF00", pattern: :solid, color_x: :red, border: { top: { style: :thin, color: :unknown } }, bold: true, background_color: nil }
    expected = { **part, color: "FFFF0000", "color" => "FF0000FF" }
    assert_equal(expected, helpers.named_colors(part))
    assert_equal({ fill_color: "FFFF0000" }, helpers.named_colors({ fill_color: :red }))
    assert_equal([:red, "FFFF0000", nil], [helpers.named_colors(:red), helpers.named_colors(:red, :font_color), helpers.named_colors(nil, :font_color)])
  end

  test "resolve_defined_names gives the index of the sheet and puts the print names last" do
    name = ->(text, sheet = nil) { { name: text, value: "v", local_sheet_name: sheet }.compact }
    names = [name.call("_xlnm.Print_Titles", "b"), name.call("_xlnm.Print_Titles", "A"), name.call("Rate"), name.call("_xlnm.Print_Area", "A"), name.call("Own", "B"), name.call("_xlnm.Print_Area")]
    expected = [["Rate", nil], ["Own", 1], ["_xlnm.Print_Area", nil], ["_xlnm.Print_Area", 0], ["_xlnm.Print_Titles", 0], ["_xlnm.Print_Titles", 1]]
    resolved = Xlsxrb::DslHelpers.resolve_defined_names(names, %w[A B])
    assert_equal(expected, resolved.map { |entry| entry.values_at(:name, :local_sheet_id) })
    assert(resolved.none? { |entry| entry.key?(:local_sheet_name) })
    assert_equal("b", names.first[:local_sheet_name])
    assert_raise_message('Defined name "Own" references unknown scope sheet "C"') { Xlsxrb::DslHelpers.resolve_defined_names([name.call("Own", "C")], %w[A B]) }
  end

  test "text? tells a String and a Symbol from other values" do
    ["a", :a, Class.new(String).new].each { |value| assert_true(helpers.text?(value)) }
    [nil, 1, ["a"]].each { |value| assert_false(helpers.text?(value)) }
  end

  test "each_chart_part yields a chart and each Hash inside it with what leads to it" do
    seen = []
    chart = { title: "T", series: Class.new(Array).new([{ data_points: [{ index: 1 }], marker: 1 }, 5]), value_axis: Class.new(Hash)[display_units: { label: { font: {} } }], bogus: {} }
    helpers.each_chart_part(:chart, chart, "chart") { |kind, part, context| seen << [kind, part, context] }
    assert_equal([[:chart, chart, "chart"], [:series, chart[:series][0], "chart series"], [:data_point, { index: 1 }, "chart series data_points"],
                  [:value_axis, chart[:value_axis], "chart value_axis"], [:display_units, { label: { font: {} } }, "chart value_axis display_units"],
                  [:display_units_label, { font: {} }, "chart value_axis display_units label"], [:font, {}, "chart value_axis display_units label font"]], seen)
  end

  test "value_form and reject_value say what a value should have been" do
    assert_nil(helpers.value_form(:boolean, nil))
    assert_nil(helpers.value_form(:boolean, false))
    assert_equal("true or false", helpers.value_form(:boolean, 1))
    assert_equal("an Integer in 0..5", helpers.value_form(0..5, 6))
    assert_equal("chart min: takes a finite number, got \"abc\"", rejection { helpers.reject_value("chart min", "a finite number", "abc") })
  end

  test "chart_series_type is the type that a series is written as" do
    { [{}, :line] => :line, [{ type: :area }, :line] => :area, [{ type: :area }, :combo] => :area, [{ type: :pie }, :combo] => :pie,
      [{}, :combo] => :bar, [{}, :column] => :bar, [{ type: :column }, :combo] => :bar, [{}, nil] => :bar }.each do |(series, type), expected|
      assert_equal(expected, helpers.chart_series_type(series, type))
    end
  end

  test "check_chart_keywords raises for what the type of a chart has no place for" do
    # What the keywords are rejected with, each of the chart and of the first series given alone.
    unused = lambda do |type, series: [{ values: "S!A1" }], **options|
      check = ->(chart) { rejection { helpers.check_chart_keywords({ type: type, **chart }) }&.slice(/\Akeyword :(.*) is not written to the file\z/, 1) }
      of_chart = options.filter_map { |key, value| check.call({ series: series&.map { |item| item.slice(:type) }, key => value }) }
      of_series = series.to_a.flat_map { |item| item.except(:type).filter_map { |key, value| check.call({ series: [{ **item.slice(:type), key => value }] }) } }
      of_chart + of_series
    end
    all = { category_axis: {}, value_axis: { min: 1 }, secondary_value_axis: false, series_axis: {}, bubble_3d: false }
    dropped = { %i[pie pie3d doughnut of_pie] => all.keys, %i[surface surface3d] => [:bubble_3d], %i[bubble] => [:series_axis], %i[bar3d line3d area3d] => [:bubble_3d],
                %i[column bar line area scatter radar stock combo] => %i[series_axis bubble_3d] }
    dropped.each do |types, keys|
      types.each do |type|
        shown = { column: :bar, combo: :bar }.fetch(type, type)
        assert_equal(keys.map { |key| "#{key} for chart with series of type #{shown.inspect}" }, unused.call(type, **all))
      end
    end
    line_only = { high_low_lines: true, drop_lines: true, marker: true }
    assert_equal([], unused.call(:line, **line_only))
    assert_equal(["high_low_lines for chart with series of type :area", "marker for chart with series of type :area"], unused.call(:area, **line_only).sort)
    assert_equal([], unused.call(:combo, series: [{ type: :column }, { type: :line }], overlap: 5, **line_only))
    marked = { marker: { symbol: :circle }, smooth: true, trendlines: [{}], error_bars: nil, invert_if_negative: false }
    assert_equal([], unused.call(:scatter, series: [marked]))
    assert_equal(%w[error_bars marker smooth].map { |key| "#{key} for chart series of type :pie" }, unused.call(:pie, series: [{ **marked, trendlines: nil, error_bars: [{}] }]).uniq.sort)
    assert_equal([], unused.call(:pie, value_axis: nil, title: "T"))
    assert_equal([], unused.call(:pie, value_axis: {}, series: [{}, { type: :line }]))
    assert_equal(["value_axis for chart with series of type :doughnut"], unused.call(:doughnut, value_axis: {}, series: []))
    assert_equal(["value_axis for chart with series of type :pie, :doughnut"], unused.call(:line, value_axis: {}, series: [{ type: :pie }, { type: :doughnut }, { type: :pie }]))
    assert_equal([], unused.call(nil, value_axis: {}, series: nil))
    assert_nothing_raised { helpers.check_chart_keywords({ value_axis: {} }) }
    second = { secondary_axis: true }
    assert_equal(["secondary_axis for chart series of type :pie"], unused.call(:combo, series: [{ **second, type: :line }, { **second, type: :pie }, { secondary_axis: false, type: :pie }]))
  end

  test "chart_options_of_type keeps the options that a series of the type takes" do
    chart = { title: "T", overlap: 5, drop_lines: nil, marker: false }
    series = { values: "S!A1", smooth: false, shape: :box }
    assert_equal([{ title: "T", overlap: 5 }, { values: "S!A1", shape: :box }], helpers.chart_options_of_type(:bar, chart, series))
    assert_equal([{ title: "T", drop_lines: nil, marker: false }, { values: "S!A1", smooth: false }], helpers.chart_options_of_type(:line, chart, series))
  end

  test "only bars and columns stand beside each other, and stacked ones on each other" do
    refused = lambda do |type, *series, **chart|
      given = { type: type, **chart, series: series }
      said = [rejection { helpers.check_clustered_lines(given, helpers.chart_series_types(given)) }, rejection { helpers.check_chart_keywords(given) }].uniq
      assert_equal(1, said.size, given.inspect)
      said[0]&.slice(/\A(.*); it is that of bars and columns\z/, 1)
    end
    clustered = { grouping: :clustered }
    %i[bar column bar3d column3d].each { |type| assert_nil(refused.call(type, **clustered), type) }
    %i[line area line3d area3d].each { |type| assert_equal("chart grouping: :clustered is not written for type #{type.inspect}", refused.call(type, **clustered)) }
    assert_equal([nil, nil], [refused.call(:line), refused.call(:line, grouping: :stacked)])
    bar = { type: :bar }
    line = { type: :line }
    assert_equal([nil, "chart grouping: :clustered is not written for type :area"], [refused.call(:combo, bar, line, **clustered), refused.call(:combo, { type: :area }, line, **clustered)])
    assert_equal("chart series grouping: :clustered is not written for type :line", refused.call(:combo, { **bar, **clustered }, { **line, **clustered }))
    assert_nil(refused.call(:combo, { **bar, **clustered }, { **line, grouping: :stacked }))

    overlap = ->(type, *series, **chart) { helpers.stacked_chart({ type: type, **chart, series: series })[:overlap] }
    stacked = { grouping: :stacked }
    assert_equal([100, 100, 100, 100], [overlap.call(:bar, **stacked), overlap.call(:column, grouping: :percent_stacked), overlap.call(:bar, {}, **stacked), overlap.call(:combo, line, { type: :column, **stacked })])
    assert_equal([nil] * 5, [overlap.call(:bar), overlap.call(:bar, **clustered), overlap.call(:line, **stacked), overlap.call(:combo, { **line, **stacked }, bar), overlap.call(:bar, clustered, **stacked)])
    assert_equal({ type: :bar, **stacked, overlap: 0 }, helpers.stacked_chart({ type: :bar, **stacked, overlap: 0 }))
    assert_equal(100, helpers.stacked_chart({ type: :bar, **stacked })[:overlap])
  end

  test "check_chart_keywords raises for the units of an axis without a unit" do
    said = ->(units, **chart) { rejection { helpers.check_chart_keywords({ type: :scatter, value_axis: { display_units: units }, **chart }) } }
    message = "chart value_axis display_units has no built_in_unit: and no custom_unit:, and is not written to the file"
    [{}, { label: {} }].each { |units| assert_equal(message, said.call(units, category_axis: { type: :date })) }
    [{ built_in_unit: :thousands }, { custom_unit: 5 }].each { |units| assert_nil(said.call(units)) }
    # The axes after one of dates are checked too.
    axes = { category_axis: { type: :date }, series: [{}, { secondary_axis: true }], secondary_value_axis: { crosses: :max, crosses_at: 1 } }
    assert_equal("keyword :crosses_at for chart secondary_value_axis with crosses: is not written to the file", said.call({ custom_unit: 5 }, **axes))
  end

  test "chart_font takes the keys that a font of a chart has, in a Hash or in a value object" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    font = Xlsxrb::Elements::DrawingFont
    given = ->(value) { helpers.chart_font(:font, value, %i[legend font]) }
    themed = { color: { scheme: :accent1, alpha: 50 }, size: 9 }
    own = font.new(**themed)
    assert_same(own, given.call(own))
    assert_equal([own, own, font.new(color: { rgb: "FF0000" })], [given.call(themed), given.call(themed.transform_keys(&:to_s)), given.call({ color: :red })])
    assert_equal([nil, nil, nil], [false, {}, { color: nil, size: nil }].map(&given))
    [1, true, nil].each { |value| assert_equal("chart legend font: takes a Hash, got #{value.inspect}", rejection { given.call(value) }) }
    [{ strike: :single_strike }, font.new(strike: :single_strike)].each { |value| assert_equal("keyword :strike for chart legend font is not written to the file", rejection { given.call(value) }) }
    clear = { color: { rgb: "FF0000", alpha: 50 } }
    [clear, font.new(**clear)].each do |value|
      assert_equal("chart legend: { font: { color: } } takes alpha: and transforms: with scheme: only; with rgb: they are not available for chart yet", rejection { given.call(value) })
    end
    assert_equal("unknown keyword: :x for chart legend: { font: { color: } }", rejection { given.call({ color: { x: 1 } }) })
    assert_match(/\AInvalid chart legend: { font: { color: } }: 1 /, rejection { given.call({ color: 1 }) })
  end

  test "check_chart_keywords raises for a value axis that no series is drawn on" do
    # What each axis given alone is rejected with.
    unused = lambda do |series:, **axes|
      axes = { nil => nil } if axes.empty?
      axes.filter_map { |axis, value| rejection { helpers.check_chart_keywords({ type: :line, series: series, axis => value }.compact) }&.slice(/\Akeyword :(.*) is not written/, 1) }
    end
    second = { secondary_axis: true }
    axes = { value_axis: { min: 1 }, secondary_value_axis: { min: 1 } }
    no_second = ["secondary_value_axis for chart without a series with secondary_axis: true"]
    [nil, [], [{}], [{}, { secondary_axis: false }], [{}, { type: :pie }]].each { |series| assert_equal(no_second, unused.call(series: series, **axes)) }
    assert_equal(["value_axis for chart whose series all have secondary_axis: true"], unused.call(series: [second], **axes))
    assert_equal(["value_axis for chart whose series all have secondary_axis: true"], unused.call(series: [second, { type: :pie }, second], **axes))
    assert_equal([], unused.call(series: [{}, second], **axes))
    [nil, false].each { |axis| assert_equal([], unused.call(series: [{}], value_axis: axis, secondary_value_axis: axis) + unused.call(series: [second], value_axis: axis, secondary_value_axis: axis)) }
    assert_equal([], unused.call(series: [{ type: :doughnut }, {}]))
    assert_equal(%w[value_axis secondary_value_axis].map { |key| "#{key} for chart with series of type :pie" }.sort, unused.call(series: [{ type: :pie }], **axes).sort)
  end

  test "check_chart_keywords raises for the keywords of an axis that another one leaves out" do
    # What each keyword of the category axis given alone, or a whole axis, is rejected with.
    unused = lambda do |type: :line, series: [{}], category_axis: {}, **axes|
      kind = category_axis.slice(:type, :crosses)
      parts = category_axis.except(*kind.keys).map { |key, value| { category_axis: { **kind, key => value } } } + axes.map { |axis, value| { axis => value } }
      parts.filter_map { |part| rejection { helpers.check_chart_keywords({ type: type, series: series, **part }) }&.slice(/\Akeyword :(.*) is not written/, 1) }
    end
    units = { base_time_unit: :days, major_time_unit: :months, minor_time_unit: :days, major_unit: 1, minor_unit: 1 }
    [{}, { type: :category }].each { |type| assert_equal(units.keys.map { |key| "#{key} for chart category_axis without type: :date" }, unused.call(category_axis: { **units, **type })) }
    assert_equal([], unused.call(category_axis: { **units, type: :date }, value_axis: { major_unit: 1, minor_unit: 1 }, title: { type: :line }))
    assert_equal([], unused.call(category_axis: { major_unit: nil }))
    labels = { auto: false, label_alignment: :center, label_offset: 10, tick_label_skip: 2, tick_mark_skip: 2, no_multi_level_labels: true }
    names = %w[auto label_alignment label_offset tick_label_skip tick_mark_skip no_multi_level_labels]
    days = units.keys.first(3).map { |key| "#{key} for chart category_axis without type: :date" }
    %i[scatter bubble].each do |type|
      assert_equal(days + names.map { |name| "#{name} for chart category_axis with series of type #{type.inspect}" }, unused.call(type: type, category_axis: { **units, **labels }))
    end
    both = [{ type: :scatter }, { type: :bubble }, { type: :scatter }]
    numbers = { cross_between: :mid_category, display_units: { built_in_unit: :thousands } }
    %i[scatter bubble].each { |type| assert_equal([], unused.call(type: type, category_axis: numbers)) }
    [nil, :date].each do |kind|
      assert_equal(numbers.keys.map { |name| "#{name} for chart category_axis with series of type :bar" }, unused.call(type: :bar, category_axis: { **numbers, type: kind }))
    end
    assert_equal(["auto for chart category_axis with series of type :scatter, :bubble"], unused.call(type: :combo, series: both, category_axis: { auto: true, label_offset: nil }))
    assert_equal([], unused.call(type: :scatter, category_axis: { **units, **labels, type: :date }))
    assert_equal([], unused.call(series: [{ type: :scatter }, {}], category_axis: labels))
    assert_equal([], unused.call(category_axis: labels))
    both = { crosses: :max, crosses_at: 5 }
    assert_equal(%w[category_axis value_axis secondary_value_axis].map { |axis| "crosses_at for chart #{axis} with crosses:" }, unused.call(value_axis: both, secondary_value_axis: both, category_axis: both, series: [{}, { secondary_axis: true }]))
    [{ crosses: :max }, { crosses_at: 5 }, { crosses: nil, crosses_at: 5 }, { crosses: :max, crosses_at: nil }].each { |axis| assert_equal([], unused.call(value_axis: axis, category_axis: axis)) }
  end

  test "check_pivot_table_values raises for a value of another type, and for items without a field" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    rejected = lambda do |data: {}, **options|
      rejection { helpers.normalize_pivot_table_options("A1:C4", row_fields: [0], data_fields: [{ field: 2, **data }], **options) }
    end
    {
      { column_grand_totals: 1 } => "column_grand_totals: takes true or false, got 1", { indent: "x" } => 'indent: takes an Integer in 0..4294967295, got "x"',
      { created_version: 256 } => "created_version: takes an Integer in 0..255, got 256", { cache: { record_count: "x" } } => 'cache record_count: takes an Integer in 0..4294967295, got "x"',
      { style_info: { name: "S", show_column_stripes: 0 } } => "style_info show_column_stripes: takes true or false, got 0",
      { data: { number_format_id: "x" } } => 'data_fields number_format_id: takes an Integer in 0..4294967295, got "x"',
      { data: { base_field: 1.5 } } => "data_fields base_field: takes an Integer in -2147483648..2147483647, got 1.5",
      { data: { show_data_as: :bogus } } => "data_fields show_data_as: takes one of :normal, :difference, :percent, :percent_difference, :run_total, :percent_of_row, :percent_of_column, :percent_of_total, :index, got :bogus",
      { items: { 0 => [1], "a" => [1] } } => 'items: takes the 0-based index of a field for each list, got "a"'
    }.each { |options, message| assert_equal("pivot_table #{message}", rejected.call(**options)) }
    { cache_id: 3, sheet: "S" }.each { |key, value| assert_equal("keyword :#{key} for pivot_table is not written to the file", rejected.call(key => value)) }
    [{}, { cache_id: nil, sheet: nil }, { items: { 0 => [1] }, column_grand_totals: false, indent: 0, created_version: 255, style_info: { name: "S" } }, { style_info: "S" },
     { data: { show_data_as: :percent_of_total, base_field: -1 } }, { data: { show_data_as: :index } }].each { |options| assert_nil(rejected.call(**options)) }
    { "percentOfTotal" => :percent_of_total, percentDiff: :percent_difference, "index" => :index }.each do |token, symbol|
      assert_equal("Invalid show_data_as: #{token.inspect} of pivot_table data_fields; use #{symbol.inspect}", rejected.call(data: { show_data_as: token }))
    end
  end

  test "pivot_axes gives two or more data fields a place among the columns or the rows" do
    axes = ->(rows, columns, count, on_rows = nil) { helpers.pivot_axes(rows, columns, count, on_rows) }
    assert_equal([[0], []], axes.call([0], [], 1, true))
    assert_equal([[0], []], axes.call([0], [], 0))
    assert_equal([[0], [1, -2]], axes.call([0], [1], 2))
    assert_equal([[0], [-2]], axes.call([0], [], 3, false))
    assert_equal([[0, -2], [1]], axes.call([0], [1], 2, true))
    assert_equal([[0, -2], [1]], axes.call([0, -2], [1], 2))
    assert_equal([[0], [-2, 1]], axes.call([0], [-2, 1], 2, true))
    options = ->(**given) { helpers.normalize_pivot_table_options("A1:C4", row_fields: [0], data_fields: [1, 2], **given).values_at(:row_fields, :column_fields) }
    assert_equal([[0], [-2]], options.call)
    assert_equal([[0, -2], []], options.call(data_on_rows: true))
    assert_equal([[0], [-2]], options.call(data_on_rows: false))
  end

  test "pivot_field_count counts the names, the columns of the source, or the fields in use" do
    count = ->(source, names, used) { helpers.pivot_field_count(source, names, used) }
    assert_equal(2, count.call("S!A1:D4", %w[a b], [0]))
    { "A1:C4" => 3, "S!B2:D9" => 3, "'a!b'!$B$2:$C$9" => 2, "S!B2" => 1 }.each { |source, columns| assert_equal(columns, count.call(source, nil, [0, 7])) }
    assert_equal(6, count.call(nil, nil, [0, 5, -2]))
    assert_equal(3, count.call("Table1", nil, [0, 1, 1, -2]))
    assert_equal(1, count.call("S!", nil, [0]))
    assert_equal(1, count.call(nil, nil, []))
    assert_equal(1, helpers.pivot_field_count(nil, nil))
  end

  test "check_pivot_table_shapes! names an option that is not of the kind it has" do
    check = ->(options) { helpers.check_pivot_table_shapes!(options) }
    assert_equal(helpers.const_get(:PIVOT_TABLE_SHAPES), check.call({}))
    good = { items: { 0 => %w[a], 1 => nil }, field_attrs: [{}, nil], fields: [{ name: "a" }], cache: { fields: 1 } }
    own = { items: Class.new(Hash)[0 => Class.new(Array).new(["a"])], fields: Class.new(Array).new([Class.new(Hash).new]) }
    [good, own, { items: nil, field_attrs: { 0 => {} }, fields: [], cache: {} }].each { |options| assert_nothing_raised { check.call(options) } }
    {
      { items: [["a"]] } => 'items: takes a Hash of an Array for each field, got [["a"]]', { items: { 0 => 1 } } => "items: takes a Hash of an Array for each field, got {0 => 1}",
      { items: Class.new(Hash)[2 => 1] } => "items: takes a Hash of an Array for each field, got {2 => 1}",
      { items: false } => "items: takes a Hash of an Array for each field, got false", { field_attrs: { 0 => 1 } } => "field_attrs: takes a Hash of a Hash for each field, got {0 => 1}",
      { field_attrs: 1 } => "field_attrs: takes a Hash of a Hash for each field, got 1", { fields: {} } => "fields: takes an Array of Hashes, got {}",
      { fields: [1] } => "fields: takes an Array of Hashes, got [1]", { cache: [] } => "cache: takes a Hash, got []",
      { cache: "a" } => 'cache: takes a Hash, got "a"'
    }.each do |options, message|
      assert_raise(ArgumentError.new("pivot_table #{message}")) { check.call(options) }
      assert_raise(ArgumentError.new("pivot_table #{message}")) { helpers.normalize_pivot_table_options("A1:B2", row_fields: [0], data_fields: [1], **options) }
    end
  end

  test "check_pivot_field_list! takes a list of fields only" do
    [[], [0], 0..1, Class.new(Array).new(["a"])].each { |fields| assert_nil(helpers.check_pivot_field_list!(:row_fields, fields)) }
    ["a", 0, nil, { field: "c" }, Class.new(Hash)[field: "c"]].each do |fields|
      assert_raise(ArgumentError.new("pivot_table row_fields: takes an Array of fields, got #{fields.inspect}")) { helpers.check_pivot_field_list!(:row_fields, fields) }
    end
  end

  test "a pivot table names the keyword whose fields are not a list" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    { row_fields: "a", data_fields: "c" }.each do |key, fields|
      assert_raise(ArgumentError.new("pivot_table #{key}: takes an Array of fields, got #{fields.inspect}")) do
        helpers.normalize_pivot_table_options("A1:C4", row_fields: [0], data_fields: [1], field_names: %w[a b c], key => fields)
      end
    end
  end
end

class DslHelpersSettingsTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers::Settings*"
  cover "Xlsxrb::DslHelpers.with_selection"

  test "Settings raises when a method gives a setting that is given" do
    again = ->(name) { ArgumentError.new("#{name} is already given; give every option in one call, or replace the setting with #{name} = { ... }") }
    settings = Xlsxrb::DslHelpers::Settings.new
    settings.called(:page_setup)
    settings.called(:page_margins)
    2.times { assert_raise(again.call(:page_setup)) { settings.called(:page_setup) } }

    [nil, false, {}, []].each do |empty|
      settings.assigned(:page_setup, empty)
      settings.called(:page_setup)
    end
    [{ scale: 50 }, true, 1].each do |value|
      settings.assigned(:sheet_view, value)
      assert_raise(again.call(:sheet_view)) { settings.called(:sheet_view) }
    end
  end

  test "with_selection adds the selection of a pane and takes no second one" do
    helper = Xlsxrb::DslHelpers.method(:with_selection)
    first = { active_cell: "A1", pane: nil }
    right = { active_cell: "B1", pane: :top_right }
    assert_same(first, helper.call(nil, first))
    assert_equal([first, right], helper.call(first, right))
    assert_equal([right, first], helper.call([right], first))

    again = { active_cell: "C1", pane: :top_left }
    error = ArgumentError.new("The pane :top_left already has a selection; give the cell and the range in one call, or replace the selections with selection = { ... }")
    assert_raise(error) { helper.call([first, right], again) }
    assert_raise(error) { helper.call(again, first) }
  end
end

class DslHelpersFilterTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.given_auto_filter"
  cover "Xlsxrb::DslHelpers.filter_criteria"
  cover "Xlsxrb::DslHelpers.filter_parts"
  cover "Xlsxrb::DslHelpers.filter_values"
  cover "Xlsxrb::DslHelpers.typed_filter"
  cover "Xlsxrb::DslHelpers.checked_filter"
  cover "Xlsxrb::DslHelpers.reject_filter_names"
  cover "Xlsxrb::DslHelpers.reject_filter_part"
  cover "Xlsxrb::DslHelpers.check_criterion_values"
  cover "Xlsxrb::DslHelpers.hold_filter_column"
  cover "Xlsxrb::DslHelpers.filter_column_key"
  cover "Xlsxrb::DslHelpers.filter_column_place"
  cover "Xlsxrb::DslHelpers.placed_filter_columns"
  cover "Xlsxrb::DslHelpers.check_filter_columns"
  cover "Xlsxrb::DslHelpers.hold_table_filter!"
  cover "Xlsxrb::DslHelpers.table_filter_options!"
  cover "Xlsxrb::DslHelpers.image_file"

  setup do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    @helpers = Xlsxrb::DslHelpers
    @elements = Xlsxrb::Elements
    @a = { type: :filters, values: ["a"] }
  end

  # The value of the block, or the message of the ArgumentError that it raises.
  def outcome
    yield
  rescue ArgumentError => e
    e.message
  end

  # What a message says that a keyword with the Symbols of the category takes.
  def rejected_form(category)
    "takes #{@elements::Enums.form(category, "x")}"
  end

  test "given_auto_filter gives the range, and the criteria and the order when one of them is given" do
    sorted = { ref: "A2:B2", conditions: [{ ref: "A2:A2" }] }
    {
      nil => { ref: nil }, "a1:$b$2" => { ref: "A1:B2" }, { ref: "a1:b2" } => { ref: "A1:B2" },
      { ref: "A1:B2", filter_columns: { 0 => ["a"], "b" => { blank: true } }, sort_state: sorted } => { ref: "A1:B2", filter_columns: { 0 => @a, "B" => { type: :filters, values: [], blank: true } }, sort_state: sorted },
      { ref: "A1:B2", sort_state: @elements::SortState.new(ref: "A2:B2") } => { ref: "A1:B2", filter_columns: {}, sort_state: { ref: "A2:B2", conditions: [] } },
      @elements::AutoFilter.new(ref: "A1:B2", filter_columns: { 1 => ["a"] }) => { ref: "A1:B2", filter_columns: { 1 => @a }, sort_state: nil },
      { ref: "A1:B2", filter_columns: nil } => { ref: "A1:B2", filter_columns: {}, sort_state: nil },
      { filter_columns: {} } => "auto_filter has no ref:, the range that is filtered",
      { ref: "A1:B2", filter_columns: [1] } => "auto_filter filter_columns: takes a Hash of criteria by the index of their column in the range, or by its letter, got [1]",
      { ref: "A1:B2", sort_state: "A1" } => 'auto_filter sort_state: takes a Hash of ref: and conditions:, or an Elements::SortState, got "A1"',
      { ref: "A1:B2", x: 1 } => "unknown keyword: :x for auto_filter"
    }.each { |given, held| assert_equal(held, outcome { @helpers.given_auto_filter(given) }, given.inspect) }
    assert_true(["A1:B2", { ref: "A1:B2" }].all? { |given| @helpers.given_auto_filter(given)[:ref].frozen? })
  end

  test "filter_criteria gives one form for the criteria of a column" do
    date = { year: 2024, date_time_grouping: :year }
    conditions = [{ operator: :greater_than, value: 1 }, { value: 2, operator: :less_than }]
    {
      "a" => @a, 1 => { type: :filters, values: ["1"] }, ["a", 1] => { type: :filters, values: %w[a 1] }, [] => {}, @elements::FilterColumn.new(column_id: 0, filters: ["a"]) => @a,
      { "type" => :custom, operator: :greater_than, value: 3 } => { type: :custom, operator: :greater_than, value: "3" }, { "type" => "top10", "value" => 3 } => { type: :top10, value: 3 },
      { top10: @elements::Top10Filter.new(value: 3, percent: true) } => { type: :top10, percent: true, value: 3 }, { top10: { value: 3 } } => { type: :top10, value: 3 },
      { custom_filters: conditions, custom_filters_and: true } => { type: :custom, filters: [{ operator: :greater_than, value: "1" }, { operator: :less_than, value: "2" }], and: true },
      { custom_filters: conditions.map { |part| @elements::CustomFilter.new(**part) } } => { type: :custom, filters: [{ operator: :greater_than, value: "1" }, { operator: :less_than, value: "2" }] },
      { date_group_items: [{ "year" => 2024, "date_time_grouping" => :year }] } => { type: :filters, values: [], date_group_items: [date] }, { "dynamic_filter" => { "type" => :today } } => { type: :dynamic, dynamic_type: :today },
      { date_group_items: [date] } => { type: :filters, values: [], date_group_items: [date] },
      nil => "filter_column: takes a Hash of criteria, an Array of values, or one value, got nil",
      { custom_filters: [{ value: "1" }] * 3 } => "filter_column custom_filters: takes one or two conditions, got #{([{ value: "1" }] * 3).inspect}"
    }.each { |given, spec| assert_equal(spec, outcome { @helpers.filter_criteria(given) }, given.inspect) }
    held = @helpers.filter_criteria(custom_filters: conditions)
    assert_true([held, held[:filters], held[:filters][0]].all?(&:frozen?))
    { 5 => "5", [1] => "[1]", { year: 1 } => { year: 1 }.inspect }.each do |given, shown|
      assert_match(/\Afilter_column date_group_items: takes an Array of Hashes of .*year:.*, got #{Regexp.escape(shown)}\z/, outcome { @helpers.filter_criteria({ type: :filters, date_group_items: given }) })
    end
    assert_match(/\A.*:x.* filter_column date_group_items/, outcome { @helpers.filter_criteria({ type: :filters, date_group_items: [{ year: 1, x: 2 }] }) })
  end

  test "filter_criteria takes the values and the options of the type, and names what a type does not have" do
    context = "filter_column type:"
    types = "(expected one of :filters, :custom, :dynamic, :top10, :color_filter, :icon_filter)"
    {
      ["a", 1, true] => { type: :filters, values: %w[a 1 true] }, { type: :filters } => {}, ["a", nil] => "filter_column filters: takes an Array of texts and numbers, got [\"a\", nil]",
      { type: :filters, filters: ["a"] } => "keyword :filters for #{context} :filters is not written to the file; use :filters without type:", { type: :top10, values: ["a"] } => "keyword :values for #{context} :top10 is not written to the file",
      { type: :custom, value: 1, show_button: false, hidden_button: true } => { type: :custom, operator: nil, value: "1", hidden_button: true, show_button: false },
      { type: :custom, value: 1, x: nil } => "unknown keyword: :x for #{context} :custom", { type: :custom, value: 1, values: ["a"] } => "keyword :values for #{context} :custom is not written to the file",
      { dynamic_filter: { type: :today, value: "x" } } => "filter_column dynamic_filter value: takes a finite number, got \"x\"", { dynamic_filter: { type: :later } } => "filter_column dynamic_filter type: #{rejected_form(:dynamic_filter_type)}, got :later",
      { type: :top10, value: "x" } => "#{context} :top10 value: takes a finite number, got \"x\"", { type: :color_filter, cell_color: 1 } => "#{context} :color_filter cell_color: takes true or false, got 1",
      { type: :filters, calendar_type: "x" } => "#{context} :filters calendar_type: #{rejected_form(:calendar_type)}, got \"x\"", { type: :filters, date_group_items: [{ year: "x" }] } => "filter_column date_group_items year: takes an Integer in 0..65535, got \"x\"",
      { type: :bogus } => "unknown filter type: :bogus #{types}", { type: "bogus" } => "unknown filter type: \"bogus\" #{types}"
    }.each { |given, spec| assert_equal(spec, outcome { @helpers.filter_criteria(given) }, given.inspect) }
  end

  test "filter_criteria names the keyword that replaces one of 0.3.x, also in a part" do
    old = ->(key, where, new) { "unknown keyword: :#{key} for filter_column #{where}; use :#{new}" }
    {
      { type: :custom, val: 1 } => old.call(:val, "type: :custom", :value), { "type" => "color_filter", "dxf_id" => 1 } => old.call(:dxf_id, "type: :color_filter", :differential_format_id), { type: :custom, filters: [{ value: 1 }, { val: 1 }] } => old.call(:val, "type: :custom filters", :value),
      { custom_filters: [{ value: 1 }, { "val" => 1 }] } => old.call(:val, "custom_filters", :value), { dynamic_filter: { max_val: 1 } } => old.call(:max_val, "dynamic_filter", :max_value), { top10: { filter_val: 1 } } => old.call(:filter_val, "top10", :filter_value),
      { color_filter: { dxf_id: 1 } } => old.call(:dxf_id, "color_filter", :differential_format_id), { val: 1 } => "unknown keyword: :val for Xlsxrb::Elements::FilterColumn"
    }.each { |given, message| assert_equal(message, outcome { @helpers.filter_criteria(given) }, given.inspect) }
  end

  test "a filter column is given by its letter or its index, the later criteria replace the earlier ones, and it is placed in the range" do
    columns = {}
    [["b", 1], [0, 2], [:B, 3]].each { |column, criteria| @helpers.hold_filter_column(columns, column, criteria) }
    assert_equal([[0, 2], ["B", 3]], columns.to_a)
    { "A1:C3" => { 0 => 2, 1 => 3 }, "B2:C3" => { 0 => 3 }, "C1:C3" => { 0 => 2 }, nil => { 0 => 2, 1 => 3 } }.each { |range, placed| assert_equal(placed, @helpers.placed_filter_columns(columns, range), range.inspect) }
    { 1 => 'Invalid column letter: "1"; pass an Integer for a column index', "A1" => 'Invalid column letter: "A1"' }.each { |column, message| assert_equal(message, outcome { @helpers.filter_column_key(column.to_s) }) }
  end

  test "check_filter_columns raises for a column beside the range" do
    {
      [{}, nil] => nil, [{ 0 => 1, 1 => 1, "B" => 1, "C" => 1 }, "B1:C2"] => :fine, [{ "A" => 1 }, "??"] => nil,
      [{ 0 => 1 }, nil] => "filter_column is given on a sheet without an auto_filter, and is not written",
      [{ 0 => 1, 2 => 1 }, "B1:C2"] => "filter_column 2 filters nothing; the auto_filter on B1:C2 has 2 columns, counted from 0",
      [{ "A" => 1 }, "B1:C2"] => 'filter_column "A" filters nothing; the auto_filter on B1:C2 has the columns B to C',
      [{ "D" => 1 }, "B1:C2"] => 'filter_column "D" filters nothing; the auto_filter on B1:C2 has the columns B to C'
    }.each do |(columns, range), result|
      found = outcome { @helpers.check_filter_columns(columns, range) }
      assert_equal(result, result == :fine && !found.is_a?(String) ? :fine : found, [columns, range].inspect)
    end
  end

  test "hold_table_filter! puts the criteria of a filter beside its range" do
    range = { ref: "A1:B2" }
    held = @elements::AutoFilter.new(**range, filter_columns: { 0 => ["a"] }, sort_state: { ref: "A2:B2" })
    form = "table auto_filter: takes true, false, an Elements::AutoFilter, or a Hash of ref:, got"
    {
      {} => {}, { auto_filter: true } => { auto_filter: true }, { auto_filter: false } => { auto_filter: false }, { auto_filter: { ref: "A1:B2" } } => { auto_filter: range },
      { auto_filter: held } => { auto_filter: range, filter_columns: held.to_h[:filter_columns], sort_state: { ref: "A2:B2" } },
      { auto_filter: { **range, filter_columns: { 0 => ["a"] } }, filter_columns: { 0 => { filters: ["a"] } } } => { auto_filter: range, filter_columns: { 0 => { filters: ["a"] } } },
      { auto_filter: { **range, filter_columns: { 0 => ["a"] } }, sort_state: { ref: "A2:B2" } } => { auto_filter: range, sort_state: { ref: "A2:B2" }, filter_columns: { 0 => ["a"] } },
      { auto_filter: { **range, filter_columns: { 0 => ["a"] } }, filter_columns: { 0 => ["b"] } } => "table is given filter_columns: and an auto_filter: with other filter_columns; give one of them",
      { auto_filter: { **range, sort_state: { ref: "A2:B2" } }, sort_state: { ref: "A2:A2" } } => "table is given sort_state: and an auto_filter: with other sort_state; give one of them",
      { auto_filter: "A1" } => "#{form} \"A1\"", { auto_filter: {} } => "#{form} {}", { auto_filter: { **range, x: 1 } } => "unknown keyword: :x for table auto_filter"
    }.each { |given, result| assert_equal(result, outcome { given.dup.tap { |opts| @helpers.hold_table_filter!(opts) } }, given.inspect) }
  end

  test "table_filter_options! gives the criteria and the order of a table one form" do
    a = { 1 => ["a"] }
    form = "table filter_columns takes a Hash of criteria by the 0-based index of their column in the table, got"
    unfiltered = "filter_columns is given for the table on B1:C3, which has no filter, and is not written"
    {
      {} => {}, { filter_columns: a } => { filter_columns: { 1 => @a } }, { auto_filter: false, filter_columns: {} } => { auto_filter: false, filter_columns: {} },
      { header_row_count: 1, filter_columns: a } => { header_row_count: 1, filter_columns: { 1 => @a } },
      { header_row_count: 0, auto_filter: { ref: "B1:C3" }, filter_columns: a } => { header_row_count: 0, auto_filter: { ref: "B1:C3" }, filter_columns: { 1 => @a } },
      { sort_state: { ref: "b2:c3", conditions: [{ ref: "b2:b3" }] } } => { sort_state: { ref: "B2:C3", conditions: [{ ref: "B2:B3" }] } },
      { sort_state: @elements::SortState.new(ref: "B2:C3") } => { sort_state: { ref: "B2:C3", conditions: [] } },
      { filter_columns: { 0 => ["a"], 2 => ["a"] } } => "filter_columns 2 filters nothing; the table on B1:C3 has 2 columns, counted from 0",
      { filter_columns: { -1 => ["a"] } } => "#{form} #{{ -1 => ["a"] }.inspect}", { filter_columns: { 0 => ["a"], "B" => ["a"] } } => "#{form} #{{ 0 => ["a"], "B" => ["a"] }.inspect}", { filter_columns: [1] } => "#{form} [1]",
      { auto_filter: false, filter_columns: a } => unfiltered, { header_row_count: 0, filter_columns: a } => unfiltered, { header_row_count: 0, auto_filter: true, filter_columns: a } => unfiltered,
      { sort_state: "B2" } => 'table sort_state: takes a Hash of ref: and conditions:, or an Elements::SortState, got "B2"'
    }.each { |given, result| assert_equal(result, outcome { given.dup.tap { |opts| @helpers.table_filter_options!(opts, "B1:C3") } }, given.inspect) }
  end

  test "image_file gives the format of an image and what is not off, and rejects what says something else" do
    png = "\x89PNG\r\n\x1A\n\0\0".b
    {
      [nil, {}] => ["png", {}], ["png", {}] => ["png", {}], [nil, { name: "n", description: "d", hidden: true }] => ["png", { name: "n", description: "d", hidden: true }],
      [nil, { hidden: false, macro: "", name: nil }] => ["png", {}], [nil, { data: png, file_data: png, filename: "image1.PNG", content_type: "image/png" }] => ["png", {}], [nil, { name: "", description: "" }] => ["png", { name: "", description: "" }], [nil, { filename: "a", content_type: nil }] => ["png", {}]
    }.each { |(extension, given), result| assert_equal(result, @helpers.image_file(png, extension, given), given.inspect) }
    jpeg = "\xFF\xD8\xFF\xE0\0\0".b
    assert_equal([["jpg", {}], ["jpeg", {}], ["jpeg", {}]], [[nil, {}], [nil, { filename: "a.JPEG" }], ["jpeg", { filename: "a.jpeg" }]].map { |extension, given| @helpers.image_file(jpeg, extension, given) })
    assert_equal('keyword :filename for image is not written to the file; use extension: "jpg"', outcome { @helpers.image_file(jpeg, "jpg", { filename: "a.jpeg" }) })
    assert_equal("unknown keyword: :bogus for image", outcome { @helpers.image_file(png, nil, { bogus: 1 }) })
    [["png", { filename: "a.gif" }], [nil, { filename: "a.gif" }], [nil, { content_type: "image/gif" }], [nil, { data: "x".b }], [nil, { file_data: "x".b }]].each do |extension, given|
      message = outcome { @helpers.image_file(png, extension, given) }
      assert_kind_of(String, message, given.inspect)
      assert_match(/image/, message)
    end
    assert_equal('keyword :filename for image is not written to the file; use extension: "png"', outcome { @helpers.image_file(png, "png", { filename: "a.gif" }) })
    assert_equal("keyword :content_type for image is not written to the file; use the first argument", outcome { @helpers.image_file(png, nil, { content_type: "image/gif" }) })
    assert_equal("keyword :data for image is not written to the file; use the first argument", outcome { @helpers.image_file(png, nil, { data: "x".b }) })
  end
end

# Hashing a password takes about as long as all other tests of this file. These tests are kept out of
# DslHelpersTest, so mutant does not run them for mutations of the other helpers.
class DslHelpersPasswordTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.normalize_protection_options"
  cover "Xlsxrb::DslHelpers.normalize_workbook_protection"
  cover "Xlsxrb::DslHelpers.hash_password_option"
  cover "Xlsxrb::DslHelpers.validate_legacy_password_hash!"

  test "normalize_protection_options hashes plain text password" do
    # A plain-text password of 4 hex digits is hashed like any other (ADR 0031)
    opts = { allow_select_locked_cells: false, password: "04B2" }
    normalized = Xlsxrb::DslHelpers.normalize_protection_options(opts)

    assert_nil(normalized[:password])
    assert_nil(normalized[:legacy_password_hash])
    assert_equal("SHA-512", normalized[:algorithm_name])
    assert_not_nil(normalized[:hash_value])
    assert_not_nil(normalized[:salt_value])
    assert_equal(100_000, normalized[:spin_count])
    assert_equal(false, normalized[:allow_select_locked_cells])

    # Original opts must not be mutated
    assert_equal("04B2", opts[:password])
    refute(opts.key?(:hash_value))

    # Explicit legacy_password_hash is preserved verbatim
    assert_equal({ legacy_password_hash: "04B2" }, Xlsxrb::DslHelpers.normalize_protection_options({ legacy_password_hash: "04B2" }))

    # Combining password with legacy_password_hash or pre-hashed SHA-512 fields raises ArgumentError
    assert_raises(ArgumentError) { Xlsxrb::DslHelpers.normalize_protection_options({ password: "secret", legacy_password_hash: "04B2" }) }
    assert_raises(ArgumentError) { Xlsxrb::DslHelpers.normalize_protection_options({ password: "secret", hash_value: "already_hashed" }) }
    assert_raises(ArgumentError) { Xlsxrb::DslHelpers.normalize_protection_options({ password: "secret", algorithm_name: "SHA-512" }) }
    assert_raises(ArgumentError) { Xlsxrb::DslHelpers.normalize_protection_options({ password: "secret", salt_value: "salt" }) }
    assert_raises(ArgumentError) { Xlsxrb::DslHelpers.normalize_protection_options({ password: "secret", spin_count: 100 }) }

    # Nil or missing password is allowed and does not hash
    assert_equal({ allow_sort: true }, Xlsxrb::DslHelpers.normalize_protection_options({ "allow_sort" => true }))
    assert_equal({ allow_sort: true, sheet: true }, Xlsxrb::DslHelpers.normalize_protection_options({ allow_sort: true }, element_class: Xlsxrb::Elements::SheetProtection))
    assert_equal({ allow_sort: true, sheet: false }, Xlsxrb::DslHelpers.normalize_protection_options({ allow_sort: true, sheet: false }, element_class: Xlsxrb::Elements::SheetProtection))
    assert_equal({ name: "r", sqref: "A1:B2" }, Xlsxrb::DslHelpers.normalize_protection_options({ name: "r", sqref: "A1:B2" }, element_class: Xlsxrb::Elements::ProtectedRange))

    # Empty or non-String password / legacy_password_hash raises ArgumentError
    err_empty = assert_raises(ArgumentError) { Xlsxrb::DslHelpers.normalize_protection_options({ password: "" }) }
    assert_equal("password must be a non-empty String", err_empty.message)
    err_int = assert_raises(ArgumentError) { Xlsxrb::DslHelpers.normalize_protection_options({ password: 1234 }) }
    assert_equal("password must be a non-empty String", err_int.message)
    err_legacy_empty = assert_raises(ArgumentError) { Xlsxrb::DslHelpers.normalize_protection_options({ legacy_password_hash: "" }) }
    assert_equal("legacy_password_hash must be a 4-character hexadecimal string", err_legacy_empty.message)
    err_legacy_int = assert_raises(ArgumentError) { Xlsxrb::DslHelpers.normalize_protection_options({ legacy_password_hash: 1234 }) }
    assert_equal("legacy_password_hash must be a 4-character hexadecimal string", err_legacy_int.message)
    %w[zzzz CC3D1 CC3].each do |bad_hash|
      assert_raises(ArgumentError, bad_hash) { Xlsxrb::DslHelpers.normalize_protection_options({ legacy_password_hash: bad_hash }) }
      assert_raises(ArgumentError, bad_hash) { Xlsxrb::DslHelpers.normalize_workbook_protection({ legacy_revisions_password_hash: bad_hash }) }
    end
  end

  test "normalize_workbook_protection hashes plain text password and validates password type" do
    hashed = Xlsxrb::DslHelpers.normalize_workbook_protection({ "password" => "ABCD", "lock_structure" => true })
    assert_nil(hashed[:password])
    assert_nil(hashed[:legacy_password_hash])
    assert_equal("SHA-512", hashed[:algorithm_name])
    assert_not_nil(hashed[:hash_value])
    assert_not_nil(hashed[:salt_value])
    assert_equal(100_000, hashed[:spin_count])
    assert_equal(true, hashed[:lock_structure])

    assert_equal({ legacy_password_hash: "ABCD" }, Xlsxrb::DslHelpers.normalize_workbook_protection({ legacy_password_hash: "ABCD" }))
    assert_equal({ legacy_revisions_password_hash: "1234" }, Xlsxrb::DslHelpers.normalize_workbook_protection({ legacy_revisions_password_hash: "1234" }))
    assert_equal({ lock_structure: true }, Xlsxrb::DslHelpers.normalize_workbook_protection({ password: nil, lock_structure: true }))

    assert_raises(ArgumentError) { Xlsxrb::DslHelpers.normalize_workbook_protection({ password: "ABCD", legacy_password_hash: "1234" }) }
    assert_raises(ArgumentError) { Xlsxrb::DslHelpers.normalize_workbook_protection({ password: "ABCD", hash_value: "abc" }) }
    assert_raises(ArgumentError) { Xlsxrb::DslHelpers.normalize_workbook_protection({ legacy_password_hash: "" }) }
    assert_raises(ArgumentError) { Xlsxrb::DslHelpers.normalize_workbook_protection({ legacy_revisions_password_hash: "" }) }

    err_empty = assert_raises(ArgumentError) { Xlsxrb::DslHelpers.normalize_workbook_protection({ password: "" }) }
    assert_equal("password must be a non-empty String", err_empty.message)
    err_int = assert_raises(ArgumentError) { Xlsxrb::DslHelpers.normalize_workbook_protection({ password: 1234 }) }
    assert_equal("password must be a non-empty String", err_int.message)
  end

  test "normalize_workbook_protection locks the structure for a password that comes without a lock" do
    locks = ->(**opts) { Xlsxrb::DslHelpers.normalize_workbook_protection(opts).slice(:lock_structure, :lock_windows, :lock_revision) }
    assert_equal({ lock_structure: true }, locks.call(password: "x"))
    assert_equal({ lock_structure: true }, Xlsxrb::DslHelpers.normalize_workbook_protection({ "password" => "x" }).slice(:lock_structure))
    with_a_lock = Xlsxrb::DslHelpers.normalize_workbook_protection({ password: "x" })
    assert_equal(["SHA-512", String, String], [with_a_lock[:algorithm_name], with_a_lock[:hash_value].class, with_a_lock[:salt_value].class])
    [{ lock_structure: false }, { lock_windows: true }, { lock_revision: true }].each { |lock| assert_equal([lock, lock], [locks.call(password: "x", **lock), locks.call(password: nil, **lock)]) }
    assert_equal([{}, {}], [locks.call(password: nil), locks.call(legacy_password_hash: "CC1D")])
  end

  test "normalize_workbook_protection takes the parts of a hash with the algorithm that made it" do
    { "" => "revisions_", "revisions_" => "" }.each do |prefix, other|
      { hash_value: "YQ==", salt_value: "YQ==", spin_count: 1 }.each do |name, value|
        given = { "#{prefix}#{name}": value }
        with_algorithm = { "#{prefix}algorithm_name": "SHA-512", **given }
        assert_equal(with_algorithm, Xlsxrb::DslHelpers.normalize_workbook_protection(with_algorithm))
        error = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_workbook_protection({ "#{other}algorithm_name": "SHA-512", **given }) }
        assert_equal("workbook_protection #{prefix}#{name}: is not written without #{prefix}algorithm_name:", error.message)
      end
    end
  end

  test "normalize_workbook_protection skips nil legacy hashes, names the key in errors, and rejects password with any pre-hashed field" do
    assert_equal(
      { lock_structure: true, legacy_password_hash: "CC1D", legacy_revisions_password_hash: nil },
      Xlsxrb::DslHelpers.normalize_workbook_protection({ "lock_structure" => true, legacy_password_hash: "CC1D", legacy_revisions_password_hash: nil })
    )
    %i[legacy_password_hash legacy_revisions_password_hash].each do |key|
      assert_raise(ArgumentError.new("#{key} must be a 4-character hexadecimal string")) { Xlsxrb::DslHelpers.normalize_workbook_protection({ key => "XYZ" }) }
    end

    nil_fields = { legacy_password_hash: nil, algorithm_name: nil, hash_value: nil, salt_value: nil, spin_count: nil }
    string_subclass = Class.new(String)
    hashed = Xlsxrb::DslHelpers.normalize_workbook_protection({ password: string_subclass.new("secret"), lock_structure: true, **nil_fields })
    assert_equal({ legacy_password_hash: nil, algorithm_name: "SHA-512", spin_count: 100_000, lock_structure: true }, hashed.except(:hash_value, :salt_value))
    assert_kind_of(String, hashed[:hash_value])
    assert_kind_of(String, hashed[:salt_value])
    assert_equal({ legacy_password_hash: "CC1D" }, Xlsxrb::DslHelpers.normalize_workbook_protection({ legacy_password_hash: string_subclass.new("CC1D") }))

    { legacy_password_hash: "CC1D", algorithm_name: "SHA-512", hash_value: "v", salt_value: "v", spin_count: 100 }.each do |key, value|
      assert_raise(ArgumentError.new("cannot combine password with legacy_password_hash or pre-hashed SHA-512 fields")) do
        Xlsxrb::DslHelpers.normalize_workbook_protection({ password: "x", key => value })
      end
    end
    ["", 5].each do |password|
      assert_raise(ArgumentError.new("password must be a non-empty String")) { Xlsxrb::DslHelpers.normalize_workbook_protection({ password: password }) }
    end
  end

  test "protection options hash a plain password and reject other password fields next to it" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    helpers = Xlsxrb::DslHelpers
    elements = Xlsxrb::Elements
    given = { "password" => Class.new(String).new("secret"), "algorithm_name" => nil }
    normalized = helpers.normalize_protection_options(given)
    assert_equal(%i[algorithm_name hash_value salt_value spin_count], normalized.keys.sort)
    assert_equal("SHA-512", normalized[:algorithm_name])
    assert_equal(%w[password algorithm_name], given.keys)

    ["", 1, false].each do |password|
      assert_raise(ArgumentError.new("password must be a non-empty String")) { helpers.normalize_protection_options({ password: password }) }
    end
    { legacy_password_hash: "ABCD", algorithm_name: "SHA-512", hash_value: "h", salt_value: "s", spin_count: 1 }.each do |key, value|
      assert_raise(ArgumentError.new("cannot combine password with legacy_password_hash or pre-hashed SHA-512 fields"), key.inspect) do
        helpers.normalize_workbook_protection({ password: "x", key => value })
      end
    end
    %i[legacy_password_hash legacy_revisions_password_hash].each do |key|
      [Class.new(String).new("aB09"), nil].each { |value| assert_equal(value, helpers.normalize_workbook_protection({ key => value })[key]) }
      ["ABC", "ABCDE", "ABCG", 1234, :ABC].each do |value|
        assert_raise(ArgumentError.new("#{key} must be a 4-character hexadecimal string")) { helpers.normalize_workbook_protection({ key => value }) }
      end
    end

    assert_equal({ sheet: true }, helpers.normalize_protection_options({}, element_class: elements::SheetProtection))
    assert_equal({ sheet: false }, helpers.normalize_protection_options({ "sheet" => false }, element_class: elements::SheetProtection))
    assert_equal({ name: "r", sqref: "A1" }, helpers.normalize_protection_options({ name: "r", sqref: "A1" }, element_class: elements::ProtectedRange))
    assert_equal({ zzz: 1 }, helpers.normalize_protection_options({ zzz: 1 }))
    assert_raise(ArgumentError.new("unknown keyword: :zzz for Xlsxrb::Elements::SheetProtection")) do
      helpers.normalize_protection_options({ zzz: 1 }, element_class: elements::SheetProtection)
    end
    assert_raise(ArgumentError.new("unknown keyword: :zzz for Xlsxrb::Elements::WorkbookProtection")) { helpers.normalize_workbook_protection({ zzz: 1 }) }
  end
end

# Kept out of DslHelpersTest for the same reason as the tests of passwords.
class DslHelpersMergeRangeIndexTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers::MergeRangeIndex*"

  def merge_index_node(leaf, *bounds)
    index = Xlsxrb::DslHelpers::MergeRangeIndex
    index.const_get(:Node).new(leaf, bounds.map { |rectangle| index.const_get(:Rectangle).new(*rectangle, rectangle.join(",")) })
  end

  def merge_index_bounds(entry)
    [entry.min_row, entry.min_col, entry.max_row, entry.max_col]
  end

  test "MergeRangeIndex bounds overlap exactly when the rectangles share a cell" do
    rectangles = (0..2).to_a.repeated_permutation(4).select { |r1, c1, r2, c2| r1 <= r2 && c1 <= c2 }
    rectangles.product(rectangles) do |first, second|
      nodes = [merge_index_node(true, first), merge_index_node(true, second)]
      assert_equal(Xlsxrb::DslHelpers.ranges_overlap?(first, second), nodes[0].overlaps?(nodes[1]), [first, second].inspect)
    end
  end

  test "MergeRangeIndex nodes cover their entries and measure their growth" do
    node = merge_index_node(true, [5, 6, 7, 8], [4, 7, 5, 9], [6, 2, 9, 3])
    assert_equal([4, 2, 9, 9], merge_index_bounds(node))
    assert_equal(48, node.area)
    { [4, 2, 9, 9] => 0, [5, 5, 6, 6] => 0, [3, 2, 4, 3] => 8, [9, 9, 10, 9] => 8, [4, 1, 4, 2] => 6, [4, 9, 4, 11] => 12, [3, 1, 10, 10] => 32 }.each do |bounds, growth|
      assert_equal(growth, node.enlargement(merge_index_node(true, bounds)), bounds.inspect)
    end
    node.entries = node.entries.first(1)
    assert_equal([5, 6, 7, 8], merge_index_bounds(node))
    node.cover(merge_index_node(true, [6, 7, 9, 7]))
    assert_equal([5, 6, 9, 8], merge_index_bounds(node))
    assert_equal([0, 0, 1_048_575, 16_383], merge_index_bounds(merge_index_node(true, [0, 0, 1_048_575, 16_383])))
  end

  test "MergeRangeIndex adds to the child that grows least, then to the smallest" do
    index = Xlsxrb::DslHelpers::MergeRangeIndex.new
    choose = lambda do |bounds, *children|
      nodes = children.map { |child| merge_index_node(true, child) }
      parent = merge_index_node(false)
      parent.entries = nodes
      nodes.index(index.__send__(:choose_child, parent, merge_index_node(true, bounds).entries.first))
    end
    assert_equal(1, choose.call([10, 0, 10, 0], [0, 0, 1, 1], [8, 0, 9, 0]))
    assert_equal(1, choose.call([10, 0, 10, 0], [0, 0, 8, 99], [9, 0, 9, 90]))
    assert_equal(1, choose.call([3, 3, 3, 3], [0, 0, 9, 9], [2, 2, 4, 4], [1, 1, 5, 5]))
    assert_equal(0, choose.call([2, 0, 2, 0], [0, 0, 1, 0], [3, 0, 4, 0]))
    assert_equal(0, choose.call([1, 0, 1, 0], [0, 0, 0, 16_383], [0, 0, 0, 16_383]))
    assert_equal(1, choose.call([1, 5, 1, 5], [0, 0, 0, 0], [0, 4, 1_048_575, 16_383]))
  end

  test "MergeRangeIndex divides a full node by row or by column" do
    index = Xlsxrb::DslHelpers::MergeRangeIndex.new
    split = lambda do |leaf, rectangles|
      node = merge_index_node(leaf, *rectangles)
      sibling = index.__send__(:split!, node)
      assert_equal([leaf, leaf], [node.leaf, sibling.leaf])
      [node, sibling].each do |part|
        columns = part.entries.map { |entry| merge_index_bounds(entry) }.transpose
        assert_equal([columns[0].min, columns[1].min, columns[2].max, columns[3].max], merge_index_bounds(part))
      end
      [node, sibling].map { |part| part.entries.map(&:range) }
    end
    names = ->(rectangles) { rectangles.map { |rectangle| rectangle.join(",") } }
    [true, false].each do |leaf|
      rows = (0..16).map { |i| [i * 3, 16 - i, (i * 3) + 1, 16 - i] }
      wide = (0..16).map { |i| [i, i % 2, i, 50] }
      tall = (0..16).map { |i| [i % 2, i, 50, i] }
      [rows, wide, tall].each do |rectangles|
        assert_equal([names.call(rectangles.first(8)), names.call(rectangles.drop(8))], split.call(leaf, rectangles.reverse))
      end
      # Equal areas are divided by row.
      diagonal = (0..16).map { |i| [i, 16 - i, i, 16 - i] }
      assert_equal(names.call(diagonal.first(8)), split.call(leaf, diagonal.reverse).first)
    end
  end

  test "MergeRangeIndex#check_and_add! names both ranges and adds only ranges it can read" do
    index = Xlsxrb::DslHelpers::MergeRangeIndex.new
    assert_equal("B2:C3", index.check_and_add!("B2:C3"))
    assert_equal("custom", index.check_and_add!("custom", [9, 9, 9, 9]))
    assert_equal("bad range", index.check_and_add!("bad range"))
    assert_equal("D1", index.check_and_add!("D1", nil))
    assert_raise(ArgumentError.new("Overlapping merged cell ranges: B2:C3 and C3:D4")) { index.check_and_add!("C3:D4") }
    assert_raise(ArgumentError.new("Overlapping merged cell ranges: custom and J10")) { index.check_and_add!("J10") }
    assert_equal("D1:E4", index.check_and_add!("D1:E4"))
  end

  test "MergeRangeIndex starts empty and divides a node that is already overfull" do
    empty = merge_index_node(true)
    assert_equal([1_048_576, 16_384, -1, -1], merge_index_bounds(empty))

    index = Xlsxrb::DslHelpers::MergeRangeIndex.new
    index.instance_variable_set(:@root, merge_index_node(true, *(0..16).map { |row| [row, 0, row, 0] }))
    index.add("A18", [17, 0, 17, 0])
    root = index.instance_variable_get(:@root)
    assert_equal([false, [8, 10]], [root.leaf, root.entries.map { |node| node.entries.size }])
  end

  test "MergeRangeIndex finds what a scan of every range finds and keeps its tree balanced" do
    random = Random.new(20)
    rectangles = (0...20).to_a.product((0...20).to_a).map do |row, column|
      top = (row * 6) + random.rand(3)
      left = (column * 6) + random.rand(3)
      [top, left, top + random.rand(3), left + random.rand(3)]
    end
    index = Xlsxrb::DslHelpers::MergeRangeIndex.new
    assert_nil(index.find_overlap([0, 0, 1_048_575, 16_383]))
    rectangles.shuffle(random: random).each { |bounds| index.add(bounds.join(","), bounds) }

    500.times do
      top = random.rand(125)
      left = random.rand(125)
      query = [top, left, top + random.rand(4), left + random.rand(4)]
      expected = rectangles.select { |bounds| Xlsxrb::DslHelpers.ranges_overlap?(bounds, query) }.map { |bounds| bounds.join(",") }
      found = index.find_overlap(query)
      expected.empty? ? assert_nil(found) : assert_include(expected, found)
    end

    depths = []
    ranges = []
    visit = lambda do |node, depth|
      assert_operator(node.entries.size, :<=, 16)
      assert_operator(node.entries.size, :>=, depth.zero? ? 2 : 8)
      columns = node.entries.map { |entry| merge_index_bounds(entry) }.transpose
      assert_equal([columns[0].min, columns[1].min, columns[2].max, columns[3].max], merge_index_bounds(node))
      if node.leaf
        depths << depth
        ranges.concat(node.entries.map(&:range))
      else
        node.entries.each { |child| visit.call(child, depth + 1) }
      end
    end
    visit.call(index.instance_variable_get(:@root), 0)
    assert_equal([2], depths.uniq)
    assert_equal(rectangles.map { |bounds| bounds.join(",") }.sort, ranges.sort)
  end
end

class DslHelpersConditionalFormatTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.normalize_conditional_format"
  cover "Xlsxrb::DslHelpers.with_one_format"

  setup do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
  end

  # The rule that the options give on A1, without its range, or the message of the ArgumentError that they raise.
  def rule(**options)
    Xlsxrb::DslHelpers.normalize_conditional_format("A1", **options)[0].except(:sqref)
  rescue ArgumentError => e
    e.message
  end

  # What is held of the format that is given to a rule that compares with 1.
  def format_of(**options)
    held = rule(type: :cell_is, operator: :equal, formulas: 1, **options)
    held.is_a?(Hash) ? held.except(:type, :operator, :formulas) : held
  end

  test "a color of a format is taken by its name, and an option that is nil or a part that is false is none" do
    red = "FFFF0000"
    thin = Xlsxrb::Elements::Border.new(top: { style: :thin })
    {
      { fill_color: :red } => { fill_color: red }, { font_color: :red } => { font_color: red }, { font: { color: :red } } => { font: { color: red } }, { fill: { foreground_color: :red } } => { fill: { foreground_color: red } },
      { differential_format: { font: { color: :red }, border: { top: :thin } } } => { differential_format: { font: { color: red }, border: thin } }, { differential_format: { "border" => { "top" => :thin } } } => { differential_format: { border: thin } },
      { font: { "bold" => true } } => { font: { bold: true } }, { fill: { "foreground_color" => "FF0000" } } => { fill: { foreground_color: "FF0000" } },
      { fill_color: nil, bold: nil, font_size: nil } => {}, { font: false, fill: false } => {}, { bold: false, stop_if_true: nil } => { bold: false, stop_if_true: nil }, { differential_format: false } => { differential_format: false }
    }.each { |given, held| assert_equal(held, format_of(**given), given.inspect) }
  end

  test "a format that is not written as it is given is rejected" do
    font = "(expected a Hash such as { name: \"Arial\", size: 12 }, or font_name: \"Arial\")"
    fill = "(expected a Hash such as { pattern_type: :solid, foreground_color: \"FFFF00\" }, or fill_color: \"FFFF00\")"
    {
      { font: 1 } => "Invalid font: 1 #{font}", { fill: 1 } => "Invalid fill: 1 #{fill}", { differential_format: 1 } => "Invalid differential_format: 1 (expected a Hash such as { border: { top: { style: :thin } } })",
      { font: { name: 1 } } => "conditional_format font: Invalid font_name: 1 (expected a String)", { rank: "x" } => 'conditional_format rank: takes an Integer in 0..4294967295, got "x"',
      { style: {} } => "unknown keyword: :style for conditional_format; use font: and fill:", { formula: "1" } => "unknown keyword: :formula for conditional_format; use :formulas",
      { fill: { gradient: {}, pattern_type: :solid } } => "keyword :pattern_type for a conditional_format fill with a gradient is not written to the file"
    }.each { |given, message| assert_equal(message, format_of(**given), given.inspect) }
    border = { top: :thin }
    [{ fill: { pattern_type: "solid" } }, { differential_format: { fill: { pattern_type: "solid" }, border: border } }].each { |given| assert_match(/\AInvalid pattern_type: "solid" .* did you mean :solid\?\z/, format_of(**given)) }
    [{ font: { scheme: "minor" } }, { differential_format: { font: { scheme: "minor" }, border: border } }].each { |given| assert_match(/\Aconditional_format font: Invalid scheme: "minor" .* did you mean :minor\?\z/, format_of(**given)) }
    assert_match(/\AInvalid underline: "double" /, format_of(underline: "double"))
  end

  test "a fill with a gradient holds the gradient alone" do
    gradient = Xlsxrb::Elements::GradientFill.new(type: :linear, stops: [{ position: 0, color: "FF0000" }, { position: 1, color: "00FF00" }])
    [{ gradient: gradient.to_h }, { "gradient" => gradient }, Xlsxrb::Elements::Fill.new(gradient: gradient)].each { |fill| assert_equal({ fill: { gradient: gradient } }, format_of(fill: fill), fill.inspect) }
  end

  test "a formula is held as text, and a date, or a number that a sheet does not have, is not taken as text" do
    formulas = lambda do |given|
      held = rule(type: :expression, formulas: given)
      held.is_a?(Hash) ? held[:formulas] : held
    end
    where = "in formulas: of a conditional format is no date or time but a calculation; give a Date or a Time"
    {
      Date.new(2026, 1, 2) => ["DATE(2026,1,2)"], [1, 1.5, true, "=A1"] => ["1", "1.5", "TRUE", "A1"], "2026-01-02" => "\"2026-01-02\" #{where}", [1, "2026/1/2"] => "\"2026/1/2\" #{where}",
      Float::NAN => "formulas: of a conditional format has NaN, which is no number of a sheet", [1, Float::INFINITY] => "formulas: of a conditional format has Infinity, which is no number of a sheet"
    }.each { |given, held| assert_equal(held, formulas.call(given), given.inspect) }
  end

  test "the text of a rule is a copy that a change of the given one does not reach" do
    text = +"a"
    held = rule(text: text)[:text]
    text << "b"
    assert_equal(["a", true, "x"], [held, held.frozen?, rule(text: :x)[:text]])
    assert_nil(rule(type: :contains_errors, text: nil)[:text])
    assert_equal("conditional_format text: takes a String or a Symbol or a finite number, got false", rule(text: false))
  end

  test "a rule that draws has what is given of its scale, bar, or icons" do
    {
      { type: :color_scale } => {}, { type: :color_scale, color_scale: nil } => {}, { type: :icon_set, icon_set: false } => {}, { type: :data_bar, color_scale: nil, icon_set: false } => {},
      { color_scale: {} } => { color_scale: {} }, { icon_set: {} } => { icon_set: {} }, { type: :data_bar, data_bar: {} } => { data_bar: {} }
    }.each do |given, held|
      type = given[:type] || given.keys[0]
      assert_equal({ type: type, **held }, rule(**given), given.inspect)
    end
    { color_scale: :ColorScale, data_bar: :DataBar, icon_set: :IconSet }.each { |key, name| assert_equal({ type: key, key => {} }, rule(key => Xlsxrb::Elements.const_get(name).new)) }
    assert_equal("keyword :icon_set for a conditional_format of type :color_scale is not written to the file", rule(type: :color_scale, icon_set: { icon_style: :three_arrows }))
  end

  test "the ranges of a rule are given once, and a message about the rule names the first ones" do
    rules = ->(sqref, **options, &block) { Xlsxrb::DslHelpers.normalize_conditional_format(sqref, type: :expression, **options, &block) }
    twice = 'keyword :sqref for conditional format is not written to the file; use the first argument, "A2", or sqref: alone'
    assert_equal([twice] * 2, [rejection { rules.call("A2", sqref: "B2", formulas: 1) }, rejection { rules.call("A2", sqref: "B2", formulas: 1) { |builder| builder } }])

    cells = (0..Xlsxrb::MAX_REFS_PER_VALIDATION).map { |row| "A#{(row * 2) + 1}" }
    parts = rules.call(cells.join(" "), formulas: 1).map { |held| held[:sqref] }
    assert_equal([2, "A#{(cells.size * 2) - 1}"], [parts.size, parts[1]])
    assert_equal(cells, parts.flat_map(&:split))
    assert_equal("The conditional format on #{parts[0]} is of type :expression and has no formulas:", rejection { rules.call(cells.join(" ")) })
  end

  test "a part of the format is given once, as an option of the rule or in differential_format:" do
    helper = Xlsxrb::DslHelpers.method(:with_one_format)
    thin = { top: { style: :thin } }
    red = Xlsxrb::Elements::Color.normalize("FF0000")
    {
      {} => {}, { bold: true } => { bold: true }, { differential_format: { border: thin } } => { differential_format: { border: thin } }, { differential_format_id: 0, text: "a" } => { differential_format_id: 0, text: "a" },
      { differential_format: nil, differential_format_id: nil, bold: true } => { differential_format: nil, differential_format_id: nil, bold: true }, { differential_format_id: nil, differential_format: { border: thin } } => { differential_format_id: nil, differential_format: { border: thin } },
      { differential_format_id: 0, differential_format: false } => { differential_format_id: 0 },
      { bold: true, text: "a", differential_format: { border: thin, fill: nil } } => { text: "a", differential_format: { border: thin, font: { bold: true } } },
      { bold: true, differential_format: { border: thin, font: { italic: true } } } => { differential_format: { border: thin, font: { italic: true, bold: true } } },
      { font: { color: "FF0000" }, differential_format: { font: { color: "FF0000", bold: nil } } } => { differential_format: { font: { color: red } } },
      { font: { superscript: true }, differential_format: { border: thin } } => { differential_format: { border: thin, font: { vertical_align: :superscript } } },
      { bold: true, differential_format: { font: { subscript: true } } } => { differential_format: { font: { vertical_align: :subscript, bold: true } } },
      { font: { bold: true, size: nil }, differential_format: { font: { size: 5 } } } => { differential_format: { font: { size: 5, bold: true } } },
      { fill_color: "FF0000", differential_format: { fill: { pattern_type: :solid, foreground_color: "FF0000", background_color: "FF0000" } } } => { differential_format: { fill: { pattern_type: :solid, foreground_color: red, background_color: red } } },
      { bold: true, differential_format: Xlsxrb::Elements::DifferentialFormat.new(font: { italic: true }) } => { differential_format: { font: { italic: true, bold: true } } }
    }.each do |given, held|
      assert_equal([given, held], given.dup.then { |options| [options, helper.call(options)] })
    end
    own = "next to differential_format_id:, which is the whole format"
    {
      { bold: true, differential_format: { font: { bold: false } } } => "font: of a conditional format is given with another one in differential_format:; give one of them",
      { fill: { pattern_type: :solid }, differential_format: { fill: { foreground_color: "FF0000" } } } => "fill: of a conditional format is given with another one in differential_format:; give one of them",
      { differential_format_id: 0, bold: true } => "font: of a conditional format is not written #{own}", { differential_format_id: 0, differential_format: { border: thin } } => "differential_format: of a conditional format is not written #{own}",
      { differential_format_id: 0, fill_color: "FF0000", differential_format: {} } => "fill: and differential_format: of a conditional format are not written #{own}"
    }.each { |given, message| assert_equal(message, rejection { helper.call(given) }, given.inspect) }
  end
end

class DslHelpersDifferentialFormatTest < Test::Unit::TestCase
  %w[rule_priorities misplaced_rule_keys rule_format_problem conditional_format_dxf conditional_format_style dxf_number_format differential_fill gradient_only integer_option check_flag].each do |name|
    cover "Xlsxrb::DslHelpers.#{name}"
  end

  setup do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    @helpers = Xlsxrb::DslHelpers
    @elements = Xlsxrb::Elements
  end

  # Checks what the helper returns, or the message of the ArgumentError that it raises, for each argument.
  def assert_results(name, results)
    results.each do |given, expected|
      result = begin
        @helpers.public_send(name, given)
      rescue ArgumentError => e
        e.message
      end
      assert_equal([expected], [result], given.inspect)
    end
  end

  test "a rule without a priority gets its position, or the next number that no other rule has" do
    assert_results(:rule_priorities, {
                     [] => [], [nil, nil] => [1, 2], [nil, 1] => [2, 1], [3, nil, nil] => [3, 2, 4], [5, nil, 2, nil] => [5, 3, 2, 4], [2, nil, 3, nil] => [2, 4, 3, 5], [1, 1, nil] => [1, 1, 3]
                   })
  end

  test "misplaced_rule_keys names what a rule of the type is written without" do
    {
      [nil, { data_bar: {} }] => [], [:cell_is, { color_scale: {}, data_bar: {}, icon_set: {} }] => %i[color_scale data_bar icon_set], [:data_bar, { data_bar: {}, icon_set: {}, color_scale: nil }] => %i[icon_set],
      [:data_bar, { formulas: ["1"] }] => %i[formulas], [:icon_set, { formulas: [] }] => [], [:data_bar, { formulas: nil }] => [], [:cell_is, { formulas: ["1"] }] => [],
      [:cell_is, { above_average: false }] => %i[above_average], [:cell_is, { above_average: true }] => [], [:above_average, { above_average: false }] => [], [:cell_is, {}] => []
    }.each { |given, keys| assert_equal(keys, @helpers.misplaced_rule_keys(*given), given.inspect) }
  end

  test "rule_format_problem says what a format cannot hold, and changes nothing" do
    number_format = "conditional_format differential_format number_format: takes a Hash of number_format_id: and format_code:, got 1"
    percent = { number_format_id: 9, format_code: "0%" }
    results = {
      {} => nil, { bold: true } => nil, { differential_format_id: 0, differential_format: { bogus: 1 } } => nil, { differential_format: 1 } => nil, { differential_format: { number_format: 1 } } => number_format,
      { differential_format: { number_format: percent } } => nil, { differential_format: { number_format: @elements::NumberFormat.new(**percent) } } => nil, { differential_format: { number_format: nil } } => nil,
      { differential_format: { bogus: 1 } } => "unknown keyword: :bogus for Xlsxrb::Elements::DifferentialFormat", { font: { bogus: 1 } } => "unknown keyword: :bogus for Xlsxrb::Elements::Font", { fill_color: "zz" } => 'invalid color rgb: "zz"'
    }
    assert_results(:rule_format_problem, results)
    assert_equal([{ bold: true }, { font: { bogus: 1 } }], results.keys.values_at(1, 9))
  end

  test "a differential format holds a border as a style does, and the options of the other parts as they are given" do
    thin = @elements::Border.new(top: { style: :thin })
    alignment = @elements::Alignment.new(horizontal: :center)
    same = [nil, 1, {}, { bogus: 1 }, { number_format: 1 }, { number_format: nil }, { border: { top: { style: :thin } } }, { border: { bogus: 1 } }, { font: { family: 2, bold: nil } }, { font: { bold: 1, bogus: 1 } }, { fill: { pattern_type: :bogus } }, { alignment: alignment }]
    assert_results(:conditional_format_dxf, same.to_h { |given| [given, given] })
    assert_results(:conditional_format_dxf, {
                     { border: { top: :thin } } => { border: thin }, { border: { top: { style: 1 } } } => { border: thin }, { border: { top: { style: 1 }, bottom: nil } } => { border: thin }, { border: false } => { border: nil }, { number_format: { number_format_id: 9 } } => { number_format: { number_format_id: 9, format_code: "0%" } },
                     { border: 1 } => "Invalid border: 1 (expected a Hash such as { top: :thin }, or border_all: :thin)", { font: { bold: 1 } } => "conditional_format font: Invalid bold: 1 (expected true or false)",
                     { border: { top: { style: 1, bogus: 1 }, bogus: 1 } } => { border: { top: { style: 1, bogus: 1 }, bogus: 1 } }, { protection: { locked: 1 } } => "conditional_format protection: Invalid locked: 1 (expected true or false)"
                   })
  end

  test "a number format of a rule has a number and a code, of which one can be left out" do
    percent = { number_format_id: 9, format_code: "0%" }
    assert_results(:dxf_number_format, {
                     { format_code: "0" } => { number_format_id: 164, format_code: "0" }, { number_format_id: nil, format_code: "0" } => { number_format_id: 164, format_code: "0" }, { number_format_id: 5, format_code: "0" } => { number_format_id: 5, format_code: "0" },
                     { number_format_id: 9 } => percent, { number_format_id: 9, format_code: nil } => percent,
                     { number_format_id: 200 } => "number_format of a conditional format has no format_code:, and 200 is not the number of a built-in format"
                   })
  end

  test "a solid fill of a rule has its color as the background color too, and a gradient nothing beside it" do
    format = @elements::DifferentialFormat
    solid = { foreground_color: "FF0000", pattern_type: :solid }
    gradient = @elements::GradientFill.new(type: :linear, stops: [{ position: 0, color: "FF0000" }, { position: 1, color: "00FF00" }])
    [{}, { fill: { **solid, pattern_type: :gray125 } }, { fill: { **solid, background_color: "00FF00" } }, { fill: { pattern_type: :solid } }, format.new(font: { bold: true })].each { |given| assert_same(given, @helpers.differential_fill(given)) }
    assert_results(:differential_fill, {
                     { fill: { foreground_color: "FF0000" } } => { fill: { **solid, background_color: "FF0000" } }, { font: { bold: true }, fill: solid } => { font: { bold: true }, fill: { **solid, background_color: "FF0000" } },
                     format.new(font: { bold: true }, fill: solid) => format.new(font: { bold: true }, fill: { **solid, background_color: "FF0000" }), format.new(fill: { gradient: gradient }) => format.new(fill: { gradient: gradient }),
                     { fill: { gradient: gradient.to_h, pattern_type: nil } } => { fill: { gradient: gradient } }, { fill: { gradient: gradient, pattern_type: :solid } } => "keyword :pattern_type for a conditional_format fill with a gradient is not written to the file"
                   })
    assert_match(/\AInvalid type: :liner .* did you mean :linear\?\z/, rejection { @helpers.differential_fill({ fill: { gradient: { type: :liner } } }) })
  end

  test "integer_option takes an Integer or nil, and check_flag true or false" do
    assert_equal([nil, 1], [nil, 1].map { |value| @helpers.integer_option("setter", value) })
    assert_equal("setter: takes an Integer, got 1.0", rejection { @helpers.integer_option("setter", 1.0) })
    assert_equal([nil, nil], [true, false].map { |value| @helpers.check_flag("flag", value) })
    assert_equal(["flag: takes true or false, got nil", "flag: takes true or false, got 1"], [nil, 1].map { |value| rejection { @helpers.check_flag("flag", value) } })
  end
end

class DslHelpersPartValuesTest < Test::Unit::TestCase
  %w[text_degrees stored_text_rotation check_part_values].each { |name| cover "Xlsxrb::DslHelpers.#{name}" }

  setup do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    @helpers = Xlsxrb::DslHelpers
  end

  test "a file holds the degrees below zero of a text as 91 to 180" do
    { 90 => 90, 91 => -1, 135 => -45, 180 => -90, 0 => 0 }.each { |stored, degrees| assert_equal([degrees, stored], [@helpers.text_degrees(stored), @helpers.stored_text_rotation(degrees)]) }
    [255, 181, nil, "91", 91.5].each { |other| assert_equal([other] * 2, [@helpers.text_degrees(other), @helpers.stored_text_rotation(other)]) }
  end

  test "a value of a part is of the type of its keyword, unless the part holds it" do
    elements = Xlsxrb::Elements
    check = ->(name, *given) { rejection { @helpers.check_part_values(elements.const_get(name), *given) } }
    flag = "Elements::ConditionalFormatThreshold greater_than_or_equal: takes true or false, got 1"
    wrong = { type: :number, greater_than_or_equal: 1 }
    {
      [:DataBar, { min_length: "x" }] => 'Elements::DataBar min_length: takes an Integer in 0..4294967295, got "x"', [:DataBar, { min_length: "x" }, { min_length: "x" }] => nil,
      [:DataBar, { min_length: "x" }, { min_length: "y" }] => 'Elements::DataBar min_length: takes an Integer in 0..4294967295, got "x"', [:DataBar, { min_length: 1 }] => nil,
      [:IconSet, { thresholds: [{ type: :number }, wrong] }] => flag, [:ColorScale, { thresholds: wrong }] => nil, [:ColorScale, { thresholds: [elements::ConditionalFormatThreshold.new(type: :min)] }] => nil, [:ColorScale, { thresholds: nil }] => nil,
      [:Top10Filter, { value: "x" }] => 'Elements::Top10Filter value: takes a finite number, got "x"'
    }.each { |given, message| assert_equal(message, check.call(*given), given.inspect) }
  end
end

class DslHelpersHeldChangesTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.held_table_changes"
  cover "Xlsxrb::DslHelpers.held_object_options"
  cover "Xlsxrb::DslHelpers.check_object_options"
  cover "Xlsxrb::DslHelpers.held_shape_changes"
  cover "Xlsxrb::DslHelpers.reject_unwritten_shape_keyword"
  cover "Xlsxrb::DslHelpers.held_rule_changes"
  cover "Xlsxrb::DslHelpers.held_visual_changes"
  cover "Xlsxrb::DslHelpers.held_visual_part"
  cover "Xlsxrb::DslHelpers.made_rule_formula"

  setup do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    @helpers = Xlsxrb::DslHelpers
    @elements = Xlsxrb::Elements
  end

  test "a keyword that a rule or a shape does not have is rejected, and one without a value or as it is held is not" do
    options = ->(klass, given, held = {}) { rejection { @helpers.held_object_options(klass, given, held) } }
    rule = @elements::ConditionalFormat
    shape = @elements::Shape
    {
      [rule, { bogus: 1 }] => "unknown keyword: :bogus for Xlsxrb::Elements::ConditionalFormat", [rule, { typ: 1 }] => "unknown keyword: :typ for Xlsxrb::Elements::ConditionalFormat; did you mean :type?",
      [rule, { text: "a", bogus: 1 }, { bogus: 2 }] => "unknown keyword: :bogus for Xlsxrb::Elements::ConditionalFormat", [rule, { bogus: nil, text: "a" }] => nil, [rule, { bogus: 1 }, { bogus: 1 }] => nil, [rule, { bogus: nil }, { bogus: 1 }] => nil,
      # The constructor names what replaces a removed keyword.
      [rule, { dxf_id: 1 }] => nil, [shape, { bold: true }] => "unknown keyword: :bold for Xlsxrb::Elements::Shape", [shape, { width: 1 }] => "unknown keyword: :width for Xlsxrb::Elements::Shape; use :width_emu",
      [shape, { left: 1 }, { text: "a" }] => "unknown keyword: :left for Xlsxrb::Elements::Shape; use :from_column", [shape, { width: nil }] => "unknown keyword: :width for Xlsxrb::Elements::Shape; use :width_emu",
      [shape, { type: "sp" }] => "unknown keyword: :type for Xlsxrb::Elements::Shape; a file has no type of a shape; use :preset for its outline",
      [shape, { anchor: nil }] => "unknown keyword: :anchor for Xlsxrb::Elements::Shape; use :from_column, :from_row, :to_column, :to_row"
    }.each { |given, message| assert_equal(message, options.call(*given), given.inspect) }
  end

  test "a shape that is given a keyword of its text and no text has an empty one" do
    changes = ->(given, held = {}) { @helpers.held_object_options(@elements::Shape, given, held) }
    assert_equal({ text: "a" }, changes.call({ text: "a" }))
    assert_equal({ preset: :rect }, changes.call({ preset: :rect }))
    assert_equal("", changes.call({ text_body: { anchor: :top } })[:text])
    assert_equal(%i[text_body], changes.call({ text_body: { anchor: :top } }, { text: "a" }).keys)
    assert_equal("Invalid Elements::Shape text_body: 1 (expected a Hash)", rejection { changes.call({ text_body: 1 }) })
  end

  test "the formula that was made from a rule on a text is made again when the rule changes" do
    formula = ->(text, cell) { ["NOT(ISERROR(SEARCH(\"#{text}\",#{cell})))"] }
    held = { type: :contains_text, operator: :contains_text, text: "x", sqref: "A2:B3 C1", formulas: formula.call("x", "A1") }
    change = ->(given, before = held) { @helpers.held_object_options(@elements::ConditionalFormat, given, before) }
    {
      { text: "y" } => { text: "y", operator: :contains_text, formulas: formula.call("y", "A1") }, { sqref: "B2" } => { sqref: "B2", operator: :contains_text, formulas: formula.call("x", "B2") },
      { type: :ends_with } => { type: :ends_with, operator: :ends_with, formulas: ['RIGHT(A1,LEN("x"))="x"'] }, { type: :contains_errors } => { type: :contains_errors, formulas: ["ISERROR(A1)"] },
      { text: "y", operator: :between } => { text: "y", operator: :between, formulas: formula.call("y", "A1") }, { text: "y", formulas: "=A1" } => { text: "y", formulas: "A1" }
    }.each { |given, changes| assert_equal(changes, change.call(given), given.inspect) }
    [{ priority: 3 }, { type: :cell_is }, { text: "" }, { sqref: "??" }, { sqref: "A1 ??" }, { sqref: "" }, { sqref: nil }].each { |given| assert_equal(given, change.call(given)) }
    [{ formulas: ["A1>1"] }, { sqref: nil }, { sqref: "??" }].each { |own| assert_equal({ text: "y" }, change.call({ text: "y" }, { **held, **own }), own.inspect) }
    assert_equal({ text: "y", type: :contains_text }, change.call({ text: "y", type: :contains_text }, {}))
    assert_equal({ data_bar: @helpers.normalize_data_bar({ color: "FF0000" }) }, change.call({ data_bar: { color: "FF0000" } }))
  end

  test "a new scale, bar, or icon set of a rule brings the thresholds and the colors that fit it" do
    held = { type: :color_scale, sqref: "A1", color_scale: @helpers.normalize_color_scale({ colors: %w[FF0000 00FF00] }) }
    scale = held[:color_scale]
    three = %w[F8696B FFFFFF 63BE7B]
    made = @helpers.normalize_color_scale({ colors: three })
    own = { **scale, thresholds: [{ type: :number, value: "1" }, { type: :max }] }
    change = ->(given, before = held) { @helpers.held_visual_changes(given, before) }
    [{}, { sqref: "B1" }, { color_scale: nil }, { color_scale: scale }].each { |given| assert_same(given, change.call(given)) }
    {
      { colors: three } => made, { **scale, colors: three } => made, @elements::ColorScale.new(**scale, colors: three) => made,
      { colors: %w[FF0000 00FF00], thresholds: [{ type: :number, value: 1 }, { type: :max }] } => own
    }.each { |given, part| assert_equal({ sqref: "B1", color_scale: part }, change.call({ sqref: "B1", color_scale: given }), given.inspect) }
    assert_equal({ data_bar: @helpers.normalize_data_bar({ color: "FF0000" }), icon_set: @helpers.normalize_icon_set({ icon_style: :four_arrows }) }, change.call({ data_bar: { color: "FF0000" }, icon_set: { icon_style: :four_arrows } }))
    reversed = { **own, colors: own[:colors].reverse }
    assert_equal([{ color_scale: reversed }, { color_scale: made }], [reversed, { **own, colors: three }].map { |given| change.call({ color_scale: given }, { color_scale: own }) })
    icons = { icon_set: @helpers.normalize_icon_set({ icon_style: :three_arrows }) }
    assert_equal({ icon_set: @helpers.normalize_icon_set({ icon_style: :four_arrows }) }, change.call({ icon_set: { **icons[:icon_set], icon_style: :four_arrows } }, icons))
    {
      { color_scale: { colors: three, thresholds: [{ type: :min }, { type: :max }, { type: :percent, value: 9 }, { type: :max }] } } => "The conditional format gives 3 in colors: and 4 in thresholds: of color_scale:, which takes 2 or 3 of both",
      { data_bar: { cfvo: [] } } => "unknown keyword: :cfvo for data_bar; use :thresholds", { data_bar: { thresholds: [{ type: :min }, { type: :number, val: 1 }] } } => "unknown keyword: :val for data_bar thresholds; use :value",
      { icon_set: @elements::IconSet.new(icon_style: :three_arrows, thresholds: [{ type: :min }]) } => "The conditional format gives 1 in thresholds: of icon_set:, which takes one for each of its 3 icons"
    }.each { |given, message| assert_equal(message, rejection { change.call(given) }) }
  end

  test "the display name, the filter, and the columns of a table follow what is changed" do
    make = ->(**given) { @elements::Table.new(name: "T", ref: "A1:B9", **given) }
    filtered = make.call(display_name: "T", auto_filter: { ref: "A1:B9" })
    totals = make.call(display_name: "Shown", totals_row_count: 1, auto_filter: { ref: "A1:B8" })
    own = make.call(display_name: "T", auto_filter: { ref: "A1:A9" })
    unfiltered = make.call(auto_filter: false)
    {
      [filtered, {}] => { auto_filter: { ref: "A1:B9" } }, [unfiltered, {}] => {}, [own, { ref: "A1:B2" }] => { ref: "A1:B2", auto_filter: { ref: "A1:A9" } },
      [filtered, { name: "N" }] => { name: "N", display_name: "N", auto_filter: { ref: "A1:B9" } }, [filtered, { name: nil }] => { name: nil, auto_filter: { ref: "A1:B9" } },
      [filtered, { name: "N", display_name: "D" }] => { name: "N", display_name: "D", auto_filter: { ref: "A1:B9" } }, [totals, { name: "N" }] => { name: "N", auto_filter: { ref: "A1:B8" } },
      [filtered, { ref: "C1:D5" }] => { ref: "C1:D5", auto_filter: { ref: "C1:D5" } }, [totals, { ref: "C1:D5" }] => { ref: "C1:D5", auto_filter: { ref: "C1:D4" } }, [filtered, { ref: nil }] => { ref: nil, auto_filter: { ref: "A1:B9" } },
      [filtered, { totals_row_count: 2 }] => { totals_row_count: 2, auto_filter: { ref: "A1:B7" } }, [filtered, { totals_row_shown: true }] => { totals_row_shown: true, auto_filter: { ref: "A1:B8" } },
      [filtered, { totals_row_shown: false }] => { totals_row_shown: false, auto_filter: { ref: "A1:B9" } }, [totals, { totals_row_shown: true }] => { totals_row_shown: true, auto_filter: { ref: "A1:B8" } },
      [filtered, { auto_filter: { ref: "A1:A2" }, ref: "A1:B2" }] => { ref: "A1:B2", auto_filter: { ref: "A1:A2" } }, [filtered, { auto_filter: false, ref: "A1:B2" }] => { ref: "A1:B2", auto_filter: false },
      [totals.with(totals_row_count: 2), { totals_row_shown: true }] => { totals_row_shown: true, auto_filter: { ref: "A1:B7" } }, [@elements::Table.new(name: "T"), { ref: "A1:B2" }] => { ref: "A1:B2" },
      [unfiltered, { columns: ["c", :d, { name: "e" }] }] => { columns: [{ name: "c" }, { name: "d" }, { name: "e" }] }, [unfiltered, { columns: "c" }] => { columns: "c" }
    }.each { |(table, changes), held| assert_equal(held, @helpers.held_table_changes(changes, table), changes.inspect) }
  end
end

class DslHelpersSheetPartsTest < Test::Unit::TestCase
  %w[
    comment_entry comment_box threaded_comment_entry threaded_comment_time guid hyperlink_entry object_options lookup_reference range_links covering_link resized_drawing check_placed_end
    number_text check_shown_header_footer sheet_view_attributes page_setup_attributes check_panes cells_of_sheet sparklines_of_sheet named_pivot_table grouped_row rows_of_sheet check_grouped_rows
    given_options check_custom_property_value normalize_app_properties reject_unused_block check_show_data_as
  ].each { |name| cover "Xlsxrb::DslHelpers.#{name}" }

  setup do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    @elements = Xlsxrb::Elements
  end

  # What the helper returns, or the message of the ArgumentError that it raises.
  def result(name, *, **)
    Xlsxrb::DslHelpers.public_send(name, *, **)
  rescue ArgumentError => e
    e.message
  end

  # Checks the result for each list of arguments.
  def assert_results(name, results)
    results.each { |given, expected| assert_equal([expected], [result(name, *given)], "#{name} #{given.inspect}") }
  end

  test "a comment has the text, the author, and the place that are given, or those of the comment that is given" do
    plain = { author: "Author", visible: false }
    other = @elements::Comment.new(ref: "B2", text: "t", author: "X", visible: true)
    rich = @elements::RichText.new(runs: [{ text: "a" }])
    comment = ->(**given) { @elements::Comment.new(ref: "A1", **plain, **given) }
    box = { from_column: 1, from_column_offset: 11.25, from_row: 0, from_row_offset: 7.5, to_column: 5, to_column_offset: 0, to_row: 4, to_row_offset: 3 }
    assert_results(:comment_entry, {
                     ["A1", "hi", plain] => comment.call(text: "hi"), ["A1", 5, plain] => comment.call(text: "5"), ["A1", rich, plain] => comment.call(text: rich), ["A1", "x", { author: :Me, visible: true }] => comment.call(text: "x", author: "Me", visible: true),
                     ["A1", other, plain] => comment.call(text: "t", author: "X", visible: true), ["A1", other, { **plain, author: "X" }] => comment.call(text: "t", author: "X", visible: true),
                     ["A1", other, { **plain, author: "Y" }] => "keyword :author for comment is not written to the file; use that of the comment given",
                     ["A1", other, { **plain, author: nil }] => comment.call(text: "t", author: "X", visible: true), ["A1", [], plain] => "comment text: takes a String or a Symbol or a finite number, got []",
                     ["A1", nil, plain] => "The comment on A1 has no text", ["A1", "x", { **plain, visible: 1 }] => "comment visible: takes true or false, got 1", ["A1", "x", { **plain, to_column: 5 }] => comment.call(text: "x", **box)
                   })
  end

  test "the box of a comment keeps its size where one end is given, and ends in the sheet" do
    box = { from_column: 2, from_column_offset: 11.25, from_row: 1, from_row_offset: 7.5, to_column: 4, to_column_offset: 11.25, to_row: 5, to_row_offset: 3.0 }
    assert_results(:comment_box, {
                     ["B2", {}] => {}, ["B2", { to_column: nil }] => {}, ["B2", { from_column: 3 }] => { **box, from_column: 3, from_column_offset: 0, to_column: 5 }, ["B2", { from_row: 3 }] => { **box, from_row: 3, from_row_offset: 0, to_row: 7 },
                     ["B2", { from_column: 3, from_column_offset: 2 }] => { **box, from_column: 3, from_column_offset: 2.25, to_column: 5 }, ["B2", { from_row: 3, from_row_offset: 409.5 }] => { **box, from_row: 3, from_row_offset: 409.5, to_row: 7 },
                     ["B2", { from_column_offset: 1.5, from_row_offset: 3 }] => { **box, from_column_offset: 1.5, from_row_offset: 3.0 },
                     ["B2", { to_column: 9 }] => { **box, to_column: 9, to_column_offset: 0 }, ["B2", { to_row: 9 }] => { **box, to_row: 9, to_row_offset: 0 }, ["B2", { to_column: 9, to_column_offset: 1584 }] => { **box, to_column: 9, to_column_offset: 1584.0 },
                     ["B2", { from_column: 16_383 }] => { **box, from_column: 16_383, from_column_offset: 0, to_column: 16_383 }, ["B2", { from_row: 1_048_575 }] => { **box, from_row: 1_048_575, from_row_offset: 0, to_row: 1_048_575 },
                     ["B2", { from_column: 9, to_column: 2 }] => "Invalid comment anchor: to_column (2) must be >= from_column (9)",
                     ["B2", { from_column_offset: 1585 }] => "Invalid comment from_column_offset: 1585 (expected a number from 0 to 1584, in points)", ["B2", { to_row_offset: -1 }] => "Invalid comment to_row_offset: -1 (expected a number from 0 to 409.5, in points)",
                     ["B2", { to_column_offset: "1" }] => "Invalid comment to_column_offset: \"1\" (expected a number from 0 to 1584, in points)"
                   })
  end

  test "a threaded comment has the ids and the time that are given, or new ones" do
    plain = { author: "Author", resolved: false }
    small = "00000000-0000-0000-0000-00000000000a"
    id = "{#{small.upcase}}"
    time = Time.utc(2026, 1, 2, 3, 4, 5)
    held = { ref: "A1", text: "hi", author: "Author", created: time, id: id, author_id: "AD:Author", provider_id: "AD" }
    other = @elements::ThreadedComment.new(ref: "B2", text: "hi", author: "Author", created: time, id: id, resolved: true)
    given = { **plain, created: time + Rational(9, 10_000), id: small }
    assert_results(:threaded_comment_entry, {
                     ["A1", "hi", given] => held, ["A1", :hi, { **given, id: " #{id} ", created: "2026-01-02T03:04:05Z" }] => held, ["A1", "hi", { **given, created: "2026-01-02T03:04:05.5Z" }] => { **held, created: time + 0.5 },
                     ["A1", "hi", { **given, resolved: true, parent_id: small, author_id: "i", provider_id: "p" }] => { **held, parent_id: id, resolved: true, author_id: "i", provider_id: "p" },
                     ["A1", other, given] => "keyword :created for threaded_comment is not written to the file; use that of the threaded_comment given", ["A1", other, { **given, author: "Y", created: nil }] => "keyword :author for threaded_comment is not written to the file; use that of the threaded_comment given", ["A1", "hi", { **given, author: nil }] => { **held, author_id: "AD:" }.except(:author),
                     ["A1", @elements::ThreadedComment.new(**held, author: "Z"), { **plain, created: nil, id: nil }] => { **held, author: "Z", author_id: "AD:Z" }, ["A1", [], given] => "threaded_comment text: takes a String or a Symbol or a finite number, got []",
                     ["A1", nil, given] => "The threaded comment on A1 has no text", ["A1", "hi", { **given, author: 1 }] => "threaded_comment author: takes a String, got 1",
                     ["A1", "hi", { **given, parent_id: "x" }] => 'threaded_comment parent_id: takes the GUID of the comment that it answers, got "x"', ["A1", "hi", { **given, created: "x" }] => 'threaded_comment created: takes a Time, a Date, or a String in ISO 8601, got "x"'
                   })
    assert_equal({ **held, resolved: true }, result(:threaded_comment_entry, "A1", other, { **given, created: time, id: id }))
    text = +"hi"
    author = +"Me"
    before = Time.now.floor
    made = Array.new(2) { result(:threaded_comment_entry, "A1", text, { author: author, resolved: false, id: "" }) }
    [text, author].each { |string| string << "x" }
    assert_equal([%w[hi Me]] * 2, made.map { |entry| entry.values_at(:text, :author) })
    assert_equal(2, made.map { |entry| entry[:id] }.grep(/\A\{\h{8}-\h{4}-\h{4}-\h{4}-\h{12}\}\z/).uniq.size)
    assert_true(made.all? { |entry| entry[:id] == entry[:id].upcase && entry[:created].between?(before, Time.now) && entry[:created].nsec.zero? })
  end

  test "a link has the target and the texts that are given, or those of the link that is given" do
    none = { location: nil, display: nil, tooltip: nil }
    other = @elements::Hyperlink.new(ref: "B2", url: "http://a", tooltip: "t")
    require "uri"
    assert_results(:hyperlink_entry, {
                     ["A1", "http://a", none] => { cell: "A1", url: "http://a" }, ["A1", URI("http://a/b"), none] => { cell: "A1", url: "http://a/b" }, ["A1", nil, { location: "S!A1", display: :d, tooltip: "t" }] => { cell: "A1", location: "S!A1", display: "d", tooltip: "t" },
                     ["A1", other, none] => { cell: "A1", url: "http://a", tooltip: "t" }, ["A1", other, { **none, display: "d" }] => { cell: "A1", url: "http://a", tooltip: "t", display: "d" },
                     ["A1", other, { **none, tooltip: "u" }] => "keyword :tooltip for hyperlink is not written to the file; use that of the hyperlink given",
                     ["A1", 1, none] => "hyperlink url: takes a String or a Symbol, got 1", ["A1", "http://a", { **none, tooltip: 1 }] => { cell: "A1", url: "http://a", tooltip: "1" }, ["A1", nil, none] => "hyperlink requires url or location:"
                   })
  end

  test "a cell is looked up by its reference, or by the index of its row and its column" do
    refused = ->(what, given) { "cell takes the reference of a cell#{what}, got #{given.inspect}" }
    index = ->(given) { "cell takes the index of a row from 0 with a column, got #{given.inspect}" }
    assert_results(:lookup_reference, {
                     [:cell, "$b$2", nil] => "B2", [:cell, :b2, nil] => "B2", [:cell, 0, "b"] => "B1", [:cell, 1, 1] => "B2", [:cell, -1, 1] => index.call(-1), [:cell, "A1", 1] => index.call("A1"),
                     [:cell, "A1:B2", nil] => refused.call("", "A1:B2"), [:cell, "", nil] => refused.call("", ""), [:cell, "A", nil] => refused.call("", "A"), [:cell, 3, nil] => refused.call("", 3)
                   })
    { "a1:$B$2" => "A1:B2", "A1" => "A1", "A1:B2:C3" => refused.call(" or a range", "A1:B2:C3"), "A1:" => refused.call(" or a range", "A1:") }.each { |given, expected| assert_equal(expected, result(:lookup_reference, :cell, given, nil, ranges: true)) }
  end

  test "a cell has the first link of the ranges that hold it" do
    links = result(:range_links, { "A1" => 1, "B2:C4" => 2, "C3:D5" => 3, "A:B" => 4 })
    assert_equal([[1, 3, 1, 2, 2], [2, 4, 2, 3, 3]], links)
    assert_true([links, *links].all?(&:frozen?))
    assert_results(:covering_link, { [links, "B2"] => 2, [links, "C4"] => 2, [links, "D5"] => 3, [links, "A1"] => nil, [links, "D2"] => nil, [links, "B5"] => nil, [links, "??"] => nil, [[], "B2"] => nil })
  end

  test "a drawing that gets a size of its own no longer ends at a cell" do
    ends = { to_column: nil, to_row: nil, to_column_offset: nil, to_row_offset: nil }
    size = { width_emu: 1, height_emu: 2 }
    half = ->(given, other) { "#{given}: 1 is not written for a drawing that ends at a cell; give #{other}: too" }
    assert_results(:resized_drawing, {
                     [size, { to_column: 3, to_row: 3 }] => ends, [size, { to_column: 3, edit_as: :absolute }] => { **ends, edit_as: nil }, [{ width_emu: 1 }, { width_emu: 5, height_emu: 2 }] => ends, [{ width_emu: 1, height_emu: nil }, { width_emu: 5, height_emu: 2 }] => ends,
                     [{ width_emu: 1 }, { to_column: 3 }] => half.call(:width_emu, :height_emu), [{ height_emu: 1 }, { width_emu: nil }] => half.call(:height_emu, :width_emu),
                     [{ width_emu: 1, name: "x" }, { to_column: 3 }] => half.call(:width_emu, :height_emu), [{ height_emu: 1 }, { width_emu: 5 }] => ends, [{ width_emu: 1 }, { height_emu: 5 }] => ends,
                     [{}, {}] => {}, [{ width_emu: nil }, {}] => {}, [{ **size, to_column: 3 }, {}] => {}, [{ **size, to_row: nil }, {}] => {}
                   })
    unwritten = ->(given) { "#{given} of image is not written for a drawing with width_emu: and height_emu: and without to_column: and to_row:" }
    assert_results(:check_placed_end, {
                     [:image, {}] => nil, [:image, { to_column_offset: 0, to_row_offset: nil, edit_as: :one_cell }] => nil, [:image, { to_column_offset: 1, to_row_offset: 2 }] => unwritten.call("to_column_offset: 1"),
                     [:image, { to_row_offset: 2, edit_as: :absolute }] => unwritten.call("to_row_offset: 2"), [:image, { edit_as: :absolute }] => unwritten.call("edit_as: :absolute")
                   })
  end

  test "a number with more digits than a cell shows is written as a Float where it is one" do
    assert_results(:number_text, {
                     [12] => "12", [BigDecimal("1.50")] => "1.5", [BigDecimal("1e-3")] => "0.001", [10**253] => "1#{"0" * 253}", [10**254] => "1.0e+254", [BigDecimal("0.#{"1" * 300}")] => "0.1111111111111111", [10**400] => "1#{"0" * 400}"
                   })
  end

  test "the settings of a sheet that Excel does not show or write are rejected" do
    zoom = ->(key, number) { "sheet_view #{key}: #{number} is not written; a zoom is 10 to 400, or 0 for none" }
    assert_results(:sheet_view_attributes, {
                     [{}] => {}, [{ workbook_view_id: 0, zoom_scale_normal: 0, color_id: 0 }] => { color_id: 0 }, [{ zoom_scale_normal: 10, view: :page_layout }] => { zoom_scale_normal: 10, view: :page_layout }, [{ "top_left_cell" => "$b$2" }] => { top_left_cell: "B2" }, [{ top_left_cell: :b2 }] => { top_left_cell: "B2" },
                     [{ workbook_view_id: 1 }] => "sheet_view workbook_view_id: 1 is not written; a workbook has one view, 0", [{ zoom_scale_normal: 1 }] => zoom.call(:zoom_scale_normal, 1), [{ zoom_scale_page_layout_view: 9 }] => zoom.call(:zoom_scale_page_layout_view, 9),
                     [{ zoom_scale_sheet_layout_view: 5 }] => zoom.call(:zoom_scale_sheet_layout_view, 5), [{ top_left_cell: "A1:B2" }] => 'sheet_view top_left_cell: "A1:B2" is no cell of a sheet', [{ x: 1 }] => "unknown keyword: :x for Xlsxrb::Elements::SheetView",
                     [{ view: "x" }] => 'Invalid view: "x" (expected a canonical Symbol such as :normal, :page_break_preview, :page_layout)'
                   })
    setup = @elements::PageSetup.new(id: "r", orientation: :landscape)
    assert_results(:page_setup_attributes, {
                     [nil] => {}, [false] => {}, [1] => "page_setup=: takes a Hash of options, or the object that a sheet or a workbook holds for them, got 1", [{ orientation: :landscape, copies: 0 }] => { orientation: :landscape, copies: 0 }, [{ horizontal_dpi: 0, vertical_dpi: 0 }] => { horizontal_dpi: 0, vertical_dpi: 0 }, [{ horizontal_dpi: 300, vertical_dpi: 1 }] => { horizontal_dpi: 300, vertical_dpi: 1 }, [setup] => { orientation: :landscape, id: "r" },
                     [{ id: "r" }] => "keyword :id for page_setup is not written to the file", [{ x: 1 }] => "unknown keyword: :x for Xlsxrb::Elements::PageSetup", [{ orientation: "x" }] => 'Invalid orientation: "x" (expected a canonical Symbol such as :default, :portrait, :landscape)'
                   })
    shown = ->(names, flag) { "header_footer #{names} is shown only with #{flag}: true" }
    { { even_header: "a", even_footer: "b" } => shown.call("even_header: and even_footer:", :different_odd_even), { first_footer: "a" } => shown.call("first_footer:", :different_first) }.each { |texts, message| assert_equal(message, result(:check_shown_header_footer, texts, texts)) }
    [{}, { odd_header: "a" }, { even_header: "a", different_odd_even: true }, { even_header: "a", different_odd_even: false }].each { |texts| assert_not_kind_of(String, result(:check_shown_header_footer, texts, texts)) }
    assert_nil(result(:check_shown_header_footer, { even_header: "a" }, @elements::HeaderFooter.new(even_header: "a")))
    assert_results(:check_panes, { [{}, nil] => nil, [nil, {}] => nil, [{}, {}] => "split_pane is not written next to freeze_pane; a sheet has one of them" })
  end

  test "the rows of a group are rows that the sheet has" do
    missing = ->(rows) { "group_rows is given the row #{rows}, which the sheet does not have; write such a row with row([])" }
    outside = ->(row) { "group_rows: the index #{row} is no row of a sheet, 0..1048575" }
    assert_results(:check_grouped_rows, { [[]] => nil, [[3]] => missing.call("3"), [[5, 3]] => missing.call("3 and 1 more"), [[5, 3, 4]] => missing.call("3 and 2 more") })
    assert_results(:rows_of_sheet, { [[0, 1_048_575], "group_rows"] => [0, 1_048_575], [[0, 1_048_576], "group_rows"] => outside.call(1_048_576), [[-1], "group_rows"] => outside.call(-1) })
    assert_results(:grouped_row, { [3] => 3, ["3"] => 'group_rows rows: takes the 0-based index of a row, a Range of them, or an Array of both, got "3"' })
  end

  test "cells without a sheet are those of the sheet, and a name is left as it is" do
    assert_results(:cells_of_sheet, {
                     ["=A1:B2", "It's"] => "'It''s'!A1:B2", ["A:B", "S"] => "'S'!A:B", [:A1, "S"] => "'S'!A1", ["=T!A1", "S"] => "T!A1", %w[name S] => "name", ["=name", "S"] => "name", ["A1", nil] => "A1", [1, "S"] => 1, [nil, "S"] => nil
                   })
    other = { sqref: "A2", formula: "T!B1:C1" }
    lines = [{ sqref: "A1", formula: "B1:C1" }, other, @elements::Sparkline.new(sqref: "A3", formula: "B3:C3")]
    placed = result(:sparklines_of_sheet, lines, "S")
    assert_equal([{ sqref: "A1", formula: "'S'!B1:C1" }, other, { sqref: "A3", formula: "'S'!B3:C3" }], placed)
    assert_same(other, placed[1])
    assert_nil(result(:sparklines_of_sheet, nil, "S"))
  end

  test "a data field without a caption is named after its field, and shows its data as one of the ways of Excel" do
    sum = { field: 1, subtotal: :sum, name: Xlsxrb::DslHelpers.pivot_data_field_name(:sum, 1, nil) }
    named = { field: 2, subtotal: :count, name: "n" }
    assert_equal({ row_fields: [0], data_fields: [{ **sum, name: "Sum of b" }, named], field_names: %w[a b c] }, result(:named_pivot_table, { row_fields: [0], data_fields: [sum, named] }, %w[a b c]))
    ways = ":normal, :difference, :percent, :percent_difference, :run_total, :percent_of_row, :percent_of_column, :percent_of_total, :index"
    assert_results(:check_show_data_as, {
                     [nil] => nil, [:percent_of_total] => nil, ["percentOfTotal"] => 'Invalid show_data_as: "percentOfTotal" of pivot_table data_fields; use :percent_of_total', ["percent"] => 'Invalid show_data_as: "percent" of pivot_table data_fields; use :percent',
                     [:bogus] => "pivot_table data_fields show_data_as: takes one of #{ways}, got :bogus"
                   })
  end

  test "the options and the properties of a workbook are of the kind that a file holds" do
    refused = ->(given) { "what: takes a Hash of options, or the object that a sheet or a workbook holds for them, got #{given.inspect}" }
    assert_results(:given_options, {
                     ["what", nil] => {}, ["what", false] => {}, ["what", { a: 1 }] => { a: 1 }, ["what", [[:a, 1]]] => { a: 1 }, ["what", @elements::SheetView.new(view: :normal)] => { view: :normal }, ["what", [1]] => refused.call([1]), ["what", [[:a, 1], 1]] => refused.call([[:a, 1], 1]), ["what", 1..2] => refused.call(1..2), ["what", 1] => refused.call(1)
                   })
    form = "the value of a custom property: takes a text, a number, true, false, or a date, got"
    taken = [1, "x", :x, 1.5, true, false, Time.now, Date.new(2026, 1, 2)]
    assert_results(:check_custom_property_value, { **taken.to_h { |value| [[value, nil], nil] }, [[], nil] => "#{form} []", [{}, :string] => "#{form} {}", [nil, nil] => "#{form} nil", [[], :number] => nil })
    pairs = "app_properties heading_pairs: takes an Array of the name and the number of each kind of parts, got"
    names = "app_properties titles_of_parts: takes an Array of names, got"
    assert_results(:normalize_app_properties, {
                     [{}] => {}, [{ "application" => "x", company: "c" }] => { app_name: "x", company: "c" }, [@elements::AppProperties.new(company: "c")] => { company: "c" }, [{ company: 1 }] => "app_properties company: takes a String, got 1", [{ x: 1 }] => "unknown keyword: :x for Xlsxrb::Elements::AppProperties", [{ 1 => 2 }] => "unknown keyword: 1 for Xlsxrb::Elements::AppProperties",
                     [{ titles_of_parts: %w[a b] }] => { titles_of_parts: %w[a b] }, [{ titles_of_parts: "a" }] => "#{names} \"a\"", [{ titles_of_parts: ["a", 1] }] => "#{names} [\"a\", 1]", [{ titles_of_parts: { "a" => 1 } }] => "#{names} #{{ "a" => 1 }.inspect}", [{ titles_of_parts: nil }] => { titles_of_parts: nil },
                     [{ heading_pairs: [["a", 1]] }] => { heading_pairs: [["a", 1]] }, [{ heading_pairs: { "a" => 1 } }] => { heading_pairs: { "a" => 1 } }, [{ heading_pairs: [["a", 1], ["b"]] }] => "#{pairs} [[\"a\", 1], [\"b\"]]", [{ heading_pairs: "a" }] => "#{pairs} \"a\""
                   })
    assert_equal("row takes no block: use build", result(:reject_unused_block, "row", "use build"))
  end
end

class DslHelpersChartOfSheetTest < Test::Unit::TestCase
  %w[
    chart_entry chart_changes regrouped_chart unlabeled_series series_of_sheet error_bars_of_sheet check_chart_references check_error_bar_amounts chart_type_problems chart_enums reject_removed_chart_keywords
  ].each { |name| cover "Xlsxrb::DslHelpers.#{name}" }

  PLACE = { from_column: 0, from_row: 0, to_column: 10, to_row: 15, from_column_offset: 0.0, from_row_offset: 0.0, to_column_offset: 0.0, to_row_offset: 0.0 }.freeze

  setup { @elements = Xlsxrb::Elements }

  def chart(type = :bar, strict: true, **options, &) = Xlsxrb::DslHelpers.chart_entry(type, options, sheet: "S", strict: strict, &)
  def series_of(**series) = chart(series: series).series[0].to_h
  def changes(chart, **given) = Xlsxrb::DslHelpers.chart_changes(given, chart)
  def message(&) = assert_raise(ArgumentError, &).message

  test "a chart has the type, the place, and the overlap that its keywords and its block give" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    series = [{ values: "'S'!A1" }]
    assert_equal({ type: :bar, series: series, **PLACE }, chart(series: { values: "A1" }).to_h)
    assert_equal([{ series: series, **PLACE }, { type: :column, series: series, **PLACE }], [chart(nil, series: { values: "A1" }), chart(:column, "type" => :bar, series: { values: "A1" })].map(&:to_h))
    placed = chart(series: { values: "A1" }, grouping: :stacked, from_column: 2, from_column_offset: 3, to_row_offset: nil).to_h
    assert_equal({ type: :bar, series: series, grouping: :stacked, overlap: 100, **PLACE, from_column: 2, from_column_offset: 3.0 }, placed)
    assert_true(placed.values_at(:from_column_offset, :to_row_offset).all?(Float))
    given = [{ values: "A1" }]
    built = chart(series: given, title: "Old") do |c|
      c.title = "T"
      c.series(values: "B1")
    end
    assert_equal([{ type: :bar, title: { text: "T" }, series: [*series, { values: "'S'!B1" }], **PLACE }, [{ values: "A1" }]], [built.to_h, given])
    assert_true(built.series.frozen?)
    assert_equal(["'S'!A1", "'S'!B1"], chart(series: { values: "A1" }) { |c| c.series(values: "B1") }.series.map(&:values))
    assert_equal(["'S'!A1"], chart { |c| c.series(values: "A1") }.series.map(&:values))
  end

  test "a chart that Excel does not show as it is given is rejected" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    assert_equal('Invalid type: "bar" (expected a canonical Symbol such as :bar, :column, :line, :pie, :area, :scatter, :doughnut, :radar, ... (19 values)); did you mean :bar?', message { chart("bar") })
    position = 'Invalid position: "r" (expected'
    called = []
    assert_equal("unknown keyword: :bogus for chart", message { chart(bogus: 1) { called << 1 } })
    assert_equal([position] * 2, [message { chart(legend: { position: "r" }) { called << 1 } }, message { chart(legend: { position: "r" }) }].map { |text| text[0, position.size] })
    assert_equal("keyword :bubble_sizes for chart series of type :bar is not written to the file", message { chart(series: { values: "A1", bubble_sizes: "B1" }) })
    assert_empty(called)
    assert_equal("keyword :marker for a series of type :pie is not written to the file", message { chart(:pie, series: { values: "A1", marker: { symbol: :circle } }) })
    text = "chart series values \"Total sum\" names no cells, and Excel leaves the data out; give a range, such as \"Sheet1!A1:A3\" or \"'My Sheet'!A1:A3\""
    assert_equal(text, message { chart(series: [{ values: "A1" }, { values: "Total sum" }]) })
    {
      { value_type: :custom } => "error_bars: of value_type: :custom has no amounts; give plus: or minus:", { plus: "a b" } => 'error_bars plus: "a b" names no cells; give a range, such as "Sheet1!A1:A3", or one amount as value:',
      { plus: "B1", value_type: :percentage } => "error_bars plus: \"'S'!B1\" is not used by value_type: :percentage; it takes value_type: :custom",
      { plus: "B1", minus: "a b", value_type: :custom } => 'error_bars minus: "a b" names no cells; give a range, such as "Sheet1!A1:A3", or one amount as value:'
    }.each { |bars, expected| assert_equal(expected, message { series_of(values: "A1", error_bars: bars) }) }
    twice = [{ values: "A1", order: 1 }, { values: "B1", order: 1 }]
    assert_equal("The order 1 of a chart series is the one of another series, where a series without order: has its index. Excel does not open a file with it", message { chart(series: twice) })
    assert_equal([1, 1], chart(series: twice, strict: false).series.map(&:order))
    assert_equal("Invalid chart to_row_offset: 9525 (expected a number from 0 to 409.5, in points)", message { chart(to_row_offset: 9525) })
  end

  test "the cells of a series without a sheet are those of the sheet of the chart" do
    assert_equal({ name: "'S'!B1", categories: "T!A1", values: "'S'!A1:A3", bubble_sizes: "'S'!C1" }, chart(:bubble, series: { values: "A1:A3", name: "=B1", categories: "T!A1", bubble_sizes: "C1" }).series[0].to_h)
    assert_equal(["=T!B1", "=x", "B1", nil], ["=T!B1", "=x", "B1", nil].map { |name| series_of(values: "A1", name: name)[:name] })
    [[{ plus: "B1:B2" }, { value_type: :custom, plus: "'S'!B1:B2" }], [{ minus: "T!B1", value_type: :custom }, { value_type: :custom, minus: "T!B1" }], [{ value: 1 }, { value: 1.0 }],
     [{ plus: "B1", minus: "C1", bar_type: :both }, { bar_type: :both, value_type: :custom, plus: "'S'!B1", minus: "'S'!C1" }]].each do |bars, held|
      assert_equal([held], series_of(values: "A1", error_bars: bars)[:error_bars])
    end
    named = @elements::ChartSeries.new(values: "T!A1", name: "x", error_bars: [{ plus: "T!B1", value_type: :custom }])
    assert_same(named, Xlsxrb::DslHelpers.series_of_sheet(named, "S"))
  end

  test "a chart that is changed has a size or an end, and the overlap of its grouping" do
    bars = chart(series: { values: "A1" })
    ends = { to_column: nil, to_row: nil, to_column_offset: nil, to_row_offset: nil }
    assert_equal([{ **ends, width_emu: 1, height_emu: 2 }, { title: "x" }, { overlap: 100, grouping: :stacked }], [changes(bars, width_emu: 1, height_emu: 2), changes(bars, title: "x"), changes(bars, grouping: :stacked)])
    stacked = { type: :bar, grouping: :stacked, overlap: 100 }
    [
      [{ grouping: :clustered }, stacked, { overlap: nil }], [{ grouping: :clustered }, { **stacked, overlap: 50 }, {}], [{ grouping: :clustered }, { **stacked, overlap: nil }, { overlap: nil }], [{ grouping: :percent_stacked }, stacked, {}],
      [{ grouping: :stacked, overlap: 1 }, { type: :bar }, {}], [{ grouping: :stacked, overlap: nil }, { type: :bar }, {}], [{ title: "x" }, stacked, {}], [{ grouping: nil }, stacked, {}], [{ grouping: :stacked }, { type: :line }, {}],
      [{ grouping: :stacked, type: :column }, { type: :line }, { overlap: 100 }]
    ].each { |given, held, expected| assert_equal([given, expected], [given, Xlsxrb::DslHelpers.regrouped_chart(given, held)]) }
    line = chart(:line, series: { values: "A1" })
    [{ values: "B1", type: :bar }, @elements::ChartSeries.new(values: "B1", type: :bar)].each { |series| assert_equal({ overlap: 100, grouping: :stacked, series: series }, changes(line, grouping: :stacked, series: series)) }
  end

  test "the data labels of a chart that is changed stay apart from those of its series" do
    labels = { show_value: true }
    held = chart(series: [{ values: "A1", data_labels: labels }, { values: "B1" }], data_labels: { show_percent: true })
    taken = { values: "C1", data_labels: false }
    given = [{ values: "C1" }, { values: "D1" }]
    assert_equal({ series: [taken, { values: "D1" }] }, changes(held, series: given))
    assert_equal([{ series: [taken] }] * 2, [changes(held, series: { values: "C1" }), changes(held, series: @elements::ChartSeries.new(values: "C1"))])
    assert_equal([{ values: "C1", data_labels: labels }], changes(held, series: { values: "C1", data_labels: labels })[:series])
    assert_equal([[taken], [taken], given.first(1)], [held.data_labels, { show_percent: true }, labels].map { |own| changes(held, series: given.first(1), data_labels: own)[:series] })
    assert_equal({ title: "x" }, changes(held, title: "x"))
    assert_equal({ series: nil, data_labels: labels }, changes(held, series: nil, data_labels: labels))
    assert_equal({ series: given }, changes(chart(series: { values: "A1", data_labels: labels }), series: given))
    assert_equal({ series: given }, changes(chart(data_labels: labels), series: given))

    same = chart(series: [{ values: "A1", data_labels: labels }, { values: "B1", data_labels: { show_percent: true } }], data_labels: labels)
    [labels, nil].each { |own| assert_equal([own, [nil, { show_percent: true }]], changes(same, data_labels: own).then { |changed| [changed[:data_labels], changed[:series].map { |series| series.data_labels&.to_h }] }) }
    assert_equal({ data_labels: nil, series: [] }, changes(chart(data_labels: labels), data_labels: nil))
  end

  test "a value of another type in a part of a chart is named with the keywords that lead to it" do
    legend = @elements::ChartLegend.holding(overlay: "x")
    title = @elements::ChartTitle.holding(text: "x", rotation: 500, overlay: 1, font: { size: 5000 })
    held = @elements::Chart.holding(type: :bar, legend: legend, title: title, category_axis: @elements::ChartAxis.holding(title: @elements::ChartTitle.holding(text: "x", rotation: "a")), gap_width: 1, vary_colors: "y")
    problems = Xlsxrb::DslHelpers.chart_type_problems(held)
    assert_equal(['chart vary_colors: takes true or false, got "y"', 'chart category_axis title rotation: takes a number from -360 to 360, in degrees, got "a"', "chart title overlay: takes true or false, got 1", 'chart legend overlay: takes true or false, got "x"'].sort, problems.sort)
    assert_empty(Xlsxrb::DslHelpers.chart_type_problems(chart(series: { values: "A1" })))
    far = @elements::Chart.holding(type: :bar, category_axis: @elements::ChartAxis.holding(label_rotation: 40_000))
    assert_equal(["chart category_axis label_rotation: takes degrees that fit in 32 bits of 60,000ths, got 40000"], Xlsxrb::DslHelpers.chart_type_problems(far))
  end

  test "a value object of a chart rejects a keyword of 0.3.x with the one that replaces it" do
    {
      @elements::ChartLegend => { { options: {} } => "unknown keyword: :options for Xlsxrb::Elements::ChartLegend; pass its keys as keywords" }, @elements::ChartSeries => { { bogus: 1, line_color: 1 } => "unknown keyword: :line_color for Xlsxrb::Elements::ChartSeries; use line: { color: }" },
      @elements::Chart => { { cat_axis_title: 1 } => "unknown keyword: :cat_axis_title for Xlsxrb::Elements::Chart; use category_axis: { title: }" }
    }.each { |klass, cases| cases.each { |given, expected| assert_equal(expected, message { Xlsxrb::DslHelpers.reject_removed_chart_keywords(klass, given) }) } }
    assert_nothing_raised { Xlsxrb::DslHelpers.reject_removed_chart_keywords(@elements::ChartSeries, { values: 1, bogus: 2 }) }
    assert_equal({ position: :chart_legend_position }, Xlsxrb::DslHelpers.__send__(:chart_enums, @elements::ChartLegend))
  end
end

class DslHelpersImageSizeTest < Test::Unit::TestCase
  %w[image_pixels jpeg_pixels header_image_size].each { |name| cover "Xlsxrb::DslHelpers.#{name}" }

  PNG = [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A].pack("C*").freeze

  def png(*sides) = "#{PNG}#{"\0" * 8}".b + sides.pack("N*")
  def jpeg(*segments) = [0xFF, 0xD8].pack("C*") + segments.join.b
  def segment(marker, content) = [0xFF, marker, content.bytesize + 2].pack("CCn") + content
  def frame(marker, down, across) = segment(marker, [8, down, across].pack("Cnn"))
  def pixels(data) = Xlsxrb::DslHelpers.image_pixels(data)

  test "the pixels of an image are read from its header" do
    assert_equal([[300, 200], [3, 2], [5, 4], [5, 4]], [png(300, 200), "GIF89a".b + [3, 2].pack("v2"), "BM#{"\0" * 16}".b + [5, 4].pack("l<2"), "BM#{"\0" * 16}".b + [5, -4].pack("l<2")].map { |data| pixels(data) })
    assert_equal([7, 6], pixels((+"").force_encoding(Encoding::UTF_8) << jpeg(frame(0xC0, 6, 7)).force_encoding(Encoding::UTF_8)))
    [png, png(1), png(0, 2), png(2, 0), "GIF89a", "GIF89a\1\0", "BM#{"\0" * 14}", "BM#{"\0" * 16}\1\0\0\0", "text", ""].each { |data| assert_nil(pixels(data), data.inspect) }
  end

  test "the pixels of a JPEG are those of its frame, after the segments before it" do
    found = {
      jpeg(segment(0xE0, "JFIF\0"), segment(0xDB, "x" * 300), frame(0xC0, 6, 7)) => [7, 6], jpeg("\xFF".b, frame(0xC2, 600, 700)) => [700, 600], jpeg("\xFF\xFF".b, frame(0xC2, 600, 700)) => [700, 600], jpeg(segment(0xBF, "\0" * 8), frame(0xC0, 6, 7)) => [7, 6],
      jpeg(segment(0xC4, "\0" * 8), frame(0xC1, 6, 7)) => [7, 6], jpeg(segment(0xC8, "\0" * 8), frame(0xC1, 6, 7)) => [7, 6], jpeg(segment(0xCC, "\0" * 8), frame(0xCF, 6, 7)) => [7, 6], jpeg(segment(0xE0, ""), frame(0xC0, 6, 7)) => [7, 6]
    }
    found.each { |data, size| assert_equal(size, pixels(data), data.inspect) }
    unread = [jpeg, jpeg([0xFF].pack("C")), jpeg(segment(0xE0, "JFIF\0")), jpeg([0xFF, 0xE0].pack("C*")), jpeg([0xFF, 0xE0, 0, 1].pack("C*"), frame(0xC0, 6, 7)), jpeg("x", frame(0xC0, 6, 7)), jpeg(frame(0xC0, 6, 7)[0, 7]), jpeg(segment(0xD0, "\0" * 8))]
    unread.each { |data| assert_nil(pixels(data), data.inspect) }
  end

  test "an image of a header has the size that is given, with its proportions, or fits into the box" do
    size = ->(data, **given) { Xlsxrb::DslHelpers.header_image_size(data, **given) }
    assert_equal([[72.0, 24.0], [24.0, 36.0], [72.0, 36.0], [18.0, 36.0]], [png(300, 100), png(200, 300), "text", png(1, 2)].map { |data| size.call(data) })
    assert_equal([[30.0, 10.0], [30.0, 10.0], [5.0, 6.0], [10.0, 3.33]], [{ width: 30 }, { height: 10 }, { width: 5, height: 6 }, { width: 10 }].map { |given| size.call(png(300, 100), **given) })
    assert_equal([0.75, 75.0], size.call(png(1, 100), height: 75))
    assert_equal([[20.0, 10.0], [0.5r.to_f + 0.25, 1.0]], [size.call("text", width: 20), size.call(png(1, 2), width: 1r / 2)])
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    [["width", 0], ["width", -1], %w[width 3], ["height", Float::NAN], ["height", Float::INFINITY], ["height", 1i]].each do |name, given|
      error = assert_raise(ArgumentError) { size.call("text", name.to_sym => given) }
      assert_equal("header_footer_image #{name}: must be a positive number of points, got #{given.inspect}", error.message)
    end
  end
end

class DslHelpersHeldValuesTest < Test::Unit::TestCase
  %w[
    canonical_option! check_attribute_value check_date_text check_pivot_parts check_style_value enum_problems held_pivot_table normalize_table_options option_type_problems own_text own_texts
    reject_repeated_column shape_preset without_defaults
  ].each { |name| cover "Xlsxrb::DslHelpers.#{name}" }

  setup do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    @elements = Xlsxrb::Elements
  end

  # What the helper returns, or the message of the ArgumentError that it raises.
  def result(name, ...)
    Xlsxrb::DslHelpers.__send__(name, ...)
  rescue ArgumentError => e
    e.message
  end

  # Checks the result for each list of arguments.
  def assert_results(name, results)
    results.each { |given, expected| assert_equal([expected], [result(name, *given)], "#{name} #{given.inspect}") }
  end

  test "a table has the options that are given" do
    table = ->(**given) { result(:normalize_table_options, "A1:B3", columns: "a", **given) }
    plain = { ref: "A1:B3", columns: ["a"] }
    held = @elements::TableStyleInfo.new(name: "Z")
    form = "table style_info: takes the name of a table style, or a Hash of name: and the flags of the style, got 1"
    {
      {} => plain, { ref: "$a$1:B3" } => plain, { style_info: nil } => plain, { totals_row_shown: true } => { **plain, totals_row_shown: true, totals_row_count: 1 }, { totals_row_shown: true, totals_row_count: 2 } => { **plain, totals_row_shown: true, totals_row_count: 2 },
      { totals_row_shown: false } => { **plain, totals_row_shown: false }, { id: 3 } => { **plain, id: 3 }, { id: 3, header_row_count: 0 } => { **plain, id: 3, header_row_count: 0 },
      { id: 3, auto_filter: false, style_info: false } => { **plain, id: 3, auto_filter: false, style_info: false }, { style_info: false } => { **plain, style_info: false }, { style_info: :X } => { **plain, style_info: { name: "X" } }, { style_info: "X", id: 1 } => { **plain, id: 1, style_info: { name: "X" } },
      { style_info: { show_row_stripes: true }, id: 1 } => { **plain, id: 1, style_info: { show_row_stripes: true } }, { style_info: { name: nil }, id: 1 } => { **plain, id: 1, style_info: { name: nil } },
      { style_info: held } => { **plain, style_info: held }, { style_info: held, id: 1 } => { **plain, id: 1, style_info: held }, { name: :n, display_name: "d" } => { **plain, name: "n", display_name: "d" },
      { name: "é".encode("ISO-8859-1"), display_name: "é".encode("UTF-16LE") } => { **plain, name: "é", display_name: "é" },
      { auto_filter: true } => { **plain, auto_filter: true }, { sort_state: { ref: "A2:A3" } } => { **plain, sort_state: { ref: "A2:A3", conditions: [] } },
      { auto_filter: "A1:B3" } => 'table auto_filter: takes true, false, an Elements::AutoFilter, or a Hash of ref:, got "A1:B3"', { ref: "A1:B4" } => "table is given the range A1:B3 and the range A1:B4; give one of them", { style_info: 1 } => form, { style_info: { x: 1 } } => "keyword :x for table style_info is not written to the file", { name: 1 } => "table name: takes a String or a Symbol, got 1", { x: 1 } => "unknown keyword: :x for table",
      { display_name: 1 } => "table display_name: takes a String or a Symbol, got 1", { id: "x" } => "table id: takes an Integer in 1..4294967295, got \"x\"", { published: true } => "keyword :published for table is not written to the file",
      { style_info: { name: 1 } } => "table style_info name: takes a String or a Symbol, got 1"
    }.each { |given, expected| assert_equal(expected, table.call(**given), given.inspect) }
    assert_equal([%w[a b], 'Invalid table range: "x"'], [result(:normalize_table_options, "A1:B3", columns: %w[a b])[:columns], result(:normalize_table_options, "x", columns: "a")])
  end

  test "a value that is not what an attribute or a style takes is named with it" do
    assert_results(:check_attribute_value, { [@elements::PageSetup, :scale, 80] => nil, [@elements::PageSetup, :scale, "x"] => 'scale=: takes an Integer in 10..400, got "x"' })
    style = "the name of a style, its index, or a Hash of its options, got 1.5"
    assert_results(:check_style_value, { [:style, :a, "row"] => nil, [:style, 1.5, "row"] => "row style: takes #{style}", [:cell_styles, 1.5, "row"] => "row cell_styles: takes a style, or an Array or a Hash of styles, where a style is its name, its index, or a Hash of its options, got 1.5" })
    assert_results(:reject_repeated_column, { ["columns", 27] => "columns has two keys for column AB; give each column once" })
    assert_results(:shape_preset, { [:rect, nil] => :rect, [:ellipse, nil] => :ellipse, [nil, nil] => "Invalid preset: nil (expected a canonical Symbol)", [:rect, 1] => "Invalid shape custom_geometry: 1 (expected the one of a shape that was read)" })
    outline = { name: "custGeom", attributes: {}, children: [] }
    assert_results(:shape_preset, { [:rect, outline] => nil, [:ellipse, outline] => "keyword :custom_geometry for shape with preset: is not written to the file" })
    reads = ->(options) { [result(:canonical_option!, options, :ref, "it", "cell") { |ref| ref.upcase if ref == "a1" }, options] }
    assert_equal([[nil, {}], [nil, { ref: nil }], ["", {}], ["A1", { ref: "A1" }], ['it ref: "x" is no cell of a sheet', { ref: "x" }]], [{}, { ref: nil }, { ref: "" }, { ref: "a1" }, { ref: "x" }].map(&reads))
  end

  test "the fields and the records of a pivot table are those of its source" do
    base = { source_ref: "A1:B3", destination: "D1", row_fields: [0], data_fields: [{ field: 1, subtotal: :sum }], field_names: %w[a b] }
    other = ->(index, given) { "pivot_table fields: the field #{index} has #{given}, which is not what row_fields:, column_fields:, page_fields:, and data_fields: say" }
    {
      {} => nil, { fields: nil } => nil, { fields: [] } => nil, { fields: [{}, {}] } => nil, { fields: [{ axis: :row }, { data_field: true }], cache_id: 1, sheet: "x" } => nil,
      { fields: [{}] } => "pivot_table fields: takes a Hash for each of the 2 fields of the source, got [{}]", { fields: [{ axis: :column, items: [] }, {}] } => other.call(0, { axis: :column }), { fields: [{}, { data_field: false }] } => other.call(1, { data_field: false }),
      { cache: { records: [[1, 2]] } } => [[1, 2]], { cache: { records: [[1, 2], [1]] }, cache_id: 1, sheet: "x" } => "pivot_table cache records: takes an Array of 2 values for each record, got [1]"
    }.each { |given, expected| assert_equal([expected], [result(:check_pivot_parts, { **base, **given })], given.inspect) }
    held = [{ **base, cache_id: 1, sheet: "x" }, @elements::PivotTable.new(**base)].map { |entry| result(:held_pivot_table, entry, "S", 2) }
    assert_equal([["PivotTable2", "S", { name: "Sum of b", field: 1, subtotal: :sum }]] * 2, held.map { |table| [table.name, table.to_h.dig(:cache, :source_sheet), table.to_h[:data_fields][0]] })
  end

  test "a date or a time in a formula is told from a calculation and from cells" do
    message = ->(text, kind) { "#{text.inspect} in a rule is no date or time but #{kind}; give a Date or a Time" }
    {
      "2026-01-02" => "a calculation", "2026/1/2" => "a calculation", "1/2/2026" => "a calculation", "12:30" => "a range of rows"
    }.each { |text, kind| assert_equal(message.call(text, kind), result(:check_date_text, text, "a rule")) }
    ["1:2", "A1", "2026-01/02", 5, nil, "=2026-01-02"].each { |text| assert_nil(result(:check_date_text, text, "a rule")) }
  end

  test "a text is held as a frozen copy in UTF-8, and binary data as it is" do
    given = +"é"
    held = Xlsxrb::DslHelpers.own_text(given)
    given << "x"
    assert_equal(["é", true, "é", "\xE9"], [held, held.frozen?, Xlsxrb::DslHelpers.own_text("é".encode("ISO-8859-1")), Xlsxrb::DslHelpers.own_text("\xE9".b)])
    data = "\xE9".b
    options = { name: +"a", old: "é".encode("ISO-8859-1"), data: data, count: 1 }
    texts = Xlsxrb::DslHelpers.own_texts(options)
    assert_equal([{ name: "a", old: "é", data: data, count: 1 }, true], [texts, texts[:name].frozen?])
    assert_same(data, texts[:data])
    [{ a: +"a" }, { a: -"é".encode("ISO-8859-1") }].each { |unlike| assert_true(Xlsxrb::DslHelpers.own_texts(unlike)[:a].then { |text| text.frozen? && text.encoding == Encoding::UTF_8 }) }
    broken = (+"\x00\xD8").force_encoding("UTF-16LE")
    assert_equal([broken, true], Xlsxrb::DslHelpers.own_text(broken).then { |text| [text, text.frozen?] })
    [{ count: 1, name: "a" }, {}].each { |kept| assert_same(kept, Xlsxrb::DslHelpers.own_texts(kept)) }
  end

  test "an element says which of its values Excel does not know, also in its parts" do
    position = "Invalid position: \"zz\" (expected a canonical Symbol such as :bottom, :top_right, :left, :right, :top)"
    legend = @elements::ChartLegend.holding(position: "zz")
    chart = @elements::Chart.holding(type: :bar, legend: legend)
    assert_results(:enum_problems, { [legend] => [position], [chart] => [position], [[legend, { a: legend }]] => [position] * 2, [{ a: [legend] }] => [position], [@elements::ChartLegend.holding(position: :left)] => [], [1] => [], [nil] => [], [[]] => [] })
    known = [@elements::PageSetup.new(orientation: :landscape), loaded_object(@elements::PageSetup, draft: true, orientation: false), @elements::Font.new(underline: true), @elements::DrawingLine.new(dash: :dot)]
    unknown = { orientation: @elements::PageSetup.new(orientation: "zz"), underline: @elements::Font.new(underline: "zz"), dash: @elements::DrawingLine.new(dash: "zz") }
    assert_equal([[]] * 4, known.map { |item| result(:enum_problems, item) })
    line = @elements::DrawingLine.new(dash: "zz", cap: :flat, join: "yy", head_end: { type: "xx" }, tail_end: { width: "ww" })
    assert_equal(["dash", "join", "head_end type", "tail_end width"], result(:enum_problems, line).map { |text| text[/\AInvalid (.*?):/, 1] })
    assert_equal(["Invalid orientation: true (expected a canonical Symbol such as :default, :portrait, :landscape)"], result(:enum_problems, loaded_object(@elements::PageSetup, orientation: true)))
    unknown.each { |name, item| assert_equal(["Invalid #{name}: \"zz\" (expected a canonical Symbol"], result(:enum_problems, item).map { |text| text[/\A.*Symbol/] }) }
    rich = @elements::RichText.new(runs: [{ text: "a" }])
    assert_results(:option_type_problems, {
                     [:comment, { author: 1, text: rich, visible: 3 }] => ["comment author: takes a String or a Symbol, got 1", "comment visible: takes true or false, got 3"], [:comment, { author: "a" }] => []
                   })
  end

  test "a value that a reader returns without the attribute is not written" do
    setup = @elements::PageSetup.new(scale: 80, draft: false, black_and_white: true)
    assert_equal({ scale: 80, black_and_white: true }, Xlsxrb::DslHelpers.without_defaults(setup).to_h.compact)
    assert_equal({ scale: 80, draft: false, black_and_white: true }, Xlsxrb::DslHelpers.without_defaults(setup, [:scale]).to_h.compact)
    format = @elements::ConditionalFormat.new(type: :top10, sqref: "A1", rank: 1, percent: false, bottom: true, formulas: [])
    assert_equal({ bottom: true }, Xlsxrb::DslHelpers.without_defaults(format, %i[percent bottom formulas]).to_h.slice(:percent, :bottom, :formulas).compact)
    scale = @elements::ConditionalFormat.new(type: :color_scale, sqref: "A1", color_scale: { colors: %w[FF0000 00FF00] })
    assert_not_nil(Xlsxrb::DslHelpers.without_defaults(scale, %i[color_scale]).color_scale)
    texts = @elements::HeaderFooter.new(odd_header: "", odd_footer: "a", align_with_margins: true, scale_with_document: false)
    assert_equal({ odd_footer: "a", scale_with_document: false }, Xlsxrb::DslHelpers.without_defaults(texts).to_h.compact)
  end
end

class DslHelpersNamesTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.given_name"
  cover "Xlsxrb::DslHelpers.sheet_place"

  test "given_name takes a String or a Symbol, and gives a text of its own" do
    given = +"a"
    assert_equal(["a", "a", ""], [given, :a, ""].map { |name| Xlsxrb::DslHelpers.given_name("the name of a style", name) })
    assert_not_same(given, Xlsxrb::DslHelpers.given_name("the name of a style", given))
    assert_equal(Encoding::UTF_8, Xlsxrb::DslHelpers.given_name("the name of a style", "\u3042".encode("Shift_JIS")).encoding)
    error = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.given_name("the name of a style", 1) }
    assert_equal("the name of a style: takes a String or a Symbol, got 1", error.message)
    ["a\u0001", :"a\x01"].each { |name| assert_match(/has U\+0001, which XML cannot hold/, assert_raise(ArgumentError) { Xlsxrb::DslHelpers.given_name("the name of a style", name) }.message) }
  end

  test "sheet_place finds a sheet by its exact name first, then as Excel compares names" do
    {
      [%w[a A], "A"] => 1, [%w[a A], :a] => 0, [%w[Data data], "DATA"] => 0, [%w[Other Data], :dATA] => 1, [[nil, "Data"], "data"] => 1,
      [["\u00e9"], "\u00c9".b] => 0, [["1"], 1] => 0, [["Data"], "x"] => nil, [[nil], "x"] => nil, [[], "x"] => nil
    }.each { |(names, name), place| assert_equal([place], [Xlsxrb::DslHelpers.sheet_place(names, name)], "#{name.inspect} in #{names}") }
  end
end

class DslHelpersPivotNamesTest < Test::Unit::TestCase
  cover "Xlsxrb::DslHelpers.pivot_source_header"
  cover "Xlsxrb::DslHelpers.pivot_header_names"
  cover "Xlsxrb::DslHelpers.pivot_header_text"

  # The names of the fields of a source whose header row has the values.
  def names(source, values)
    Xlsxrb::DslHelpers.pivot_header_names(source) { values }
  end

  test "pivot_source_header gives the sheet, the row, and the columns of the header of a range" do
    header = Xlsxrb::DslHelpers.method(:pivot_source_header)
    {
      "B2:C4" => [nil, 1, 1, 2], "$B$2:$C$4" => [nil, 1, 1, 2], "A1" => [nil, 0, 0, 0], "S!B2:C4" => ["S", 1, 1, 2], "'It''s'!A1:B2" => ["It's", 0, 0, 1], "'a!b'!A1:B2" => ["a!b", 0, 0, 1], "'$'!A1:B2" => ["$", 0, 0, 1],
      "Table1" => nil, "S!Table1" => nil, "" => nil, nil => nil
    }.each { |source, place| assert_equal(place, header.call(source), source.inspect) }
  end

  test "the names of the fields of a pivot table are the texts of the header of its source" do
    asked = []
    values = ->(*place) { (asked << place) && ["x", "a", 1, "y"] }
    assert_equal([%w[a 1], %w[a 1]], ["B3:C9", "'S 1'!B3:C9"].map { |source| Xlsxrb::DslHelpers.pivot_header_names(source, &values) })
    assert_equal([[nil, 2], ["S 1", 2]], asked)
    assert_nil(Xlsxrb::DslHelpers.pivot_header_names("Table1", &values))
    assert_equal(2, asked.size)
    [nil, ["a"], ["a", nil], ["a", ""], ["a", Float::NAN], ["a", Date.new(2026, 1, 2)]].each { |row| assert_nil(names("A1:B9", row), row.inspect) }
  end

  test "a name that differs from another one in its case only gets a number" do
    assert_equal([%w[A a2 A3], %w[a A2 b]], [names("A1:C9", %w[A a A]), names("A1:C9", %w[a A b])])
  end

  test "a header cell that is no text gives the text that Excel shows" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    elements = Xlsxrb::Elements
    formula = ->(value) { elements::Formula.new(expression: "A2", cached_value: value) }
    {
      1 => "1", 2.0 => "2", 2.5 => "2.5", -0.5 => "-0.5", 1e15 => "1000000000000000", true => "TRUE", false => "FALSE", a: "a", formula.call("f") => "f", formula.call(3.0) => "3", elements::RichText.new(runs: [{ text: "r" }, { text: "t" }]) => "rt",
      "\u3042".encode("UTF-16LE") => "\u3042"
    }.each { |value, text| assert_equal([value.is_a?(Symbol) ? value.to_s : text], names("A1:A2", [value]), value.inspect) }
    [formula.call(nil), Float::INFINITY, Rational(1, 2)].each { |value| assert_nil(names("A1:A2", [value]), value.inspect) }
  end

  test "a name that another field has gets the next number that no field has" do
    {
      %w[a a a] => %w[a a2 a3], %w[a A b a] => %w[a A2 b a3], %w[a a2 a a] => %w[a a2 a3 a4], %w[a a a2 a2 a] => %w[a a2 a22 a23 a3], %w[a3 a a a a] => %w[a3 a a2 a4 a5]
    }.each { |header, fields| assert_equal(fields, names("A1:#{%w[A B C D E][header.size - 1]}9", header), header.inspect) }
  end
end
