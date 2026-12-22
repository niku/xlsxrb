# frozen_string_literal: true

require "test_helper"

class DslHelpersTest < Test::Unit::TestCase
  cover Xlsxrb::DslHelpers
  cover Xlsxrb::Elements::Workbook

  # --- normalize_merge_range ---

  test "normalize_merge_range with string range" do
    assert_equal("A1:C3", Xlsxrb::DslHelpers.normalize_merge_range("A1:C3"))
    assert_equal("A1", Xlsxrb::DslHelpers.normalize_merge_range("A1"))

    # Invalid range in strict mode
    assert_raises(ArgumentError) { Xlsxrb::DslHelpers.normalize_merge_range("invalid_range") }
    assert_raises(ArgumentError) { Xlsxrb::DslHelpers.normalize_merge_range("123:456") }

    # Lenient mode bypasses format check
    assert_equal("custom_range", Xlsxrb::DslHelpers.normalize_merge_range("custom_range", strict_excel_mode: false))
  end

  # --- normalize_protection_options ---

  test "normalize_protection_options hashes plain text password" do
    opts = { allow_select_locked_cells: false, password: "mypassword" }
    normalized = Xlsxrb::DslHelpers.normalize_protection_options(opts)

    assert_nil(normalized[:password])
    assert_equal("SHA-512", normalized[:algorithm_name])
    assert_not_nil(normalized[:hash_value])
    assert_not_nil(normalized[:salt_value])
    assert_equal(100_000, normalized[:spin_count])
    assert_equal(false, normalized[:allow_select_locked_cells])

    # Original opts must not be mutated
    assert_equal("mypassword", opts[:password])
    refute(opts.key?(:hash_value))

    # 4-hex-digit plain-text password is always SHA-512 hashed (ADR 0031)
    hex_hashed = Xlsxrb::DslHelpers.normalize_protection_options({ password: "04B2" })
    assert_nil(hex_hashed[:legacy_password_hash])
    assert_equal("SHA-512", hex_hashed[:algorithm_name])
    assert_not_nil(hex_hashed[:hash_value])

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
    hashed = Xlsxrb::DslHelpers.normalize_workbook_protection({ "password" => "secret", "lock_structure" => true })
    assert_nil(hashed[:password])
    assert_nil(hashed[:legacy_password_hash])
    assert_equal("SHA-512", hashed[:algorithm_name])
    assert_not_nil(hashed[:hash_value])
    assert_not_nil(hashed[:salt_value])
    assert_equal(100_000, hashed[:spin_count])
    assert_equal(true, hashed[:lock_structure])

    hex_hashed = Xlsxrb::DslHelpers.normalize_workbook_protection({ password: "ABCD" })
    assert_nil(hex_hashed[:legacy_password_hash])
    assert_equal("SHA-512", hex_hashed[:algorithm_name])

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

  # --- normalize_column_indices ---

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

  # --- normalize_page_margins ---

  test "normalize_page_margins compacts nil values" do
    margins = Xlsxrb::DslHelpers.normalize_page_margins(top: 0.75, bottom: 0.75)
    assert_equal({ top: 0.75, bottom: 0.75 }, margins)

    all_margins = Xlsxrb::DslHelpers.normalize_page_margins(
      left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3
    )
    assert_equal(6, all_margins.size)
  end

  # --- normalize_table_options ---

  test "normalize_table_options builds canonical hash" do
    tbl = Xlsxrb::DslHelpers.normalize_table_options(
      "A1:C10",
      columns: %w[ID Name Price],
      name: "Products",
      display_name: "ProductsTable",
      style: "TableStyleMedium2",
      auto_filter: false
    )
    assert_equal("A1:C10", tbl[:ref])
    assert_equal(%w[ID Name Price], tbl[:columns])
    assert_equal("Products", tbl[:name])
    assert_equal("ProductsTable", tbl[:display_name])
    assert_equal("TableStyleMedium2", tbl[:style])
    assert_equal(false, tbl[:auto_filter])

    # Minimal table options without optional keys
    min_tbl = Xlsxrb::DslHelpers.normalize_table_options("B2:D5", columns: %w[X Y])
    assert_equal("B2:D5", min_tbl[:ref])
    assert_equal(%w[X Y], min_tbl[:columns])
    refute(min_tbl.key?(:name))
    refute(min_tbl.key?(:display_name))
    refute(min_tbl.key?(:style))

    # Symbol columns and totals_row normalization
    sym_tbl = Xlsxrb::DslHelpers.normalize_table_options(
      "A1:C10",
      columns: [:id, { name: :total, totals_row_function: :sum }, "status"],
      totals_row: true,
      auto_filter: false
    )
    assert_equal("A1:C10", sym_tbl[:ref])
    assert_equal("id", sym_tbl[:columns][0])
    assert_equal({ name: "total", totals_row_function: :sum }, sym_tbl[:columns][1])
    assert_equal("status", sym_tbl[:columns][2])
    assert_equal(1, sym_tbl[:totals_row_count])
    assert_equal(false, sym_tbl[:auto_filter])

    # totals_row: false sets totals_row_count: 0
    tr_false = Xlsxrb::DslHelpers.normalize_table_options("A1:B2", columns: %w[A B], totals_row: false)
    assert_equal(0, tr_false[:totals_row_count])

    # totals_row: true / false
    trs_true = Xlsxrb::DslHelpers.normalize_table_options("A1:B2", columns: %w[A B], totals_row: true)
    assert_equal(1, trs_true[:totals_row_count])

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
          { name: "total", formula: :"[@a]*2", totals_row_formula: "SUM([total])", calculated_column_formula: "[@a]*2", totals_row_function: :custom },
          { name: "x", calculated_column_formula: "[@b]", formula: "[@ignored]" },
          { totals_row_function: :sum }
        ],
        name: "Sales",
        display_name: "SalesTable",
        style: "TableStyleLight1"
      },
      Xlsxrb::DslHelpers.normalize_table_options(
        "A1:D3",
        columns: [
          :id,
          hash_subclass[{ name: :total, formula: :"[@a]*2", totals_row_formula: :"SUM([total])" }],
          { name: "x", calculated_column_formula: "[@b]", formula: "[@ignored]" },
          { totals_row_function: :sum }
        ],
        name: :Sales,
        display_name: :SalesTable,
        style: "TableStyleLight1"
      )
    )

    array_subclass = Class.new(Array)
    assert_equal({ ref: "A1:B2", columns: %w[a b] }, Xlsxrb::DslHelpers.normalize_table_options("A1:B2", columns: array_subclass[:a, :b]))
    { nil => 0, "3" => 3 }.each do |given, count|
      assert_equal({ ref: "A1:B2", columns: %w[a b], totals_row_count: count }, Xlsxrb::DslHelpers.normalize_table_options("A1:B2", columns: %w[a b], totals_row_count: given))
    end
    capture_warnings do
      { nil => 0, 2 => 2 }.each do |given, count|
        assert_equal({ ref: "A1:B2", columns: %w[a b], totals_row_count: count }, Xlsxrb::DslHelpers.normalize_table_options("A1:B2", columns: %w[a b], totals_row: given))
      end
    end

    # The deprecation warning points at the caller outside the library, not at the library frame that called normalize_table_options.
    line = nil
    warning = capture_warnings do
      Xlsxrb.build do |w|
        w.sheet("S") do |s|
          line = __LINE__ + 1
          s.table("A1:B3", columns: %w[A B], totals_row: true)
        end
      end
    end
    assert_equal("#{__FILE__}:#{line}: warning: [Xlsxrb DEPRECATION] Table option totals_row: is deprecated and will be removed in 0.3.0; use totals_row_count: instead.\n", warning)

    {
      -> { Xlsxrb::DslHelpers.normalize_table_options("A0", columns: %w[a]) } => 'Invalid table range: "A0"',
      -> { Xlsxrb::DslHelpers.normalize_table_options("A1:B2", columns: %w[a], bogus: 1) } => "unknown keyword: :bogus for table",
      -> { Xlsxrb::DslHelpers.normalize_table_options("A1:B2", columns: [{ name: "a", bogus: 1 }]) } => "unknown keyword: :bogus for table column",
      -> { Xlsxrb::DslHelpers.normalize_table_options("A1:B2", columns: [{ name: "a", totals_row_function: "sum" }]) } =>
        "Invalid totals_row_function: \"sum\" (expected a canonical Symbol such as :none, :sum, :min, :max, :average, :count, :count_nums, :std_dev, :var, :custom); did you mean :sum?"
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
      ["A1:B2,", "print_area"] => 'Invalid print_area range: ""',
      ["A1, B0", "page"] => 'Invalid page range: "B0"',
      ["", "page"] => 'Invalid page range: ""',
      [nil, "page"] => "Invalid page range: nil"
    }.each do |(range, context), message|
      call = context == "print_area" ? -> { Xlsxrb::DslHelpers.validate_print_area!(range) } : -> { Xlsxrb::DslHelpers.validate_print_area!(range, context: context) }
      assert_raise(ArgumentError.new(message)) { call.call }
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
    hashed = Xlsxrb::DslHelpers.normalize_workbook_protection({ password: "secret", lock_structure: true, **nil_fields })
    assert_equal({ legacy_password_hash: nil, algorithm_name: "SHA-512", spin_count: 100_000, lock_structure: true }, hashed.except(:hash_value, :salt_value))
    assert_kind_of(String, hashed[:hash_value])
    assert_kind_of(String, hashed[:salt_value])
    string_subclass = Class.new(String)
    assert_equal("SHA-512", Xlsxrb::DslHelpers.normalize_workbook_protection({ password: string_subclass.new("secret") })[:algorithm_name])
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

  test "ranges_overlap? matches a cell-by-cell intersection for every pair of rectangles on a 3x3 grid" do
    rects = [0, 1, 2].repeated_permutation(4).select { |r1, c1, r2, c2| r1 <= r2 && c1 <= c2 }
    cells = rects.to_h { |r1, c1, r2, c2| [[r1, c1, r2, c2], (r1..r2).to_a.product((c1..c2).to_a)] }
    rects.product(rects).each do |first, second|
      assert_equal(cells[first].intersect?(cells[second]), Xlsxrb::DslHelpers.ranges_overlap?(first, second), "#{first.inspect} vs #{second.inspect}")
    end
  end

  # --- absolute_range ---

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

  # --- normalize_row_values ---

  test "normalize_row_values returns array as-is without allocations" do
    arr = [1, "two", 3.0]
    assert_same(arr, Xlsxrb::DslHelpers.normalize_row_values(arr))
    assert_nil(Xlsxrb::DslHelpers.normalize_row_values(nil))
  end

  test "normalize_row_values converts column-keyed hash to sparse array" do
    assert_equal([], Xlsxrb::DslHelpers.normalize_row_values({}))
    assert_equal([10, nil, 30], Xlsxrb::DslHelpers.normalize_row_values({ "A" => 10, "C" => 30 }))
    assert_equal(["x", nil, "y"], Xlsxrb::DslHelpers.normalize_row_values({ 0 => "x", 2 => "y" }))
    assert_equal([42], Xlsxrb::DslHelpers.normalize_row_values({ A: 42 }))

    # Hash subclass support
    subclass_hash = Class.new(Hash).new
    subclass_hash["B"] = 99
    assert_equal([nil, 99], Xlsxrb::DslHelpers.normalize_row_values(subclass_hash))
  end

  # --- normalize_row_styles ---

  test "normalize_row_styles returns non-hash values as-is without allocations" do
    arr = %i[s1 s2]
    assert_same(arr, Xlsxrb::DslHelpers.normalize_row_styles(arr))
    assert_nil(Xlsxrb::DslHelpers.normalize_row_styles(nil))
    assert_equal(:bold, Xlsxrb::DslHelpers.normalize_row_styles(:bold))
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

  # --- validate_row_bounds! ---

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
    assert_equal("Row height -0.1 must be between 0 and 409 points (Excel limitation)", err.message)

    # Row height exceeds 409
    err = assert_raises(ArgumentError) do
      Xlsxrb::DslHelpers.validate_row_bounds!(0, 409.1, strict_excel_mode: true)
    end
    assert_equal("Row height 409.1 must be between 0 and 409 points (Excel limitation)", err.message)

    # Lenient mode bypasses all checks
    assert_nil(Xlsxrb::DslHelpers.validate_row_bounds!(2_000_000, 1000, strict_excel_mode: false))
    assert_nil(Xlsxrb::DslHelpers.validate_row_bounds!(2_000_000, -10, strict_excel_mode: false))
  end

  # --- compress_runs & complement_runs ---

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

  # --- area_ref & chunked_sqrefs ---

  test "area_ref formats single cell and rectangular range" do
    assert_equal("A1", Xlsxrb::DslHelpers.area_ref([0, 0], [0, 0]))
    assert_equal("A1:A5", Xlsxrb::DslHelpers.area_ref([0, 0], [0, 4]))
    assert_equal("A1:C1", Xlsxrb::DslHelpers.area_ref([0, 2], [0, 0]))
    assert_equal("B2:C5", Xlsxrb::DslHelpers.area_ref([1, 2], [1, 4]))
  end

  test "chunked_sqrefs chunks references by limit" do
    assert_equal([], Xlsxrb::DslHelpers.chunked_sqrefs([], []))
    col_runs = [[0, 0], [2, 2]]
    row_runs = [[1, 2], [4, 5]]
    # 2 cols * 2 rows = 4 areas: A2:A3, A5:A6, C2:C3, C5:C6
    assert_equal(["A2:A3 A5:A6 C2:C3 C5:C6"], Xlsxrb::DslHelpers.chunked_sqrefs(col_runs, row_runs))
    assert_equal(["A2:A3 A5:A6", "C2:C3 C5:C6"], Xlsxrb::DslHelpers.chunked_sqrefs(col_runs, row_runs, 2))
  end

  test "date_style_variant gives styled Date and Time values a style with the default format" do
    plain = Xlsxrb::StyleBuilder.new("hl")
    formatted = Xlsxrb::StyleBuilder.new("money")
    formatted.number_format = "#,##0"

    assert_equal(%w[hl__xlsxrb_date yyyy-mm-dd], Xlsxrb::DslHelpers.date_style_variant(Date.new(2026, 1, 2), "hl", plain))
    assert_equal(["hl__xlsxrb_time", "yyyy-mm-dd hh:mm:ss"], Xlsxrb::DslHelpers.date_style_variant(DateTime.new(2026, 1, 2), "hl", plain))
    assert_equal(["hl__xlsxrb_time", "yyyy-mm-dd hh:mm:ss"], Xlsxrb::DslHelpers.date_style_variant(Time.utc(2026, 1, 2), "hl", plain))
    assert_nil(Xlsxrb::DslHelpers.date_style_variant(Date.new(2026, 1, 2), "money", formatted))
    assert_nil(Xlsxrb::DslHelpers.date_style_variant(Date.new(2026, 1, 2), "missing", nil))
    assert_nil(Xlsxrb::DslHelpers.date_style_variant(46_024, "hl", plain))
    assert_nil(Xlsxrb::DslHelpers.date_style_variant("2026-01-02", "hl", plain))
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

  # --- quote_sheet_name, format_absolute_reference & normalize_defined_name_value ---

  test "quote_sheet_name wraps and escapes single quotes" do
    assert_equal("'Sheet1'", Xlsxrb::DslHelpers.quote_sheet_name("Sheet1"))
    assert_equal("'Sheet1'", Xlsxrb::DslHelpers.quote_sheet_name(:Sheet1))
    assert_equal("'O''Connor'", Xlsxrb::DslHelpers.quote_sheet_name("O'Connor"))
    assert_equal("'O''Connor''s Pub'", Xlsxrb::DslHelpers.quote_sheet_name("O'Connor's Pub"))
  end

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

  test "normalize_defined_name_value auto-formats bare references and coordinates" do
    assert_equal("", Xlsxrb::DslHelpers.normalize_defined_name_value)
    assert_equal("$A$1:$A$10", Xlsxrb::DslHelpers.normalize_defined_name_value("A1:A10"))
    assert_equal("'Data'!$A$1:$A$10", Xlsxrb::DslHelpers.normalize_defined_name_value("A1:A10", sheet: "Data"))
    assert_equal("'Data'!$A$1", Xlsxrb::DslHelpers.normalize_defined_name_value("A1", sheet: "Data"))
    assert_equal("'O''Connor'!$A$1:$A$10", Xlsxrb::DslHelpers.normalize_defined_name_value(range: :"A1:A10", sheet: "O'Connor"))
    assert_equal("'Sheet1'!$A$2:$A$10", Xlsxrb::DslHelpers.normalize_defined_name_value(columns: 0, rows: 1..9, sheet: "Sheet1"))
    assert_equal("'Sheet1'!$C$2:$C$9", Xlsxrb::DslHelpers.normalize_defined_name_value(columns: "C", rows: 1...9, sheet: "Sheet1"))
    assert_equal("'Sheet1'!$A$2:$A$5", Xlsxrb::DslHelpers.normalize_defined_name_value(rows: Class.new(Range).new(1, 4), sheet: "Sheet1"))
    assert_equal("'Sheet1'!$C$5", Xlsxrb::DslHelpers.normalize_defined_name_value(columns: "C", rows: 4, sheet: "Sheet1"))
    assert_equal("'Sheet1'!$A$5", Xlsxrb::DslHelpers.normalize_defined_name_value(rows: 4, sheet: "Sheet1"))
    assert_equal("'Sheet1'!$C:$C", Xlsxrb::DslHelpers.normalize_defined_name_value(columns: "C", sheet: "Sheet1"))
    assert_equal("'Sheet1'!$A:$B", Xlsxrb::DslHelpers.normalize_defined_name_value("A:B", sheet: "Sheet1"))
    assert_equal("'Sheet1'!$1:$10", Xlsxrb::DslHelpers.normalize_defined_name_value("1:10", sheet: "Sheet1"))

    # Leaves formulas, constants, and already-qualified references untouched
    assert_equal("0.10", Xlsxrb::DslHelpers.normalize_defined_name_value("0.10", sheet: "Data"))
    assert_equal("=SUM($A$1:$A$10)", Xlsxrb::DslHelpers.normalize_defined_name_value("=SUM($A$1:$A$10)", sheet: "Data"))
    assert_equal("Sheet1!$A$1:$B$2", Xlsxrb::DslHelpers.normalize_defined_name_value("Sheet1!$A$1:$B$2"))
    assert_equal("'Other'!$A$1:$B$2", Xlsxrb::DslHelpers.normalize_defined_name_value("'Other'!$A$1:$B$2", sheet: "Data"))
  end

  # --- normalize_data_validation ---

  test "normalize_data_validation handles list array and message newlines" do
    res = Xlsxrb::DslHelpers.normalize_data_validation("A1:A10", list: %w[Active Inactive], prompt: "Line1\nLine2", error: "Err1\r\nErr2")
    assert_equal(1, res.size)
    dv = res.first
    assert_equal("A1:A10", dv[:sqref])
    assert_equal(:list, dv[:type])
    assert_equal('"Active,Inactive"', dv[:formula1])
    assert_equal("Line1_x000a_Line2", dv[:prompt])
    assert_equal("Err1_x000a_Err2", dv[:error])
    assert_equal(true, dv[:show_input_message])
    assert_equal(true, dv[:show_error_message])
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
      Xlsxrb::DslHelpers.normalize_conditional_format(columns: 0, rows: 1..Xlsxrb::MAX_ROW, type: :cell_is, operator: :greater_than, formula: "0")
    end
    res = Xlsxrb::DslHelpers.normalize_data_validation(columns: 0, rows: 1...Xlsxrb::MAX_ROW, list: %w[Yes No])
    assert_equal("A2:A1048576", res.first[:sqref])
  end

  test "normalize_data_validation supports hide_drop_down and warns on deprecated aliases" do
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

    out_dep_err = capture_warnings do
      dvs = Xlsxrb::DslHelpers.normalize_data_validation("A1:A5", list: %w[A B], show_drop_down: true, error_message: "ErrMsg", prompt_message: "PromptMsg")
      assert_equal(true, dvs.first[:hide_drop_down])
      assert_equal(false, dvs.first.key?(:show_drop_down))
      assert_equal("ErrMsg", dvs.first[:error])
      assert_equal(false, dvs.first.key?(:error_message))
      assert_equal("PromptMsg", dvs.first[:prompt])
      assert_equal(false, dvs.first.key?(:prompt_message))
    end
    assert_include(out_dep_err, "[Xlsxrb DEPRECATION] data_validation option :show_drop_down is deprecated and will be removed in 0.3.0; use :hide_drop_down instead.")
    assert_include(out_dep_err, "[Xlsxrb DEPRECATION] data_validation option :error_message is deprecated and will be removed in 0.3.0; use :error instead.")
    assert_include(out_dep_err, "[Xlsxrb DEPRECATION] data_validation option :prompt_message is deprecated and will be removed in 0.3.0; use :prompt instead.")

    out_single_err = capture_warnings do
      dvs_err = Xlsxrb::DslHelpers.normalize_data_validation("A1:A5", list: %w[A B], error_message: "OnlyErr")
      assert_equal("OnlyErr", dvs_err.first[:error])
      dvs_mix = Xlsxrb::DslHelpers.normalize_data_validation("A1:A5", list: %w[A B], hide_drop_down: false, show_drop_down: true, prompt_message: "OnlyPrompt")
      assert_equal(false, dvs_mix.first[:hide_drop_down])
      assert_equal("OnlyPrompt", dvs_mix.first[:prompt])
    end
    assert_include(out_single_err, ":error_message is deprecated")
    assert_include(out_single_err, ":prompt_message is deprecated")
    assert_not_include(out_single_err, ":show_drop_down")

    out_both_err = capture_warnings do
      dvs = Xlsxrb::DslHelpers.normalize_data_validation("A1:A5", list: %w[A B], hide_drop_down: false, show_drop_down: true, error: "CanonErr", error_message: "OldErr", prompt: "CanonPr", prompt_message: "OldPr")
      assert_equal(false, dvs.first[:hide_drop_down])
      assert_equal(false, dvs.first.key?(:show_drop_down))
      assert_equal("CanonErr", dvs.first[:error])
      assert_equal(false, dvs.first.key?(:error_message))
      assert_equal("CanonPr", dvs.first[:prompt])
      assert_equal(false, dvs.first.key?(:prompt_message))
    end
    assert_equal("", out_both_err)
  end

  # --- sheet_name ---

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

  test "sanitize_sheet_name handles empty replace_char and warns on invalid replace_char" do
    clean_err = capture_warnings do
      assert_equal("History_", Xlsxrb::DslHelpers.sanitize_sheet_name("History", replace_char: ""))
      assert_equal("Sheet", Xlsxrb::DslHelpers.sanitize_sheet_name("???", replace_char: ""))
      assert_equal("Sheet", Xlsxrb::DslHelpers.sanitize_sheet_name("'''", replace_char: ""))
      assert_equal("Sheet", Xlsxrb::DslHelpers.sanitize_sheet_name("'#{" " * 35}A", replace_char: ""))
      assert_equal("Sales2026", Xlsxrb::DslHelpers.sanitize_sheet_name("Sales:2026", replace_char: ""))
      assert_equal("Sales_2026", Xlsxrb::DslHelpers.sanitize_sheet_name("Sales:2026", replace_char: "_"))
    end
    assert_equal("", clean_err)

    facade_err = capture_warnings { assert_equal("Sales:2026", Xlsxrb.sanitize_sheet_name("Sales:2026", replace_char: ":")) }
    assert_include(
      facade_err,
      'warning: [Xlsxrb DEPRECATION] Invalid replace_char ":" in Xlsxrb.sanitize_sheet_name is deprecated and will raise ArgumentError in 0.3.0; pass a single valid character or "".'
    )
    assert_not_include(facade_err, "lib/xlsxrb.rb:")

    [":", "'", " ", "__", "\u{1F600}"].each do |bad_char|
      warn_err = capture_warnings { Xlsxrb::DslHelpers.sanitize_sheet_name("Sales:2026", replace_char: bad_char) }
      assert_include(warn_err, "[Xlsxrb DEPRECATION] Invalid replace_char #{bad_char.inspect} in Xlsxrb.sanitize_sheet_name")
    end

    unless defined?(RBS::Test)
      non_str_err = capture_warnings do
        assert_raise(TypeError) { Xlsxrb::DslHelpers.sanitize_sheet_name("Sales:2026", replace_char: 123) }
      end
      assert_include(non_str_err, "[Xlsxrb DEPRECATION] Invalid replace_char 123 in Xlsxrb.sanitize_sheet_name")
    end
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
    assert_equal({ pattern: :solid, fg_color: Xlsxrb::Elements::Color.new(rgb: "FFFFFF00") }, dxf[:fill])
    assert_equal({ type: :cell_is, formula: "100" }, rule)

    # Allows boolean true/false on underline and validates font/fill enums
    assert_equal({ font: { underline: true } }, Xlsxrb::DslHelpers.extract_dxf_from_rule!({ underline: true }))
    assert_equal({ font: { underline: false } }, Xlsxrb::DslHelpers.extract_dxf_from_rule!({ underline: false }))
    assert_equal({ fill: { pattern: :none } }, Xlsxrb::DslHelpers.extract_dxf_from_rule!({ fill: { pattern: :none } }))
    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.extract_dxf_from_rule!({ underline: "single" }) }
    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.extract_dxf_from_rule!({ fill: { pattern: "solid" } }) }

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
      formula: 100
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
      formula: 50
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
      formula: "C1>0"
    )
    assert_equal("C1:C2 C4:C5", rules_exc.first[:sqref])
  end

  test "normalize_conditional_format auto-completes 2-color and 3-color scales" do
    # 2-color scale
    rules2 = Xlsxrb::DslHelpers.normalize_conditional_format(
      "B1:B20",
      type: :color_scale,
      colors: %w[FFFFFF 5B9BD5]
    )
    cs2 = rules2.first[:color_scale]
    assert_equal([Xlsxrb::Elements::Color.new(rgb: "FFFFFFFF"), Xlsxrb::Elements::Color.new(rgb: "FF5B9BD5")], cs2[:colors])
    assert_equal([{ type: :min }, { type: :max }], cs2[:cfvo])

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
    assert_equal([{ type: :min }, { type: :percent, val: "50" }, { type: :max }], cs3[:cfvo])
  end

  test "normalize_conditional_format auto-completes icon_set with 3, 4, 5 icons" do
    rules3 = Xlsxrb::DslHelpers.normalize_conditional_format("A1:A5", type: :icon_set, icon_style: :three_arrows)
    is3 = rules3.first[:icon_set]
    assert_equal(:three_arrows, is3[:icon_set])
    assert_equal(3, is3[:cfvo].size)

    rules4 = Xlsxrb::DslHelpers.normalize_conditional_format("A1:A5", type: :icon_set, icon_style: :four_rating)
    is4 = rules4.first[:icon_set]
    assert_equal(:four_rating, is4[:icon_set])
    assert_equal(4, is4[:cfvo].size)
    assert_equal(%w[0 25 50 75], is4[:cfvo].map { |c| c[:val] })

    rules5 = Xlsxrb::DslHelpers.normalize_conditional_format("A1:A5", type: :icon_set, icon_style: :five_quarters)
    is5 = rules5.first[:icon_set]
    assert_equal(:five_quarters, is5[:icon_set])
    assert_equal(5, is5[:cfvo].size)
    assert_equal(%w[0 20 40 60 80], is5[:cfvo].map { |c| c[:val] })
  end

  test "normalize_conditional_format with block form" do
    rules = Xlsxrb::DslHelpers.normalize_conditional_format("C1:C10") do |cf|
      cf.type = :cell_is
      cf.operator = :greater_than
      cf.formula = 100
      cf.bold = true
      cf.fill_color = "FF0000"
      cf.above_average = true
      cf.equal_average = true
      cf.std_dev = 2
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
    assert_equal(2, rules.first[:std_dev])
    assert_equal(5, rules.first[:rank])
    assert_equal(true, rules.first[:percent])
    assert_equal(true, rules.first[:bottom])
    assert_equal("urgent", rules.first[:text])
    assert_equal(:this_month, rules.first[:time_period])
  end

  test "normalize_conditional_format infers type and validates time_period and style enums" do
    # Time period inference and canonical symbol preservation
    rules_tp = Xlsxrb::DslHelpers.normalize_conditional_format("D1:D10", time_period: :last7_days)
    assert_equal(:time_period, rules_tp.first[:type])
    assert_equal(:last7_days, rules_tp.first[:time_period])

    # Validates nested font/fill/dxf hashes in conditional formatting
    cf_dxf = Xlsxrb::DslHelpers.normalize_conditional_format(
      "D1:D10",
      type: :cell_is,
      operator: :equal,
      formula: "0",
      font: { underline: :double },
      fill: { pattern: :none },
      dxf: { font: { scheme: :minor }, fill: { pattern: :solid } }
    )
    assert_equal(:minor, cf_dxf.first[:dxf][:font][:scheme])
    assert_raise(ArgumentError) do
      Xlsxrb::DslHelpers.normalize_conditional_format("D1:D10", time_period: :last_7_days)
    end
    assert_raise(ArgumentError) do
      Xlsxrb::DslHelpers.normalize_conditional_format("D1:D10", type: :cell_is, dxf: { font: { underline: "double" } })
    end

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

  test "normalize_conditional_format raises when neither sqref nor coordinates provided" do
    assert_raises(ArgumentError) do
      Xlsxrb::DslHelpers.normalize_conditional_format(type: :cell_is)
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
    assert_equal([1], normalized[:column_fields])
    assert_equal(
      [
        { field: 2, name: "Average of Sales", subtotal: :average },
        { field: 2, name: "Sum of Sales", subtotal: :sum },
        { field: 2, name: "Total", subtotal: :sum }
      ],
      normalized[:data_fields]
    )
    assert_equal("E1", normalized[:ref])
    assert_equal("E1", normalized[:destination])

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
    assert_equal("Unrecognized logo data: bytes do not match a supported image format (PNG, JPEG, GIF, BMP, WebP, TIFF, EMF, WMF, SVG)", err_unknown.message)
    err_ext = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_image_format(png, extension: "xyz") }
    assert_equal('Invalid image extension: "xyz"', err_ext.message)
    err_mismatch = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_image_format(png, extension: "jpg") }
    assert_equal('Image extension "jpg" does not match detected image format "png"', err_mismatch.message)

    # Non-UTF8 binary data safely triggers unrecognized error without Encoding::CompatibilityError
    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_image_format("\xFF\xFE\x00\x01".b) }
  end

  test "validate_chart_options! enforces canonical DrawingML chart enum Symbols" do
    opts = {
      type: :bar,
      bar_dir: :column,
      disp_blanks_as: :zero,
      legend: { position: :right, layout: { target: :inner, x_mode: :edge } },
      data_labels: { position: :out_end, labels: [{ idx: 0, position: :center, layout: { w_mode: :factor } }] },
      category_axis: { position: :bottom, orientation: :min_max, tick_lbl_pos: :next_to, major_tick_mark: :cross, crosses: :auto_zero, lbl_algn: :center, base_time_unit: :days },
      value_axis: { position: :left, cross_between: :mid_cat, disp_units: { built_in_unit: :thousands } },
      val_axis_disp_units: :millions,
      plot_area: { layout: { y_mode: :edge } },
      title: { layout: { h_mode: :factor } },
      print_settings: { page_setup: { orientation: :landscape } },
      pivot_fmts: [{ idx: 0, marker: { symbol: :triangle } }],
      series: [{
        type: :line,
        shape: :cone_to_max,
        marker: { symbol: :diamond },
        marker_symbol: :circle,
        data_points: [{ idx: 0, marker_symbol: :square }],
        trendline: { type: :moving_avg, label: { layout: { target: :outer } } },
        trendlines: [{ type: :linear }],
        error_bars: { direction: :y, bar_type: :both, val_type: :fixed_val },
        error_bars_list: [{ direction: :x, bar_type: :plus, val_type: :percentage }]
      }]
    }
    assert_same(opts, Xlsxrb::DslHelpers.validate_chart_options!(opts))

    [
      { bar_dir: :col },
      { legend: { position: "r" } },
      { legend: { position: :right, layout: { target: "inner" } } },
      { data_labels: { position: :outEnd } },
      { data_labels: { labels: [{ position: "ctr" }] } },
      { category_axis: { position: "b" } },
      { category_axis: { pos: :bottom } },
      { series: [{ cat_ref: "S!$A$1:$A$2" }] },
      { series: [{ val_ref: "S!$B$1:$B$2" }] },
      { value_axis: { disp_units: "thousands" } },
      { value_axis: { disp_units: { built_in_unit: "millions" } } },
      { series: [{ shape: "cone" }] },
      { series: [{ marker: { symbol: "circle" } }] },
      { series: [{ data_points: [{ marker_symbol: "square" }] }] },
      { series: [{ trendline: { type: "linear" } }] },
      { series: [{ trendlines: [{ type: "poly" }] }] },
      { series: [{ error_bars: { bar_type: "both" } }] },
      { series: [{ error_bars_list: [{ val_type: :fixedVal }] }] },
      { print_settings: { page_setup: { orientation: "landscape" } } },
      { pivot_fmts: [{ marker: { symbol: "diamond" } }] }
    ].each do |bad|
      assert_raise(ArgumentError, bad.inspect) { Xlsxrb::DslHelpers.validate_chart_options!(bad) }
    end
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

  test "TableBuilder#totals_row?, #totals_row=, and totals_row: option emit deprecation warnings" do
    tb = Xlsxrb::TableBuilder.new("A1:B3", columns: %w[A B], totals_row_count: 1)
    no_warn = capture_warnings { assert_equal(true, tb.totals_row_shown?) }
    assert_equal("", no_warn)

    tb_warn = capture_warnings do
      assert_equal(true, tb.totals_row?)
      assert_equal(false, (tb.totals_row = false))
      assert_equal(0, tb.totals_row_count)
    end
    assert_include(tb_warn, "TableBuilder#totals_row? is deprecated")
    assert_include(tb_warn, "TableBuilder#totals_row= is deprecated")

    opt_warn = capture_warnings do
      norm = Xlsxrb::DslHelpers.normalize_table_options("A1:B3", columns: %w[A B], totals_row: true)
      assert_equal(1, norm[:totals_row_count])
    end
    assert_include(opt_warn, "Table option totals_row: is deprecated")

    builder_opt_warn = capture_warnings do
      tb2 = Xlsxrb::TableBuilder.new("A1:B3", columns: %w[A B], totals_row: true)
      assert_equal(1, tb2.totals_row_count)
    end
    assert_include(builder_opt_warn, "Table option totals_row: is deprecated")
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
      vert_align: :superscript,
      scheme: :minor,
      pattern: :solid
    }
    assert_same(valid_ff, Xlsxrb::DslHelpers.validate_font_fill_enums!(valid_ff))
    assert_equal({ underline: false }, Xlsxrb::DslHelpers.validate_font_fill_enums!({ underline: false }))
    assert_equal({ underline: :double_accounting }, Xlsxrb::DslHelpers.validate_font_fill_enums!({ underline: :double_accounting }))

    assert_raises(ArgumentError) { Xlsxrb::DslHelpers.validate_font_fill_enums!({ underline: "double" }) }
    assert_raises(ArgumentError) { Xlsxrb::DslHelpers.validate_font_fill_enums!({ vert_align: :super }) }
    assert_raises(ArgumentError) { Xlsxrb::DslHelpers.validate_font_fill_enums!({ scheme: "minor" }) }
    assert_raises(ArgumentError) { Xlsxrb::DslHelpers.validate_font_fill_enums!({ pattern: "darkGray" }) }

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
    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.resolve_defined_name_scope(123, current_sheet: "S1") }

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

  test "parse_merge_bounds, ranges_overlap?, check_merge_overlap!, register_table_names!, and check_duplicate_defined_name!" do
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
      Xlsxrb.build { |w| w.sheet("S") { |s| s.shape(preset: :rect, fill_color: "red") } }
    end
    assert_raise(ArgumentError) do
      Xlsxrb.write(StringIO.new) { |w| w.sheet("S") { |s| s.shape(preset: :rect, line_color: "nope") } }
    end
    assert_raise(ArgumentError) do
      Xlsxrb.build { |w| w.sheet("S") { |s| s.chart(:bar, series: [{ values: "S!$A$1:$A$1", fill_color: "red" }]) } }
    end
    assert_raise(ArgumentError) do
      Xlsxrb.write(StringIO.new) { |w| w.sheet("S") { |s| s.chart(:bar, series: [{ values: "S!$A$1:$A$1", fill_color: "red" }]) } }
    end

    wb = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.row([1])
        s.shape(preset: :rect, fill_color: :red, line_color: "#00f")
        s.chart(:bar, series: [{ values: "S!$A$1:$A$1", fill_color: :green }])
      end
    end
    assert_equal("FF0000", wb.sheet("S").shapes.first.to_h[:fill_color])
    assert_equal("0000FF", wb.sheet("S").shapes.first.to_h[:line_color])
    assert_equal("00FF00", wb.sheet("S").charts.first.series.first[:fill_color])
  end

  test "S2 validates remaining refs, drawing anchors, and Workbook#valid?" do
    png = "\x89PNG\r\n\x1a\n".b + ("x" * 16)

    # print_area
    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.print_area = "zz!" } } }
    assert_raise(ArgumentError) { Xlsxrb.write(StringIO.new) { |w| w.sheet("S") { |s| s.print_area = "zz!" } } }
    assert_equal("A1:B2, $D$1:$E$5", Xlsxrb.build { |w| w.sheet("S") { |s| s.print_area = "A1:B2, $D$1:$E$5" } }.sheet("S").print_area)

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
    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.chart(:bar, from_column: 5, to_column: 2) } } }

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

    existing = [{ name: "Tax", local_sheet_name: nil }, { name: "Local", local_sheet_name: "Sheet1" }]
    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.check_duplicate_defined_name!("tax", nil, existing) }
    assert_raise(ArgumentError) { Xlsxrb::DslHelpers.check_duplicate_defined_name!("local", "sheet1", existing) }
    assert_nothing_raised { Xlsxrb::DslHelpers.check_duplicate_defined_name!("Tax", "Sheet1", existing) }
    assert_nothing_raised { Xlsxrb::DslHelpers.check_duplicate_defined_name!("Local", "Sheet2", existing) }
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

  test "check_duplicate_defined_name! compares names and scopes of Hash and DefinedName entries" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    check = Xlsxrb::DslHelpers.method(:check_duplicate_defined_name!)
    options = Class.new(Hash).new.merge!(name: "Tax", local_sheet_name: "Data")
    entries = [{ name: :Tax, local_sheet_name: "Data" }, options, Xlsxrb::Elements::DefinedName.new(name: "Tax", value: "1", local_sheet_name: "Data")]
    entries.each do |entry|
      assert_raise_message('Duplicate defined name "tax" in scope "data"') { check.call("tax", "data", [entry]) }
      assert_raise_message('Duplicate defined name :tax in scope "data"') { check.call(:tax, "data", [{}, entry]) }
      assert_equal([nil, nil, nil], [check.call("tax", nil, [entry]), check.call("tax", "other", [entry]), check.call("rate", "data", [entry])])
    end
    [{ name: "Tax" }, Xlsxrb::Elements::DefinedName.new(name: "Tax", value: "1")].each do |entry|
      assert_raise_message('Duplicate defined name "tax"') { check.call("tax", nil, [entry]) }
      assert_nil(check.call("tax", "data", [entry]))
    end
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

    existing = [{ name: "Tax\u30A2", local_sheet_name: nil }]
    assert_raise_message("Duplicate defined name #{"TAX\u3042".inspect}") { Xlsxrb::DslHelpers.check_duplicate_defined_name!("TAX\u3042", nil, existing) }
    assert_nothing_raised { Xlsxrb::DslHelpers.check_duplicate_defined_name!("Tax\u30AC", nil, existing) }
    # Neither scope is written as its key, so both sides must be folded to match.
    scoped = [{ name: "Rate", local_sheet_name: "\u30B7\u30FC\u30C8" }]
    assert_raise_message("Duplicate defined name \"rate\" in scope #{"\uFF7C\uFF70\uFF84".inspect}") { Xlsxrb::DslHelpers.check_duplicate_defined_name!("rate", "\uFF7C\uFF70\uFF84", scoped) }
    assert_nothing_raised { Xlsxrb::DslHelpers.check_duplicate_defined_name!("rate", "\u30B8\u30FC\u30C8", scoped) }
    assert_nothing_raised { Xlsxrb::DslHelpers.check_duplicate_defined_name!("rate", nil, scoped) }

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
    err_lines = loaded.errors.select { |e| e.include?("4-character hexadecimal string") }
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
     ->(w) { w.sheet("S") { |s| s.chart(:bar, from_column: 16_384, from_row: 0) } }].each do |fn|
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
    assert_include(err.message, "fill_alpha:/line_alpha:")
    err_obj = assert_raise(ArgumentError) { Xlsxrb::DslHelpers.normalize_drawing_color!(Xlsxrb::Elements::Color.new(rgb: "80FF0000")) }
    assert_include(err_obj.message, "fill_alpha:/line_alpha:")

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

  # --- MergeRangeIndex ---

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

  test "normalize_defined_name_value reads ranges of letters and indexes, with or without their end" do
    value = ->(**opts) { Xlsxrb::DslHelpers.normalize_defined_name_value(**opts) }
    {
      { columns: "B".."D" } => "$B:$D", { columns: "B"..."D" } => "$B:$C", { columns: :B...:D } => "$B:$C", { columns: 2 } => "$C:$C",
      { columns: "B".."C", rows: 3 } => "$B$4:$C$4", { columns: 1...3, rows: 2...4 } => "$B$3:$C$4", { rows: 1..1 } => "$A$2",
      { columns: "B", rows: 1..2, range: "D4" } => "$D$4"
    }.each { |given, expected| assert_equal(expected, value.call(**given), given.inspect) }
  end
end
