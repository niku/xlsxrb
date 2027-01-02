# frozen_string_literal: true

require "test_helper"
require "tempfile"
require_relative "support/excel_rules"

# Tests for all newly promoted Facade DSL features.
# Each feature is tested in both streaming (Xlsxrb.write) and in-memory (Xlsxrb.build) modes.
class FacadeFeaturesTest < Test::Unit::TestCase
  # =====================================================
  # Hyperlinks
  # =====================================================

  test "hyperlink options form in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Links") do |s|
        s.row(["Click here", "Internal"])
        s.hyperlink("A1", "https://example.com", display: "Example", tooltip: "Visit")
        s.hyperlink("B1", location: "Sheet1!A1")
      end
    end

    tmp = Tempfile.new(["facade_hyperlink_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    links = reader.hyperlinks
    assert(links.key?("A1"), "Hyperlink on A1 should exist")
    link = links["A1"]
    url = link.is_a?(Hash) ? link[:url] : link
    assert_equal("https://example.com", url)
  ensure
    tmp&.close!
  end

  test "hyperlink options form in generate API" do
    tmp = Tempfile.new(["facade_hyperlink_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("Links") do |s|
        s.row(["Click here"])
        s.hyperlink("A1", "https://example.com", display: "Example")
      end
    end

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    links = reader.hyperlinks
    assert(links.key?("A1"), "Hyperlink on A1 should exist")
    link = links["A1"]
    url = link.is_a?(Hash) ? link[:url] : link
    assert_equal("https://example.com", url)
  ensure
    tmp&.close!
  end

  test "hyperlink keyword args in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Links") do |s|
        s.row(["Link"])
        s.hyperlink("A1", "https://example.com", display: "Example")
      end
    end

    tmp = Tempfile.new(["facade_hyperlink_block", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    links = reader.hyperlinks
    assert(links.key?("A1"))
  ensure
    tmp&.close!
  end

  # =====================================================
  # Auto Filter
  # =====================================================

  test "auto_filter in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Data") do |s|
        s.row(%w[Name Score])
        s.row(["Alice", 95])
        s.row(["Bob", 87])
        s.auto_filter = "A1:B3"
      end
    end

    tmp = Tempfile.new(["facade_autofilter_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    af = reader.auto_filter
    assert_equal("A1:B3", af)
  ensure
    tmp&.close!
  end

  test "auto_filter in generate API" do
    tmp = Tempfile.new(["facade_autofilter_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("Data") do |s|
        s.row(%w[Name Score])
        s.row(["Alice", 95])
        s.auto_filter = "A1:B2"
      end
    end

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    af = reader.auto_filter
    assert_equal("A1:B2", af)
  ensure
    tmp&.close!
  end

  # =====================================================
  # Data Validation
  # =====================================================

  test "validate_data options form in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("DV") do |s|
        s.row(["Value"])
        s.data_validation("A2:A100", type: :whole, operator: :between,
                                     formula1: "1", formula2: "100",
                                     show_error_message: true, error: "Enter 1-100")
      end
    end

    tmp = Tempfile.new(["facade_dv_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    dvs = reader.data_validations
    assert_equal(1, dvs.size)
    assert_equal("A2:A100", dvs[0][:sqref])
  ensure
    tmp&.close!
  end

  test "validate_data keyword args in generate API" do
    tmp = Tempfile.new(["facade_dv_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("DV") do |s|
        s.row(["Value"])
        s.data_validation("A2:A100", list: %w[A B C], show_error_message: true)
      end
    end

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    dvs = reader.data_validations
    assert_equal(1, dvs.size)
    assert_equal("A2:A100", dvs[0][:sqref])
  ensure
    tmp&.close!
  end

  test "data_validation hide_drop_down round-trips without warning and the removed aliases are rejected" do
    assert_raise(ArgumentError) { Xlsxrb::DataValidationBuilder.new("A1", unknown_dv_opt: true) }

    warn_err = capture_warnings do
      wb = Xlsxrb.build do |w|
        w.sheet("DV") do |s|
          s.row(["Value"])
          s.data_validation("A2:A5", list: %w[A B]) do |dv|
            dv.hide_drop_down = true
            assert_true(dv.hide_drop_down?)
            dv.error = "Invalid choice"
            dv.prompt = "Select one"
          end
        end
      end
      assert_true(wb["DV"].data_validations.first.hide_drop_down?)
      bytes = Xlsxrb.write(wb)
      loaded = Xlsxrb.load(StringIO.new(bytes))
      assert_true(loaded["DV"].data_validations.first.hide_drop_down?)

      stream_bytes = Xlsxrb.write do |w|
        w.sheet("DV") do |s|
          s.row(["Value"])
          s.data_validation("A2:A5", list: %w[A B], hide_drop_down: true)
        end
      end
      Xlsxrb.read(StringIO.new(stream_bytes)) do |s|
        assert_true(s.data_validations.first.hide_drop_down?)
      end
    end
    assert_equal("", warn_err)

    builder = Xlsxrb::DataValidationBuilder.new("A1")
    %i[show_drop_down? show_drop_down= error_message error_message= prompt_message prompt_message=].each do |name|
      refute_respond_to(builder, name)
    end
    { show_drop_down: true, error_message: "Bad", prompt_message: "Choose" }.each do |key, value|
      assert_raise(ArgumentError) { Xlsxrb::DataValidationBuilder.new("A1", key => value) }
      error = assert_raise(ArgumentError) do
        Xlsxrb.build { |w| w.sheet("DV") { |s| s.data_validation("A2:A5", list: %w[A B], key => value) } }
      end
      assert_include(error.message, "unknown keyword: :#{key} for Xlsxrb::Elements::DataValidation")
      assert_raise(ArgumentError) do
        Xlsxrb.write(StringIO.new) { |w| w.sheet("DV") { |s| s.data_validation("A2:A5", list: %w[A B], key => value) } }
      end
    end
  end

  # =====================================================
  # Conditional Formatting
  # =====================================================

  test "conditional_format in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("CF") do |s|
        s.row([10, 20, 30])
        s.conditional_format("A1:C1", type: :cell_is, operator: :greater_than, formulas: "15", priority: 1)
      end
    end

    tmp = Tempfile.new(["facade_cf_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    cfs = reader.conditional_formats
    assert_equal(1, cfs.size)
    assert_equal("A1:C1", cfs[0][:sqref])
  ensure
    tmp&.close!
  end

  test "conditional_format in generate API" do
    tmp = Tempfile.new(["facade_cf_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("CF") do |s|
        s.row([10, 20, 30])
        s.conditional_format("A1:C1", type: :cell_is, operator: :greater_than, formulas: "15", priority: 1)
      end
    end

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    cfs = reader.conditional_formats
    assert_equal(1, cfs.size)
  ensure
    tmp&.close!
  end

  test "conditional_format with fill_color emits dxf and dxfId" do
    tmp = Tempfile.new(["facade_cf_dxf_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("CF") do |s|
        s.row([90, 45, 72, 88])
        s.conditional_format("A1:D1",
                             type: :cell_is,
                             operator: :greater_than,
                             formulas: "80",
                             priority: 1,
                             fill_color: "FFFFC7CE")
      end
    end

    entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
    sheet_xml = entries["xl/worksheets/sheet1.xml"]
    styles_xml = entries["xl/styles.xml"]

    assert_not_nil(sheet_xml)
    assert_not_nil(styles_xml)
    assert_match(/cfRule[^>]*dxfId="0"/, sheet_xml)
    assert_match(/<dxfs count="1">/, styles_xml)
    assert_match(%r{<fgColor rgb="FFFFC7CE"/>}, styles_xml)
  ensure
    tmp&.close!
  end

  # =====================================================
  # Tables
  # =====================================================

  test "table in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Tables") do |s|
        s.row(%w[Name Score])
        s.row(["Alice", 95])
        s.row(["Bob", 87])
        s.table("A1:B3", columns: %w[Name Score], name: "ScoreTable")
      end
    end

    tmp = Tempfile.new(["facade_table_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    tables = reader.tables
    assert_equal(1, tables.size)
    assert_equal("ScoreTable", tables[0][:name])
    assert_equal("A1:B3", tables[0][:ref])
  ensure
    tmp&.close!
  end

  test "table in generate API" do
    tmp = Tempfile.new(["facade_table_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("Tables") do |s|
        s.row(%w[Name Score])
        s.row(["Alice", 95])
        s.table("A1:B2", columns: %w[Name Score], name: "MyTable")
      end
    end

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    tables = reader.tables
    assert_equal(1, tables.size)
    assert_equal("MyTable", tables[0][:name])
  ensure
    tmp&.close!
  end

  test "table accepts style string in generate API" do
    tmp = Tempfile.new(["facade_table_style_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("Tables") do |s|
        s.row(%w[Name Score])
        s.row(["Alice", 95])
        s.table("A1:B2",
                columns: %w[Name Score],
                name: "StyledTable",
                style_info: { name: "TableStyleMedium9", show_first_column: true, show_row_stripes: false })
      end
    end

    entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
    tbl_xml = entries["xl/tables/table1.xml"]
    assert_not_nil(tbl_xml)
    assert_match(/tableStyleInfo[^>]*name="TableStyleMedium9"/, tbl_xml)
    assert_match(/showFirstColumn="1"/, tbl_xml)
    assert_match(/showRowStripes="0"/, tbl_xml)
  ensure
    tmp&.close!
  end

  test "table with block builder, symbols, totals row, and auto_filter: false" do
    tmp = Tempfile.new(["table_block", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("Data") do |s|
        s.row(%w[Item Qty Price])
        s.row(["Widget", 10, 5.0])
        s.row(["Gadget", 20, 15.0])
        s.row(["Total", 30, 20.0])
        s.table("A1:C4") do |t|
          t.name = "Sales"
          t.display_name = "SalesSummary"
          t.column(:item)
          t.column(:qty, totals_row_function: :sum)
          t.column(:price, totals_row_function: :average)
          t.style_info = { name: "TableStyleLight1", show_column_stripes: true }
          t.totals_row_count = 1
          t.auto_filter = false
        end
      end
    end

    entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
    tbl_xml = entries["xl/tables/table1.xml"]
    assert_not_nil(tbl_xml)
    assert_match(/totalsRowCount="1"/, tbl_xml)
    refute_match(/<autoFilter/, tbl_xml)
    assert_match(/totalsRowFunction="sum"/, tbl_xml)
    assert_match(/totalsRowFunction="average"/, tbl_xml)
    assert_match(/tableStyleInfo[^>]*name="TableStyleLight1"/, tbl_xml)
    assert_match(/showColumnStripes="1"/, tbl_xml)
  ensure
    tmp&.close!
  end

  test "Ooxml::Writer directly generates table xml with a style and auto_filter: false" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_table("A1:C5",
                     columns: ["ID", "Name", { name: "Amount", totals_row_function: "sum" }],
                     name: "RawTable",
                     style_info: { name: "TableStyleDark1", show_first_column: true },
                     auto_filter: false,
                     totals_row_count: 1)
    tbl = writer.tables.first
    xml = writer.send(:generate_table_xml, tbl)
    assert_match(/totalsRowCount="1"/, xml)
    refute_match(/<autoFilter/, xml)
    assert_match(/tableStyleInfo[^>]*name="TableStyleDark1"/, xml)
    assert_match(/showFirstColumn="1"/, xml)
  end

  test "table calculated columns and totals row formulas via builder and reader" do
    tmp = Tempfile.new(["table_calc_col", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.sheet("Orders") do |s|
          s.row(%w[Item Qty Price Total])
          s.row(["Widget", 10, 5.0, 50.0])
          s.row(["Gadget", 20, 15.0, 300.0])
          s.row(["Totals", Xlsxrb.formula("SUBTOTAL(109,B2:B3)"), Xlsxrb.formula("SUBTOTAL(101,C2:C3)"), Xlsxrb.formula("SUBTOTAL(109,D2:D3)")])
          s.table("A1:D4") do |t|
            t.name = "OrdersTable"
            t.column(:item)
            t.column(:qty, totals_row_function: :sum)
            t.column(:price, totals_row_function: :average)
            t.calculated_column(:total, "[@Qty]*[@Price]", totals_row_formula: "SUBTOTAL(109,[Total])")
            t.totals_row_count = 1
          end
        end
      end

      entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
      tbl_xml = entries["xl/tables/table1.xml"]
      assert_not_nil(tbl_xml)
      assert_includes(tbl_xml, "<calculatedColumnFormula>OrdersTable[[#This Row],[Qty]]*OrdersTable[[#This Row],[Price]]</calculatedColumnFormula>")
      assert_match(%r{<totalsRowFormula>SUBTOTAL\(109,\[Total\]\)</totalsRowFormula>}, tbl_xml)
      assert_match(/totalsRowFunction="custom"/, tbl_xml)

      reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
      tbl = reader.tables.first
      assert_equal(4, tbl[:columns].size)
      total_col = tbl[:columns][3]
      assert_equal("OrdersTable[[#This Row],[Qty]]*OrdersTable[[#This Row],[Price]]", total_col[:calculated_column_formula])
      assert_equal("SUBTOTAL(109,[Total])", total_col[:totals_row_formula])
      assert_equal("custom", total_col[:totals_row_function])
    ensure
      tmp&.close!
    end
  end

  test "a table in the build API takes formula for a calculated column as a stream does" do
    columns_xml = ->(io) { Xlsxrb::Ooxml::ZipReader.open(StringIO.new(io.string), &:read_all)["xl/tables/table1.xml"][%r{<tableColumns.*</tableColumns>}m] }
    calculated = %r{<tableColumn id="2" name="b"><calculatedColumnFormula>Table1\[\[#This Row\],\[a\]\]\*2</calculatedColumnFormula></tableColumn>}
    {
      "calculated_column" => ->(s) { s.table("A1:B2") { |t| [t.column("a"), t.calculated_column("b", "[@a]*2")] } },
      "column with formula" => ->(s) { s.table("A1:B2") { |t| [t.column("a"), t.column("b", formula: "[@a]*2")] } },
      "a Hash with formula" => ->(s) { s.table("A1:B2", columns: ["a", { name: "b", formula: "[@a]*2" }]) },
      "formula under calculated_column_formula" => ->(s) { s.table("A1:B2", columns: ["a", { name: "b", calculated_column_formula: "[@a]*2", formula: "[@a]*2" }]) }
    }.each do |name, table|
      definition = lambda do |w|
        w.sheet("S") do |s|
          s.row(%w[a b])
          s.row([1, 2])
          table.call(s)
        end
      end
      built = Xlsxrb.build(&definition)
      built_io = StringIO.new
      Xlsxrb.write(built_io, built)
      streamed_io = StringIO.new
      Xlsxrb.write(streamed_io, &definition)

      assert_equal({ id: 2, name: "b", calculated_column_formula: "[@a]*2" }, built.sheets[0].tables[0].columns[1].to_h, name)
      assert_match(calculated, columns_xml.call(built_io), name)
      assert_equal(columns_xml.call(streamed_io), columns_xml.call(built_io), name)
    end
  end

  test "a table column formula is written with its references to the row in the form a file holds" do
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.row(%w[qty price total])
        s.row([2, 3, 6])
        s.row([nil, nil, Xlsxrb.formula("SUM(Sales[total])")])
        s.table("A1:C3", name: "Orders", display_name: "Sales", totals_row_count: 1,
                         columns: ["qty", "price", { name: "total", formula: "=[@qty]*[@[price]]", totals_row_formula: "SUM(Sales[total])-[@]+Other[@x]" }])
      end
    end
    written = ["Sales[[#This Row],[qty]]*Sales[[#This Row],[price]]", "SUM(Sales[total])-Sales[#This Row]+Other[[#This Row],[x]]"]
    built = Xlsxrb.build(&definition)
    [Xlsxrb.write(built), Xlsxrb.write(&definition)].each do |bytes|
      table_xml = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(bytes)).read_entry("xl/tables/table1.xml")
      assert_equal([written], table_xml.scan(%r{<calculatedColumnFormula>([^<]*)</calculatedColumnFormula><totalsRowFormula>([^<]*)</totalsRowFormula>}))
      assert_equal([], ExcelRules.check(bytes).map(&:to_s))
      column = Xlsxrb.load(StringIO.new(bytes)).sheet("S").tables[0].columns[2]
      assert_equal(written, [column.calculated_column_formula, column.totals_row_formula])
      # A formula already in the form of a file is written as it is.
      rewritten = Xlsxrb.load(StringIO.new(Xlsxrb.write(Xlsxrb.load(StringIO.new(bytes))))).sheet("S").tables[0].columns[2]
      assert_equal(written, [rewritten.calculated_column_formula, rewritten.totals_row_formula])
    end
    # The built table holds the formula as it was given, without its leading "=".
    assert_equal("[@qty]*[@[price]]", built.sheet("S").tables[0].columns[2].calculated_column_formula)
  end

  test "a table column with no formula under formula is a plain column in the build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.row(%w[a b])
        s.row([1, 2])
        s.table("A1:B2", columns: ["a", { name: "b", formula: nil }])
      end
    end

    assert_equal({ id: 2, name: "b" }, workbook.sheets[0].tables[0].columns[1].to_h)
  end

  test "a table column takes every key of a table column when built, streamed, and loaded" do
    columns_xml = ->(io) { Xlsxrb::Ooxml::ZipReader.open(StringIO.new(io.string), &:read_all)["xl/tables/table1.xml"][%r{<tableColumns.*</tableColumns>}m] }
    keys = {
      unique_name: "u<1>", totals_row_function: :sum, totals_row_label: "Total", header_row_differential_format_id: 0, data_differential_format_id: 1, totals_row_differential_format_id: 2,
      header_row_cell_style: "Heading 1", data_cell_style: "Normal", totals_row_cell_style: "Total"
    }
    written = 'id="1" uniqueName="u&lt;1&gt;" name="a" totalsRowFunction="sum" totalsRowLabel="Total" headerRowDxfId="0" dataDxfId="1" totalsRowDxfId="2" ' \
              'headerRowCellStyle="Heading 1" dataCellStyle="Normal" totalsRowCellStyle="Total"'
    attributes = ->(xml) { xml[/<tableColumn id="1"[^>]*>/].scan(/\S+="[^"]*"/).sort }
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.row(%w[a b])
        s.row([1, 2])
        s.table("A1:B2", columns: [{ name: "a", **keys.transform_keys { |key| key.to_s.sub("dxf", "differential_format").to_sym } }, "b"])
      end
    end
    built = Xlsxrb.build(strict_excel_mode: false, &definition)
    built_io = StringIO.new
    Xlsxrb.write(built_io, built)
    streamed_io = StringIO.new
    Xlsxrb.write(streamed_io, strict_excel_mode: false, &definition)
    loaded = Xlsxrb.load(StringIO.new(streamed_io.string))
    rewritten_io = StringIO.new
    Xlsxrb.write(rewritten_io, loaded)

    assert_equal({ id: 1, name: "a", **keys }, built.sheets[0].tables[0].columns[0].to_h)
    assert_equal([{ id: 1, name: "a", **keys }, { id: 2, name: "b" }], loaded.sheets[0].tables[0].columns.map(&:to_h))
    assert_equal(loaded.sheets[0].tables[0].columns, Xlsxrb.load(StringIO.new(built_io.string)).sheets[0].tables[0].columns)
    assert_equal(loaded.sheets[0].tables, Xlsxrb.load(StringIO.new(rewritten_io.string)).sheets[0].tables)
    [built_io, streamed_io, rewritten_io].each do |io|
      assert_equal(written.scan(/\S+="[^"]*"/).sort, attributes.call(columns_xml.call(io)))
      assert_include(columns_xml.call(io), '<tableColumn id="2" name="b"/>')
    end
  end

  test "shared formula serialization and reader expansion" do
    tmp = Tempfile.new(["shared_formula", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.sheet("Formulas") do |s|
          s.row([10, Xlsxrb.shared_formula("A1*2", shared_index: 0, ref: "B1:B3", cached_value: 20)])
          s.row([20, Xlsxrb.shared_formula(shared_index: 0, cached_value: 40)])
          s.row([30, Xlsxrb.shared_formula(shared_index: 0, cached_value: 60)])
        end
      end

      entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
      sheet_xml = entries["xl/worksheets/sheet1.xml"]
      assert_not_nil(sheet_xml)
      assert_match(%r{<f t="shared" si="0" ref="B1:B3">A1\*2</f>}, sheet_xml)
      assert_match(%r{<f t="shared" si="0"/>}, sheet_xml)

      # Test Reader#cells formula expansion
      reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
      cells = reader.cells(sheet: 0)
      assert_equal(10, cells["A1"])
      assert_equal("A1*2", cells["B1"].expression)
      assert_equal(:shared, cells["B1"].type)
      assert_equal(0, cells["B1"].shared_index)

      assert_equal(20, cells["A2"])
      assert_equal("A2*2", cells["B2"].expression)
      assert_equal(:shared, cells["B2"].type)
      assert_equal(0, cells["B2"].shared_index)

      assert_equal(30, cells["A3"])
      assert_equal("A3*2", cells["B3"].expression)
      assert_equal(:shared, cells["B3"].type)
      assert_equal(0, cells["B3"].shared_index)

      # Test streaming event parser formula expansion
      events = []
      Xlsxrb::Ooxml::WorksheetParser.each_event(sheet_xml) { |ev| events << ev if ev.type == :cell }
      b1_ev = events.find { |ev| ev.args[0] == "B1" }
      b2_ev = events.find { |ev| ev.args[0] == "B2" }
      b3_ev = events.find { |ev| ev.args[0] == "B3" }
      assert_equal("A1*2", b1_ev.args[4])
      assert_equal("A2*2", b2_ev.args[4])
      assert_equal("A3*2", b3_ev.args[4])
    ensure
      tmp&.close!
    end
  end

  # =====================================================
  # Comments
  # =====================================================

  test "comment in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Comments") do |s|
        s.row(["Value"])
        s.comment("A1", "This is a comment", author: "Test")
      end
    end

    tmp = Tempfile.new(["facade_comment_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    comments = reader.comments
    assert_equal(1, comments.size)
    assert_equal("A1", comments[0][:ref])
    assert_equal("This is a comment", comments[0][:text])
  ensure
    tmp&.close!
  end

  test "comment in generate API" do
    tmp = Tempfile.new(["facade_comment_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("Comments") do |s|
        s.row(["Value"])
        s.comment("A1", "Stream comment", author: "Author")
      end
    end

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    comments = reader.comments
    assert_equal(1, comments.size)
    assert_equal("A1", comments[0][:ref])
  ensure
    tmp&.close!
  end

  # =====================================================
  # Merge Cells
  # =====================================================

  test "merge in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Merge") do |s|
        s.row(["Merged title", nil, nil])
        s.row([1, 2, 3])
        s.merge("A1:C1")
      end
    end

    tmp = Tempfile.new(["facade_merge_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    merged = reader.merged_cells
    assert_equal(["A1:C1"], merged)
  ensure
    tmp&.close!
  end

  test "merge in generate API" do
    tmp = Tempfile.new(["facade_merge_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("Merge") do |s|
        s.row(["Merged"])
        s.merge("A1:B1")
      end
    end

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    merged = reader.merged_cells
    assert_equal(["A1:B1"], merged)
  ensure
    tmp&.close!
  end

  # =====================================================
  # Freeze Panes
  # =====================================================

  test "freeze_pane in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Frozen") do |s|
        s.row(["Header"])
        s.row([1])
        s.freeze_pane(row: 1, column: 0)
      end
    end

    tmp = Tempfile.new(["facade_freeze_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    pane = reader.freeze_pane
    assert_not_nil(pane, "Freeze pane should exist")
    # Reader returns row/col for freeze pane
    assert_equal(1, pane[:row])
  ensure
    tmp&.close!
  end

  test "freeze_pane in generate API" do
    tmp = Tempfile.new(["facade_freeze_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("Frozen") do |s|
        s.freeze_pane(row: 1, column: 1)
        s.row(["Header"])
        s.row([1])
      end
    end

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    pane = reader.freeze_pane
    assert_not_nil(pane)
  ensure
    tmp&.close!
  end

  # =====================================================
  # Page Margins
  # =====================================================

  test "page_margins in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Margins") do |s|
        s.row(["Data"])
        s.page_margins(left: 1.0, right: 1.0, top: 1.5, bottom: 1.5)
      end
    end

    tmp = Tempfile.new(["facade_margins_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    margins = reader.page_margins
    assert_not_nil(margins)
    assert_in_delta(1.0, margins[:left])
    assert_in_delta(1.5, margins[:top])
  ensure
    tmp&.close!
  end

  test "page_margins in generate API" do
    tmp = Tempfile.new(["facade_margins_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("Margins") do |s|
        s.row(["Data"])
        s.page_margins(left: 0.5, right: 0.5)
      end
    end

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    margins = reader.page_margins
    assert_not_nil(margins)
    assert_in_delta(0.5, margins[:left])
  ensure
    tmp&.close!
  end

  # =====================================================
  # Page Setup
  # =====================================================

  test "page_setup in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Setup") do |s|
        s.row(["Data"])
        s.page_setup(orientation: :landscape, paper_size: 9)
      end
    end

    tmp = Tempfile.new(["facade_pagesetup_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    ps = reader.page_setup
    assert_not_nil(ps)
    assert_equal("landscape", ps[:orientation])
  ensure
    tmp&.close!
  end

  test "page_setup in generate API" do
    tmp = Tempfile.new(["facade_pagesetup_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("Setup") do |s|
        s.row(["Data"])
        s.page_setup(orientation: :portrait, scale: 80)
      end
    end

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    ps = reader.page_setup
    assert_not_nil(ps)
    assert_equal("portrait", ps[:orientation])
  ensure
    tmp&.close!
  end

  # =====================================================
  # Header / Footer
  # =====================================================

  test "header_footer in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("HF") do |s|
        s.row(["Data"])
        s.header_footer(odd_header: "&CReport Title", odd_footer: "&CPage &P")
      end
    end

    tmp = Tempfile.new(["facade_hf_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    hf = reader.header_footer
    assert_not_nil(hf)
    assert_equal("&CReport Title", hf[:odd_header])
    assert_equal("&CPage &P", hf[:odd_footer])
  ensure
    tmp&.close!
  end

  test "header_footer in generate API" do
    tmp = Tempfile.new(["facade_hf_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("HF") do |s|
        s.row(["Data"])
        s.header_footer(odd_header: "&LLeft Header")
      end
    end

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    hf = reader.header_footer
    assert_not_nil(hf)
    assert_equal("&LLeft Header", hf[:odd_header])
  ensure
    tmp&.close!
  end

  # =====================================================
  # Print Options
  # =====================================================

  test "print_options in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("PO") do |s|
        s.row(["Data"])
        s.print_options(grid_lines: true, horizontal_centered: true)
      end
    end

    tmp = Tempfile.new(["facade_po_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    opts = reader.print_options
    assert(opts[:grid_lines], "Grid lines should be set")
  ensure
    tmp&.close!
  end

  # =====================================================
  # Sheet Protection
  # =====================================================

  test "protect_sheet in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Protected") do |s|
        s.row(["Data"])
        s.sheet_protection(sheet: true, allow_objects: false)
      end
    end

    tmp = Tempfile.new(["facade_prot_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    prot = reader.sheet_protection
    assert_not_nil(prot, "Sheet protection should exist")
  ensure
    tmp&.close!
  end

  test "protect_sheet keyword args in generate API" do
    tmp = Tempfile.new(["facade_prot_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("Protected") do |s|
        s.row(["Data"])
        s.sheet_protection(sheet: true, allow_scenarios: false)
      end
    end

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    prot = reader.sheet_protection
    assert_not_nil(prot)
  ensure
    tmp&.close!
  end

  test "protect_sheet plain password is hashed in generate API" do
    tmp = Tempfile.new(["facade_prot_hash_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("Protected") do |s|
        s.row(["Data"])
        s.sheet_protection(sheet: true, password: "secret")
      end
    end

    entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
    sheet_xml = entries["xl/worksheets/sheet1.xml"]
    assert_not_nil(sheet_xml)
    assert_match(/algorithmName="SHA-512"/, sheet_xml)
    assert_match(%r{hashValue="[A-Za-z0-9+/]+=*"}, sheet_xml)
    assert_match(%r{saltValue="[A-Za-z0-9+/]+=*"}, sheet_xml)
    assert_match(/spinCount="100000"/, sheet_xml)
    assert_not_match(/password="secret"/, sheet_xml)
  ensure
    tmp&.close!
  end

  # =====================================================
  # Row / Column Breaks
  # =====================================================

  test "page_break_row and page_break_col in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Breaks") do |s|
        10.times { |i| s.row(["Row #{i}"]) }
        s.row_break(5)
        s.column_break(3)
      end
    end

    tmp = Tempfile.new(["facade_breaks_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    rbs = reader.row_breaks
    cbs = reader.col_breaks
    # Reader may return hashes or integers depending on implementation
    rb_ids = rbs.map { |b| b.is_a?(Hash) ? b[:id] : b }
    cb_ids = cbs.map { |b| b.is_a?(Hash) ? b[:id] : b }
    assert_include(rb_ids, 5)
    assert_include(cb_ids, 3)
  ensure
    tmp&.close!
  end

  # =====================================================
  # Defined Names / Print Area / Print Titles
  # =====================================================

  test "defined_name in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Data") do |s|
        s.row([100])
      end
      w.defined_name("MyRange", "'Data'!$A$1:$A$1")
    end

    tmp = Tempfile.new(["facade_defname_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    names = reader.defined_names
    assert(names.any? { |dn| dn[:name] == "MyRange" }, "Defined name should exist")
  ensure
    tmp&.close!
  end

  test "defined_name in generate API" do
    tmp = Tempfile.new(["facade_defname_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("Data") do |s|
        s.row([100])
      end
      w.defined_name("Total", "'Data'!$A$1")
    end

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    names = reader.defined_names
    assert(names.any? { |dn| dn[:name] == "Total" })
  ensure
    tmp&.close!
  end

  test "print_area in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Data") do |s|
        s.row([1, 2, 3])
        s.row([4, 5, 6])
        s.print_area = "A1:C2"
      end
    end

    tmp = Tempfile.new(["facade_printarea_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    names = reader.defined_names
    pa = names.find { |dn| dn[:name] == "_xlnm.Print_Area" }
    assert_not_nil(pa, "Print area defined name should exist")
  ensure
    tmp&.close!
  end

  test "a print area of several ranges names the sheet before each of them" do
    block = lambda do |w|
      w.sheet("A, 'b'!") do |s|
        s.print_area = "A1:B2, $D$1:E2"
        s.print_titles(rows: "1:1", columns: "A:B")
        s.row([1])
      end
      w.sheet("Last") { |s| s.row([w["A, 'b'!"].print_area]) }
    end
    streamed = StringIO.new
    Xlsxrb.write(streamed, &block)
    built = StringIO.new
    Xlsxrb.write(built, Xlsxrb.build(&block))
    moved = StringIO.new
    Xlsxrb.write(moved, Xlsxrb.build { |w| w.sheet("Old") }.then { |w| w.with(sheets: [w.sheet(0).with(name: "A, 'b'!", print_area: "A1:B2, $D$1:E2", print_titles: { rows: "1:1", columns: "A:B" })]) })

    [streamed, built, moved].each do |io|
      workbook = Xlsxrb.load(StringIO.new(io.string))
      area = workbook.defined_names.find { |name| name.name == "_xlnm.Print_Area" }
      assert_equal("'A, ''b''!'!$A$1:$B$2,'A, ''b''!'!$D$1:$E$2", area.value)
      assert_equal("A1:B2,D1:E2", workbook.sheet(0).print_area)
      assert_equal({ rows: "1:1", columns: "A:B" }, workbook.sheet(0).print_titles.to_h)
    end
    assert_equal("A1:B2,D1:E2", Xlsxrb.load(StringIO.new(streamed.string)).sheet("Last").rows[0].cells[0].value)
  end

  test "a sheet is named by a Symbol as it is read by one" do
    block = lambda do |w|
      assert_equal("Data", w.sheet(:Data) { |s| s.row([1]) }.name)
      assert_equal("Data", w[:Data].name)
      assert_raise(ArgumentError) { w.sheet(:data) }
      assert_raise(ArgumentError) { w.sheet(1) } unless defined?(RBS::Test) # RBS runtime checks reject the type first.
    end
    streamed = StringIO.new
    Xlsxrb.write(streamed, &block)
    built = StringIO.new
    Xlsxrb.write(built, Xlsxrb.build(&block))

    [streamed, built].each { |io| assert_equal(["Data"], Xlsxrb.load(StringIO.new(io.string)).sheet_names) }
  end

  # What each method that takes a reference holds for it.
  REFERENCES = {
    hyperlink: [:cell, ->(s, ref) { s.hyperlink(ref, "https://example.com") }, ->(s) { s.hyperlinks_by_ref.keys.first }],
    comment: [:cell, ->(s, ref) { s.comment(ref, "x") }, ->(s) { s.comments[0].ref }],
    threaded_comment: [:cell, ->(s, ref) { s.threaded_comment(ref, "x") }, ->(s) { s.threaded_comments[0].ref }],
    sparkline_group: [:cell, ->(s, ref) { s.sparkline_group(sparklines: [{ sqref: ref, formula: "S!A1:B1" }]) }, ->(s) { s.sparkline_groups[0].sparklines[0].sqref }],
    cell_watch: [:cell, ->(s, ref) { s.cell_watch(ref) }, ->(s) { s.cell_watches[0] }],
    freeze_pane: [:cell, ->(s, ref) { s.freeze_pane(row: 1, top_left_cell: ref) }, ->(s) { s.freeze_pane.top_left_cell }],
    split_pane: [:cell, ->(s, ref) { s.split_pane(x_split: 1000, top_left_cell: ref) }, ->(s) { s.split_pane.top_left_cell }],
    active_cell: [:cell, ->(s, ref) { s.selection(ref) }, ->(s) { s.selections[0].active_cell }],
    pivot_table: [:cell, ->(s, ref) { s.pivot_table("A1:B4", row_fields: [0], data_fields: [{ field: 1 }], field_names: %w[a b], destination: ref) }, ->(s) { s.pivot_tables[0].destination }],
    auto_filter: [:range, ->(s, ref) { s.auto_filter = ref }, ->(s) { s.auto_filter.ref }],
    sort_state: [:range, ->(s, ref) { s.sort_state(ref, [{ ref: "A1" }]) }, ->(s) { s.sort_state.ref }],
    sort_condition: [:range, ->(s, ref) { s.sort_state("A1:Z99", [{ ref: ref }]) }, ->(s) { s.sort_state.conditions[0].ref }],
    table: [:range, ->(s, ref) { s.table(ref, columns: %w[a b]) }, ->(s) { s.tables[0].ref }],
    merge: [:range, ->(s, ref) { s.merge(ref) }, ->(s) { s.merged_cells[0] }],
    selection: [:range, ->(s, ref) { s.selection(ref) }, ->(s) { s.selections[0].sqref }],
    assigned_selection: [:range, ->(s, ref) { s.selection = { active_cell: "B2", sqref: ref } }, ->(s) { s.selections[0].sqref }],
    print_area: [:range, ->(s, ref) { s.print_area = ref }, lambda(&:print_area)],
    protected_range: [:range, ->(s, ref) { s.protected_range("n", ref) }, ->(s) { s.protected_ranges[0].sqref }],
    ignored_error: [:range, ->(s, ref) { s.ignored_error(ref, formula: true) }, ->(s) { s.ignored_errors[0].sqref }],
    data_validation: [:range, ->(s, ref) { s.data_validation(ref, list: %w[a b]) }, ->(s) { s.data_validations[0].sqref }],
    conditional_format: [:range, ->(s, ref) { s.conditional_format(ref, type: :duplicate_values, bold: true) }, ->(s) { s.conditional_formats[0].sqref }],
    formula: [:range, ->(s, ref) { s.row([Xlsxrb.formula("1+1", type: :array, ref: ref)]) }, ->(s) { s.rows[0].cells[0].formula.ref }],
    array_formula: [:range, ->(s, ref) { s.row([Xlsxrb.array_formula("1+1", ref: ref)]) }, ->(s) { s.rows[0].cells[0].formula.ref }],
    shared_formula: [:range, ->(s, ref) { [[], [nil, Xlsxrb.shared_formula("1+1", shared_index: 0, ref: ref)]].each { |row| s.row(row) } }, ->(s) { s["B2"].formula.ref }]
  }.freeze

  test "every method that takes a reference takes the same forms of it and holds A1" do
    forms = { cell: ["B2", "b2", "$B$2", :B2], range: ["B2:C3", "b2:c3", "$B$2:$C$3", :"B2:C3"] }
    REFERENCES.each do |name, (kind, set, get)|
      forms.fetch(kind).each do |form|
        block = ->(w) { w.sheet("S") { |s| set.call(s, form) } }
        held = [Xlsxrb.build(strict_excel_mode: false, &block), Xlsxrb.load(StringIO.new(Xlsxrb.write(strict_excel_mode: false, &block)))].map { |workbook| get.call(workbook.sheet(0)) }
        assert_equal([forms.fetch(kind).first] * 2, held, "#{name} #{form.inspect}")
      end
    end
  end

  test "load keeps the links to other workbooks, in the order in which formulas number them" do
    types = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    link = lambda do |sheet|
      "<externalLink xmlns=\"#{main}\"><externalBook xmlns:r=\"#{types}\" r:id=\"rId7\"><sheetNames><sheetName val=\"#{sheet}\"/></sheetNames></externalBook></externalLink>"
    end
    names = %w[Prévu Two]
    links = names.each_with_index.map do |name, index|
      { xml: link.call(name).b, relationships: [{ id: "rId7", type: "#{types}/externalLinkPath", target: "file:///tmp/a%20b/book#{index}.xlsx?a=1&b=2" }] }
    end
    built = Xlsxrb.build do |w|
      w.sheet("D") do |s|
        s.row(%w[k v])
        s.row(["a", 1])
        s.threaded_comment("A1", "hi")
        s.pivot_table("D!A1:B2", row_fields: [0], data_fields: [{ field: 1, subtotal: :sum }], field_names: %w[k v], destination: "F1")
      end
    end
    formula = Xlsxrb::Elements::Formula.new(expression: "[2]Two!A1")
    row = Xlsxrb::Elements::Row.new(index: 2, cells: [Xlsxrb::Elements::Cell.new(row_index: 2, column_index: 0, value: 42, formula: formula)])
    sheet = built.sheet(0)
    linked = built.with(sheets: [sheet.with(rows: sheet.rows + [row])], unmapped_data: { external_links: links })

    [linked, linked.with(sheets: [Xlsxrb::Elements::Worksheet.new(name: "E")])].each do |workbook|
      file = Xlsxrb.write(workbook)
      loaded = Xlsxrb.load(StringIO.new(file))
      assert_equal(links, loaded.unmapped_data[:external_links])

      zip = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(file))
      relationships = Xlsxrb::Ooxml::RelationshipsParser.parse_entries(zip.read_entry("xl/_rels/workbook.xml.rels"))
      assert_equal(relationships.map { |entry| entry[:id] }.uniq.size, relationships.size)
      ids = zip.read_entry("xl/workbook.xml").scan(/<externalReference r:id="(.*?)"/).flatten
      assert_equal(["externalLinks/externalLink1.xml", "externalLinks/externalLink2.xml"], ids.map { |id| relationships.find { |entry| entry[:id] == id }[:target] })
      assert_equal(2, zip.read_entry("[Content_Types].xml").scan("spreadsheetml.externalLink+xml").size)
      assert_equal(1, zip.read_entry("xl/externalLinks/_rels/externalLink2.xml.rels").scan('TargetMode="External"').size)
    end
  end

  test "load reads the links of a Strict file, and keeps none when one is not in the file" do
    file = Xlsxrb.write(Xlsxrb::Elements::Workbook.new(sheets: [Xlsxrb::Elements::Worksheet.new(name: "S")], unmapped_data: { external_links: [
                                                         { xml: '<externalLink xmlns="http://purl.oclc.org/ooxml/spreadsheetml/main"/>'.b,
                                                           relationships: [{ id: "rId1", type: "http://purl.oclc.org/ooxml/officeDocument/relationships/externalLinkPath", target: "b.xlsx" }] }
                                                       ] }))
    links = Xlsxrb.load(StringIO.new(file)).unmapped_data[:external_links]
    assert_equal([{ xml: '<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>',
                    relationships: [{ id: "rId1", type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath", target: "b.xlsx" }] }], links)

    zip = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(file))
    assert_equal([], Xlsxrb.send(:read_external_links, zip, { "rId3" => "externalLinks/externalLink1.xml" }, %w[rId3 rId9], "xl"))
    assert_equal([], Xlsxrb.send(:read_external_links, zip, {}, [], "xl"))
  end

  test "load keeps the theme of a workbook, and write writes it with its pictures" do
    drawing = "http://purl.oclc.org/ooxml/drawingml/main"
    relations = "http://purl.oclc.org/ooxml/officeDocument/relationships"
    xml = "<a:theme xmlns:a=\"#{drawing}\" name=\"Thème\"><a:blip xmlns:r=\"#{relations}\" r:embed=\"rId4\"/></a:theme>"
    picture = { id: "rId4", extension: "jpeg", data: "\xFF\xD8a".b }
    logo = { id: "rId5", extension: "png", data: MINIMAL_PNG }
    built = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.row([1])
        s.image(MINIMAL_PNG)
        s.threaded_comment("A1", "hi")
      end
    end
    file = Xlsxrb.write(built.with(unmapped_data: { theme: { xml: xml.b, images: [picture, logo] } }))
    loaded = Xlsxrb.load(StringIO.new(file))
    kept = xml.gsub(drawing, "http://schemas.openxmlformats.org/drawingml/2006/main").gsub(relations, "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
    assert_equal({ xml: kept.b, images: [picture, logo] }, loaded.unmapped_data[:theme])

    again = Xlsxrb.write(loaded.with(defined_names: []))
    assert_equal(kept.b, read_part(again, "xl/theme/theme1.xml").b)
    assert_equal([picture[:data], MINIMAL_PNG], %w[image1.jpeg image2.png].map { |name| read_part(again, "xl/theme/media/#{name}").b })
    types = read_part(again, "[Content_Types].xml")
    assert_equal([%w[png image/png], %w[jpeg image/jpeg]], types.scan(/<Default Extension="(png|jpeg)" ContentType="(.*?)"/))
    assert_match(%r{PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme\+xml"}, types)
    relationships = Xlsxrb::Ooxml::RelationshipsParser.parse_entries(read_part(again, "xl/_rels/workbook.xml.rels"))
    assert_equal(relationships.map { |entry| entry[:id] }.uniq.size, relationships.size)
    assert_equal(["theme/theme1.xml"], relationships.filter_map { |entry| entry[:target] if entry[:type].end_with?("/theme") })
  end

  test "load keeps the settings of a workbook that it has no attribute for, and write writes them" do
    file = Xlsxrb.write { |w| w.sheet("S") { |s| s.row([1]) } }
    settings = '<fileSharing readOnlyRecommended="1" userName="A &amp; B" other="1"/><workbookPr showObjects="placeholders" backupFile="1" codeName="Book"/>' \
               '<bookViews><workbookView xWindow="-5" windowWidth="20000" tabRatio="300" activeTab="0"/><workbookView xWindow="7" minimized="1" tabRatio="100" activeTab="3"/></bookViews>'
    calculation = '<calcPr calcId="191029" calcMode="manual" iterate="1" iterateCount="7" fullPrecision="0" fullCalcOnLoad="1"/>'
    file = rewrite_entry(file, "xl/workbook.xml") do |xml|
      xml.sub(/<workbookPr[^>]*>/, "").sub("<sheets>") { "#{settings}<sheets>" }.sub("</sheets>") { "</sheets>#{calculation}<fileRecoveryPr autoRecover=\"0\"/>" }
    end
    loaded = Xlsxrb.load(StringIO.new(file))
    assert_equal([300, 0, "Book", true], [loaded.workbook_view.tab_ratio, loaded.workbook_view.active_sheet_index, loaded.workbook_properties.code_name, loaded.calculation_properties.full_calculation_on_load?])

    xml = read_part(Xlsxrb.write(loaded), "xl/workbook.xml")
    ['<fileSharing readOnlyRecommended="1" userName="A &amp; B"/><workbookPr codeName="Book" showObjects="placeholders" backupFile="1"/>',
     '<bookViews><workbookView activeTab="0" tabRatio="300" xWindow="-5" windowWidth="20000"/></bookViews>',
     '<calcPr fullCalcOnLoad="1" calcMode="manual" iterate="1" iterateCount="7" fullPrecision="0"/><fileRecoveryPr autoRecover="0"/></workbook>'].each { |part| assert_include(xml, part) }
    assert_equal(loaded.unmapped_data, Xlsxrb.load(StringIO.new(Xlsxrb.write(loaded))).unmapped_data)

    plain = Xlsxrb.load(StringIO.new(Xlsxrb.write { |w| w.sheet("S") { |s| s.row([1]) } }))
    assert_nil(plain.unmapped_data[:workbook_attributes])
    assert_not_match(/fileSharing|workbookView|calcPr|fileRecoveryPr/, read_part(Xlsxrb.write(plain), "xl/workbook.xml"))
  end

  test "the first view of a sheet with several ones is read" do
    file = Xlsxrb.write { |w| w.sheet("S") { |s| s.row([1]) } }
    file = rewrite_entry(file, "xl/worksheets/sheet1.xml") do |xml|
      xml.sub(%r{<sheetViews>.*</sheetViews>|(?=<sheetData>)}m) do
        '<sheetViews><sheetView zoomScale="70" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="B3" sqref="B3"/></sheetView>' \
          '<sheetView zoomScale="200" showGridLines="0" workbookViewId="1"><pane xSplit="3" topLeftCell="D1" activePane="topRight" state="frozen"/><selection pane="topRight" activeCell="E5" sqref="E5"/></sheetView></sheetViews>'
      end
    end
    sheets = [Xlsxrb.load(StringIO.new(file)).sheet(0)]
    Xlsxrb.read(StringIO.new(file)) { |sheet| sheets << sheet.load }
    assert_equal(2, sheets.size)
    sheets.each do |sheet|
      assert_equal([70, true, 1, 0, %w[B3]], [sheet.sheet_view.zoom_scale, sheet.sheet_view.show_grid_lines?, sheet.freeze_pane.row, sheet.freeze_pane.column, sheet.selections.map(&:active_cell)])
    end
  end

  test "page breaks are written as they were read" do
    breaks = '<rowBreaks count="3" manualBreakCount="2"><brk id="4" max="16383" man="1"/><brk id="8" max="16383"/><brk id="9" min="1" max="5" man="1" pt="1"/></rowBreaks>'
    file = Xlsxrb.write { |w| w.sheet("S") { |s| s.row([1]) } }
    file = rewrite_entry(file, "xl/worksheets/sheet1.xml") { |xml| xml.sub("</sheetData>") { "</sheetData>#{breaks}" } }
    loaded = Xlsxrb.load(StringIO.new(file))
    assert_equal([[true, false], [false, false], [true, true]], loaded.sheet(0).row_breaks.map { |entry| [entry.manual?, entry.pivot_table?] })
    assert_include(read_part(Xlsxrb.write(loaded), "xl/worksheets/sheet1.xml"),
                   '<rowBreaks count="3" manualBreakCount="2"><brk id="4" max="16383" man="1"/><brk id="8" max="16383" man="0"/><brk id="9" max="5" man="1" min="1" pt="1"/></rowBreaks>')
  end

  test "a formula whose results spill is written with its metadata, and load keeps it" do
    definition = lambda do |w|
      w.style(:red) { |style| style.bold = true }
      w.sheet("S") do |s|
        s.row([1, Xlsxrb.formula("SORT(A1:A2)", dynamic: true), Xlsxrb.formula("A1:A2*2", ref: "C1:C2", dynamic: true, cached_value: 2)])
        s.row([2, Xlsxrb.formula("UNIQUE(A1:A2)", dynamic: true)], cell_styles: [nil, :red])
        s.row([3, Xlsxrb.formula("A1:A2", type: :array, ref: "B3:B4")])
      end
    end
    built = Xlsxrb.build(&definition)
    files = [Xlsxrb.write(built), Xlsxrb.write(&definition)]
    files += files.map { |file| Xlsxrb.write(Xlsxrb.load(StringIO.new(file))) }
    files.each do |file|
      sheet = read_part(file, "xl/worksheets/sheet1.xml")
      ['<c r="B1" cm="1"><f t="array" ref="B1" ca="1">_xlfn._xlws.SORT(A1:A2)</f>', '<c r="C1" cm="1"><f t="array" ref="C1:C2">A1:A2*2</f><v>2</v>',
       /<c r="B2" s="\d+" cm="1"><f t="array" ref="B2" ca="1">_xlfn\.UNIQUE\(A1:A2\)/, '<c r="B3"><f t="array" ref="B3:B4" ca="1">A1:A2</f>'].each { |cell| assert_match(cell.is_a?(String) ? Regexp.new(Regexp.escape(cell)) : cell, sheet) }
      assert_include(read_part(file, "xl/metadata.xml"), '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>')
      assert_include(read_part(file, "xl/_rels/workbook.xml.rels"), 'relationships/sheetMetadata" Target="metadata.xml"/>')
      assert_include(read_part(file, "[Content_Types].xml"), '<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>')
      rows = Xlsxrb.load(StringIO.new(file)).sheet(0).rows
      assert_equal([true, true, true, false], [rows[0].cells[1], rows[0].cells[2], rows[1].cells[1], rows[2].cells[1]].map { |cell| cell.formula.dynamic? })
    end
    plain = Xlsxrb.write { |w| w.sheet("S") { |s| s.row([Xlsxrb.formula("A2:A3", type: :array, ref: "A1")]) } }
    assert_not_include(Xlsxrb::Ooxml::ZipReader.open(StringIO.new(plain), &:entry_names), "xl/metadata.xml")

    assert_equal([:array, true, nil], Xlsxrb.formula("A1", dynamic: true).then { |formula| [formula.type, formula.dynamic?, formula.ref] })
    assert_raise(ArgumentError.new("dynamic: is for an array formula, not for one of the type :shared")) { Xlsxrb.formula("A1", shared_index: 0, dynamic: true) }
  end

  test "the attributes of a formula that is a data table are written" do
    table = { expression: "", type: :data_table, ref: "B2:C3", cached_value: 5 }
    {
      { **table, data_table_2d: true, data_table_row: true, data_table_ref1: "E1", data_table_ref2: "E2" } => '<f t="dataTable" ref="B2:C3" dt2D="1" dtr="1" r1="E1" r2="E2"/><v>5</v>',
      { **table, data_table_ref1: "E1", calculate_always: true } => '<f t="dataTable" ref="B2:C3" r1="E1" ca="1"/><v>5</v>',
      { expression: "A1:A2", type: :array, ref: "B2:C3", always_calculate_array: true, assign_to_name: true, cached_value: 1 } => '<f t="array" aca="1" ref="B2:C3" bx="1">A1:A2</f><v>1</v>'
    }.each do |attributes, xml|
      formula = Xlsxrb::Elements::Formula.new(**attributes)
      definition = lambda do |w|
        w.style(:red) { |style| style.bold = true }
        w.sheet("S") do |s|
          s.row([formula])
          s.row([formula], cell_styles: [:red])
        end
      end
      file = Xlsxrb.write(strict_excel_mode: false, &definition)
      [file, Xlsxrb.write(Xlsxrb.build(strict_excel_mode: false, &definition)), Xlsxrb.write(Xlsxrb.load(StringIO.new(file)))].each do |bytes|
        assert_equal(2, read_part(bytes, "xl/worksheets/sheet1.xml").scan(xml).size, xml)
        assert_equal([formula, formula], Xlsxrb.load(StringIO.new(bytes)).sheet(0).rows.map { |row| row.cells[0].formula })
      end
    end
  end

  test "document properties are read from the parts that the package names" do
    file = Xlsxrb.write do |w|
      w.core_properties(title: "Core")
      w.app_properties(company: "App")
      w.custom_property("Custom", 5)
      w.sheet("S") { |s| s.row([1]) }
    end
    parts = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(file), &:read_all)
    names = { "docProps/core.xml" => "package/services/metadata/core-properties/1.psmdcp", "docProps/app.xml" => "props/a.xml", "docProps/custom.xml" => "props/c.xml" }
    rels = names.inject(parts["_rels/.rels"].dup.force_encoding(Encoding::UTF_8)) { |xml, (from, to)| xml.sub(from, "/#{to}") }
    pack = lambda do |entries|
      io = StringIO.new("".b)
      Xlsxrb::Ooxml::ZipWriter.open(io) { |zip| entries.each { |name, data| zip.add_binary_entry(name, data.b) } }
      Xlsxrb.load(StringIO.new(io.string))
    end
    moved = parts.transform_keys { |name| names.fetch(name, name) }
    strict = rels.gsub("officeDocument/2006/relationships/extended-properties", "officeDocument/relationships/extendedProperties")
                 .gsub("officeDocument/2006/relationships/custom-properties", "officeDocument/relationships/customProperties")
    # Without a relationship to them the parts are read under the names that Excel gives them.
    unnamed = parts["_rels/.rels"].gsub(/<Relationship [^>]*docProps[^>]*>/, "")
    [parts, { **moved, "_rels/.rels" => rels }, { **moved, "_rels/.rels" => strict }, { **parts, "_rels/.rels" => unnamed }].each do |entries|
      workbook = pack.call(entries)
      assert_equal(["Core", "App", 5], [workbook.core_properties.title, workbook.app_properties.company, workbook.custom_properties["Custom"].value])
    end
    empty = pack.call(parts.reject { |name, _| name.start_with?("docProps") })
    assert_equal([nil, nil, {}], [empty.core_properties.title, empty.app_properties.company, empty.custom_properties])
  end

  test "a table has a comment, formats, criteria of its filter, and a sort state when built, streamed, and loaded" do
    formats = %i[header_row data totals_row header_row_border table_border totals_row_border].to_h { |part| [:"#{part}_differential_format_id", 0] }
    styles = { header_row_cell_style: "Heading 1", data_cell_style: "Normal", totals_row_cell_style: "Total" }
    options = {
      comment: "a & b", **formats, **styles,
      filter_columns: { 1 => { type: :top10, value: 1, top: true, percent: true }, 0 => %w[1 3] }, sort_state: { ref: "A2:B3", conditions: [{ ref: "B2:B3", descending: true }] }
    }
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.conditional_format("D1", type: :expression, formulas: "TRUE", font: { bold: true })
        [%w[a b], [1, 2], [3, 1], ["Total"]].each { |row| s.row(row) }
        s.table("A1:B4", columns: [{ name: "a", totals_row_label: "Total" }, "b"], name: "T", totals_row_count: 1, **options)
      end
    end
    files = nil
    assert_empty(capture_warnings { files = [Xlsxrb.write(Xlsxrb.build(&definition)), Xlsxrb.write(&definition)] })
    tables = files.map { |file| Xlsxrb.load(StringIO.new(file)).sheet(0).tables[0] }
    files << Xlsxrb.write(Xlsxrb.load(StringIO.new(files[0])))
    files.each do |file|
      xml = read_part(file, "xl/tables/table1.xml")
      ['comment="a &amp; b" headerRowDxfId="0" dataDxfId="0" totalsRowDxfId="0" headerRowBorderDxfId="0" tableBorderDxfId="0" totalsRowBorderDxfId="0"',
       'headerRowCellStyle="Heading 1" dataCellStyle="Normal" totalsRowCellStyle="Total"',
       '<autoFilter ref="A1:B3"><filterColumn colId="0"><filters><filter val="1"/><filter val="3"/></filters></filterColumn><filterColumn colId="1"><top10 top="1" percent="1" val="1"/></filterColumn>',
       '</filterColumn></autoFilter><sortState ref="A2:B3"><sortCondition ref="B2:B3" descending="1"/></sortState><tableColumns']
        .each { |text| assert_include(xml, text) }
    end
    tables << Xlsxrb.build(&definition).sheet(0).tables[0] << Xlsxrb.read(StringIO.new(files[2])) { |sheet| break sheet.tables[0] }
    tables.each do |table|
      assert_equal({ comment: "a & b", **formats, **styles }, table.to_h.slice(:comment, *formats.keys, *styles.keys))
      assert_equal([0, 1], table.filter_columns.keys.sort)
      assert_equal(%w[1 3], table.filter_columns[0].filters)
      assert_equal("B2:B3", table.sort_state.conditions[0].ref)
      assert_equal(table, Xlsxrb::Elements::Table.new(**table.to_h))
      assert_nil(table.with(filter_columns: nil, sort_state: nil).filter_columns)
    end
    assert_true(Xlsxrb.load(StringIO.new(files[0])).valid?)
  end

  test "a table raises for a comment, a format, a filter, or a sort state that Excel does not open or that is not written" do
    {
      { comment: "x" * 255 } => nil,
      { comment: "x" * 256 } => "The comment of the table on A1:B3",
      { data_differential_format_id: 7 } => "The table on A1:B3 has data_differential_format_id: 7, and the workbook has no such format",
      { table_border_differential_format_id: 7 } => "The table on A1:B3 has table_border_differential_format_id: 7",
      { sort_state: { ref: "A2:B3", column_sort: true, conditions: [{ ref: "A2:B2" }] } } => "The table on A1:B3 has a sort_state with column_sort:, and a table sorts its rows",
      { sort_state: { ref: "A2:B3", conditions: [{ ref: "A2:B3" }] } } => "The sort_state on A2:B3",
      { filter_columns: { 0 => { type: :top10 } } } => "The filter of column 0 is of type :top10 and has no value:",
      { filter_columns: { 2 => ["1"] } } => "filter_columns 2 filters nothing; the table on A1:B3 has 2 columns, counted from 0",
      { filter_columns: { 1 => ["1"] }, auto_filter: false } => "filter_columns is given for the table on A1:B3, which has no filter, and is not written",
      { filter_columns: { 1 => ["1"] }, auto_filter: { ref: "A1:B3" } } => nil,
      { filter_columns: {}, auto_filter: false } => nil,
      { filter_columns: { "A" => ["1"] } } => 'table filter_columns takes a Hash of criteria by the 0-based index of their column in the table, got {"A" => ["1"]}',
      { filter_columns: { -1 => ["1"] } } => "table filter_columns takes a Hash",
      { filter_columns: ["1"] } => "table filter_columns takes a Hash",
      { sort_state: "A2:B3" } => 'table sort_state: takes a Hash of ref: and conditions:, or an Elements::SortState, got "A2:B3"'
    }.each do |options, message|
      notes = Array(sheet_notes(before_rows: false) { |s| s.table("A1:B3", columns: %w[a b], **options) })
      message ? assert_include(notes.join, message, options.inspect) : assert_equal([], notes, options.inspect)
    end
    book = Xlsxrb.build { |w| w.sheet("S") { |s| [%w[a b], [1, 2]].each { |row| s.row(row) }.then { s.table("A1:B2", columns: %w[a b]) } } }
    sheet = book.sheet(0)
    { comment: "x" * 256, header_row_differential_format_id: 0 }.each do |key, value|
      changed = book.with(sheets: [sheet.with(tables: [sheet.tables[0].with(key => value)])])
      assert_equal([1, false], [changed.errors.size, changed.valid?], key)
    end
  end

  test "the tint of a color of each kind is written, and load keeps it" do
    parts = ["xl/styles.xml", "xl/worksheets/sheet1.xml", "xl/sharedStrings.xml"]
    colors = ->(file) { parts.to_h { |part| [part, read_part(file, part).scan(/<(?:\w+:)?\w*[cC]olor\w* [^>]*>/).sort] } }
    { { rgb: "FF8800" } => 'rgb="FFFF8800" tint="-0.25"', { theme: 4 } => 'theme="4" tint="-0.25"', { indexed: 10 } => 'indexed="10" tint="-0.25"', { auto: true } => 'auto="1" tint="-0.25"' }.each do |color, xml|
      color = { **color, tint: -0.25 }
      definition = lambda do |w|
        w.style(:tinted) do |style|
          style.font_color = color
          style.fill = { pattern_type: :solid, foreground_color: color, background_color: color }
          style.border = { top: { style: :thin, color: color } }
        end
        w.sheet("S", tab_color: color) do |s|
          s.row([1, Xlsxrb.rich_text({ text: "r", font: { color: color } })], cell_styles: [:tinted])
          s.conditional_format("A1", type: :expression, formulas: "TRUE", font: { color: color }, fill: { background_color: color })
          s.conditional_format("A2", type: :color_scale, color_scale: { colors: [color, color] })
          s.conditional_format("A3", type: :data_bar, data_bar: { color: color })
          s.sparkline_group(type: :line, sparklines: [{ formula: "S!A1:B1", sqref: "D1" }], color_series: color)
        end
      end
      files = [Xlsxrb.write(Xlsxrb.build(&definition)), Xlsxrb.write(&definition)]
      files += files.map { |file| Xlsxrb.write(Xlsxrb.load(StringIO.new(file))) }
      files.each do |file|
        found = colors.call(file)
        assert_equal({ "xl/styles.xml" => 6, "xl/worksheets/sheet1.xml" => 5, "xl/sharedStrings.xml" => 1 }, found.transform_values { |tags| tags.count { |tag| tag.include?(xml) } }, "#{color} #{found}")
      end
      held = Xlsxrb::Elements::Color.new(**color)
      assert_equal(held, Xlsxrb.load(StringIO.new(files[1])).sheet(0).sheet_properties.tab_color)
      Xlsxrb.read(StringIO.new(files[0])) { |sheet| assert_equal(held, sheet.sheet_properties.tab_color) }
    end
  end

  # Excel saves these for a column of its largest width, 255, and a row of its largest height.
  test "the largest column width and row height of Excel are taken" do
    write = lambda do |w|
      w.sheet("S") do |s|
        s.column(0, width: 255.7109375)
        s.row([1], height: 409.5)
      end
    end
    [Xlsxrb.write(Xlsxrb.build(&write)), Xlsxrb.write(&write)].each do |file|
      workbook = Xlsxrb.load(StringIO.new(file))
      sheet = workbook.sheet(0)
      assert_equal([[255.7109375], [409.5], []], [sheet.columns.map(&:width), sheet.rows.map(&:height), workbook.errors])
    end
    { "Column width 256.1 must be between 0 and 256 characters (Excel limitation)" => ->(s) { s.column(0, width: 256.1) },
      "Row height 409.6 must be between 0 and 409.5 points (Excel limitation)" => ->(s) { s.row([1], height: 409.6) } }.each do |message, call|
      [-> { Xlsxrb.build { |w| w.sheet("S", &call) } }, -> { Xlsxrb.write { |w| w.sheet("S", &call) } }].each do |run|
        assert_equal(message, assert_raises(ArgumentError, &run).message)
      end
    end
  end

  test "a page scale of 0 in a file is no scale" do
    file = Xlsxrb.write(Xlsxrb.build { |w| w.sheet("S") { |s| s.page_setup(orientation: :landscape, scale: 50) } })
    zero = rewrite_entry(file, "xl/worksheets/sheet1.xml") { |xml| xml.sub('scale="50"', 'scale="0"') }
    scales = [file, zero].map do |bytes|
      workbook = Xlsxrb.load(StringIO.new(bytes))
      [workbook.sheet(0).page_setup.scale, workbook.errors, read_part(Xlsxrb.write(workbook), "xl/worksheets/sheet1.xml")[/<pageSetup[^>]*>/]]
    end
    assert_equal([[50, [], '<pageSetup orientation="landscape" scale="50"/>'], [nil, [], '<pageSetup orientation="landscape"/>']], scales)
  end

  # Excel shows a thread only if a comment of the cell has the author "tc=" with the id of the thread.
  test "a thread has the comment by which Excel finds it" do
    ids = Array.new(2) { |index| "{00000000-0000-0000-0000-00000000000#{index}}" }
    threads = lambda do |s|
      s.threaded_comment("B2", "why?", author: "a", id: ids[0])
      s.threaded_comment("B2", "because", author: "b", id: ids[1], parent_id: ids[0])
      s.comment("A1", "note", author: "c")
    end
    built_and_streamed("xl/comments1.xml", &threads).map(&:first).each do |xml|
      assert_equal(["c", "tc=#{ids[0]}"], xml.scan(%r{<author>(.*?)</author>}).flatten)
      assert_equal([%w[A1 0], %w[B2 1]], xml.scan(/<comment ref="(.*?)" authorId="(.*?)"/))
      assert_match(/\[Threaded comment\].*Comment:\n    why\?\nReply:\n    because</m, xml)
    end
    write = lambda do |w|
      w.sheet("S") do |s|
        s.row([1])
        threads.call(s)
      end
    end
    file = Xlsxrb.write(Xlsxrb.build(&write))
    # The comment is not one of the user, so a loaded sheet does not have it, as the built one.
    loaded = Xlsxrb.load(StringIO.new(file))
    assert_equal([%w[A1], ids], [loaded.sheet(0).comments.map(&:ref), loaded.sheet(0).threaded_comments.map(&:id)])
    assert_equal([%w[A1], ids], Xlsxrb.read(StringIO.new(file)) { |sheet| break [sheet.comments.map(&:ref), sheet.threaded_comments.map(&:id)] })
    assert_equal(read_part(file, "xl/comments1.xml"), read_part(Xlsxrb.write(loaded), "xl/comments1.xml"))

    # A comment that names a thread that the sheet does not have is a comment.
    alone = built_and_streamed("xl/comments1.xml") { |s| s.comment("A1", "x", author: "tc=#{ids[0]}") }
    assert_equal(1, alone[0][0].scan("<comment ").size)
    file = Xlsxrb.write { |w| w.sheet("S") { |s| s.comment("A1", "x", author: "tc=#{ids[0]}") } }
    assert_equal(["x"], Xlsxrb.load(StringIO.new(file)).sheet(0).comments.map(&:text))
  end

  test "a thread on a cell that has a comment or another thread raises as Excel does not show it" do
    id = "{00000000-0000-0000-0000-000000000001}"
    note = ->(other) { "The threaded comment on A1 is not shown by Excel, as the cell has #{other}" }
    comment = ->(s, **opts) { s.comment("A1", "c", **opts) }
    thread = ->(s, **opts) { s.threaded_comment("A1", "t", created: Time.utc(2026), **opts) }
    { [comment, thread] => "a comment", [thread, comment] => "a comment", [thread, thread] => "another thread" }.each do |(first, second), other|
      assert_rejected(note.call(other), before: ->(s, _w) { first.call(s) }) { |s, _w| second.call(s) }
    end
    [
      [->(s) { comment.call(s, author: "tc=#{id}") }, ->(s) { thread.call(s, id: id) }], [->(s) { thread.call(s, id: id) }, ->(s) { comment.call(s, author: "tc=#{id}") }],
      [->(s) { thread.call(s, id: id) }, ->(s) { thread.call(s, parent_id: id) }]
    ].each { |calls| assert_equal([], sheet_notes { |s| calls.each { |call| call.call(s) } }) }

    # A workbook that holds both is written with the comment, and Excel opens it.
    book = Xlsxrb.build { |w| w.sheet("S") { |s| s.comment("A1", "c") } }
    both = book.with(sheets: [book.sheet(0).with(threaded_comments: [Xlsxrb::Elements::ThreadedComment.new(ref: "A1", text: "t")])])
    assert_equal([], both.errors)
    assert_equal(["Author"], read_part(Xlsxrb.write(both), "xl/comments1.xml").scan(%r{<author>(.*?)</author>}).flatten)
  end

  test "a style takes the font, the alignment, and the protection that were read" do
    font = Xlsxrb::Elements::Font.new(name: "Calibri", size: 11, bold: true, family: 2, charset: 128, scheme: :minor)
    alignment = Xlsxrb::Elements::Alignment.new(horizontal: :center, wrap_text: true)
    protection = Xlsxrb::Elements::CellProtection.new(locked: false)
    xml = '<font><b/><sz val="11"/><name val="Calibri"/><family val="2"/><charset val="128"/><scheme val="minor"/></font>'
    written = lambda do |**options, &block|
      write = lambda do |w|
        w.style(:f, **options, &block)
        w.sheet("S") { |s| s.row([1], cell_styles: { 0 => :f }) }
      end
      [Xlsxrb.write(Xlsxrb.build(&write)), Xlsxrb.write(&write)].map { |file| read_part(file, "xl/styles.xml").scan(%r{<font>.*?</font>}).last }
    end
    forms = [
      [{ font: font, alignment: alignment, protection: protection }, nil], [{ font: font.to_h }, nil], [{}, ->(s) { s.font = font }], [{}, ->(s) { s.font(**font.to_h) }],
      [{}, ->(s) { [s.alignment = alignment, s.protection = protection, s.font = font] }]
    ]
    forms.each_with_index do |(options, block), index|
      warnings = capture_warnings { assert_equal([xml, xml], written.call(**options, &block), index.to_s) }
      assert_equal("", warnings, index.to_s)
    end

    message = "Invalid scheme: :body (expected a canonical Symbol such as :none, :major, :minor)"
    assert_equal(message, assert_raises(ArgumentError) { written.call(font: { scheme: :body }) }.message)
    [{ family: 15 }, { charset: 256 }].each { |options| assert_raises(ArgumentError) { written.call(font: options) } }
  end

  test "a pivot table is moved by its destination" do
    built = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        [%w[a b], ["x", 2]].each { |row| s.row(row) }
        s.pivot_table("A1:B2", row_fields: [0], data_fields: [1], destination: "E1")
      end
    end
    [built, Xlsxrb.load(StringIO.new(Xlsxrb.write(built)))].each do |workbook|
      sheet = workbook[0]
      moved = sheet.pivot_tables[0].with(destination: "K1")
      written = Xlsxrb.load(StringIO.new(Xlsxrb.write(workbook.with(sheets: [sheet.with(pivot_tables: [moved])]))))
      assert_equal(%w[K1 K1], [moved.destination, written[0].pivot_tables[0].destination])
    end
  end

  test "the style of a pivot table is written when it is given to with" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Data") { |s| [%w[k v], ["a", 1], ["b", 2]].each { |row| s.row(row) } }
      w.sheet("P") { |s| s.pivot_table("Data!A1:B3", row_fields: ["k"], data_fields: ["v"], destination: "A3") }
    end
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(workbook)))
    written = lambda do |*steps|
      pivot = steps.reduce(loaded.sheet(1).pivot_tables[0]) { |table, changes| table.with(**changes) }
      changed = loaded.with(sheets: [loaded.sheet(0), loaded.sheet(1).with(pivot_tables: [pivot])])
      read_part(Xlsxrb.write(without_kept_parts(changed)), "xl/pivotTables/pivotTable1.xml")[/<pivotTableStyleInfo[^>]*>/]
    end
    assert_nil(written.call({}))
    style = Xlsxrb::Elements::PivotTableStyleInfo.new(name: "PivotStyleLight16")
    assert_equal('<pivotTableStyleInfo name="PivotStyleLight16" showColHeaders="0" showRowStripes="1"/>',
                 written.call({ style_info: style }, { style_info: style.with(show_column_headers: false, show_row_stripes: true) }))
    assert_equal('<pivotTableStyleInfo name="PivotStyleDark1" showRowHeaders="1" showColStripes="1"/>',
                 written.call({ style_info: { name: "PivotStyleDark1", show_row_headers: true, show_column_stripes: true } }))
    assert_equal('<pivotTableStyleInfo name="PivotStyleDark1"/>', written.call({ style_info: { show_row_stripes: true } }, { style_info: "PivotStyleDark1" }))
  end

  test "the format of a background or header image follows a new file name" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    [Xlsxrb::Elements::BackgroundImage, Xlsxrb::Elements::HeaderFooterImage].each do |klass|
      image = klass.new(filename: "a.png", extension: "png", data: "x", content_type: "image/png")
      format = ->(changes) { image.with(**changes).then { |changed| [changed.filename, changed.extension, changed.content_type] } }
      assert_equal(["b.gif", "gif", "image/gif"], format.call({ filename: "b.gif" }))
      assert_equal(["b", "png", "image/png"], format.call({ filename: "b" }))
      assert_equal(["a.png", "jpg", "image/jpeg"], format.call({ extension: "jpg" }))
      assert_equal("y", image.with(data: "y", content_type: "image/png").data)
      assert_match(%r{\AThe content_type given to Elements::\w+#with is not written; the extension of filename: gives it, "image/png"\z}, rejection { image.with(content_type: "image/gif") })
    end

    workbook = Xlsxrb.build { |w| w.sheet("S") { |s| s.row([1]) } }
    background = Xlsxrb::Elements::BackgroundImage.new(filename: "b.jpg", data: MINIMAL_PNG)
    file = Xlsxrb.write(workbook.with(sheets: [workbook.sheet(0).with(background_image: background)]))
    assert_equal("image/jpeg", Xlsxrb.load(StringIO.new(file)).sheet(0).background_image.content_type)
  end

  test "an attribute that is not written raises when with changes it" do
    pivot = Xlsxrb::Elements::PivotTable.new(name: "P", destination: "A3")
    assert_equal("unknown keyword: :cache_id for Xlsxrb::Elements::PivotTable; did you mean :cache?", rejection { pivot.with(cache_id: 2) })
    assert_equal("Q", pivot.with(name: "Q").name)
  end

  test "the first cell of a view and the synchronized range are read as other references are" do
    forms = lambda do |view, properties|
      build = lambda do |w|
        w.sheet("S") do |s|
          s.sheet_view(top_left_cell: view)
          s.sheet_properties(sync_ref: properties)
          s.row([1])
        end
      end
      files = [Xlsxrb.write(Xlsxrb.build(&build)), Xlsxrb.write(&build)]
      files.map { |file| read_part(file, "xl/worksheets/sheet1.xml").then { |xml| [xml[/topLeftCell="([^"]*)"/, 1], xml[/syncRef="([^"]*)"/, 1]] } }.uniq
    end
    assert_equal([%w[B2 A1:C3]], forms.call("$b$2", "$A$1:c3"))
    assert_equal([%w[B2 D4]], forms.call(:B2, :d4))
    assert_equal([[nil, nil]], forms.call("", ""))
    %w[A0 XFE1 zz].each do |ref|
      assert_rejected("sheet_view top_left_cell: \"#{ref}\" is no cell of a sheet") { |s, _w| s.sheet_view(top_left_cell: ref) }
      assert_rejected("sheet_properties sync_ref: \"#{ref}\" is no cell or range of a sheet") { |s, _w| s.sheet_properties(sync_ref: ref) }
    end

    workbook = Xlsxrb.build { |w| w.sheet("S") { |s| s.row([1]) } }
    changed = ->(ref) { workbook.with(sheets: [workbook.sheet(0).with(sheet_properties: { sync_ref: ref })]).errors }
    assert_equal([1, 0], [changed.call("A0").size, changed.call("A1:B2").size])
  end

  # Excel fits a row to its cells again only where the file does not say that its height was set.
  test "a height or a width that was not set stays so in a workbook that is read and written" do
    file = Xlsxrb.write(Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.column("A", width: 20)
        s.row([1], height: 30)
        s.row([2], height: 40)
      end
    end)
    unset = rewrite_entry(file, "xl/worksheets/sheet1.xml") { |xml| xml.sub(' customWidth="1"', "").sub('ht="30.0" customHeight="1"', 'ht="30.0"') }
    workbook = Xlsxrb.load(StringIO.new(unset))
    sizes = lambda do |changed|
      xml = read_part(Xlsxrb.write(changed), "xl/worksheets/sheet1.xml")
      xml.scan(/<(?:row|col) [^>]*>/).map { |tag| [tag[/(?:ht|width)="([^"]*)"/, 1], tag.include?(" custom")] }
    end
    assert_equal([["20.0", false], ["30.0", false], ["40.0", true]], sizes.call(workbook))

    sheet = workbook.sheet(0)
    first, second = sheet.rows.to_a
    changed = sheet.with(columns: [sheet.columns[0].with(width: 25.0)], rows: [first.with(height: 35.0), second.with(custom_height: false)])
    assert_equal([["25.0", true], ["35.0", true], ["40.0", false]], sizes.call(workbook.with(sheets: [changed])))
    assert_equal([false, false], [first.with(height: nil), sheet.columns[0].with(width: nil)].map { |part| part.to_h.values_at(:custom_height, :custom_width).any? })
  end

  test "custom_height: and custom_width: say whether a given height or width is kept" do
    build = lambda do |w|
      w.sheet("S") do |s|
        s.column("A", width: 20)
        s.column("B", width: 20, custom_width: false)
        s.column("C", width: 20)
        s.column("C", custom_width: false)
        s.column("D", width: 20, custom_width: false)
        s.column("D", width: 21)
        s.column("E", width: 20)
        s.column("E", hidden: true)
        s.row([1], height: 30)
        s.row([2], height: 30, custom_height: false)
        s.row([3], custom_height: true)
        s.row([4], hidden: true)
      end
    end
    [Xlsxrb.write(Xlsxrb.build(&build)), Xlsxrb.write(&build)].each do |file|
      xml = read_part(file, "xl/worksheets/sheet1.xml")
      assert_equal([true, false, false, true, true], xml.scan(/<col [^>]*>/).map { |tag| tag.include?('customWidth="1"') })
      assert_equal([true, false, true, false], xml.scan(/<row [^>]*>/).map { |tag| tag.include?('customHeight="1"') })
    end
    kept = ->(**given) { [Xlsxrb::Elements::Row.new(index: 0, **given.transform_keys(size: :height, custom: :custom_height)).custom_height?, Xlsxrb::Elements::Column.new(index: 0, **given.transform_keys(size: :width, custom: :custom_width)).custom_width?] }
    { {} => false, { size: 20 } => true, { size: 20, custom: false } => false, { size: 20, custom: nil } => true, { custom: true } => true }.each { |given, set| assert_equal([set, set], kept.call(**given), given.inspect) }
  end

  # A loaded chart holds its parts under the names of the 0.3 series, some of them twice.
  test "a changed part of a loaded chart is written under each name that gives it" do
    line = { color: "FF0000", width: 1 }
    axis = { number_format: "0", tick_label_position: :low, line: line }
    workbook = Xlsxrb.load(StringIO.new(Xlsxrb.write(Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.row([1])
        s.chart(
          type: :line, value_axis: { **axis, display_units: :thousands }, category_axis: { **axis, label_offset: 50 },
          series: [{
            values: "S!$A$1:$A$2", line: line, marker: { symbol: :circle, size: 5 }, trendlines: { type: :linear, line: line },
            error_bars: { value_type: :percentage, value: 5, line: line }, data_labels: { show_value: true, number_format: "0" },
            data_points: [{ index: 0, fill: { color: "00FF00" } }]
          }]
        )
      end
    end)))
    sheet = workbook.sheet(0)
    chart = sheet.charts[0]
    series = chart.series[0]
    write = ->(changed) { read_part(Xlsxrb.write(workbook.with(sheets: [sheet.with(charts: [changed])])), "xl/charts/chart1.xml") }
    change = lambda do |part, **changes|
      held = series.public_send(part)
      chart.with(series: [series.with(part => held.is_a?(Array) ? held.map { |item| item.with(**changes) } : held.with(**changes))])
    end
    blue = { color: "0000FF" }
    blue_line = '<a:ln><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln>'
    {
      chart.with(value_axis: chart.value_axis.with(number_format: "0.0")) => '<c:numFmt formatCode="0.0" sourceLinked="0"/>',
      chart.with(value_axis: { number_format: "0.0" }) => '<c:numFmt formatCode="0.0" sourceLinked="0"/>',
      chart.with(value_axis: { number_format: { format_code: "0.0" } }) => '<c:numFmt formatCode="0.0"',
      chart.with(value_axis: chart.value_axis.with(display_units: :millions)) => '<c:builtInUnit val="millions"/>',
      chart.with(category_axis: chart.category_axis.with(label_offset: 60)) => '<c:lblOffset val="60"/>',
      chart.with(category_axis: chart.category_axis.with(tick_label_position: :high)) => '<c:tickLblPos val="high"/>',
      chart.with(series: [series.with(line: blue)]) => blue_line,
      chart.with(series: series.with(marker: { symbol: :square })) => '<c:marker><c:symbol val="square"/></c:marker>',
      chart.with(series: [series.with(trendlines: { type: :logarithmic })]) => '<c:trendline><c:trendlineType val="log"/></c:trendline>',
      chart.with(series: [series.with(trendlines: [{ type: :logarithmic }])]) => '<c:trendline><c:trendlineType val="log"/></c:trendline>',
      chart.with(series: [series.with(error_bars: { value_type: :percentage, value: 7 })]) => '<c:val val="7"/></c:errBars>',
      chart.with(series: [series.with(error_bars: [{ value_type: :percentage, value: 7 }])]) => '<c:val val="7"/></c:errBars>',
      change.call(:trendlines, line: blue) => blue_line,
      change.call(:error_bars, value: 8) => '<c:val val="8"/>',
      change.call(:error_bars, line: blue) => blue_line,
      change.call(:data_labels, show_value: false) => '<c:showVal val="0"/>',
      change.call(:data_labels, number_format: "0.0") => '<c:numFmt formatCode="0.0"',
      change.call(:data_points, index: 1) => '<c:dPt><c:idx val="1"/>',
      change.call(:data_points, fill: blue) => '<a:srgbClr val="0000FF"/>'
    }.each { |changed, xml| assert_include(write.call(changed), xml) }
    {
      "<c:trendline>" => %i[trendlines], "<c:errBars>" => %i[error_bars], "<c:dLbls>" => %i[data_labels]
    }.each do |tag, keys|
      assert_include(write.call(chart), tag)
      keys.each { |key| assert_not_include(write.call(chart.with(series: [series.with(key => nil)])), tag, key) }
    end
    assert_not_include(write.call(chart.with(series: [series.with(data_labels: nil)])), "<c:dLbls>")
    assert_include(write.call(chart.with(data_labels: { show_percent: true })), '<c:dLbls><c:showPercent val="1"/></c:dLbls>')
    assert_equal("unknown keyword: :line_color for Xlsxrb::Elements::ChartSeries; use line: { color: }", rejection { series.with(line: blue, line_color: "00FF00") })
  end

  test "data_labels: false of a series leaves out the labels of the chart" do
    build = lambda do |w|
      w.sheet("S") do |s|
        s.row([1, 2])
        s.chart(type: :column, data_labels: { show_value: true }, series: [{ values: "S!$A$1" }, { values: "S!$B$1", data_labels: false }])
      end
    end
    [Xlsxrb.write(Xlsxrb.build(&build)), Xlsxrb.write(&build)].each do |file|
      assert_equal([true, false], read_part(file, "xl/charts/chart1.xml").scan(%r{<c:ser>.*?</c:ser>}m).map { |xml| xml.include?("<c:dLbls>") })
    end
  end

  test "a new color scale, data bar, or icon set of a rule is read as conditional_format reads it" do
    workbook = Xlsxrb.load(StringIO.new(Xlsxrb.write(Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.row([1])
        s.conditional_format("A1:A5", type: :color_scale, color_scale: { colors: %w[FF0000 00FF00] })
        s.conditional_format("A1:A5", type: :data_bar)
        s.conditional_format("A1:A5", type: :icon_set)
      end
    end)))
    sheet = workbook.sheet(0)
    scale, bar, icons = sheet.conditional_formats
    write = lambda do |rule|
      xml = read_part(Xlsxrb.write(workbook.with(sheets: [sheet.with(conditional_formats: [rule])])), "xl/worksheets/sheet1.xml")
      [xml.scan(/<cfvo type="(\w+)"(?: val="(\d+)")?/).map(&:compact).map { |cfvo| cfvo.join(" ") }, xml.scan(/<color rgb="FF(\w+)"/).flatten, xml[/iconSet="(\w+)"/, 1]]
    end
    three = %w[F8696B FFFFFF 63BE7B]
    four = ["percent 0", "percent 25", "percent 50", "percent 75"]
    {
      scale.with(color_scale: scale.color_scale) => [%w[min max], %w[FF0000 00FF00], nil],
      scale.with(color_scale: { colors: three }) => [["min", "percent 50", "max"], three, nil],
      scale.with(color_scale: scale.color_scale.with(colors: three)) => [["min", "percent 50", "max"], three, nil],
      scale.with(color_scale: scale.color_scale.with(thresholds: [{ type: :number, value: 1 }, { type: :max }])) => [["num 1", "max"], %w[FF0000 00FF00], nil],
      scale.with(color_scale: { thresholds: [{ type: :number, value: 1 }, { type: :max }], colors: %w[FF0000 00FF00] }) => [["num 1", "max"], %w[FF0000 00FF00], nil],
      bar.with(data_bar: { color: "FF0000" }) => [%w[min max], %w[FF0000], nil],
      icons.with(icon_set: { icon_style: :four_arrows }) => [four, [], "4Arrows"],
      icons.with(icon_set: icons.icon_set.with(icon_style: :four_arrows)) => [four, [], "4Arrows"],
      icons.with(icon_set: icons.icon_set.with(reverse: true)) => [["percent 0", "percent 33", "percent 67"], [], "3Arrows"],
      Xlsxrb::Elements::ConditionalFormat.new(sqref: "A1", type: :icon_set, icon_set: { icon_style: :four_arrows }) => [four, [], "4Arrows"]
    }.each { |rule, expected| assert_equal(expected, write.call(rule)) }
    {
      { color_scale: { thresholds: [{ type: :number, valu: 1 }, { type: :max }], colors: %w[FF0000 00FF00] } } => /\Akeyword :valu for color_scale thresholds is not written to the file\z/,
      { color_scale: { thresholds: [{ type: :min }, { type: :percent, value: 9 }], colors: three } } => /gives 3 in colors: and 2 in thresholds:/,
      { data_bar: true } => /Invalid data_bar: true/,
      { icon_set: "3Flags" } => /Invalid icon_set: "3Flags"/,
      { icon_set: { icon_style: :nine } } => /nine/
    }.each { |changes, message| assert_match(message, rejection { scale.with(**changes) }) }
  end

  test "a style option that is nil, false, or empty sets nothing" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    options_of = ->(style) { %i[font fill border alignment protection].map { |group| style.public_send(group).to_h } }
    plain = options_of.call(Xlsxrb::StyleBuilder.new)
    applied = ->(**options) { options_of.call(Xlsxrb::StyleBuilder.new.tap { |style| style.__send__(:apply_options_internal!, **options) }) }
    [nil, false, {}, { pattern_type: nil }, { foreground_color: nil }].each do |value|
      assert_equal(plain, applied.call(fill: value), value.inspect)
      assert_equal(plain, applied.call(fill_pattern: value), value.inspect)
    end
    solid = applied.call(fill: { foreground_color: "FF0000" })
    assert_equal(solid, applied.call(fill_pattern: { foreground_color: "FF0000" }))
    assert_not_equal(plain, solid)

    %i[font fill border alignment protection border_all border_left border_top border_diagonal].each do |name|
      [nil, false].each do |value|
        style = Xlsxrb::StyleBuilder.new
        style.public_send(:"#{name}=", value)
        assert_equal(plain, options_of.call(style), "#{name} = #{value.inspect}")
      end
    end
    sides = Xlsxrb::StyleBuilder.new
    sides.border_all = :thin
    sides.border_top = false
    assert_equal(%i[left right bottom], sides.border.to_h.keys)
    sides.border_all = false
    assert_equal({}, sides.border.to_h)
    assert_raise_message(/\AInvalid font: 1 /) { Xlsxrb::StyleBuilder.new.font = 1 }

    [nil, false, {}].each do |value|
      results = built_and_streamed("xl/styles.xml") { |s| s.conditional_format("A1", formulas: ["A1>0"], font: value, fill: value) }
      results.each { |result| assert_not_include(result.first, "<dxf>") }
    end
  end

  test "category_ref_type of a series raises for a value that is not written" do
    series = { categories: "S!$A$1:$B$1", values: "S!$A$2:$B$2" }
    { nil => "strRef", :number => "numRef" }.each do |type, tag|
      results = built_and_streamed("xl/charts/chart1.xml") { |s| s.chart(type: :line, series: [{ **series, category_ref_type: type }]) }
      results.each do |xml, warnings|
        assert_include(xml, "<c:cat><c:#{tag}>")
        assert_equal([], warnings, type.inspect)
      end
    end
    assert_rejected("chart series category_ref_type: takes :number, or nil for texts, got :numbers") { |s, _w| s.chart(type: :line, series: [{ **series, category_ref_type: :numbers }]) }
    book = Xlsxrb.build { |w| w.sheet("S") { |s| s.chart(type: :line, series: [{ **series, category_ref_type: :number }]) } }
    assert_equal([:number] * 2, [book, Xlsxrb.load(StringIO.new(Xlsxrb.write(book)))].map { |made| made.sheet(0).charts[0].series[0].category_ref_type })
  end

  test "a page setup given to Worksheet#with sets the scaling that Excel uses" do
    page_setup = Xlsxrb::Elements::PageSetup
    scaled = Xlsxrb.build { |w| w.sheet("S") { |s| s.page_setup(scale: 50) } }
    fitted = Xlsxrb.build { |w| w.sheet("S") { |s| s.page_setup(fit_to_width: 1) } }
    [scaled, fitted].flat_map { |book| [book, Xlsxrb.load(StringIO.new(Xlsxrb.write(book)))] }.each do |book|
      sheet = book.sheet(0)
      before = sheet.fit_to_page?
      after = ->(**changes) { sheet.with(**changes).fit_to_page? }
      assert_true(after.call(page_setup: sheet.page_setup.with(fit_to_width: 2)))
      assert_true(after.call(page_setup: sheet.page_setup.with(fit_to_height: 0)))
      assert_true(after.call(page_setup: { scale: 80, fit_to_height: 3 }))
      assert_false(after.call(page_setup: sheet.page_setup.with(scale: 70)))
      assert_equal(before, after.call(page_setup: sheet.page_setup.with(orientation: :landscape)))
      assert_equal(before, after.call(page_setup: nil))
      assert_equal(before, after.call(page_setup: page_setup.new(scale: 70, fit_to_width: 3), sheet_properties: sheet.sheet_properties))
      assert_same(sheet.sheet_properties, sheet.with(page_setup: sheet.page_setup).sheet_properties)
    end
    bare = Xlsxrb::Elements::Worksheet.new(name: "S")
    assert_true(bare.with(page_setup: { fit_to_width: 1 }).fit_to_page?)
    assert_false(bare.with(page_setup: { scale: 50 }).fit_to_page?)
    assert_equal("FF0000", scaled.sheet(0).with(sheet_properties: { tab_color: "FF0000" }).with(page_setup: { fit_to_width: 1 }).sheet_properties.tab_color.rgb[-6..])
  end

  CUSTOM_GEOMETRY = '<a:custGeom><a:avLst><a:gd name="adj" fmla="val 50"/></a:avLst><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>' \
                    '<a:pathLst><a:path w="100" h="100"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="100" y="50"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>'
  private_constant :CUSTOM_GEOMETRY

  test "the outline of a freeform shape is kept" do
    drawing = "xl/drawings/drawing1.xml"
    built = Xlsxrb.write(Xlsxrb.build { |w| w.sheet("S") { |s| s.shape(text: "x", fill: { color: "FF0000" }) } })
    book = Xlsxrb.load(StringIO.new(rewrite_entry(built, drawing) { |xml| xml.sub(%r{<a:prstGeom.*?</a:prstGeom>}m, CUSTOM_GEOMETRY) }))
    shape = book.sheet(0).shapes.first
    assert_nil(shape.preset)
    assert_equal([], book.errors)
    assert_true(Ractor.shareable?(book))
    written = ->(new_shape) { read_part(Xlsxrb.write(without_kept_parts(book.with(sheets: [book.sheet(0).with(shapes: [new_shape])]))), drawing) }
    assert_include(written.call(shape), "<xdr:spPr>#{CUSTOM_GEOMETRY}<a:solidFill>")
    assert_include(written.call(shape.with(text: "y")), CUSTOM_GEOMETRY)
    changed = written.call(shape.with(preset: :ellipse))
    assert_equal([true, false], ['<a:prstGeom prst="ellipse">', "custGeom"].map { |text| changed.include?(text) })
    assert_include(written.call(shape.with(custom_geometry: nil)), '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>')

    options = shape.to_h
    assert_equal({ color: { rgb: "FF0000", transforms: [] } }, options[:fill])
    outputs = built_and_streamed(drawing) { |s| s.shape(**options) }
    outputs.each { |xml, warnings| assert_equal([true, []], [xml.include?(CUSTOM_GEOMETRY), warnings]) }
    assert_rejected("keyword :custom_geometry for shape with preset: is not written to the file") { |s, _w| s.shape(**options, preset: :ellipse) }
  end

  test "a workbook is written from the position of the output on" do
    book = Xlsxrb.build { |w| w.sheet("S") { |s| s.row(["hello"]) } }
    forms = [->(io, **options) { Xlsxrb.write(io, book, **options) }, ->(io, **options) { Xlsxrb.write(io, **options) { |w| w.sheet("S") { |s| s.row(["hello"]) } } }]
    values = ->(bytes, **options) { Xlsxrb.load(StringIO.new(bytes), **options).sheet(0).rows.map(&:values) }
    forms.each do |write|
      [{}, { password: "pw" }].each do |options|
        ["w+", "a+"].each do |mode|
          Tempfile.create("written") do |tempfile|
            File.binwrite(tempfile.path, mode == "a+" ? "HEAD" : "")
            File.open(tempfile.path, "#{mode}b") do |io|
              io.write("HEAD") if mode == "w+"
              size = write.call(io, **options)
              io.write("TAIL")
              io.flush
              bytes = File.binread(tempfile.path)
              assert_equal(["HEAD", "TAIL", size + 8], [bytes[0, 4], bytes[-4..], bytes.bytesize], mode)
              assert_equal([["hello"]], values.call(bytes[4..-5], **options), mode)
            end
          end
          io = StringIO.new(+"HEAD", mode)
          io.write("HEAD") if mode == "w+"
          write.call(io, **options)
          assert_equal(["HEAD", [["hello"]]], [io.string.byteslice(0, 4), values.call(io.string.byteslice(4..), **options)], "StringIO #{mode}")
        end
      end
    end
    # A file opened with "a" is empty here, so its first position is 0 as in one opened with "w".
    Tempfile.create("written") do |tempfile|
      File.open(tempfile.path, "ab") { |io| forms[1].call(io) }
      assert_equal([["hello"]], values.call(File.binread(tempfile.path)))
      tempfile.binmode
      forms[1].call(tempfile)
      tempfile.flush
      assert_equal([["hello"]], values.call(File.binread(tempfile.path)))
    end
  end

  test "a style index that is not in the styles of the workbook raises" do
    given = { "of a cell" => ->(s) { s.row([1], cell_styles: [5]) }, "of all cells" => ->(s) { s.row([1], cell_styles: 5) },
              "in a Hash" => ->(s) { s.row([1], cell_styles: { "A" => 5 }) }, "of a row" => ->(s) { s.row([1], row_style: 5) },
              "of a column" => ->(s) { s.column(0, column_style: 5) } }
    given.each do |name, settings|
      write = ->(w) { w.sheet("S", &settings) }
      { "built" => ->(**options) { Xlsxrb.build(**options, &write) }, "streamed" => ->(**options) { Xlsxrb.write(**options, &write) } }.each do |form, call|
        assert_equal("The style index 5 is not in the styles of the workbook, 0..0. Excel does not open a file with it", rejection { call.call }, "#{name}, #{form}")
        assert_nil(rejection { call.call(strict_excel_mode: false) }, "#{name}, #{form}")
      end
    end
    # The default format and the formats that the workbook defines are there.
    known = ->(w) { w.sheet("S") { |s| s.row([1, 2, 3], cell_styles: [{ bold: true }, 1, 0], row_style: 1) } }
    assert_equal([nil, nil], [rejection { Xlsxrb.build(&known) }, rejection { Xlsxrb.write(&known) }])
  end

  test "the data of a chart and of a sparkline without a sheet is on the sheet that shows it" do
    series = { categories: "A2:A3", values: "=$B$2:$B$3", name: "B1" }
    given = { "A1:B1" => "'My S'!A1:B1", :B2 => "'My S'!B2", "B:B" => "'My S'!B:B", "$2:$2" => "'My S'!$2:$2", "Other!A1:B1" => "Other!A1:B1", "sales" => "sales" }
    write = lambda do |w|
      w.sheet("My S") do |s|
        [%w[a b], ["x", 1], ["y", 2]].each { |row| s.row(row) }
        s.chart(type: :column, series: [series])
        s.chart(:bubble) { |chart| chart.series(categories: "A2:A3", values: "B2:B3", bubble_sizes: "Other!C1:C2") }
        s.sparkline_group(sparklines: [Xlsxrb::Elements::Sparkline.new(formula: "A3:B3", sqref: "D9"), *given.keys.map.with_index { |cells, row| { sqref: "D#{row + 1}", formula: cells } }])
      end
      w.sheet("Other")
    end
    write_streamed = ->(w) { w.sheet("My S") { |s| s.chart(type: :column, series: [series]) || s.sparkline_group(sparklines: [{ sqref: "D1", formula: "A1:B1" }]) } }
    streamed = nil
    built = Xlsxrb.build(&write)
    assert_empty(capture_warnings { streamed = Xlsxrb.write(&write_streamed) })
    [built, Xlsxrb.load(StringIO.new(Xlsxrb.write(built)))].each do |book|
      sheet = book.sheet(0)
      first, second = sheet.charts.map { |chart| chart.series.first.to_h }
      assert_equal(["'My S'!A2:A3", "'My S'!$B$2:$B$3", "B1"], first.values_at(:categories, :values, :name))
      assert_equal("'My S'!B2:B3", second[:values])
      assert_include(second.values, "Other!C1:C2")
      assert_equal(["'My S'!A3:B3", *given.values], sheet.sparkline_groups.first.sparklines.map(&:formula))
    end
    sheet = Xlsxrb.load(StringIO.new(streamed)).sheet(0)
    assert_equal(["'My S'!A2:A3", "'My S'!A1:B1"], [sheet.charts.first.series.first.to_h[:categories], sheet.sparkline_groups.first.sparklines.first.formula])
  end

  test "names of tables, their columns, and pivot fields are taken in other encodings" do
    sales, kind = %w[売上 種別].map { |text| text.encode(Encoding::Shift_JIS) }
    write = lambda do |w|
      w.sheet("S") do |s|
        [[kind, "売上"], ["a", 1], ["b", 2]].each { |row| s.row(row) }
        s.table("A1:B3", columns: [kind, { name: sales, totals_row_function: :sum }], name: sales)
        s.pivot_table("A1:B3", row_fields: [kind], data_fields: [sales], destination: "E1")
        s.pivot_table("A1:B3", row_fields: ["種別"], data_fields: [{ field: sales }], field_names: [kind, sales], destination: "H1")
        s.data_validation("C1", list: ["é", sales])
      end
    end
    [Xlsxrb.write(Xlsxrb.build(&write)), Xlsxrb.write(&write)].each do |file|
      sheet = Xlsxrb.load(StringIO.new(file)).sheet(0)
      assert_equal(["売上", %w[種別 売上]], [sheet.tables.first.name, sheet.tables.first.columns.map(&:name)])
      assert_equal([[[0], [1]]] * 2, sheet.pivot_tables.map { |pivot| [pivot.row_fields, pivot.data_fields.map(&:field)] })
      assert_equal('"é,売上"', sheet.data_validations.first.formula1)
    end
  end

  test "a text with bytes that are no characters raises an error that names it" do
    message = 'The text "a\xFFb" has bytes that are no characters in UTF-8'
    assert_raise(ArgumentError.new(message)) { Xlsxrb.formula("a\xFFb") }
    given = { comment: ->(s) { s.comment("A1", "a\xFFb") }, title: ->(s) { s.chart(:line, title: "a\xFFb", series: [{ values: "A1:A2" }]) },
              formula: ->(s) { s.row([Xlsxrb.formula("A2", cached_value: "a\xFFb")]) }, rich_text: ->(s) { s.row([Xlsxrb.rich_text("a\xFFb")]) } }
    given.each do |name, settings|
      write = ->(w) { w.sheet("S", &settings) }
      [-> { Xlsxrb.write(Xlsxrb.build(&write)) }, -> { Xlsxrb.write(&write) }].each { |call| assert_raise(ArgumentError.new(message), name.to_s, &call) }
    end
  end

  test "two keys for one column of a row raise" do
    { "row has two keys for column A; give each column once" => [{ "A" => 1, 0 => 2 }], "row has two keys for column B; give each column once" => [{ "b" => :x, B: nil }],
      "cell_styles has two keys for column B; give each column once" => [[1, 2], { cell_styles: { "B" => { bold: true }, 1 => { italic: true } } }] }.each do |message, (row, options)|
      assert_rejected(message) { |s, _w| s.row(row, **options.to_h) }
    end
    # Nothing is lost where the first value is nil, or where a column of a range gets a style of its own.
    write = ->(w) { w.sheet("S") { |s| s.row({ "A" => nil, 0 => 2 }, cell_styles: { 0..3 => { bold: true }, 1 => { italic: true }, "C" => nil, 2 => { bold: true } }) } }
    [Xlsxrb.build(&write), Xlsxrb.load(StringIO.new(Xlsxrb.write(&write)))].each { |workbook| assert_equal(2, workbook[0]["A1"].value) }
  end

  test "a column given as digits raises" do
    given = [->(s) { s.row({ "1" => 5 }) }, ->(s) { s.column("1", width: 5) }, ->(s) { s.group_columns("1") }, ->(s) { s.column_break("1") }, ->(s) { s.freeze_pane(column: "1") }]
    given.each { |call| assert_rejected('Invalid column letter: "1"; pass an Integer for a column index') { |s, _w| call.call(s) } }
    assert_rejected("Invalid column letter: #{:"1".inspect}; pass an Integer for a column index") { |s, _w| s.row([1, 2], cell_styles: { "1": { bold: true } }) }
  end

  test "a quote in an item of a list of a data validation is doubled" do
    write = ->(w) { w.sheet("S") { |s| s.data_validation("A1", list: ['5" pipe', 'a"b"']) } }
    [Xlsxrb.write(Xlsxrb.build(&write)), Xlsxrb.write(&write)].each do |file|
      assert_equal(['"5"" pipe,a""b"""'], Xlsxrb.load(StringIO.new(file)).sheet(0).data_validations.map(&:formula1))
    end
  end

  test "errors names what is in the list of sheets and is no sheet" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    book = Xlsxrb.build { |w| w.sheet("S") { |s| s.row([1]) } }
    changed = book.with(sheets: [book.sheet(0), nil, 5, 6])
    assert_equal([nil, 5, 6], changed.sheets.drop(1))
    assert_equal(["sheets must hold Worksheet objects only (got NilClass, Integer)"], changed.errors.map(&:message))
    assert_equal([true, book], [changed.with(sheets: book.sheets).valid?, changed.with(sheets: book.sheets)])
  end

  test "a drawing keeps its system and named colors" do
    built = Xlsxrb.write(Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.row([1])
        s.shape(text: "x", fill: { color: "123456" })
        s.image(MINIMAL_PNG, line: { color: "123456" })
        s.chart(type: :line, series: [{ values: "S!$A$1", line: { color: "123456" } }])
      end
    end)
    { '<a:sysClr val="windowText" lastClr="010203"/>' => "010203", '<a:prstClr val="dkBlue"/>' => "00008B" }.each do |xml, rgb|
      changed = %w[xl/drawings/drawing1.xml xl/charts/chart1.xml].reduce(built) do |bytes, name|
        rewrite_entry(bytes, name) { |part| part.gsub('<a:srgbClr val="123456"/>', xml).tap { |new_part| assert_not_equal(part, new_part) } }
      end
      again = Xlsxrb.write(without_kept_parts(Xlsxrb.load(StringIO.new(changed))))
      parts = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(again), &:read_all)
      assert_equal([2, 1], %w[xl/drawings/drawing1.xml xl/charts/chart1.xml].map { |name| parts[name].scan(%(<a:srgbClr val="#{rgb}"/>)).size })
    end
  end

  test "every object of a drawing has a number of its own" do
    ids = lambda do |book|
      Xlsxrb::Ooxml::ZipReader.open(StringIO.new(Xlsxrb.write(book))) { |zip| zip.read_entry("xl/drawings/drawing1.xml") }.scan(/<xdr:cNvPr id="(\d+)"/).flatten.map(&:to_i)
    end
    built = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.row([1])
        s.image(MINIMAL_PNG)
        s.chart(type: :line, series: [{ values: "S!$A$1" }])
        2.times { |i| s.shape(text: i.to_s) }
      end
    end
    assert_equal([2, 3, 4, 5], ids[built])
    sheet = Xlsxrb.load(StringIO.new(Xlsxrb.write(built))).sheet(0)
    assert_equal([4, 5], sheet.shapes.map(&:id))
    # The shapes keep their numbers, so added images take the free ones.
    image = sheet.images[0]
    assert_equal([2, 3, 6, 7, 4, 5], ids[built.with(sheets: [sheet.with(images: [image, image, image])])])
    twice = [sheet.shapes[0], sheet.shapes[0], Xlsxrb::Elements::Shape.new(text: "new"), sheet.shapes[1]]
    assert_equal([2, 3, 4, 6, 7, 5], ids[built.with(sheets: [sheet.with(shapes: twice)])])
  end

  test "a workbook is loaded without the optional and the wrong values of its parts" do
    built = Xlsxrb.write(Xlsxrb.build do |w|
      w.sheet("S", tab_color: "FF0000") do |s|
        s.row(["a"])
        s.threaded_comment("A1", "text", author: "x")
        s.image(MINIMAL_PNG)
      end
    end)
    change = ->(name, pattern, text) { Xlsxrb.load(StringIO.new(rewrite_entry(built, name) { |xml| xml.sub(pattern, text).tap { |new_xml| assert_not_equal(xml, new_xml) } })) }

    # The time of a comment is optional in the file format.
    comment = change["xl/threadedComments/threadedComment1.xml", / dT="[^"]*"/, ""].sheet(0).threaded_comments.first
    assert_equal(["text", "x", nil], [comment.text, comment.author, comment.created])
    assert_equal("text", change["xl/threadedComments/threadedComment1.xml", / personId="[^"]*"/, ""].sheet(0).threaded_comments.first.text)
    ["", "zzz", "-1", "FF00"].each do |rgb|
      assert_nil(change["xl/worksheets/sheet1.xml", /(<tabColor rgb=)"[^"]*"/, "\\1\"#{rgb}\""].sheet(0).sheet_properties&.tab_color)
    end
    # A relationship without a target names no part.
    book = change["xl/worksheets/_rels/sheet1.xml.rels", %r{ Target="../drawings/drawing1.xml"}, ""]
    assert_equal([[["a"]], []], [book.sheet(0).to_a.map { |row| row.cells.map(&:value) }, book.images])
  end

  test "an image that moves and sizes with its cells is kept as one" do
    drawing = "xl/drawings/drawing1.xml"
    built = Xlsxrb.write(Xlsxrb.build { |w| w.sheet("S") { |s| s.image(MINIMAL_PNG) } })
    { '<xdr:twoCellAnchor editAs="oneCell">' => :one_cell, "<xdr:twoCellAnchor>" => :two_cell, '<xdr:twoCellAnchor editAs="absolute">' => :absolute }.each do |anchor, edit_as|
      book = Xlsxrb.load(StringIO.new(rewrite_entry(built, drawing) { |xml| xml.sub('<xdr:twoCellAnchor editAs="oneCell">', anchor) }))
      assert_equal(edit_as, book.images[0].edit_as)
      again = Xlsxrb.load(StringIO.new(Xlsxrb.write(without_kept_parts(book))))
      assert_equal(edit_as, again.images[0].edit_as)
    end
    one_cell = Xlsxrb.write(Xlsxrb.build { |w| w.sheet("S") { |s| s.image(MINIMAL_PNG, width_emu: 9525, height_emu: 9525) } })
    assert_nil(Xlsxrb.load(StringIO.new(one_cell)).images[0].edit_as)
  end

  test "a picture that is linked to its file is kept with and without its data" do
    drawing = "xl/drawings/drawing1.xml"
    rels = "xl/drawings/_rels/drawing1.xml.rels"
    built = Xlsxrb.write(Xlsxrb.build { |w| w.sheet("S") { |s| 2.times { |n| s.image(MINIMAL_PNG, from_column: n) } } })
    linked = rewrite_entry(built, rels) { |xml| xml.sub("</Relationships>", '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="file:///pictures/a.png" TargetMode="External"/></Relationships>') }
    load = ->(source) { Xlsxrb.load(StringIO.new(rewrite_entry(linked, drawing) { |xml| xml.sub('<a:blip r:embed="rId1"/>', source) })) }
    link = 'Target="file:///pictures/a.png" TargetMode="External"'
    parts = ->(book) { (bytes = Xlsxrb.write(without_kept_parts(book))) && [drawing, rels].map { |name| read_part(bytes, name) } }
    blips = ->(xml) { [xml.scan(/<a:blip[^>]*>/), xml.scan(/<xdr:cNvPr id="(\d+)"/).flatten] }

    book = load.call('<a:blip r:link="rId9"/>')
    assert_equal([[], nil, 0], [book.errors, book.images[0].data, book.images[0].bytesize])
    xml, relations = parts.call(book)
    assert_equal([['<a:blip r:link="rId1"/>', '<a:blip r:embed="rId2"/>'], %w[2 3]], blips.call(xml))
    assert_match(%r{Id="rId1"[^>]* #{Regexp.escape(link)}/><Relationship Id="rId2"[^>]* Target="../media/image1.png"/>}, relations)

    book = load.call('<a:blip r:embed="rId1" r:link="rId9"/>')
    xml, relations = parts.call(book)
    assert_equal([['<a:blip r:embed="rId1" r:link="rId2"/>', '<a:blip r:embed="rId3"/>'], %w[2 3]], blips.call(xml))
    assert_include(relations, link)
    # New data is no copy of the file that the link names.
    changed = ->(**changes) { parts.call(book.with(sheets: [book.sheet(0).with(images: [book.images[0].with(**changes)])])).last.include?(link) }
    assert_equal([true, true, false], [changed.call(name: "x"), changed.call(data: MINIMAL_PNG), changed.call(data: "GIF89a")])

    # A picture without a source is an empty frame in Excel, and stays one.
    book = load.call("<a:blip/>")
    assert_equal(["an image has no data"], book.errors.map(&:message))
    assert_equal([["<a:blip/>", '<a:blip r:embed="rId1"/>'], %w[2 3]], blips.call(parts.call(book).first))
  end

  # Returns a workbook of the sheets Ch, A, B, and C, the first of which is a chart sheet unless +kind+ is another.
  def workbook_with_chart_sheet(workbook_view, names, kind: "chartsheet")
    bytes = Xlsxrb.write(Xlsxrb.build { |w| %w[Ch A B C].each { |name| w.sheet(name) { |s| s.row([name]) } } })
    bytes = rewrite_entry(bytes, "xl/_rels/workbook.xml.rels") { |xml| xml.sub(%r{relationships/worksheet"( Target="worksheets/sheet1.xml")}, "relationships/#{kind}\"\\1") }
    rewrite_entry(bytes, "xl/workbook.xml") do |xml|
      xml.sub("<sheets>", "<bookViews><workbookView #{workbook_view}/></bookViews><sheets>").sub("</sheets>", "</sheets><definedNames>#{names}</definedNames>")
    end
  end

  test "chart sheets do not move the names, the print areas, and the active sheet of the worksheets" do
    names = '<definedName name="_xlnm.Print_Area" localSheetId="2">B!$A$1:$B$2</definedName><definedName name="_xlnm.Print_Titles" localSheetId="1">A!$1:$1</definedName>' \
            '<definedName name="cells" localSheetId="0">A!$A$9</definedName><definedName name="cells" localSheetId="3">C!$A$1</definedName><definedName name="all">A!$A$2</definedName>'
    bytes = workbook_with_chart_sheet('activeTab="2" firstSheet="1"', names)
    loaded = Xlsxrb.load(StringIO.new(bytes))
    [loaded, Xlsxrb.load(StringIO.new(Xlsxrb.write(loaded)))].each do |book|
      assert_equal([%w[A B C], 1, "B", 0, []], [book.sheet_names, book.active_sheet_index, book.active_sheet.name, book.workbook_view.first_sheet_index, book.errors])
      assert_equal([nil, "A1:B2", nil], book.sheets.map(&:print_area))
      assert_equal(["1:1", nil, nil], book.sheets.map { |sheet| sheet.print_titles&.rows })
      assert_equal([["_xlnm.Print_Area", 1], ["_xlnm.Print_Titles", 0], ["all", nil], ["cells", 2]], book.defined_names.map { |name| [name.name, name.local_sheet_id] }.sort_by(&:first))
    end
    streamed = []
    Xlsxrb.read(StringIO.new(bytes)) { |sheet| streamed << [sheet.name, sheet.print_area, sheet.print_titles&.rows] }
    assert_equal([["A", nil, "1:1"], ["B", "A1:B2", nil], ["C", nil, nil]], streamed)
    Tempfile.create(["chart_sheet", ".xlsx"]) do |file|
      File.binwrite(file.path, bytes)
      reader = Xlsxrb::Ooxml::Reader.new(file.path)
      assert_equal(["B!$A$1:$B$2", nil, "A!$1:$1"], [reader.print_area(sheet: "B"), reader.print_area(sheet: "C"), reader.print_titles(sheet: 0)])
    end

    # Numbers that no sheet has are left for Workbook#errors when every sheet is a worksheet.
    book = Xlsxrb.load(StringIO.new(workbook_with_chart_sheet('activeTab="0" firstSheet="0"', names)))
    assert_equal([nil, "A", 0], [book.active_sheet_index, book.active_sheet.name, book.workbook_view.first_sheet_index])
    book = Xlsxrb.load(StringIO.new(workbook_with_chart_sheet('activeTab="9" firstSheet="3"', '<definedName name="x" localSheetId="8">A!$A$1</definedName>')))
    assert_equal([nil, 2, []], [book.active_sheet_index, book.workbook_view.first_sheet_index, book.defined_names])
    book = Xlsxrb.load(StringIO.new(workbook_with_chart_sheet('activeTab="9" firstSheet="7"', '<definedName name="x" localSheetId="8">A!$A$1</definedName>', kind: "worksheet")))
    assert_equal([9, 7, 8], [book.active_sheet_index, book.workbook_view.first_sheet_index, book.defined_names.first.local_sheet_id])
    assert_equal(3, book.errors.size)
  end

  test "a workbook whose active sheet is hidden is written with the first visible sheet as the active one" do
    built = Xlsxrb.write(Xlsxrb.build { |w| %w[A B C].each { |name| w.sheet(name) { |s| s.row([1]) } } })
    book = lambda do |hidden, view|
      Xlsxrb.load(StringIO.new(rewrite_entry(built, "xl/workbook.xml") do |xml|
        hidden.reduce(xml.sub("<sheets>", "#{view}<sheets>")) { |text, name| text.sub(%(<sheet name="#{name}"), '\0 state="hidden"') }
      end))
    end
    view = '<bookViews><workbookView activeTab="0"/></bookViews>'
    [[%w[A], view, nil, "B"], [%w[A], "", nil, "B"], [%w[B], view, 0, "A"], [%w[A B], view, nil, "C"]].each do |hidden, xml, index, active|
      loaded = book.call(hidden, xml)
      assert_equal([index, active, []], [loaded.active_sheet_index, loaded.active_sheet.name, loaded.errors])
      again = Xlsxrb.load(StringIO.new(Xlsxrb.write(loaded)))
      assert_equal(active, again.active_sheet.name)
      assert_equal([active], again.sheets.select { |sheet| sheet.sheet_view&.tab_selected? }.map(&:name))
    end
    assert_equal("A", book.call(%w[A B C], view).active_sheet.name)
    assert_nil(Xlsxrb::Elements::Workbook.new(sheets: []).active_sheet)
  end

  test "a shape takes only an outline that was read" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    part = ->(name, attributes = {}, children = []) { { name: name, attributes: attributes, children: children } }
    [5, {}, part["path"], part["custGeom", nil], part["custGeom", {}, nil]].each do |value|
      message = "Invalid shape custom_geometry: #{value.inspect} (expected the one of a shape that was read)"
      assert_raise(ArgumentError.new(message)) { Xlsxrb::Elements::Shape.new(custom_geometry: value) }
      assert_raise(ArgumentError.new(message)) { Xlsxrb.build { |w| w.sheet("S") { |s| s.shape(custom_geometry: value) } } }
    end
    # Names that the file format does not have are not written.
    geometry = part["custGeom", { "x><b" => "1" }, [part["b/><c"], part["rect", { "l" => "\"<", "t" => 1 }], 5]]
    shape = Xlsxrb::Elements::Shape.new(custom_geometry: geometry)
    xml = read_part(Xlsxrb.write(Xlsxrb::Elements::Workbook.new(sheets: [Xlsxrb::Elements::Worksheet.new(name: "S", shapes: [shape])])), "xl/drawings/drawing1.xml")
    assert_include(xml, '<xdr:spPr><a:custGeom><a:rect l="&quot;&lt;"/></a:custGeom></xdr:spPr>')
  end

  test "print titles take the forms in which a spreadsheet shows a range of rows or columns" do
    formulas = lambda do |titles|
      build = lambda do |w|
        w.sheet("My Sheet") do |s|
          s.print_titles(**titles)
          s.row([1])
        end
      end
      built = Xlsxrb.build(&build)
      plain = Xlsxrb.build { |w| w.sheet("My Sheet") { |s| s.row([1]) } }
      changed = plain.with(sheets: [plain.sheet(0).with(print_titles: titles)])
      files = [Xlsxrb.write(built), Xlsxrb.write(&build), Xlsxrb.write(changed)]
      files.map { |file| read_part(file, "xl/workbook.xml")[/<definedName name="_xlnm.Print_Titles"[^>]*>([^<]*)</, 1].gsub("&apos;", "'") }.uniq
    end
    { "$1:$2" => "$1:$2", "3" => "$3:$3", 0..1 => "$1:$2", 4 => "$5:$5" }.each { |rows, run| assert_equal(["'My Sheet'!#{run}"], formulas.call({ rows: rows }), rows.inspect) }
    { "$A:$B" => "$A:$B", "c" => "$C:$C", :D => "$D:$D", 0..1 => "$A:$B" }.each { |columns, run| assert_equal(["'My Sheet'!#{run}"], formulas.call({ columns: columns }), columns.inspect) }
    assert_equal(["'My Sheet'!$A:$A,'My Sheet'!$1:$1"], formulas.call({ rows: "1", columns: "A" }))
  end

  test "print titles that are no range of rows or columns raise, and a workbook with them is not valid" do
    ["1:1x", "0:1", "1:2:3", "zz:zz", "1:1048577", "A1:B2"].each do |rows|
      assert_rejected("print_titles rows: #{rows.inspect} is no range of rows of a sheet, such as \"1:2\"") { |s, _w| s.print_titles(rows: rows) }
    end
    ["A:XFE", "1:2", "A:B:C", "A1:B1"].each do |columns|
      assert_rejected("print_titles columns: #{columns.inspect} is no range of columns of a sheet, such as \"A:B\"") { |s, _w| s.print_titles(columns: columns) }
    end
    [{ rows: "1:1048576" }, { rows: "2:1" }, { columns: "A:XFD" }].each { |titles| assert_equal([], sheet_notes { |s| s.print_titles(**titles) }) }

    workbook = Xlsxrb.build { |w| w.sheet("S") { |s| s.row([1]) } }
    changed = workbook.with(sheets: [workbook.sheet(0).with(print_titles: { rows: "0:1", columns: "A:B" })])
    assert_equal(1, changed.errors.map(&:message).grep(/print_titles rows: "0:1" is no range of rows/).size)
  end

  # Excel shows the theme color of a color that has an RGB value too.
  test "a color given another way takes away the old one" do
    color = Xlsxrb::Elements::Color.new(theme: 4, tint: 0.5)
    {
      { rgb: "FF0000" } => { rgb: "FFFF0000" }, { theme: nil, rgb: "FF0000" } => { rgb: "FFFF0000" }, { rgb: "FF0000", tint: 0.2 } => { rgb: "FFFF0000", tint: 0.2 },
      { indexed: 3 } => { indexed: 3 }, { auto: true } => { auto: true }, { theme: 5 } => { theme: 5, tint: 0.5 }, { tint: 0.1 } => { theme: 4, tint: 0.1 },
      { rgb: "FF0000", theme: 1 } => { rgb: "FFFF0000", theme: 1 }, { auto: false } => { theme: 4, tint: 0.5, auto: false }, { theme: nil } => { tint: 0.5 }, {} => { theme: 4, tint: 0.5 }
    }.each { |changes, expected| assert_equal(expected, color.with(**changes).to_h, changes.inspect) }
  end

  test "a fill has either a pattern or a gradient after a change" do
    gradient = { type: :linear, stops: [{ position: 0.0, color: { rgb: "FFFF0000" } }] }
    faded = Xlsxrb::Elements::Fill.new(gradient: gradient)
    solid = Xlsxrb::Elements::Fill.new(pattern_type: :solid, foreground_color: "00FF00")
    red = { rgb: "FFFF0000" }
    held = ->(fill) { [fill.pattern_type, fill.foreground_color&.to_h, fill.gradient&.to_h] }
    {
      [faded, { pattern_type: :solid, foreground_color: "FF0000" }] => [:solid, red, nil], [faded, { foreground_color: "FF0000" }] => [nil, red, nil],
      [faded, { gradient: nil }] => [nil, nil, nil], [faded, {}] => [nil, nil, gradient], [solid, { gradient: gradient }] => [nil, nil, gradient],
      [solid, { foreground_color: "FF0000" }] => [:solid, red, nil], [solid, { gradient: gradient, pattern_type: :gray125 }] => [:gray125, { rgb: "FF00FF00" }, gradient]
    }.each { |(fill, changes), expected| assert_equal(expected, held.call(fill.with(**changes)), changes.inspect) }
  end

  test "a color alone is a solid fill in the styles of a workbook, and a pattern of a file without a type is none" do
    workbook = Xlsxrb.build do |w|
      w.style(:a, fill_color: "FF0000")
      w.sheet("S") { |s| s.row([1], cell_styles: { 0 => :a }) }
    end
    styles = workbook.styles
    alone = styles.fills.map { |fill| fill.foreground_color ? Xlsxrb::Elements::Fill.new(foreground_color: "00FF00") : fill }
    file = Xlsxrb.write(workbook.with(styles: styles.with(fills: alone)))
    solid = '<patternFill patternType="solid"><fgColor rgb="FF00FF00"/></patternFill>'
    assert_include(read_part(file, "xl/styles.xml"), solid)

    untyped = Xlsxrb.load(StringIO.new(rewrite_entry(file, "xl/styles.xml") { |xml| xml.sub(solid, solid.sub(' patternType="solid"', "")) }))
    assert_equal(%i[none gray125 none], untyped.styles.fills.map(&:pattern_type))
    assert_include(read_part(Xlsxrb.write(untyped), "xl/styles.xml"), solid.sub("solid", "none"))
  end

  test "default_font takes a font that was read, and a new name alone" do
    font = Xlsxrb::Elements::Font.new(name: "Calibri", size: 12, family: 2, charset: 128, scheme: :minor)
    whole = '<font><sz val="12"/><name val="Calibri"/><family val="2"/><charset val="128"/><scheme val="minor"/></font>'
    renamed = '<font><sz val="12"/><name val="Arial"/></font>'
    {
      ->(w) { w.default_font(font) } => whole,
      ->(w) { w.default_font(font, bold: true) } => whole.sub("<font>", "<font><b/>"),
      ->(w) { [w.default_font(font), w.default_font("Calibri")] } => whole,
      ->(w) { [w.default_font(font), w.default_font("Arial")] } => renamed,
      ->(w) { [w.default_font(font), w.default_font(name: "Arial")] } => renamed,
      ->(w) { [w.default_font(font), w.default_font("Arial", scheme: :major)] } => renamed.sub("</font>", '<scheme val="major"/></font>')
    }.each do |call, expected|
      write = lambda do |w|
        call.call(w)
        w.sheet("S")
      end
      files = [Xlsxrb.write(Xlsxrb.build(&write)), Xlsxrb.write(&write)]
      assert_equal([expected] * 2, files.map { |file| read_part(file, "xl/styles.xml")[%r{<font>.*?</font>}] })
    end
    write = ->(w) { [w.default_font("Arial"), w.sheet("S")] }
    files = [Xlsxrb.write(Xlsxrb.build(default_font: font, &write)), Xlsxrb.write(default_font: font, &write)]
    assert_equal([renamed] * 2, files.map { |file| read_part(file, "xl/styles.xml")[%r{<font>.*?</font>}] })
  end

  # Excel shows the font that the theme has for a scheme in place of the name.
  test "a new name of a font takes away what tells of the old one" do
    font = Xlsxrb::Elements::Font.new(name: "Calibri", size: 11, family: 2, charset: 128, scheme: :minor)
    assert_equal({ name: "Arial", size: 11 }, font.with(name: "Arial").to_h)
    assert_equal({ name: "Arial", size: 11, family: 3, scheme: :major }, font.with(name: "Arial", family: 3, scheme: :major).to_h)
    assert_equal([font, font.to_h.merge(size: 12)], [font.with(name: "Calibri"), font.with(size: 12).to_h])

    named = lambda do |&block|
      held = nil
      Xlsxrb.build do |w|
        w.style(:f) do |s|
          s.font = font
          block.call(s)
          held = s.font.to_h
        end
        w.sheet("S")
      end
      held
    end
    assert_equal({ name: "Arial", size: 11 }, named.call { |s| s.font_name = "Arial" })
    assert_equal({ name: "Arial", size: 11, scheme: :major }, named.call { |s| s.font(scheme: :major, name: "Arial") })
    assert_equal(font.to_h, named.call { |s| s.font_name = "Calibri" })
  end

  test "a style takes a gradient in every form of its fill" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    stops = [{ position: 0, color: "FF0000" }, { position: 1, color: "00FF00" }]
    path = { type: :path, left: 0.5, right: 0.5, top: 0.25, bottom: 0.25, stops: stops }
    held = Xlsxrb::Elements::Fill.new(gradient: path)
    xml = '<gradientFill type="path" left="0.5" right="0.5" top="0.25" bottom="0.25">'
    written = lambda do |**options, &block|
      write = lambda do |w|
        w.style(:g, **options, &block)
        w.sheet("S") { |s| s.row([1], cell_styles: { 0 => :g }) }
      end
      [Xlsxrb.write(Xlsxrb.build(&write)), Xlsxrb.write(&write)].map { |file| read_part(file, "xl/styles.xml")[/<gradientFill.*?>/] }
    end
    [
      { fill: { gradient: path } }, { fill: { gradient: held.gradient } }, { fill: held }, { fill_gradient: path }, { fill_gradient: held.gradient }
    ].each { |options| assert_equal([xml, xml], written.call(**options), options.inspect) }
    [
      ->(s) { s.fill = { gradient: path } }, ->(s) { s.fill = held }, ->(s) { s.fill = { gradient: held.gradient } },
      ->(s) { s.fill(gradient: path) }, ->(s) { s.fill(gradient: held.gradient) }, ->(s) { s.fill_gradient(**path) }
    ].each_with_index { |block, index| assert_equal([xml, xml], written.call(&block), index.to_s) }
    inline = Xlsxrb.write(Xlsxrb.build { |w| w.sheet("S") { |s| s.row([1], cell_styles: { 0 => { fill: { gradient: path } } }) } })
    assert_equal(xml, read_part(inline, "xl/styles.xml")[/<gradientFill.*?>/])

    assert_equal([nil, nil], written.call(fill: { gradient: nil }))
    both = "Give a fill either gradient: or a pattern, not both"
    [
      -> { written.call(fill: { gradient: path, pattern_type: :solid }) }, -> { written.call { |s| s.fill = { gradient: path, foreground_color: "FF0000" } } },
      -> { written.call { |s| s.fill(gradient: path, background_color: "FF0000") } }
    ].each { |call| assert_equal(both, assert_raises(ArgumentError, &call).message) }
    assert_raises(ArgumentError) { written.call(fill: { gradient: 5 }) }
  end

  test "the format of a rule has a gradient fill" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    gradient = { degree: 90, stops: [{ position: 0, color: "FF0000" }, { position: 1, color: "00FF00" }] }
    written = '<fill><gradientFill degree="90.0"><stop position="0.0"><color rgb="FFFF0000"/></stop><stop position="1.0"><color rgb="FF00FF00"/></stop></gradientFill></fill>'
    rule = ->(**format) { ->(s) { s.conditional_format("A1", type: :expression, formulas: "TRUE", **format) } }
    formats = [{ fill: { gradient: gradient } }, { fill: Xlsxrb::Elements::Fill.new(gradient: gradient) }]
    formats.each do |format|
      built_and_streamed("xl/styles.xml", &rule.call(**format)).map(&:first).each { |xml| assert_equal("<dxf>#{written}</dxf>", xml[%r{<dxf>.*</dxf>}], format) }
      assert_equal([], sheet_notes(&rule.call(**format)))
    end
    assert_equal([], sheet_notes(&rule.call(font: Xlsxrb::Elements::Font.new(bold: true))))

    notes = sheet_notes(&rule.call(fill: { gradient: gradient, pattern_type: :solid }))
    assert_equal("keyword :pattern_type for a conditional_format fill with a gradient is not written to the file", notes)
    {
      gradient.merge(type: :circle) => /Invalid type: :circle/, gradient.merge(angle: 90) => /unknown keyword: :angle/,
      gradient.merge(stops: "red") => /stops must be an Array/, 90 => /gradient must be an Elements::GradientFill/
    }.each { |value, message| assert_match(message, sheet_notes(&rule.call(fill: { gradient: value })), value) }

    bytes = Xlsxrb.write(Xlsxrb.build { |w| w.sheet("S", &rule.call(fill: { gradient: { type: :path, left: 0.5, right: 0.5, stops: [{ position: 0, color: "FF0000" }] } })) })
    loaded = Xlsxrb.load(StringIO.new(bytes))
    assert_equal(:path, loaded.styles.differential_formats.first.fill.gradient.type)
    assert_equal(read_part(bytes, "xl/styles.xml")[%r{<dxfs.*</dxfs>}], read_part(Xlsxrb.write(loaded), "xl/styles.xml")[%r{<dxfs.*</dxfs>}])
  end

  test "rich_text takes its runs as one Array and another rich text as its runs" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    bold = { text: "b", font: { bold: true } }
    text = Xlsxrb.rich_text("a", bold)
    [Xlsxrb.rich_text(["a", bold].map { |run| run.is_a?(Hash) ? run : { text: run } }), Xlsxrb.rich_text([["a"], ["b", { bold: true }]]), Xlsxrb.rich_text(text), Xlsxrb.rich_text(text.runs)].each do |same|
      assert_equal(text, same)
    end
    assert_equal("abab", Xlsxrb.rich_text(text, [bold, text.runs[0]].reverse).map(&:text).join)
    assert_equal([], Xlsxrb.rich_text([]).runs)
    [[%w[a b]], [["a", { bold: true }, "b"]]].each do |runs|
      assert_equal("rich_text run: takes a text, and a font as the second entry of an Array, got #{runs.first.inspect}", rejection { Xlsxrb.rich_text(*runs) })
    end
    assert_equal("abc", Xlsxrb.rich_text(["a", nil], ["b", { bold: true }], ["c", Xlsxrb::Elements::Font.new(bold: true)]).to_s)
  end

  test "a defined name has a comment" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    definition = lambda do |w|
      w.defined_name("Rate", "=0.1", comment: "A \"rate\" < 1")
      w.sheet("S") do |s|
        s.defined_name("First", "A1", comment: 12)
        s.row([1])
      end
    end
    built = Xlsxrb.build { |w| capture_warnings { definition.call(w) } }
    streamed = Xlsxrb.write { |w| capture_warnings { definition.call(w) } }
    [built, Xlsxrb.load(StringIO.new(Xlsxrb.write(built))), Xlsxrb.load(StringIO.new(streamed))].each do |workbook|
      assert_equal(["A \"rate\" < 1", "12"], workbook.defined_names.map(&:comment))
    end
    assert_include(read_part(streamed, "xl/workbook.xml"), 'comment="A &quot;rate&quot; &lt; 1"')

    ->(s, w) { [s, w] }.then do |both|
      2.times do |index|
        assert_nil(rejection { Xlsxrb.write { |w| w.sheet("S") { |s| both.call(s, w)[index].defined_name("Rate", "=0.1", comment: "é" * 255) } } })
        assert_refused_by_excel("The comment of the defined name Rate has 256 characters, more than 255") { |s, w| both.call(s, w)[index].defined_name("Rate", "=0.1", comment: "c" * 256) }
      end
    end
    long = built.with(defined_names: [{ name: "Rate", value: "0.1", comment: "c" * 256 }])
    assert_match(/The comment of the defined name Rate has 256 characters/, long.errors.first.to_s)
  end

  test "a theme is kept without the pictures that are not in the file" do
    type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    relations = [["image", "../media/a.png"], ["image", "/xl/media/b.PNG"], ["image", "gone.png"], ["image", "../media/c"], ["other", "../media/a.png"], ["image", "https://example.com/a.png"]]
    rels = relations.each_with_index.map { |(kind, target), i| "<Relationship Id=\"r#{i}\" Type=\"#{type}/#{kind}\" Target=\"#{target}\"/>" }
    io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io) do |zip|
      { "xl/theme/t.xml" => "<t/>", "xl/theme/_rels/t.xml.rels" => "<Relationships>#{rels.join}</Relationships>", "xl/media/a.png" => "A", "xl/media/b.PNG" => "B", "xl/media/c" => "C", "xl/theme/u.xml" => "<u/>" }
        .each { |name, text| zip.add_entry(name, text) }
    end
    zip = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(io.string))
    read = ->(*entries) { Xlsxrb.send(:read_theme, zip, entries, "xl") }
    assert_equal({ xml: "<t/>", images: [{ id: "r0", extension: "png", data: "A" }, { id: "r1", extension: "png", data: "B" }] }, read.call({ type: nil }, { type: "#{type}/theme", target: "theme/t.xml" }))
    assert_equal({ xml: "<u/>", images: [] }, read.call({ type: "#{type}/theme", target: "/xl/theme/u.xml" }))
    assert_nil(read.call({ type: "#{type}/theme", target: "theme/none.xml" }))
    assert_nil(read.call({ type: "#{type}/styles", target: "theme/t.xml" }))
  end

  test "a build and a stream raise for what is given and not written" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    {
      "The comment on A1 has no text" => ->(s, _w) { s.comment("A1", nil) },
      "The threaded comment on A1 has no text" => ->(s, _w) { s.threaded_comment("A1", nil) },
      "ignored_error on A1 names no error to ignore, such as number_stored_as_text: true" => ->(s, _w) { s.ignored_error("$a$1") },
      "The sparkline on A1 has no data range; give it as formula:" => ->(s, _w) { s.sparkline_group(sparklines: [{ sqref: "a1" }]) },
      "row_break(-1) is outside a worksheet and gives no page break" => ->(s, _w) { s.row_break(-1) },
      "row_break(1048576) is outside a worksheet and gives no page break" => ->(s, _w) { s.row_break(1_048_576) },
      "column_break(16384) is outside a worksheet and gives no page break" => ->(s, _w) { s.column_break(16_384) },
      "The item \"a,b\" of a data validation list has a comma, at which Excel splits it into more items; write the items to cells and give their range as formula1:" => ->(s, _w) { s.data_validation("A1", list: ["a,b"]) }
    }.each { |message, call| [true, false].each { |strict| assert_rejected(message, strict: strict, &call) } }
  end

  test "a second hyperlink, style, or custom property raises, and a build and a stream write the first one" do
    link = "https://example.com/"
    {
      "A second hyperlink is given on A1; a cell has one" => [->(s, _w) { s.hyperlink("A1", "#{link}1") }, ->(s, _w) { s.hyperlink("a1", Xlsxrb.hyperlink("#{link}2")) }],
      'A second custom property is named "a"; a workbook has one of a name' => [->(_s, w) { w.custom_property("a", "1") }, ->(_s, w) { w.custom_property("a", "2") }],
      'A second style named "x" has another format; give it a name of its own' => [
        lambda { |s, w|
          w.style(:x, bold: true)
          s.style(:x, bold: true)
        }, ->(s, _w) { s.style(:x, italic: true) }
      ]
    }.each { |message, (before, call)| assert_rejected(message, before: before, &call) }
    %i[build write].each { |way| assert_nil(rejection { Xlsxrb.public_send(way) { |w| %w[S T].each { |name| w.sheet(name) { |s| s.hyperlink("A1", link) || s.style(:x, bold: true) } } } }) }
    [->(w) { w.cell_style("x", bold: true) }, ->(w) { w.style("x", bold: true) }].each do |definition|
      assert_rejected('A second style named "x" has another format; give it a name of its own', before: ->(_s, w) { definition.call(w) }) { |_s, w| w.cell_style("x", italic: true) }
    end
  end

  test "a chart takes one series without an Array" do
    series = { categories: "S!$A$1:$A$2", values: "S!$B$1:$B$2" }
    list = lambda do |given|
      block = ->(w) { w.sheet("S") { |s| s.chart(:line, series: given) } }
      [Xlsxrb.build(&block), Xlsxrb.load(StringIO.new(Xlsxrb.write(&block)))].map { |workbook| workbook.sheet(0).charts.map(&:series) }
    end
    assert_equal(list.call([series]), list.call(series))
  end

  test "a date in a data validation, a conditional format, and a defined name is that date" do
    block = lambda do |w|
      w.defined_name("start", Date.new(2024, 1, 31))
      w.sheet("S") do |s|
        s.data_validation("A1", type: :date, operator: :between, formula1: Date.new(2024, 1, 31), formula2: Time.new(2024, 2, 1, 9, 30, 0))
        s.data_validation("A2") do |dv|
          dv.type = :time
          dv.operator = :equal
          dv.formula1 = Time.new(2024, 2, 1, 9, 30, 0)
        end
        s.conditional_format("B1", type: :cell_is, operator: :greater_than, formulas: Time.new(2024, 2, 1, 9, 30, 0), bold: true)
        s.conditional_format("B2", type: :cell_is, operator: :greater_than, bold: true) { |cf| cf.formulas = Date.new(2024, 1, 31) }
      end
    end
    built = Xlsxrb.build(&block)
    [built, Xlsxrb.load(StringIO.new(Xlsxrb.write(built))), Xlsxrb.load(StringIO.new(Xlsxrb.write(&block)))].each do |workbook|
      sheet = workbook.sheet(0)
      assert_equal([["DATE(2024,1,31)", "DATE(2024,2,1)+TIME(9,30,0)"], ["TIME(9,30,0)", nil]], sheet.data_validations.map { |dv| [dv.formula1, dv.formula2] })
      assert_equal([["DATE(2024,2,1)+TIME(9,30,0)"], ["DATE(2024,1,31)"]], sheet.conditional_formats.map(&:formulas))
      assert_equal("DATE(2024,1,31)", workbook.defined_names[0].value)
    end
  end

  test "text of any encoding is written as UTF-8" do
    ["Shift_JIS", "EUC-JP", "UTF-16LE", Encoding::BINARY].each do |encoding|
      text = encoding == Encoding::BINARY ? "日本".b : "日本".encode(encoding)
      block = lambda do |w|
        w.core_properties(title: text)
        w.defined_name(text, "=".encode(text.encoding) + "1".encode(text.encoding))
        w.sheet(text) do |s|
          s.header_footer(odd_header: text)
          s.row([text, Xlsxrb.formula(text, cached_value: text), Xlsxrb.rich_text({ text: text })])
          s.comment("A1", text)
        end
        assert_equal("日本", w[text].name)
      end
      streamed = StringIO.new
      Xlsxrb.write(streamed, &block)
      inline = StringIO.new
      Xlsxrb.write(inline, shared_strings: false, &block)
      workbook = Xlsxrb.build(&block)
      built = StringIO.new
      Xlsxrb.write(built, workbook)
      assert_equal("日本", workbook.sheet(0).rows[0].cells[0].value)

      [streamed, inline, built].each do |io|
        read = Xlsxrb.load(StringIO.new(io.string))
        sheet = read.sheet("日本")
        cells = sheet.rows[0].cells
        texts = [read.core_properties.title, read.defined_names[0].name, sheet.header_footer.odd_header, cells[0].value, cells[1].formula.expression,
                 cells[1].value, cells[2].value.to_s, cells[0].comment.text.to_s]
        assert_equal(["日本"] * 8, texts, encoding.to_s)
        assert_equal("1", read.defined_names[0].value)
      end
    end
  end

  test "the pane and phonetic settings of a sheet take String keys and value objects and reject unknown keys" do
    block = lambda do |w|
      w.sheet("S") do |s|
        s.freeze_pane = { "row" => 1, col: 2 }
        assert_equal({ row: 1, column: 2, top_left_cell: "C2", active_pane: :bottom_right, state: :frozen }, s.freeze_pane.to_h)
        s.freeze_pane = Xlsxrb::Elements::FreezePane.new(row: 3)
        assert_equal({ row: 3, column: 0, top_left_cell: "A4", active_pane: :bottom_left, state: :frozen }, s.freeze_pane.to_h)
        s.freeze_pane = nil
        s.split_pane = { "x_split" => 100 }
        assert_equal({ x_split: 100, y_split: 0, state: :split }, s.split_pane.to_h)
        s.split_pane = nil
        s.selection = [{ active_cell: "A1" }, Xlsxrb::Elements::Selection.new(pane: :top_right, active_cell: "B1")]
        assert_equal([{ active_cell: "A1" }, { pane: :top_right, active_cell: "B1" }], s.selections.map(&:to_h))
        s.selection = { "active_cell" => "C3" }
        assert_equal([{ active_cell: "C3" }], s.selections.map(&:to_h))
        s.phonetic_properties = Xlsxrb::Elements::PhoneticProperties.new(font_id: 3, type: :hiragana)
        assert_equal({ font_id: 3, type: :hiragana }, s.phonetic_properties.to_h)
        s.phonetic_properties = 2
        assert_equal({ font_id: 2 }, s.phonetic_properties.to_h)
        s.phonetic_properties = { "fontId" => 1 }
        assert_equal({ font_id: 1 }, s.phonetic_properties.to_h)

        assert_raise(ArgumentError) { s.freeze_pane = { rows: 1 } }
        assert_raise(ArgumentError) { s.freeze_pane = { row: 1, top_left_cell: "zz!" } }
        assert_raise(ArgumentError) { s.split_pane = { xsplit: 1 } }
        assert_raise(ArgumentError) { s.selection = { active_cell: "zz!" } }
        assert_raise(ArgumentError) { s.selection = [{ cell: "A1" }] }
        assert_raise(ArgumentError) { s.phonetic_properties = { font: 1 } }
        assert_raise(ArgumentError) { s.phonetic_properties = "hiragana" } unless defined?(RBS::Test) # RBS runtime checks reject the type first.
      end
    end
    Xlsxrb.build(&block)
    Xlsxrb.write(StringIO.new, &block)
  end

  def formulas_of(xml)
    xml.scan(%r{<(?:f|formula\d?|definedName|\w+Formula)\b[^>]*>[^<]*</}).map(&:to_s)
  end

  test "a shared formula with a newer function is read with the names that Excel shows in every cell" do
    bytes = Xlsxrb.write { |w| w.sheet("S") { |s| (1..3).each { |n| s.row([n, Xlsxrb.formula("IFS(A#{n}>1,2)")]) } } }
    file = rewrite_entry(bytes, "xl/worksheets/sheet1.xml") do |xml|
      xml.sub(%r{<f>_xlfn\.IFS\(A1&gt;1,2\)</f>}, '<f t="shared" ref="B1:B3" si="0">_xlfn.IFS(A1&gt;1,2)</f>')
         .gsub(%r{<f>_xlfn\.IFS\(A[23]&gt;1,2\)</f>}, '<f t="shared" si="0"/>')
    end
    assert_equal(["IFS(A1>1,2)", "IFS(A2>1,2)", "IFS(A3>1,2)"], Xlsxrb.load(StringIO.new(file)).sheet(0).rows.map { |row| row.cells[1].formula.expression })
  end

  test "a newer function is written with the prefix of the file wherever a formula goes" do
    formula = "IFS(TRUE,1)"
    block = lambda do |w|
      w.style(:bold, bold: true)
      w.defined_name("Pick", formula)
      w.sheet("S") do |s|
        s.row(%w[N V])
        s.row([1, Xlsxrb.formula(formula, cached_value: 1)])
        s.row([Xlsxrb.formula("=#{formula}"), Xlsxrb.array_formula("SORT(A2:A2)", ref: "B3")], cell_styles: %i[bold bold])
        s.table("A1:B3", columns: ["N", { name: "V", calculated_column_formula: formula }], name: "T")
        s.conditional_format("A2:A3", type: :expression, formulas: [formula])
        s.data_validation("D1", type: :custom, formula1: formula, formula2: formula)
      end
    end
    workbook = Xlsxrb.build(&block)
    assert_equal(formula, workbook.sheet(0).rows[1].cells[1].formula.expression)
    built = StringIO.new
    Xlsxrb.write(built, workbook)
    streamed = StringIO.new
    Xlsxrb.write(streamed, &block)

    [built, streamed].each do |io|
      parts = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(io.string), &:read_all)
      xml = parts.select { |name, _| name.match?(%r{\Axl/(workbook|worksheets/sheet1|tables/table1)\.xml\z}) }.values.join
      assert_equal(7, xml.scan("_xlfn.IFS(TRUE,1)").size)
      assert_equal(7, xml.scan("IFS(").size)
      assert_include(xml, "_xlfn._xlws.SORT(A2:A2)")
      loaded = Xlsxrb.load(StringIO.new(io.string))
      again = Xlsxrb.write(without_kept_parts(loaded))
      %w[xl/workbook.xml xl/worksheets/sheet1.xml xl/tables/table1.xml].each { |name| assert_equal(formulas_of(parts[name]), formulas_of(zip_entry(again, name)), name) }
      [loaded, Xlsxrb.load(StringIO.new(again))].each do |book|
        sheet = book.sheet(0)
        dv = sheet.data_validations[0]
        read = [sheet["B2"].formula.expression, sheet["A3"].formula.expression, book.defined_name("Pick").value, sheet.tables[0].columns[1].calculated_column_formula, *sheet.conditional_formats[0].formulas, dv.formula1, dv.formula2]
        assert_equal([formula] * 7, read)
        assert_equal("SORT(A2:A2)", sheet["B3"].formula.expression)
      end
      cells = Xlsxrb.read(StringIO.new(io.string)) { |sheet| break sheet.each.flat_map(&:cells).filter_map(&:formula).map(&:expression) }
      assert_equal([formula, formula, "SORT(A2:A2)"], cells)
    end
  end

  test "each pane of a sheet keeps its selection when it is written, read, and written again" do
    message = "selection takes a cell, sqref:, or pane:; use selections to read what the sheet has"
    top = { pane: :top_right, active_cell: "C1", sqref: "C1" }
    block = lambda do |w|
      w.sheet("S") do |s|
        s.freeze_pane(row: 1, column: 1)
        assert_equal([], s.selections)
        assert_raise(ArgumentError.new(message)) { s.selection }
        s.selection("A1")
        s.selection("C1", pane: :top_right)
        s.selection("B5", pane: :bottom_right)
        again = ["The pane ", " already has a selection; give the cell and the range in one call, or replace the selections with selection = { ... }"]
        assert_raise(ArgumentError.new(again.join(":top_left"))) { s.selection("B2", pane: :top_left) }
        assert_raise(ArgumentError.new(again.join(":bottom_right"))) { s.selection("D4:E5", pane: :bottom_right) }
        expected = [{ active_cell: "A1", sqref: "A1" }, top, { active_cell: "B5", sqref: "B5", pane: :bottom_right }]
        assert_equal(expected, s.selections.map(&:to_h))
        s.row([1])
      end
      w.sheet("One") do |s|
        s.selection("B2")
        assert_equal(["B2"], s.selections.map(&:active_cell))
      end
      w.sheet("None") { |s| s.row([1]) }
    end
    workbook = Xlsxrb.build(&block)
    built = StringIO.new
    Xlsxrb.write(built, workbook)
    streamed = StringIO.new
    Xlsxrb.write(streamed, &block)

    [built, streamed].each do |io|
      read = Xlsxrb.load(StringIO.new(io.string))
      again = StringIO.new
      Xlsxrb.write(again, read)
      [read, Xlsxrb.load(StringIO.new(again.string))].each do |loaded|
        assert_equal(workbook.sheets.map(&:selections), loaded.sheets.map(&:selections))
        assert_equal([3, 1, 0], loaded.sheets.map { |sheet| sheet.selections.size })
      end
      Xlsxrb.read(StringIO.new(io.string)) do |sheet|
        next unless sheet.name == "S"

        assert_equal(workbook.sheet(0).selections, sheet.selections)
      end
    end
  end

  test "a file with two selections for one pane is read with the last" do
    data = StringIO.new
    Xlsxrb.write(data) { |w| w.sheet("S") { |s| s.selection("A1") } }
    parts = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(data.string), &:read_all)
    xml = parts["xl/worksheets/sheet1.xml"].sub(%r{<selection[^>]*/>}) { |tag| "#{tag}<selection pane=\"topRight\" activeCell=\"C1\"/><selection/><selection pane=\"topLeft\" activeCell=\"B2\"/>" }
    listener = Xlsxrb::Ooxml::Reader::SheetViewListener.new
    Xlsxrb::Ooxml::XmlParser.parse(xml, listener)
    assert_equal(%w[C1 B2], listener.selections.map { |selection| selection[:active_cell] })
  end

  # Each setting that a sheet or a workbook has one of, with two sets of options.
  SHEET_SETTINGS = {
    outline_properties: [{ summary_below: false }, { summary_right: false }],
    sort_state: [{ ref: "A1:A3", conditions: [{ ref: "A1:A3" }] }, { ref: "B1:B3", conditions: [{ ref: "B1:B3" }] }],
    freeze_pane: [{ row: 1 }, { column: 1 }],
    split_pane: [{ x_split: 100 }, { y_split: 100 }],
    page_margins: [{ left: 1.0 }, { right: 1.0 }],
    page_setup: [{ orientation: :landscape }, { scale: 50 }],
    header_footer: [{ odd_header: "a" }, { odd_footer: "b" }],
    print_options: [{ grid_lines: true }, { headings: true }],
    print_titles: [{ rows: "1:1" }, { columns: "A:A" }],
    sheet_protection: [{ sheet: true }, { allow_sort: true }],
    sheet_properties: [{ tab_color: "FF0000" }, { filter_mode: false }],
    sheet_view: [{ zoom_scale: 90 }, { show_grid_lines: false }],
    sheet_format: [{ default_row_height: 20 }, { default_column_width: 20 }],
    sheet_calculation_properties: [{ full_calculation_on_load: true }, { full_calculation_on_load: false }]
  }.freeze
  WORKBOOK_SETTINGS = {
    workbook_properties: [{ code_name: "Book" }, { filter_privacy: true }],
    workbook_view: [{ tab_ratio: 500 }, { show_sheet_tabs: true }],
    calculation_properties: [{ full_calculation_on_load: true }, { full_calculation_on_load: false }],
    workbook_protection: [{ lock_structure: true }, { lock_windows: true }],
    core_properties: [{ title: "a" }, { subject: "b" }],
    app_properties: [{ company: "a" }, { manager: "b" }]
  }.freeze

  test "a second call of the method of a setting raises, and an assignment replaces the setting" do
    # sort_state takes its options by position.
    arguments = ->(options) { options.key?(:conditions) ? [options.values, {}] : [[], options] }
    call = ->(owner, name, options) { owner.public_send(name, *arguments.call(options)[0], **arguments.call(options)[1]) }
    check = lambda do |owner, name, first, second|
      error = ArgumentError.new("#{name} is already given; give every option in one call, or replace the setting with #{name} = { ... }")
      owner.public_send(name)
      call.call(owner, name, first)
      given = owner.public_send(name)
      2.times { assert_raise(error) { call.call(owner, name, second) } }
      assert_equal(given, owner.public_send(name), name)

      # The assignment after the method replaces everything.
      owner.public_send(:"#{name}=", { **first, **second })
      given = owner.public_send(name)
      assert_raise(error) { call.call(owner, name, first) }
      assert_equal(given, owner.public_send(name), name)
      owner.public_send(:"#{name}=", nil)
      call.call(owner, name, second)
    end
    block = lambda do |w|
      WORKBOOK_SETTINGS.each { |name, (first, second)| check.call(w, name, first, second) }
      # A sheet has one kind of panes.
      unfreeze = ->(s, name) { s.freeze_pane = nil if name == :split_pane }
      w.sheet("S") { |s| SHEET_SETTINGS.each { |name, (first, second)| unfreeze.call(s, name) || check.call(s, name, first, second) } }
      # Each sheet has settings of its own.
      w.sheet("T") do |s|
        SHEET_SETTINGS.each do |name, (first, _second)|
          unfreeze.call(s, name)
          call.call(s, name, first)
        end
      end
    end
    Xlsxrb.build(&block)
    Xlsxrb.write(StringIO.new, &block)
  end

  test "the second call of the method of a setting leaves nothing in the file" do
    SHEET_SETTINGS.each do |name, (first, second)|
      next if name == :sort_state

      assert_rejected("#{name} is already given; give every option in one call, or replace the setting with #{name} = { ... }",
                      before: ->(s, _w) { s.public_send(name, **first) }) { |s, _w| s.public_send(name, **second) }
    end
    WORKBOOK_SETTINGS.each do |name, (first, second)|
      assert_rejected("#{name} is already given; give every option in one call, or replace the setting with #{name} = { ... }",
                      before: ->(_s, w) { w.public_send(name, **first) }) { |_s, w| w.public_send(name, **second) }
    end
  end

  test "print_titles= and outline_properties= replace every option of the setting" do
    results = %i[build write].map do |way|
      seen = []
      made = Xlsxrb.public_send(way) do |w|
        w.sheet("S") do |s|
          s.print_titles(rows: "1:1", columns: "A:A")
          s.print_titles = { rows: "2:2" }
          seen << s.print_titles.to_h
          s.print_titles = {}
          seen << s.print_titles
          s.print_titles = Xlsxrb::Elements::PrintTitles.new(rows: "3:3", columns: "B:B")
          seen << s.print_titles.to_h
          s.print_titles = nil
          seen << s.print_titles
          s.print_titles = { columns: 0..1 }
          # RBS runtime checks reject the keyword first.
          assert_raise(ArgumentError) { s.print_titles = { row: 1 } } unless defined?(RBS::Test)
          seen << s.print_titles.to_h

          s.sheet_properties(code_name: "Code", summary_below: false, summary_right: true)
          s.outline_properties = { summary_right: false }
          seen << s.outline_properties.to_h << s.sheet_properties.to_h
          s.outline_properties = nil
          seen << s.outline_properties.to_h
          s.outline_properties = { summary_below: false }
          s.row([1])
        end
        w.sheet("T") { |s| s.print_titles(rows: 0) || s.print_titles = nil }
      end
      bytes = way == :build ? Xlsxrb.write(made) : made
      loaded = Xlsxrb.load(StringIO.new(bytes))
      seen << loaded[0].print_titles.to_h << loaded[0].sheet_properties.to_h << loaded[1].print_titles
    end
    code = { code_name: "Code" }
    expected = [{ rows: "2:2" }, nil, { rows: "3:3", columns: "B:B" }, nil, { columns: "A:B" }, { summary_right: false }, { **code, summary_right: false }, {},
                { columns: "A:B" }, { **code, summary_below: false }, nil]
    assert_equal(expected, results[0])
    assert_equal(expected, results[1])
  end

  test "the name of a table column takes the line break of its header cell and gives it back" do
    definition = lambda do |w|
      w.sheet("S") do |s|
        s << %W[Unit\nprice Total] << [1, 2]
        s.table("A1:B2", name: "Prices", columns: ["Unit\nprice", { name: "Total", totals_row_label: "Sum" }])
      end
    end
    built = Xlsxrb.build(&definition)
    [Xlsxrb.write(built), Xlsxrb.write(&definition)].each do |bytes|
      xml = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes), &:read_all)["xl/tables/table1.xml"]
      assert_include(xml, 'name="Unit_x000a_price"')
      loaded = Xlsxrb.load(StringIO.new(bytes))
      assert_equal(%W[Unit\nprice Total], loaded.sheet(0).tables[0].columns.map(&:name))
      assert_include(Xlsxrb::Ooxml::ZipReader.open(StringIO.new(Xlsxrb.write(loaded)), &:read_all)["xl/tables/table1.xml"], 'name="Unit_x000a_price"')
    end

    # A header given as the file holds it is the same column.
    assert_equal("", capture_warnings { Xlsxrb.build { |w| w.sheet("S") { |s| (s << ["a\nb"] << [1]) && s.table("A1:A2", columns: ["a_x000a_b"]) } } })
  end

  test "print_titles in generate API" do
    tmp = Tempfile.new(["facade_printtitles_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("Data") do |s|
        s.row(%w[Header1 Header2])
        s.row([1, 2])
        s.print_titles(rows: "1:1")
      end
    end

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    names = reader.defined_names
    pt = names.find { |dn| dn[:name] == "_xlnm.Print_Titles" }
    assert_not_nil(pt, "Print titles defined name should exist")
  ensure
    tmp&.close!
  end

  test "worksheet-level print_area and print_titles in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Report") do |s|
        s.row(%w[H1 H2 H3])
        s.row([1, 2, 3])
        s.print_area = "A1:C10"
        s.print_titles(rows: 0..0, columns: 0..1)
      end
    end

    assert_equal("A1:C10", workbook.sheet(0).print_area)
    assert_equal("1:1", workbook.sheet(0).print_titles.rows)
    assert_equal("A:B", workbook.sheet(0).print_titles.columns)

    tmp = Tempfile.new(["facade_sheet_print", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path, workbook)
      reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
      assert_equal("$A$1:$C$10", reader.print_area(sheet: "Report"))
      assert_equal("'Report'!$A:$B,'Report'!$1:$1", reader.print_titles(sheet: "Report"))
    ensure
      tmp&.close!
    end
  end

  test "worksheet-level print_titles in streaming write API" do
    tmp = Tempfile.new(["facade_sheet_print_stream", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.sheet("Summary") do |s|
          s.row(%w[ColA ColB ColC])
          s.print_area = "A1:C50"
          s.print_titles(rows: 0, columns: "A:B")
        end
      end

      reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
      assert_equal("$A$1:$C$50", reader.print_area(sheet: "Summary"))
      assert_equal("'Summary'!$A:$B,'Summary'!$1:$1", reader.print_titles(sheet: "Summary"))
    ensure
      tmp&.close!
    end
  end

  test "DOM write auto-generates defined names from Elements::Worksheet print settings" do
    ws = Xlsxrb::Elements::Worksheet.new(
      name: "DirectSheet",
      rows: [Xlsxrb::Elements::Row.new(index: 0, cells: [Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "Hi")])],
      print_area: "A1:B20",
      print_titles: { rows: "1:2", columns: "A:A" }
    )
    wb = Xlsxrb::Elements::Workbook.new(sheets: [ws])

    tmp = Tempfile.new(["dom_print_names", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path, wb)
      reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
      assert_equal("$A$1:$B$20", reader.print_area(sheet: "DirectSheet"))
      assert_equal("'DirectSheet'!$A:$A,'DirectSheet'!$1:$2", reader.print_titles(sheet: "DirectSheet"))
    ensure
      tmp&.close!
    end
  end

  test "print_titles and single quotes in sheet names across builders" do
    sheet_name = "Master's Data"
    expected_rows = "2:3"
    expected_cols = "A:B"
    expected_ref = "'Master''s Data'!$A:$B,'Master''s Data'!$2:$3"

    live_build_pt = nil
    wb = Xlsxrb.build do |w|
      w.sheet(sheet_name) do |s|
        s.row(%w[H1 H2])
        s.row([1, 2])
        s.print_area = "A1:B2"
        s.print_titles(rows: 1..2, columns: expected_cols)
        live_build_pt = s.print_titles
      end
    end
    assert_equal(expected_rows, live_build_pt.rows)
    assert_equal(expected_cols, live_build_pt.columns)

    tmp_build = Tempfile.new(["facade_print_quote_build", ".xlsx"])
    tmp_stream = Tempfile.new(["facade_print_quote_stream", ".xlsx"])
    begin
      Xlsxrb.write(tmp_build.path, wb)
      loaded_build = Xlsxrb.load(tmp_build.path).sheet(0)
      assert_equal("A1:B2", loaded_build.print_area)
      assert_equal(expected_rows, loaded_build.print_titles.rows)
      assert_equal(expected_cols, loaded_build.print_titles.columns)
      assert_equal(expected_ref, Xlsxrb::Ooxml::Reader.new(tmp_build.path).print_titles(sheet: sheet_name))

      live_stream = nil
      Xlsxrb.write(tmp_stream.path) do |w|
        w.sheet(sheet_name) do |s|
          s.row(%w[H1 H2])
          s.row([1, 2])
          s.print_area = "A1:B2"
          s.print_titles(rows: 1..2, columns: expected_cols)
          live_stream = s.print_titles
        end
      end
      assert_equal(expected_rows, live_stream.rows)
      assert_equal(expected_cols, live_stream.columns)

      loaded_stream = Xlsxrb.load(tmp_stream.path).sheet(0)
      assert_equal("A1:B2", loaded_stream.print_area)
      assert_equal(expected_rows, loaded_stream.print_titles.rows)
      assert_equal(expected_cols, loaded_stream.print_titles.columns)
      assert_equal(expected_ref, Xlsxrb::Ooxml::Reader.new(tmp_stream.path).print_titles(sheet: sheet_name))
    ensure
      tmp_build&.close!
      tmp_stream&.close!
    end
  end

  # =====================================================
  # Workbook Protection
  # =====================================================

  test "protect_workbook in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("S") { |s| s.row(["Data"]) }
      w.workbook_protection(lock_structure: true)
    end

    tmp = Tempfile.new(["facade_wbprot_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    prot = reader.workbook_protection
    assert_not_nil(prot, "Workbook protection should exist")
  ensure
    tmp&.close!
  end

  test "protect_workbook in generate API" do
    tmp = Tempfile.new(["facade_wbprot_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("S") { |s| s.row(["Data"]) }
      w.workbook_protection(lock_structure: true, lock_windows: true)
    end

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    prot = reader.workbook_protection
    assert_not_nil(prot)
  ensure
    tmp&.close!
  end

  # =====================================================
  # Document Properties
  # =====================================================

  test "core_properties in build API" do
    created_time = "2026-09-26T12:00:00Z"
    modified_time = "2026-09-26T13:30:00Z"
    workbook = Xlsxrb.build do |w|
      w.sheet("S") { |s| s.row(["Data"]) }
      w.core_properties(
        creator: "Test Author",
        title: "Test Title",
        created: created_time,
        modified: modified_time,
        last_modified_by: "Modifier",
        category: "Reports"
      )
    end

    tmp = Tempfile.new(["facade_coreprop_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    # Verify raw XML
    entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
    core_xml = entries["docProps/core.xml"]
    assert_match(%r{<dcterms:created xsi:type="dcterms:W3CDTF">#{created_time}</dcterms:created>}, core_xml)
    assert_match(%r{<dcterms:modified xsi:type="dcterms:W3CDTF">#{modified_time}</dcterms:modified>}, core_xml)
    assert_match(%r{<cp:lastModifiedBy>Modifier</cp:lastModifiedBy>}, core_xml)
    assert_match(%r{<cp:category>Reports</cp:category>}, core_xml)

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    props = reader.core_properties
    assert_equal("Test Author", props[:creator])
    assert_equal("Test Title", props[:title])
    assert_equal(Time.utc(2026, 9, 26, 12, 0, 0), props[:created])
    assert_equal(Time.utc(2026, 9, 26, 13, 30, 0), props[:modified])
    assert_equal("Modifier", props[:last_modified_by])
    assert_equal("Reports", props[:category])
  ensure
    tmp&.close!
  end

  test "core_properties in generate API" do
    tmp = Tempfile.new(["facade_coreprop_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("S") { |s| s.row(["Data"]) }
      w.core_properties(creator: "Stream Author")
    end

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    props = reader.core_properties
    assert_equal("Stream Author", props[:creator])
  ensure
    tmp&.close!
  end

  test "app_properties in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("S") { |s| s.row(["Data"]) }
      w.app_properties(company: "Acme Corp")
    end

    tmp = Tempfile.new(["facade_appprop_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    # Verify the app.xml file contains the property
    entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
    app_xml = entries["docProps/app.xml"]
    assert_not_nil(app_xml, "docProps/app.xml should exist")
    assert_match(/Acme Corp/, app_xml, "Company should be in app.xml")
  ensure
    tmp&.close!
  end

  test "custom_property in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("S") { |s| s.row(["Data"]) }
      w.custom_property("Department", "Engineering", type: :string)
    end

    tmp = Tempfile.new(["facade_custprop_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    props = reader.custom_properties
    assert(props.any? { |p| p[:name] == "Department" && p[:value] == "Engineering" })
  ensure
    tmp&.close!
  end

  # =====================================================
  # Selection
  # =====================================================

  test "select_cell in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Sel") do |s|
        s.row(%w[A B])
        s.selection("B1")
      end
    end

    tmp = Tempfile.new(["facade_sel_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    sel = reader.selection
    assert_not_nil(sel)
    assert_equal("B1", sel[:active_cell])
  ensure
    tmp&.close!
  end

  # =====================================================
  # Images
  # =====================================================

  # Minimal 1x1 white pixel PNG for image tests.
  MINIMAL_PNG = [
    0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A,
    0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
    0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
    0x08, 0x02, 0x00, 0x00, 0x00, 0x90, 0x77, 0x53,
    0xDE, 0x00, 0x00, 0x00, 0x0C, 0x49, 0x44, 0x41,
    0x54, 0x08, 0xD7, 0x63, 0xF8, 0xCF, 0xC0, 0x00,
    0x00, 0x00, 0x02, 0x00, 0x01, 0xE2, 0x21, 0xBC,
    0x33, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E,
    0x44, 0xAE, 0x42, 0x60, 0x82
  ].pack("C*").freeze

  test "image in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Img") do |s|
        s.row(["With image"])
        s.image(MINIMAL_PNG, extension: "png", from_column: 0, from_row: 0)
      end
    end

    tmp = Tempfile.new(["facade_image_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    images = reader.images
    assert_equal(1, images.size, "Image should be present")
  ensure
    tmp&.close!
  end

  test "image takes the bytes of a picture in one place" do
    definition = lambda do |w|
      w.sheet("Img") do |s|
        s.row(["With image"])
        s.image(MINIMAL_PNG, file_data: nil, extension: "png")
        s.image(MINIMAL_PNG, file_data: MINIMAL_PNG)
      end
    end

    [Xlsxrb.write(&definition), Xlsxrb.write(Xlsxrb.build(&definition))].each do |bytes|
      images = Xlsxrb.load(StringIO.new(bytes)).sheets.first.images
      assert_equal([MINIMAL_PNG] * 2, images.map(&:data))
      assert_equal(["image/png"] * 2, images.map(&:content_type))
    end
    assert_rejected("keyword :file_data for image is not written to the file; use the first argument") { |s, _w| s.image(MINIMAL_PNG, file_data: "junk") }
  end

  test "image in generate API" do
    tmp = Tempfile.new(["facade_image_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("Img") do |s|
        s.row(["With image"])
        s.image(MINIMAL_PNG, extension: "png")
      end
    end

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    images = reader.images
    assert_equal(1, images.size)
  ensure
    tmp&.close!
  end

  # =====================================================
  # Shapes
  # =====================================================

  test "shape in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Shapes") do |s|
        s.row(["Data"])
        s.shape(preset: :rect, text: "Hello", from_column: 1, from_row: 1, to_column: 3, to_row: 4)
      end
    end

    tmp = Tempfile.new(["facade_shape_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
  ensure
    tmp&.close!
  end

  test "shape in generate API" do
    tmp = Tempfile.new(["facade_shape_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("Shapes") do |s|
        s.row(["Data"])
        s.shape(preset: :ellipse, text: "Circle")
      end
    end

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
  ensure
    tmp&.close!
  end

  # A shape and a chart with a value for every line option.
  LINE_OPTIONS_DEFINITION = lambda do |w|
    w.sheet("Lines") do |s|
      s.row(["x", 1])
      s.shape(preset: :line, line: { dash: :system_dash, cap: :round, compound: :double, alignment: :center, join: :bevel,
                                     head_end: { type: :triangle, width: :medium, length: :medium }, tail_end: { type: :arrow } },
              text: "x", font: { line: { dash: :dash, cap: :flat, join: :bevel } })
      s.chart(:line, series: [{ categories: "Lines!$A$1:$A$1", values: "Lines!$B$1:$B$1", line: { dash: :system_dash, cap: :round, join: :bevel },
                                marker: { symbol: :circle, line: { dash: :dash } } }],
                     title: { text: "T", line: { color: "FF0000", dash: :system_dash } }, value_axis: { major_gridlines: { line: { dash: :dash } } })
    end
  end

  # The lines written into the drawing and into the chart of LINE_OPTIONS_DEFINITION.
  def written_lines(bytes)
    %w[xl/drawings/drawing1.xml xl/charts/chart1.xml].map { |name| zip_entry(bytes, name).scan(%r{<a:ln(?: [^>/]*)?>.*?</a:ln>}) }
  end

  test "a line option of a shape or a chart is written as its OOXML token, in build and stream" do
    definition = LINE_OPTIONS_DEFINITION
    expected = [
      ['<a:ln cap="rnd" algn="ctr" cmpd="dbl"><a:prstDash val="sysDash"/><a:bevel/><a:headEnd type="triangle" w="med" len="med"/><a:tailEnd type="arrow"/></a:ln>',
       '<a:ln cap="flat"><a:prstDash val="dash"/><a:bevel/></a:ln>'],
      ['<a:ln><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:prstDash val="sysDash"/></a:ln>', '<a:ln cap="rnd"><a:prstDash val="sysDash"/><a:bevel/></a:ln>',
       '<a:ln><a:prstDash val="dash"/></a:ln>', '<a:ln><a:prstDash val="dash"/></a:ln>']
    ]
    [-> { Xlsxrb.write(Xlsxrb.build(&definition)) }, -> { Xlsxrb.write(&definition) }].each do |write|
      assert_equal("", capture_warnings { assert_equal(expected, written_lines(write.call)) })
    end
  end

  test "a line option takes its canonical Symbol only, and names it for an OOXML token" do
    line = { dash: ["sysDash", :sysDash, :system_dash], cap: ["rnd", :rnd, :round], join: ["bevel", "miter", :miter] }
    line.each do |key, (string, token, canonical)|
      [string, token].each do |value|
        {
          ->(s) { s.chart(:line, series: [{ values: "S!$B$1:$B$1", line: { key => value } }]) } => "Invalid chart series: [{ line: { #{key}: } }]",
          ->(s) { s.chart(:line) { |c| c.series(values: "S!$B$1:$B$1") { |series| series.line(key => value) } } } => "Invalid chart series: [{ line: { #{key}: } }]",
          ->(s) { s.shape(line: { key => value }) } => "Invalid shape line: { #{key}: }"
        }.each do |call, name|
          %i[build write].each do |way|
            error = assert_raise(ArgumentError, "#{name} #{value.inspect}") { Xlsxrb.public_send(way, &one_sheet_with_chart(&call)) }
            assert_true(error.message.start_with?("#{name}: #{value.inspect} (expected a canonical Symbol such as "), error.message)
            assert_true(error.message.end_with?("; did you mean #{key == :join && value == string ? ":bevel" : canonical.inspect}?"), error.message)
          end
        end
      end
    end
  end

  test "a chart that is read holds the line options as Symbols, and gives them back to chart" do
    [->(d) { Xlsxrb.write(Xlsxrb.build(&d)) }, ->(d) { Xlsxrb.write(&d) }].each do |write|
      chart = Xlsxrb.load(StringIO.new(write.call(LINE_OPTIONS_DEFINITION))).sheets.first.charts.first
      assert_equal(%i[system_dash round bevel dash], chart.series.first.then { |series| [series.line.dash, series.line.cap, series.line.join, series.marker.line.dash] })
      assert_equal(%i[system_dash dash], [chart.title.line.dash, chart.value_axis.major_gridlines.line.dash])
      given = ->(w) { w.sheet("Lines") { |s| s.chart(:line, series: chart.series, value_axis: chart.value_axis) } }
      again = Xlsxrb.load(StringIO.new(write.call(given))).sheets.first.charts.first
      caches = { categories_cache: nil, values_cache: nil }
      assert_equal([chart.series.first.with(**caches), chart.value_axis], [again.series.first.with(**caches), again.value_axis])
    end
  end

  test "a loaded workbook holds the Symbols of its line options and is written again without a warning" do
    first = Xlsxrb.write(&LINE_OPTIONS_DEFINITION)
    loaded = Xlsxrb.load(StringIO.new(first))
    assert_equal({ dash: :system_dash, cap: :round, compound: :double, alignment: :center, join: :bevel,
                   head_end: { type: :triangle, width: :medium, length: :medium }, tail_end: { type: :arrow } }, loaded.sheets.first.shapes.first.line.to_h)

    second = nil
    assert_equal("", capture_warnings { second = Xlsxrb.write(without_kept_parts(loaded)) })
    assert_equal(written_lines(first), written_lines(second))
  end

  test "the writer raises ArgumentError for a line option that reaches it as a Symbol or a number it cannot write" do
    error = assert_raise(ArgumentError) { Xlsxrb::Elements::Shape.new(preset: :line, line: { cap: :rounded }) }
    assert_equal("Invalid Elements::Shape line: { cap: }: :rounded (expected a canonical Symbol such as :round, :square, :flat); did you mean :round?", error.message)

    {
      { line_cap: :rounded } => /\AInvalid line_cap: :rounded /,
      { line_align: :middle } => /\AInvalid line_align: :middle /, { line_compound: :dbl2 } => /\AInvalid line_compound: :dbl2 /,
      { line_dash: :sys_dash } => /\AInvalid line_dash: :sys_dash /, { head_end: { type: :arow } } => /\AInvalid type: :arow /,
      { tail_end: { w: 5 } } => /\AInvalid w: 5 /, { head_end: { len: :huge } } => /\AInvalid len: :huge /,
      { text: "x", text_font: { line_cap: 1 } } => /\AInvalid line_cap: 1 /, { text: "x", text_font: { line_dash: :dashed } } => /\AInvalid line_dash: :dashed /
    }.each do |options, message|
      writer = Xlsxrb::Ooxml::Writer.new
      writer.add_shape(preset: "line", **options)
      error = assert_raise(ArgumentError, options.inspect) { writer.write(StringIO.new) }
      assert_match(message, error.message)
    end
    writer = Xlsxrb::Ooxml::Writer.new
    error = assert_raise(ArgumentError) { writer.add_chart(type: :line, series: [{ values: "Sheet1!$B$1:$B$1", line: { dash: :sys_dash } }]) }
    assert_match(/\AInvalid chart series: \[\{ line: \{ dash: \} \}\]: :sys_dash .*; did you mean :system_dash\?\z/, error.message)
  end

  # =====================================================
  # Sheet View (zoom, gridlines)
  # =====================================================

  test "sheet_view in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("View") do |s|
        s.row(["Data"])
        s.sheet_view(zoom_scale: 150, show_grid_lines: false)
      end
    end

    tmp = Tempfile.new(["facade_view_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    sv = reader.sheet_view
    assert_not_nil(sv)
    assert_equal(150, sv[:zoom_scale])
  ensure
    tmp&.close!
  end

  # =====================================================
  # Sort State
  # =====================================================

  test "sort_state in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Sort") do |s|
        s.row(%w[Name Score])
        s.row(["Alice", 95])
        s.row(["Bob", 87])
        s.auto_filter = "A1:B3"
        s.sort_state("A2:B3", [{ ref: "B2:B3", descending: true }])
      end
    end

    tmp = Tempfile.new(["facade_sort_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    ss = reader.sort_state
    assert_not_nil(ss, "Sort state should exist")
    assert_equal("A2:B3", ss[:ref])
  ensure
    tmp&.close!
  end

  # =====================================================
  # Combined features test
  # =====================================================

  test "multiple features on same sheet in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Combined") do |s|
        s.row(%w[Name Score Grade])
        s.row(["Alice", 95, "A"])
        s.row(["Bob", 87, "B"])
        s.auto_filter = "A1:C3"
        s.merge("A1:B1")
        s.freeze_pane(row: 1)
        s.page_margins(left: 1.0, right: 1.0)
        s.page_setup(orientation: :landscape)
        s.hyperlink("A2", "https://example.com")
        s.data_validation("B2:B3", type: :whole, formula1: "0", formula2: "100")
      end
      w.core_properties(creator: "Combined Test")
    end

    tmp = Tempfile.new(["facade_combined_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    # Read back and verify everything
    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    assert_equal("A1:C3", reader.auto_filter)
    assert_equal(["A1:B1"], reader.merged_cells)
    assert_not_nil(reader.freeze_pane)
    assert_not_nil(reader.page_margins)
    assert_not_nil(reader.page_setup)
    assert(reader.hyperlinks.key?("A2"))
    assert_equal(1, reader.data_validations.size)
    assert_equal("Combined Test", reader.core_properties[:creator])
  ensure
    tmp&.close!
  end

  test "multiple features on same sheet in generate API" do
    tmp = Tempfile.new(["facade_combined_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("Combined") do |s|
        s.freeze_pane(row: 1)
        s.row(%w[Name Score])
        s.row(["Alice", 95])
        s.auto_filter = "A1:B2"
        s.merge("A1:B1")
        s.page_margins(left: 0.5, right: 0.5)
        s.header_footer(odd_header: "&CTest")
        s.conditional_format("B2", type: :cell_is, operator: :greater_than, formulas: "90")
      end
      w.core_properties(title: "Combined Stream")
    end

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    assert_equal("A1:B2", reader.auto_filter)
    assert_equal(["A1:B1"], reader.merged_cells)
    assert_not_nil(reader.freeze_pane)
    assert_not_nil(reader.page_margins)
    assert_not_nil(reader.header_footer)
    assert_equal(1, reader.conditional_formats.size)
    assert_equal("Combined Stream", reader.core_properties[:title])
  ensure
    tmp&.close!
  end

  # =====================================================
  # Formula writing (without cached value)
  # =====================================================

  test "formula without cached value in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Calc") do |s|
        s.row([10, 20, Xlsxrb.formula("SUM(A1:B1)")])
      end
    end

    tmp = Tempfile.new(["facade_formula_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    result = Xlsxrb.load(tmp.path)
    sheet = result.sheet(0)
    cell = sheet.row_at(0).cell_at(2)
    assert_not_nil(cell, "Cell at column 2 (C1) should exist")
    assert_not_nil(cell.formula, "Formula should be present")
    formula_text = cell.formula.is_a?(Xlsxrb::Elements::Formula) ? cell.formula.expression : cell.formula
    assert_equal("SUM(A1:B1)", formula_text)
  ensure
    tmp&.close!
  end

  test "formula without cached value in generate API" do
    tmp = Tempfile.new(["facade_formula_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("Calc") do |s|
        s.row([10, 20, Xlsxrb.formula("SUM(A1:B1)")])
      end
    end

    result = Xlsxrb.load(tmp.path)
    sheet = result.sheet(0)
    cell = sheet.row_at(0).cell_at(2)
    assert_not_nil(cell, "Cell at column 2 (C1) should exist")
    assert_not_nil(cell.formula, "Formula should be present")
    formula_text = cell.formula.is_a?(Xlsxrb::Elements::Formula) ? cell.formula.expression : cell.formula
    assert_equal("SUM(A1:B1)", formula_text)
  ensure
    tmp&.close!
  end

  test "formula with cached value in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Calc") do |s|
        s.row([10, 20, Xlsxrb.formula("SUM(A1:B1)", cached_value: "30"), Xlsxrb.formula("SUM(A1:B1)", cached_value: 30)])
      end
    end

    tmp = Tempfile.new(["facade_formula_cached", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    result = Xlsxrb.load(tmp.path)
    sheet = result.sheet(0)
    str_cell = sheet.row_at(0).cell_at(2)
    assert_not_nil(str_cell, "Cell at column 2 (C1) should exist")
    str_formula_text = str_cell.formula.is_a?(Xlsxrb::Elements::Formula) ? str_cell.formula.expression : str_cell.formula
    assert_equal("SUM(A1:B1)", str_formula_text)
    assert_equal("30", str_cell.value)

    num_cell = sheet.row_at(0).cell_at(3)
    assert_not_nil(num_cell, "Cell at column 3 (D1) should exist")
    num_formula_text = num_cell.formula.is_a?(Xlsxrb::Elements::Formula) ? num_cell.formula.expression : num_cell.formula
    assert_equal("SUM(A1:B1)", num_formula_text)
    assert_equal(30, num_cell.value)
  ensure
    tmp&.close!
  end

  # =====================================================
  # Pivot Tables
  # =====================================================

  test "pivot_table in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Data") do |s|
        s.row(%w[Region Product Amount])
        s.row(["East", "Widget", 100])
        s.row(["West", "Widget", 200])
        s.row(["East", "Gadget", 150])
        s.pivot_table(
          "Data!A1:C4",
          row_fields: [0],
          data_fields: [{ field: 2, name: "Sum of Amount", subtotal: :sum }],
          destination: "E1",
          name: "SalesPivot",
          field_names: %w[Region Product Amount]
        )
      end
    end

    tmp = Tempfile.new(["facade_pivot_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    # Verify the ZIP contains pivot table entries
    entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
    assert(entries.key?("xl/pivotTables/pivotTable1.xml"), "pivotTable1.xml should exist")
    assert(entries.key?("xl/pivotCache/pivotCacheDefinition1.xml"), "pivotCacheDefinition1.xml should exist")
    assert(entries.key?("xl/pivotCache/pivotCacheRecords1.xml"), "pivotCacheRecords1.xml should exist")

    # Verify workbook.xml references pivot cache
    wb_xml = entries["xl/workbook.xml"]
    assert_match(/pivotCache/, wb_xml, "workbook.xml should contain pivotCache element")

    # Verify pivot table XML contains name
    pt_xml = entries["xl/pivotTables/pivotTable1.xml"]
    assert_match(/SalesPivot/, pt_xml, "pivotTable XML should contain the name")
  ensure
    tmp&.close!
  end

  test "pivot_table in generate API" do
    tmp = Tempfile.new(["facade_pivot_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("Data") do |s|
        s.row(%w[Region Product Amount])
        s.row(["East", "Widget", 100])
        s.row(["West", "Widget", 200])
        s.pivot_table(
          "Data!A1:C3",
          row_fields: [0],
          data_fields: [{ field: 2, name: "Total", subtotal: :sum }],
          field_names: %w[Region Product Amount]
        )
      end
    end

    entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
    assert(entries.key?("xl/pivotTables/pivotTable1.xml"), "pivotTable1.xml should exist")
    assert(entries.key?("xl/pivotCache/pivotCacheDefinition1.xml"), "pivotCacheDefinition1.xml should exist")
  ensure
    tmp&.close!
  end

  # =====================================================
  # Sparklines
  # =====================================================

  test "sparkline_group in build API produces extLst XML" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Sales") do |s|
        s.row([10, 20, 30])
        s.row([15, 25, 35])
        s.row([5, 10, 20])
        s.sparkline_group(
          sparklines: [
            { formula: "Sales!A1:C1", sqref: "D1" },
            { formula: "Sales!A2:C2", sqref: "D2" },
            { formula: "Sales!A3:C3", sqref: "D3" }
          ],
          type: :column,
          markers: true,
          color_series: "FF376092"
        )
      end
    end

    tmp = Tempfile.new(["facade_sparkline_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
    sheet_xml = entries["xl/worksheets/sheet1.xml"]

    assert_match(/extLst/, sheet_xml, "sheet should contain extLst")
    assert_match(/x14:sparklineGroups/, sheet_xml, "sheet should contain sparklineGroups")
    assert_match(/x14:sparklineGroup/, sheet_xml, "sheet should contain sparklineGroup")
    assert_match(/type="column"/, sheet_xml, "sparkline type should be column")
    assert_match(/markers="1"/, sheet_xml, "markers attribute should be set")
    assert_match(%r{<xm:f>Sales!A1:C1</xm:f>}, sheet_xml, "data ref should be present")
    assert_match(%r{<xm:sqref>D1</xm:sqref>}, sheet_xml, "location ref should be present")
    assert_match(/colorSeries.*rgb="FF376092"/, sheet_xml, "color series should be set")
  ensure
    tmp&.close!
  end

  test "sparkline_group in generate API produces extLst XML" do
    tmp = Tempfile.new(["facade_sparkline_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("Data") do |s|
        s.row([1, 2, 3])
        s.row([4, 5, 6])
        s.sparkline_group(
          sparklines: [
            { formula: "Data!A1:C1", sqref: "D1" },
            { formula: "Data!A2:C2", sqref: "D2" }
          ],
          high: true,
          low: true
        )
      end
    end

    entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
    sheet_xml = entries["xl/worksheets/sheet1.xml"]

    assert_match(/x14:sparklineGroups/, sheet_xml, "sheet should contain sparklineGroups")
    assert_match(/high="1"/, sheet_xml, "high attribute should be set")
    assert_match(/low="1"/, sheet_xml, "low attribute should be set")
    assert_match(%r{<xm:f>Data!A1:C1</xm:f>}, sheet_xml, "data ref should be present")
  ensure
    tmp&.close!
  end

  test "sparkline line type (default) omits type attribute" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Sheet1") do |s|
        s.row([1, 2, 3])
        s.sparkline_group(
          sparklines: [{ formula: "Sheet1!A1:C1", sqref: "D1" }]
        )
      end
    end

    tmp = Tempfile.new(["facade_sparkline_default", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
    sheet_xml = entries["xl/worksheets/sheet1.xml"]

    assert_match(/x14:sparklineGroup/, sheet_xml)
    # Default line type should not emit type attribute
    refute_match(/type="line"/, sheet_xml, "line type should not be explicitly set")
  ensure
    tmp&.close!
  end

  test "sparkline_group helper in build API maps win_loss to stacked and preserves options" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Metrics") do |s|
        s.row([1, 2, 3])
        s.row([4, -2, 3])
        s.row([10, 20, 30])
        s.sparkline_group(sparklines: [{ sqref: "D1", formula: "Metrics!A1:C1" }], type: :line)
        s.sparkline_group(sparklines: [{ sqref: "D2", formula: "Metrics!A2:C2" }], type: :stacked, high: true, low: true)
        s.sparkline_group(sparklines: [{ sqref: "D3", formula: "Metrics!A3:C3" }], type: :column, markers: true)
      end
    end

    ws = workbook.sheets.first
    assert_equal(3, ws.sparkline_groups.size)
    assert_equal(:stacked, ws.sparkline_groups[1].type.to_sym)
    assert_true(ws.sparkline_groups[1].high?)
    assert_true(ws.sparkline_groups[1].low?)

    tmp = Tempfile.new(["facade_add_sparkline_build", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
    sheet_xml = entries["xl/worksheets/sheet1.xml"]

    assert_match(/x14:sparklineGroup[^>]*type="stacked"/, sheet_xml)
    assert_match(/x14:sparklineGroup[^>]*type="column"/, sheet_xml)
    assert_match(/high="1"/, sheet_xml)
    assert_match(/low="1"/, sheet_xml)
    assert_match(/markers="1"/, sheet_xml)
    assert_match(%r{<xm:sqref>D2</xm:sqref>}, sheet_xml)
  ensure
    tmp&.close!
  end

  test "sparkline_group helper in stream API writes valid sparklines" do
    tmp = Tempfile.new(["facade_add_sparkline_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("StreamMetrics") do |s|
        s.row([5, 10, -5, 20])
        s.sparkline_group(sparklines: [{ sqref: "E1", formula: "StreamMetrics!A1:D1" }], type: :stacked)
      end
    end

    entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
    sheet_xml = entries["xl/worksheets/sheet1.xml"]

    assert_match(/x14:sparklineGroup[^>]*type="stacked"/, sheet_xml)
    assert_match(%r{<xm:f>StreamMetrics!A1:D1</xm:f>}, sheet_xml)
    assert_match(%r{<xm:sqref>E1</xm:sqref>}, sheet_xml)
  ensure
    tmp&.close!
  end

  test "sparkline_group in a stream takes the entries the build API takes" do
    definition = lambda do |w|
      w.sheet("Metrics") do |s|
        s.row([5, 10, -5, 20])
        s.sparkline_group(sparklines: [Xlsxrb::Elements::Sparkline.new(sqref: "E1", formula: "Metrics!A1:D1"), { sqref: "E2", formula: "Metrics!A2:D2" }], type: :line)
      end
    end
    built = Tempfile.new(["facade_sparkline_entries_build", ".xlsx"])
    streamed = Tempfile.new(["facade_sparkline_entries_stream", ".xlsx"])
    Xlsxrb.write(built.path, Xlsxrb.build(&definition))
    Xlsxrb.write(streamed.path, &definition)

    groups = Xlsxrb.load(streamed.path).sheets.first.sparkline_groups

    assert_equal([["E1", "Metrics!A1:D1"], ["E2", "Metrics!A2:D2"]], groups.first.sparklines.map { |sparkline| [sparkline.sqref, sparkline.formula] })
    assert_equal(Xlsxrb.load(built.path).sheets.first.sparkline_groups, groups)
  ensure
    built&.close!
    streamed&.close!
  end

  test "sparkline_group in a stream takes an Elements::Sparkline, and no sparklines without strict_excel_mode" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    tmp = Tempfile.new(["facade_sparkline_objects_stream", ".xlsx"])
    Xlsxrb.write(tmp.path, strict_excel_mode: false) do |w|
      w.sheet("Metrics") do |s|
        s.sparkline_group(sparklines: [Xlsxrb::Elements::Sparkline.new(sqref: "E3", formula: "Metrics!A3:D3")])
        s.sparkline_group(sparklines: nil)
      end
    end

    groups = Xlsxrb.load(tmp.path).sheets.first.sparkline_groups

    assert_equal([[%w[E3 Metrics!A3:D3]], []], groups.map { |group| group.sparklines.map { |sparkline| [sparkline.sqref, sparkline.formula] } })
  ensure
    tmp&.close!
  end

  test "sparkline_group raises ArgumentError if sparklines is missing" do
    omit "RBS runtime hooks intercept ArgumentError" if defined?(RBS::Test)

    assert_raises(ArgumentError) do
      Xlsxrb.build do |w|
        w.sheet("Errors", &:sparkline_group)
      end
    end
  end

  test "Xlsxrb.write serializes sparkline_groups from direct Elements::Worksheet" do
    sgs = [{ type: :stacked, sparklines: [{ sqref: "E1", formula: "A1:D1" }] }]
    c1 = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 10)
    row = Xlsxrb::Elements::Row.new(index: 0, cells: [c1])
    ws = Xlsxrb::Elements::Worksheet.new(name: "DirectWS", rows: [row], sparkline_groups: sgs)
    wb = Xlsxrb::Elements::Workbook.new(sheets: [ws])

    tmp = Tempfile.new(["facade_direct_sparkline_ws", ".xlsx"])
    Xlsxrb.write(tmp.path, wb)

    entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
    sheet_xml = entries["xl/worksheets/sheet1.xml"]

    assert_match(/x14:sparklineGroup[^>]*type="stacked"/, sheet_xml)
    assert_match(%r{<xm:f>A1:D1</xm:f>}, sheet_xml)
    assert_match(%r{<xm:sqref>E1</xm:sqref>}, sheet_xml)
  ensure
    tmp&.close!
  end

  test "conditional_format raises ArgumentError for an icon_set that is not a Hash" do
    string = 'Invalid icon_set: "3Arrows" (expected a Hash such as { icon_style: :three_arrows })'
    symbol = "Invalid icon_set: :four_arrows (expected a Hash such as { icon_style: :four_arrows })"
    [
      ->(definition) { Xlsxrb.build(&definition) },
      ->(definition) { Xlsxrb.write(StringIO.new, &definition) }
    ].each do |make|
      assert_raise(ArgumentError.new(string)) do
        make.call(->(w) { w.sheet("Rules") { |s| s.conditional_format("A1:A5", type: :icon_set, icon_set: "3Arrows") } })
      end
      assert_raise(ArgumentError.new(symbol)) do
        make.call(->(w) { w.sheet("Rules") { |s| s.conditional_format("A1:A5", type: :icon_set, icon_set: :four_arrows) } })
      end
    end
  end

  test "conditional_format raises ArgumentError for a data_bar that is not a Hash and takes the forms its message names" do
    message = 'Invalid data_bar: true (expected a Hash such as { color: "5A8DD4" }, or type: :data_bar alone for the bar of the defaults)'
    given = ->(w) { w.sheet("Rules") { |s| s.conditional_format("A1:A5", type: :data_bar, data_bar: true) } }
    assert_raise(ArgumentError.new(message)) { Xlsxrb.build(&given) }
    assert_raise(ArgumentError.new(message)) { Xlsxrb.write(StringIO.new, &given) }

    named = lambda do |w|
      w.sheet("Rules") do |s|
        s.conditional_format("A1:A5", type: :data_bar, data_bar: { color: "5A8DD4" })
        s.conditional_format("B1:B5", type: :data_bar)
      end
    end
    bars = [Xlsxrb.build(&named), Xlsxrb.load(StringIO.new(Xlsxrb.write(&named)))].map do |workbook|
      workbook.sheet(0).conditional_formats.map { |rule| rule.data_bar.color.rgb }
    end
    assert_equal([%w[FF5A8DD4 FF5A8DD4]] * 2, bars)
  end

  test "conditional_format takes the icon set forms its error message names" do
    definition = lambda do |w|
      w.sheet("Rules") do |s|
        s.conditional_format("A1:A5", type: :icon_set, icon_set: { icon_style: :four_arrows })
        s.conditional_format("B1:B5", icon_set: { "icon_style" => :four_arrows })
      end
    end
    tmp = Tempfile.new(["facade_icon_set_forms", ".xlsx"])
    Xlsxrb.write(tmp.path, &definition)

    built = Xlsxrb.build(&definition).sheets.first.conditional_formats.map { |rule| rule.to_h[:icon_set] }
    loaded = Xlsxrb.load(tmp.path).sheets.first.conditional_formats.map { |rule| rule.to_h[:icon_set] }

    assert_equal([:four_arrows] * 2, built.map { |icons| icons[:icon_style] })
    assert_equal(built, loaded)
  ensure
    tmp&.close!
  end

  test "a formula given with a leading = is written without it, as the formula of a cell is" do
    definition = lambda do |w|
      w.defined_name("Rate", "=0.1")
      w.sheet("S") do |s|
        s.row(%w[a b])
        s.row([1, Xlsxrb.formula("=A2*2")])
        s.conditional_format("A1:A5", type: :expression, formulas: "=A1>5", bold: true)
        s.conditional_format("B1:B5", type: :cell_is, operator: :between, formulas: ["=1", "=10"], bold: true)
        s.conditional_format("C1:C5", type: :color_scale, color_scale: { colors: %w[FF0000 00FF00], thresholds: [{ type: :formula, value: "=MIN(C1:C5)" }, { type: :max }] })
        s.data_validation("D1:D5", type: :whole, operator: :between, formula1: "=1", formula2: "=10")
        s.defined_name("First", "=S!$A$1")
        s.table("A1:B2", columns: [{ name: "a", totals_row_formula: "=SUM([a])" }, { name: "b", formula: "=[@a]*2" }])
      end
    end
    built = Xlsxrb.build(&definition)
    built_bytes = Xlsxrb.write(built)
    streamed_bytes = Xlsxrb.write(&definition)

    [built_bytes, streamed_bytes].each do |bytes|
      files = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes), &:read_all)
      sheet = files["xl/worksheets/sheet1.xml"]
      assert_equal(["A2*2"], sheet.scan(%r{<f[^>]*>([^<]*)</f>}).flatten)
      assert_equal(["A1&gt;5", "1", "10"], sheet.scan(%r{<formula>([^<]*)</formula>}).flatten)
      assert_equal(["MIN(C1:C5)"], sheet.scan(/<cfvo type="formula" val="([^"]*)"/).flatten)
      assert_equal([%w[1 10]], sheet.scan(%r{<formula1>([^<]*)</formula1><formula2>([^<]*)</formula2>}))
      assert_equal(["0.1", "S!$A$1"], files["xl/workbook.xml"].scan(%r{<definedName[^>]*>([^<]*)</definedName>}).flatten)
      assert_equal(["SUM([a])"], files["xl/tables/table1.xml"].scan(%r{<totalsRowFormula>([^<]*)</totalsRowFormula>}).flatten)
      assert_equal(["Table1[[#This Row],[a]]*2"], files["xl/tables/table1.xml"].scan(%r{<calculatedColumnFormula>([^<]*)</calculatedColumnFormula>}).flatten)
    end

    loaded = Xlsxrb.load(StringIO.new(built_bytes))
    sheet = built.sheet(0)
    assert_equal([["A1>5"], %w[1 10], []], sheet.conditional_formats.map(&:formulas))
    assert_equal([%w[1 10]], sheet.data_validations.map { |rule| [rule.formula1, rule.formula2] })
    assert_equal(["0.1", "S!$A$1"], built.defined_names.map(&:value))
    assert_equal(["SUM([a])", "[@a]*2"], sheet.tables[0].columns.flat_map { |column| [column.totals_row_formula, column.calculated_column_formula].compact })
    assert_equal(loaded.sheet(0).conditional_formats, sheet.conditional_formats)
    assert_equal(loaded.sheet(0).data_validations, sheet.data_validations)
    assert_equal(loaded.defined_names, built.defined_names)
  end

  test "a formula that a file holds with a leading = is read as the file holds it" do
    sheet = Xlsxrb::Elements::Worksheet.new(
      name: "S",
      conditional_formats: [{ sqref: "A1:A5", type: :expression, priority: 1, formulas: ["=A1>5"] }],
      data_validations: [{ sqref: "B1:B5", type: :whole, operator: :between, formula1: "=1", formula2: "=10" }]
    )
    workbook = Xlsxrb::Elements::Workbook.new(sheets: [sheet], defined_names: [{ name: "Rate", value: "=0.1" }])
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(workbook)))

    assert_equal([["=A1>5"]], loaded.sheet(0).conditional_formats.map(&:formulas))
    assert_equal([["=1", "=10"]], loaded.sheet(0).data_validations.map { |rule| [rule.formula1, rule.formula2] })
    assert_equal(["=0.1"], loaded.defined_names.map(&:value))
  end

  test "conditional_format in the build API takes the format options a stream takes" do
    dxfs_xml = ->(bytes) { Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes), &:read_all)["xl/styles.xml"][%r{<dxfs.*</dxfs>}m] }
    yellow = { pattern_type: :solid, foreground_color: { rgb: "FFFFFF00" }, background_color: { rgb: "FFFFFF00" } }
    number_format = { number_format_id: 164, format_code: "0.00" }
    {
      { fill: { foreground_color: "FFFF00" } } => { fill: yellow },
      { fill_color: "FFFF00" } => { fill: yellow },
      { fill: { foreground_color: "FFFF00", background_color: "FF0000" } } => { fill: { foreground_color: { rgb: "FFFFFF00" }, background_color: { rgb: "FFFF0000" } } },
      { fill: { foreground_color: { theme: 4 }, pattern_type: :dark_gray } } => { fill: { pattern_type: :dark_gray, foreground_color: { theme: 4 } } },
      { font: { size: 12 } } => { font: { size: 12.0 } },
      { font: { superscript: true } } => { font: { vertical_align: :superscript } },
      { font: { subscript: true, bold: true } } => { font: { bold: true, vertical_align: :subscript } },
      { differential_format: { fill: { foreground_color: "FFFF00" }, protection: { locked: false } } } => { fill: yellow, protection: { locked: false } },
      { font: { size: 12, vertical_align: :subscript, superscript: true } } => { font: { size: 12.0, vertical_align: :subscript } },
      { differential_format: { number_format: number_format, font: { bold: true } } } => { font: { bold: true }, number_format: number_format }
    }.each do |options, dxf|
      definition = lambda do |w|
        w.sheet("Rules") do |s|
          s.row([1])
          s.conditional_format("A1:A5", type: :expression, formulas: "A1>0", **options)
        end
      end
      built = Xlsxrb.build(&definition)
      built_bytes = Xlsxrb.write(built)
      streamed_bytes = Xlsxrb.write(&definition)
      loaded = Xlsxrb.load(StringIO.new(built_bytes))

      assert_equal([dxf], built.styles.differential_formats.map(&:to_h), options.inspect)
      assert_equal(loaded.styles.differential_formats, built.styles.differential_formats, options.inspect)
      assert_equal(loaded.sheets[0].conditional_formats, built.sheets[0].conditional_formats, options.inspect)
      assert_equal(dxfs_xml.call(streamed_bytes), dxfs_xml.call(built_bytes), options.inspect)
    end
  end

  test "a built icon set holds the name of its icons once, as the one read back does" do
    [{ icon_style: :five_arrows }, { "icon_style" => :five_arrows, reverse: nil }].each do |icons|
      built = Xlsxrb.build { |w| w.sheet("Rules") { |s| s.row([1]) || s.conditional_format("A1:A5", type: :icon_set, icon_set: icons) } }
      loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(built)))
      held = built.sheets[0].conditional_formats[0].icon_set
      assert_equal(%i[icon_style thresholds], held.to_h.keys.sort, icons.inspect)
      assert_equal(:five_arrows, held.icon_style, icons.inspect)
      assert_equal(loaded.sheets[0].conditional_formats[0].icon_set, held, icons.inspect)
    end
  end

  test "a built pivot table holds the cell given as destination, as the one read back does" do
    definition = lambda do |w|
      w.sheet("Data") do |s|
        [%w[Region Sales], ["East", 1], ["West", 2]].each { |row| s.row(row) }
        s.pivot_table("A1:B3", row_fields: [0], data_fields: [{ field: 1 }], destination: "G3")
        assert_equal(["G3"], s.pivot_tables.map(&:destination))
      end
    end
    built = Xlsxrb.build(&definition)
    assert_equal(["G3"], built.sheets[0].pivot_tables.map(&:destination))
    assert_equal(["G3"], Xlsxrb.load(StringIO.new(Xlsxrb.write(built))).sheets[0].pivot_tables.map(&:destination))
    assert_equal(["G3"], Xlsxrb.load(StringIO.new(Xlsxrb.write(&definition))).sheets[0].pivot_tables.map(&:destination))
  end

  test "a built data bar given as a Hash holds the thresholds and the color that the file gets, as the one read back does" do
    red = { rgb: "FFFF0000" }
    blue = { rgb: "FF5A8DD4" }
    ends = [{ type: :min }, { type: :max }]
    own = [{ type: :number, value: "1" }, { type: :max }]
    xml = ->(bytes) { Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.read_entry("xl/worksheets/sheet1.xml").force_encoding(Encoding::UTF_8)[%r{<dataBar.*</dataBar>}] } }
    {
      { color: "FF0000" } => [{ thresholds: ends, color: red }, '<dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FFFF0000"/></dataBar>'],
      { "color" => "FF0000", show_value: nil } => [{ thresholds: ends, color: red }, '<dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FFFF0000"/></dataBar>'],
      { show_value: false } => [{ thresholds: ends, color: blue, show_value: false }, '<dataBar showValue="0"><cfvo type="min"/><cfvo type="max"/><color rgb="FF5A8DD4"/></dataBar>'],
      { thresholds: [{ type: :number, value: 1 }, { type: :max }], color: nil } => [{ thresholds: own, color: blue }, '<dataBar><cfvo type="num" val="1"/><cfvo type="max"/><color rgb="FF5A8DD4"/></dataBar>'],
      {} => [{ thresholds: ends, color: blue }, '<dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF5A8DD4"/></dataBar>']
    }.each do |bar, (held, written)|
      definition = ->(w) { w.sheet("Rules") { |s| s.conditional_format("A1:A5", type: :data_bar, data_bar: bar) || s.row([1]) } }
      built = Xlsxrb.build(&definition)
      bytes = Xlsxrb.write(built)
      assert_equal(held, built.sheets[0].conditional_formats[0].data_bar.to_h, bar.inspect)
      assert_equal(Xlsxrb.load(StringIO.new(bytes)).sheets[0].conditional_formats, built.sheets[0].conditional_formats, bar.inspect)
      assert_equal([written, written], [xml.call(bytes), xml.call(Xlsxrb.write(&definition))], bar.inspect)
    end

    # A bar that is false, which the signature of the rule does not allow, is the bar of the file.
    unless defined?(RBS::Test)
      built = Xlsxrb.build { |w| w.sheet("Rules") { |s| s.conditional_format("B1:B5", type: :data_bar, data_bar: false) } }
      assert_equal([{ thresholds: ends, color: blue }], built.sheets[0].conditional_formats.map { |rule| rule.data_bar.to_h })
    end
  end

  test "a built conditional format holds no font or fill option beside its format" do
    definition = lambda do |w|
      w.sheet("Rules") do |s|
        s.row([1])
        s.conditional_format("A1:A5", type: :expression, formulas: "A1>0", differential_format: { font: { bold: true }, protection: { locked: false } }, italic: true, fill_color: "FFFF00")
        s.conditional_format("B1:B5", type: :expression, formulas: "B1>0", differential_format_id: 0)
      end
    end
    built = Xlsxrb.build(&definition)
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(built)))

    yellow = { rgb: "FFFFFF00" }
    assert_equal([{ font: { bold: true, italic: true }, fill: { pattern_type: :solid, foreground_color: yellow, background_color: yellow }, protection: { locked: false } }], built.styles.differential_formats.map(&:to_h))
    assert_equal(
      [
        { sqref: "A1:A5", type: :expression, differential_format_id: 0, priority: 1, formulas: ["A1>0"] },
        { sqref: "B1:B5", type: :expression, differential_format_id: 0, priority: 2, formulas: ["B1>0"] }
      ],
      built.sheets[0].conditional_formats.map(&:to_h)
    )
    assert_equal(loaded.sheets[0].conditional_formats, built.sheets[0].conditional_formats)

    { { bold: true } => "font: of a conditional format is", { differential_format: { protection: { locked: true } } } => "differential_format: of a conditional format is", { bold: true, fill: { foreground_color: "FFFF00" } } => "font: and fill: of a conditional format are" }.each do |format, given|
      assert_rejected("#{given} not written next to differential_format_id:, which is the whole format") { |s, _w| s.conditional_format("B1:B5", type: :expression, formulas: "B1>0", differential_format_id: 0, **format) }
    end
  end

  test "Excel finds the color of the solid fill of a conditional format in the background color" do
    fills = lambda do |**options|
      rule = ->(w) { w.sheet("S") { |s| s.conditional_format("A1", type: :expression, formulas: ["TRUE"], **options) } }
      [Xlsxrb.write(Xlsxrb.build(&rule)), Xlsxrb.write(&rule)].map { |bytes| zip_entry(bytes, "xl/styles.xml")[%r{<dxf>.*</dxf>}] }.uniq
    end
    both = '<fgColor rgb="FFFFFF00"/><bgColor rgb="FFFFFF00"/>'
    solid = ["<dxf><fill><patternFill patternType=\"solid\">#{both}</patternFill></fill></dxf>"]
    format = Xlsxrb::Elements::DifferentialFormat.new(fill: { pattern_type: :solid, foreground_color: "FFFF00" })
    assert_equal(solid, fills.call(fill_color: "FFFF00"))
    assert_equal(solid, fills.call(fill: { pattern_type: :solid, foreground_color: "FFFF00" }))
    locked = "<protection locked=\"0\"/></dxf>"
    assert_equal([solid[0].sub("</dxf>", locked)], fills.call(differential_format: format.with(protection: { locked: false })))
    assert_equal(solid, fills.call(fill: { foreground_color: "FFFF00" }))
    border = { top: { style: :thin } }
    assert_equal(["<dxf><fill><patternFill patternType=\"solid\">#{both}</patternFill></fill><border><top style=\"thin\"/></border></dxf>"], fills.call(differential_format: { fill: { foreground_color: "FFFF00" }, border: border }))
    assert_equal(['<dxf><fill><patternFill patternType="gray125"><fgColor rgb="FFFFFF00"/></patternFill></fill></dxf>'], fills.call(fill: { pattern_type: :gray125, foreground_color: "FFFF00" }))
  end

  test "a conditional format on a text needs no formula in the build API and in a stream" do
    rules = lambda do |w|
      w.sheet("S") do |s|
        s.row(["Error"])
        s.conditional_format("A1:A5", text: "Error", fill_color: :red)
        s.conditional_format("B1:B5") do |rule|
          rule.type = :begins_with
          rule.text = "A"
          rule.bold = true
        end
      end
    end
    built = Xlsxrb.build(&rules)
    [Xlsxrb.write(built), Xlsxrb.write(&rules)].each do |bytes|
      xml = zip_entry(bytes, "xl/worksheets/sheet1.xml")
      assert_include(xml, "<formula>NOT(ISERROR(SEARCH(&quot;Error&quot;,A1)))</formula>")
      assert_include(xml, "<formula>LEFT(B1,LEN(&quot;A&quot;))=&quot;A&quot;</formula>")
      assert_equal(%w[containsText beginsWith], xml.scan(/operator="(\w+)"/).flatten)
      assert_equal(built.sheet(0).conditional_formats, Xlsxrb.load(StringIO.new(bytes)).sheet(0).conditional_formats)
    end
  end

  test "conditional_format with block builder and coordinate targeting in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Formatting") do |s|
        (1..10).each { |i| s.row([i, i * 10]) }
        # Block builder with coordinate targeting
        s.conditional_format(columns: 0..1, rows: 1..9) do |cf|
          cf.type = :cell_is
          cf.operator = :greater_than
          cf.formulas = 50
          cf.bold = true
          cf.fill_color = "FFC7CE"
          cf.font_color = "9C0006"
        end
        # 2-color scale
        s.conditional_format(columns: 0, rows: 0..9) do |cf|
          cf.type = :color_scale
          cf.color_scale = { colors: %w[FFFFFF 5B9BD5] }
        end
        # 4-arrows icon set
        s.conditional_format(columns: 1, rows: 0..9) do |cf|
          cf.type = :icon_set
          cf.icon_set = { icon_style: :four_arrows }
        end
      end
    end

    tmp = Tempfile.new(["facade_cf_block", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)
    entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
    sheet_xml = entries["xl/worksheets/sheet1.xml"]

    assert_match(/sqref="A2:B10"/, sheet_xml)
    assert_match(/type="cellIs"/, sheet_xml)
    assert_match(/operator="greaterThan"/, sheet_xml)
    assert_match(%r{<formula>50</formula>}, sheet_xml)
    # 2-color scale has 2 cfvos
    assert_match(/sqref="A1:A10"/, sheet_xml)
    assert_match(/type="colorScale"/, sheet_xml)
    assert_match(/rgb="FFFFFFFF"/, sheet_xml)
    assert_match(/rgb="FF5B9BD5"/, sheet_xml)
    # 4-arrows icon set has 4 cfvos
    assert_match(/iconSet="4Arrows"/, sheet_xml)
    assert_match(/val="75"/, sheet_xml)
  ensure
    tmp&.close!
  end

  test "conditional_format with block builder in stream API" do
    tmp = Tempfile.new(["facade_cf_stream_block", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("StreamCF") do |s|
        (1..5).each { |i| s.row([i, i * 2]) }
        s.conditional_format("A1:B5") do |cf|
          cf.type = :cell_is
          cf.operator = :between
          cf.formulas = [2, 4]
          cf.bold = true
          cf.fill_color = "FFFF00"
        end
      end
    end

    entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
    sheet_xml = entries["xl/worksheets/sheet1.xml"]
    assert_match(/sqref="A1:B5"/, sheet_xml)
    assert_match(/type="cellIs"/, sheet_xml)
    assert_match(/operator="between"/, sheet_xml)
    assert_match(%r{<formula>2</formula>}, sheet_xml)
    assert_match(%r{<formula>4</formula>}, sheet_xml)
  ensure
    tmp&.close!
  end

  test "conditional_format with extended statistical and error rules across in-memory and streaming" do
    tmp = Tempfile.new(["facade_cf_extended_roundtrip", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("CfTest") do |s|
        (1..10).each { |i| s.row([i, i * 10]) }

        # Block with top10
        s.conditional_format("A1:A10") do |cf|
          cf.rank = 5
          cf.percent = true
          cf.bottom = true
          cf.bold = true
        end

        # Block with above_average
        s.conditional_format("B1:B10") do |cf|
          cf.above_average = true
          cf.equal_average = true
          cf.standard_deviation = 1
          cf.fill_color = "00FF00"
        end

        # Options with time_period
        s.conditional_format("C1:C10", time_period: :last7_days, bold: true)

        # Options with contains_errors
        s.conditional_format("D1:D10", type: :contains_errors, fill_color: "FF0000")
      end
    end

    entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
    sheet_xml = entries["xl/worksheets/sheet1.xml"]

    # Top10
    assert_match(/type="top10"/, sheet_xml)
    assert_match(/rank="5"/, sheet_xml)
    assert_match(/percent="1"/, sheet_xml)
    assert_match(/bottom="1"/, sheet_xml)

    # AboveAverage
    assert_match(/type="aboveAverage"/, sheet_xml)
    assert_match(/equalAverage="1"/, sheet_xml)
    assert_match(/stdDev="1"/, sheet_xml)

    # TimePeriod
    assert_match(/type="timePeriod"/, sheet_xml)
    assert_match(/timePeriod="last7Days"/, sheet_xml)

    # ContainsErrors
    assert_match(/type="containsErrors"/, sheet_xml)

    # Read back through reader
    rules = Xlsxrb::Ooxml::Reader.new(tmp.path).conditional_formats(sheet: 0)
    top10_rule = rules.find { |r| r[:type] == "top10" }
    assert_not_nil(top10_rule)
    assert_equal(5, top10_rule[:rank])
    assert_equal(true, top10_rule[:percent])
    assert_equal(true, top10_rule[:bottom])

    avg_rule = rules.find { |r| r[:type] == "aboveAverage" }
    assert_not_nil(avg_rule)
    assert_equal(true, avg_rule[:equal_average])
    assert_equal(1, avg_rule[:standard_deviation])

    tp_rule = rules.find { |r| r[:type] == "timePeriod" }
    assert_not_nil(tp_rule)
    assert_equal("last7Days", tp_rule[:time_period])

    err_rule = rules.find { |r| r[:type] == "containsErrors" }
    assert_not_nil(err_rule)
  ensure
    tmp&.close!
  end

  test "row and column grouping and outline_properties in streaming write" do
    tmp = Tempfile.new(["facade_outline_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("GroupSheet") do |s|
        s.outline_properties(summary_below: true, summary_right: false, show_outline_symbols: true, apply_styles: true)
        s.group_columns("B".."D", outline_level: 1, collapsed: true, hidden: true)

        s.row(["Header A", "B", "C", "D"])
        s.group_rows(outline_level: 1, collapsed: true, hidden: true) do
          s.row(["Detail 1", 10, 20, 30])
          s.row(["Detail 2", 40, 50, 60])
        end
        s.row(["Summary", 50, 70, 90])
      end
    end

    entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
    sheet_xml = entries["xl/worksheets/sheet1.xml"]

    # OutlinePr
    assert_match(/<outlinePr[^>]+applyStyles="1"/, sheet_xml)
    assert_match(/<outlinePr[^>]+summaryBelow="1"/, sheet_xml)
    assert_match(/<outlinePr[^>]+summaryRight="0"/, sheet_xml)
    assert_match(/<outlinePr[^>]+showOutlineSymbols="1"/, sheet_xml)

    # Columns
    assert_match(/<col[^>]+min="2"[^>]+max="2"[^>]+outlineLevel="1"[^>]+collapsed="1"/, sheet_xml)
    assert_match(/<col[^>]+min="4"[^>]+max="4"[^>]+outlineLevel="1"[^>]+collapsed="1"/, sheet_xml)

    # Rows (rows 2 and 3 are grouped)
    assert_match(/<row[^>]+r="2"[^>]+collapsed="1"[^>]+outlineLevel="1"/, sheet_xml)
    assert_match(/<row[^>]+r="3"[^>]+collapsed="1"[^>]+outlineLevel="1"/, sheet_xml)

    # Reader inspection
    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    outline_pr = reader.outline_properties(sheet: 0)
    assert_equal(true, outline_pr[:summary_below])
    assert_equal(false, outline_pr[:summary_right])
    assert_equal(true, outline_pr[:show_outline_symbols])
    assert_equal(true, outline_pr[:apply_styles])

    # Streaming read
    Xlsxrb.read(tmp.path) do |sheet|
      assert_equal(Xlsxrb::Elements::OutlineProperties.new(**outline_pr), sheet.outline_properties)
    end
  ensure
    tmp&.close!
  end

  test "row and column grouping and outline_properties in in-memory build" do
    wb = Xlsxrb.build do |w|
      w.sheet("BuildGroupSheet") do |s|
        s.outline_properties(summary_below: false, summary_right: true, show_outline_symbols: false)
        s.group_columns(0..2, outline_level: 2, collapsed: false)

        s.row(["Header 1", "Header 2", "Header 3"])
        s.group_rows(outline_level: 1, collapsed: true, hidden: true) do
          s.row(["Row 1", "R1C2", "R1C3"])
          s.row(["Row 2", "R2C2", "R2C3"])
        end
        s.row(["Summary Row", "", ""])
      end
    end

    tmp = Tempfile.new(["facade_outline_build", ".xlsx"])
    Xlsxrb.write(tmp.path, wb)

    entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
    sheet_xml = entries["xl/worksheets/sheet1.xml"]

    assert_match(/<outlinePr[^>]+summaryBelow="0"/, sheet_xml)
    assert_match(/<outlinePr[^>]+summaryRight="1"/, sheet_xml)
    assert_match(/<outlinePr[^>]+showOutlineSymbols="0"/, sheet_xml)
    assert_match(/<row[^>]+r="2"[^>]+collapsed="1"/, sheet_xml)
    assert_match(/<row[^>]+r="3"[^>]+collapsed="1"/, sheet_xml)

    # DOM inspection
    ws = wb.sheets.first
    assert_equal(Xlsxrb::Elements::OutlineProperties.new(summary_below: false, summary_right: true, show_outline_symbols: false), ws.outline_properties)
    assert_equal(ws.outline_properties, Xlsxrb.load(tmp.path).sheet(0).outline_properties)

    reloaded_rows = Xlsxrb.load(tmp.path).sheet(0).rows
    assert_equal([false, true, true, false], reloaded_rows.map(&:collapsed?))
    resaved_rows = Xlsxrb.load(StringIO.new(Xlsxrb.write(Xlsxrb.load(tmp.path)))).sheet(0).rows
    assert_equal([false, true, true, false], resaved_rows.map(&:collapsed?))
  ensure
    tmp&.close!
  end

  test "build keeps the threaded comments of styled cells" do
    wb = Xlsxrb.build do |w|
      w.style(:b, bold: true)
      w.sheet("S") do |s|
        s.row(%w[styled plain], cell_styles: [:b, nil])
        s.threaded_comment("A1", "on a styled cell", author: "x")
        s.threaded_comment("B1", "on a plain cell", author: "x")
      end
    end

    cells = wb.sheets.first.rows.first.cells
    assert_equal(["on a styled cell"], cells[0].threaded_comments.map(&:text))
    assert_equal(["on a plain cell"], cells[1].threaded_comments.map(&:text))
  end

  test "column best_fit and collapsed flags are preserved across builders and readers" do
    live_build_cols = nil
    wb = Xlsxrb.build do |w|
      w.sheet("Cols") do |s|
        s.column(0, width: 15, best_fit: true, collapsed: true)
        s.column(1, width: 20, best_fit: false, collapsed: false)
        live_build_cols = s.columns.map { |c| [c.index, c.best_fit?, c.collapsed?] }
        s.row(%w[A B])
      end
    end
    assert_equal([[0, true, true], [1, false, false]], live_build_cols)

    tmp_build = Tempfile.new(["col_flags_build", ".xlsx"])
    tmp_stream = Tempfile.new(["col_flags_stream", ".xlsx"])
    begin
      Xlsxrb.write(tmp_build.path, wb)

      live_stream_cols = nil
      Xlsxrb.write(tmp_stream.path) do |w|
        w.sheet("Cols") do |s|
          s.column(0, width: 15, best_fit: true, collapsed: true)
          s.column(1, width: 20, best_fit: false, collapsed: false)
          live_stream_cols = s.columns.map { |c| [c.index, c.best_fit?, c.collapsed?] }
          s.row(%w[A B])
        end
      end
      assert_equal([[0, true, true], [1, false, false]], live_stream_cols)

      [tmp_build.path, tmp_stream.path].each do |path|
        loaded_cols = Xlsxrb.load(path).sheet(0).columns.map { |c| [c.index, c.best_fit?, c.collapsed?] }
        assert_equal([[0, true, true], [1, false, false]], loaded_cols)

        Xlsxrb.read(path) do |stream_sheet|
          stream_cols = stream_sheet.columns.map { |c| [c.index, c.best_fit?, c.collapsed?] }
          assert_equal([[0, true, true], [1, false, false]], stream_cols)

          mat_cols = stream_sheet.load.columns.map { |c| [c.index, c.best_fit?, c.collapsed?] }
          assert_equal([[0, true, true], [1, false, false]], mat_cols)
        end
      end
    ensure
      tmp_build&.close!
      tmp_stream&.close!
    end
  end

  test "table autoFilter presence and absence roundtrip across build, stream, load, read, and to_data" do
    populate = lambda do |wb|
      wb.sheet("Tables") do |s|
        s.row(%w[A B C X Y Z])
        s.row([1, 2, 3, 4, 5, 6])
        s.row([7, 8, 9, 10, 11, 12])
        s.row(["T", 8, 12, "T", 15, 18])
        s.table("A1:C4", columns: %w[A B C], name: "WithFilter")
        s.table("D1:F4", columns: %w[X Y Z], name: "NoFilter", auto_filter: false)
      end
    end

    mem_bytes = Xlsxrb.write(Xlsxrb.build(&populate))
    stream_bytes = Xlsxrb.write(&populate)

    [mem_bytes, stream_bytes].each do |bytes|
      loaded = Xlsxrb.load(StringIO.new(bytes))
      assert_equal("A1:C4", loaded.sheet(0).tables[0].auto_filter.ref)
      assert_nil(loaded.sheet(0).tables[1].auto_filter)

      Xlsxrb.read(StringIO.new(bytes)) do |stream_sheet|
        assert_equal("A1:C4", stream_sheet.tables[0].auto_filter.ref)
        assert_nil(stream_sheet.tables[1].auto_filter)
      end

      resaved_bytes = Xlsxrb.write(loaded)
      resaved_entries = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(resaved_bytes)).read_all
      assert_include(resaved_entries.fetch("xl/tables/table1.xml"), '<autoFilter ref="A1:C4"/>')
      refute_includes(resaved_entries.fetch("xl/tables/table2.xml"), "<autoFilter")

      reloaded = Xlsxrb.load(StringIO.new(resaved_bytes))
      assert_equal("A1:C4", reloaded.sheet(0).tables[0].auto_filter.ref)
      assert_nil(reloaded.sheet(0).tables[1].auto_filter)
    end
  end

  test "Xlsxrb.load and Xlsxrb.read reject type_cast: and leave date and time values as serials by default" do
    bytes = Xlsxrb.write do |w|
      w.style(:d, number_format: "yyyy-mm-dd")
      w.style(:dt, number_format: "yyyy-mm-dd hh:mm:ss")
      %w[One Two].each do |name|
        w.sheet(name) do |s|
          s.row([Date.new(2026, 4, 1), Time.utc(2026, 4, 1, 9, 30, 0), 123], cell_styles: [:d, :dt, nil])
        end
      end
    end
    serials = [46_113, 46_113.395833333336, 123]
    typed = [Date.new(2026, 4, 1), Time.utc(2026, 4, 1, 9, 30, 0), 123]
    cell_values = ->(sheet) { sheet.each_row.flat_map { |row| row.cells.map(&:value) } }

    loaded = Xlsxrb.load(StringIO.new(bytes))
    assert_equal([serials, serials], loaded.sheets.map { |sheet| cell_values.call(sheet) })
    assert_equal([typed], loaded.sheet(0).each_row_values(type_cast: true).to_a)

    unless defined?(RBS::Test)
      [true, false].each do |flag|
        assert_raise(ArgumentError, "Xlsxrb.load type_cast: #{flag}") { Xlsxrb.load(StringIO.new(bytes), type_cast: flag) }
        assert_raise(ArgumentError, "Xlsxrb.read type_cast: #{flag}") { Xlsxrb.read(StringIO.new(bytes), type_cast: flag) { |sheet| sheet } }
      end
    end

    streamed = []
    Xlsxrb.read(StringIO.new(bytes)) do |sheet|
      assert_false(sheet.respond_to?(:type_cast?))
      streamed << [cell_values.call(sheet), sheet.each_row_values.to_a, sheet.each_row_values(type_cast: true).to_a, cell_values.call(sheet.load)]
    end
    assert_equal([[serials, [serials], [typed], serials]] * 2, streamed)
  end

  # =====================================================
  # Drawings
  # =====================================================

  test "chart title given as a Hash names the chart frame by its text in build and stream" do
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.row(%w[k a])
        s.row(["x", 1])
        s.chart(:column, from_column: 4, from_row: 0, to_column: 10, to_row: 12) do |c|
          c.title(text: "Bar <Title>", font: { bold: true })
          c.series(name: "A", categories: "S!$A$2:$A$2", values: "S!$B$2:$B$2")
        end
        s.chart(:column, from_column: 4, from_row: 14, to_column: 10, to_row: 26) do |c|
          c.title(font: { bold: true })
          c.series(name: "A", categories: "S!$A$2:$A$2", values: "S!$B$2:$B$2")
        end
      end
    end

    [Xlsxrb.write(Xlsxrb.build(&definition)), Xlsxrb.write(&definition)].each do |bytes|
      drawing = zip_entry(bytes, "xl/drawings/drawing1.xml")
      assert_equal(['name="Bar &lt;Title&gt;"', 'name="Chart"'], drawing.scan(/<xdr:cNvPr [^>]*>/).map { |tag| tag[/name="[^"]*"/] })
      charts = Xlsxrb.load(StringIO.new(bytes)).sheet(0).charts
      assert_equal(["Bar <Title>", "Chart"], charts.map(&:name))
      assert_equal("Bar <Title>", charts.first.title.text)
    end
  end

  test "chart number format given as a String is written for the category axis and the data labels" do
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.row(%w[k a])
        s.row(["x", 1])
        s.chart(:column, from_column: 4, from_row: 0, to_column: 10, to_row: 12) do |c|
          c.series(name: "A", categories: "S!$A$2:$A$2", values: "S!$B$2:$B$2")
          c.category_axis(number_format: "General")
          c.value_axis(number_format: "0.0")
          c.data_labels(number_format: '0.0"<kg>"', show_value: true, labels: [{ index: 0, number_format: "0.00", show_value: true }])
        end
      end
    end

    [Xlsxrb.write(Xlsxrb.build(&definition)), Xlsxrb.write(&definition)].each do |bytes|
      chart = zip_entry(bytes, "xl/charts/chart1.xml")
      assert_equal(['formatCode="0.00"', 'formatCode="0.0&quot;&lt;kg&gt;&quot;"', 'formatCode="General"', 'formatCode="0.0"'],
                   chart.scan(/<c:numFmt [^>]*>/).map { |tag| tag[/formatCode="[^"]*"/] })
      loaded = Xlsxrb.load(StringIO.new(bytes)).sheet(0).charts.first
      assert_equal("General", loaded.category_axis.number_format.format_code)
    end
  end

  test "chart options given in the title Hash and the axis Hashes are written in build and stream" do
    series = [{ categories: "S!$A$1:$A$1", values: "S!$B$1:$B$1" }, { categories: "S!$A$1:$A$1", values: "S!$C$1:$C$1", secondary_axis: true }]
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.row(["x", 1, 2])
        s.chart(:combo, series: series, title: { text: "T", overlay: true },
                        category_axis: { auto: false, label_offset: 50, tick_label_skip: 2, tick_mark_skip: 3, no_multi_level_labels: true },
                        secondary_value_axis: { fill: { color: "EEEEEE" } })
        s.chart(:combo, series: series, title: { text: "T" }, category_axis: { auto: true, no_multi_level_labels: false },
                        secondary_value_axis: { fill: { none: true } })
      end
    end

    [Xlsxrb.write(Xlsxrb.build(&definition)), Xlsxrb.write(&definition)].each do |bytes|
      first, second = (1..2).map { |index| zip_entry(bytes, "xl/charts/chart#{index}.xml") }
      { first => 1, second => 0 }.each do |chart, flag|
        assert_include(chart[%r{<c:title>.*?</c:title>}m], "<c:overlay val=\"#{flag}\"/>")
        assert_include(chart, "<c:auto val=\"#{1 - flag}\"/>")
        assert_include(chart, "<c:noMultiLvlLbl val=\"#{flag}\"/>")
      end
      assert_include(first, '<c:lblOffset val="50"/><c:tickLblSkip val="2"/><c:tickMarkSkip val="3"/>')
      assert_include(first.scan(%r{<c:valAx>.*?</c:valAx>}m).last, '<c:spPr><a:solidFill><a:srgbClr val="EEEEEE"/></a:solidFill></c:spPr>')
      assert_include(second.scan(%r{<c:valAx>.*?</c:valAx>}m).last, "<c:spPr><a:noFill/></c:spPr>")
    end
  end

  test "the field of view of a chart is given and read in degrees, and written in half degrees" do
    views = { 15 => 30, 22.5 => 45, 0 => 0, 120 => 240, 0.3 => 1 }
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.row([1])
        views.each_key { |degrees| s.chart(:column3d, view_3d: { perspective: degrees }, series: [{ values: "S!$A$1:$A$1" }]) }
      end
    end
    [Xlsxrb.write(Xlsxrb.build(&definition)), Xlsxrb.write(&definition)].each do |bytes|
      parts = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes), &:read_all)
      assert_equal(views.values.map(&:to_s), (1..views.size).map { |number| parts["xl/charts/chart#{number}.xml"][/<c:perspective val="([^"]*)"/, 1] })
      loaded = Xlsxrb.load(StringIO.new(bytes))
      read = loaded.sheet(0).charts.map(&:view_3d)
      assert_equal([15.0, 22.5, 0.0, 120.0, 0.5], read.map(&:perspective))
      # A changed chart is written from its attributes.
      sheet = loaded.sheet(0)
      changed = loaded.with(sheets: [sheet.with(charts: sheet.charts.map { |chart| chart.with(gap_width: 7) })])
      assert_equal(read, Xlsxrb.load(StringIO.new(Xlsxrb.write(changed))).sheet(0).charts.map(&:view_3d))
    end
  end

  test "chart options set through plot_area, chart_space, view_3d, and plot_visible_only are written in build and stream" do
    series = [{ categories: "S!$A$1:$A$1", values: "S!$B$1:$B$1" }]
    layout = { x: 0.1, y: 0.1, width: 0.5, height: 0.5 }
    print_settings = { page_setup: { orientation: :landscape } }
    area = { fill: { color: "FF0000" }, line: { color: "00FF00", width: 1, dash: :dash }, layout: layout }
    space = { fill: { color: "0000FF" }, line: { color: "00FFFF", width: 2, dash: :dot }, font: { bold: true } }
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.row(["x", 1])
        s.chart(:bar3d, series: series, rounded_corners: true, protection: { chart_object: true }, print_settings: print_settings) do |c|
          c.plot_area(**area)
          c.chart_space(**space)
          c.style = 5
          c.view_3d(rotation_x: 20, right_angle_axes: true)
          c.plot_visible_only = false
          c.data_labels(show_legend_key: true, show_value: true)
        end
        s.chart(:bar3d, series: series, plot_area: area, chart_space: space, rounded_corners: true, style: 5,
                        protection: { chart_object: true }, print_settings: print_settings, view_3d: { rotation_x: 20, right_angle_axes: true },
                        plot_visible_only: false, data_labels: { show_legend_key: true, show_value: true })
        s.chart(:bar3d, series: series, plot_area: { fill: { none: true } }, chart_space: { fill: { none: true } }, rounded_corners: false, plot_visible_only: true)
      end
    end

    [Xlsxrb.write(Xlsxrb.build(&definition)), Xlsxrb.write(&definition)].each do |bytes|
      from_builder, from_keywords, empty = (1..3).map { |index| zip_entry(bytes, "xl/charts/chart#{index}.xml") }
      assert_equal(from_keywords, from_builder)
      ['<c:roundedCorners val="1"/>', '<c:style val="5"/>', '<c:protection><c:chartObject val="1"/></c:protection>', '<c:rotX val="20"/>',
       '<c:rAngAx val="1"/>', '<c:plotVisOnly val="0"/>', '<c:showLegendKey val="1"/><c:showVal val="1"/>', '<a:srgbClr val="FF0000"/>',
       '<a:ln w="12700"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill><a:prstDash val="dash"/></a:ln>', '<a:srgbClr val="0000FF"/>',
       '<a:ln w="25400"><a:solidFill><a:srgbClr val="00FFFF"/></a:solidFill><a:prstDash val="dot"/></a:ln>', '<c:x val="0.1"/>',
       '<a:defRPr b="1"/>', '<c:pageSetup orientation="landscape"/>'].each { |xml| assert_include(from_builder, xml) }
      assert_equal(2, empty.scan("<a:noFill/>").size)
      assert_include(empty, '<c:roundedCorners val="0"/>')
      assert_include(empty, '<c:plotVisOnly val="1"/>')
      assert_not_include(empty, "<c:dLbls>")
    end
  end

  def chart_keywords_with_spelled_out_names
    labels = { number_format: "0.0", show_value: true, show_category_name: true, show_series_name: true }
    trendline = { type: :linear, display_r_squared: true, display_equation: true, label: { number_format: "0.00" } }
    {
      bar_direction: :bar, series_lines: true,
      pivot_formats: [{ index: 0 }], title: { text: "T", layout: { x: 0.1, y: 0.1, width: 0.5, height: 0.2 } },
      plot_area: { layout: { x: 0.1, y: 0.2, width: 0.8, height: 0.7, width_mode: :edge, height_mode: :factor } },
      legend: { layout: { x: 0.7, width: 0.2, height_mode: :edge }, entries: [{ index: 1, delete: true }] },
      show_data_labels_over_max: true, frame_no_group: true,
      data_labels: { **labels, labels: [{ index: 0, **labels }] },
      category_axis: { number_format: "0", tick_label_position: :low, tick_label_skip: 2, label_alignment: :left, label_offset: 50, no_multi_level_labels: true },
      value_axis: { number_format: "0.0", tick_label_position: :high, display_units: { built_in_unit: :thousands, label: { font: { bold: true } } } },
      secondary_value_axis: { number_format: "0.00", tick_label_position: :none, display_units: { custom_unit: 500 } },
      view_3d: { rotation_x: 10, rotation_y: 20, height_percent: 80, right_angle_axes: true },
      data_table: { show_horizontal_border: true, show_vertical_border: false },
      print_settings: { page_margins: { left: 0.5, right: 0.5, top: 1, bottom: 1, header: 0.2, footer: 0.2 } },
      series: [
        { categories: "S!$A$1:$A$1", values: "S!$B$1:$B$1", category_ref_type: :number, data_labels: labels, trendlines: [trendline],
          error_bars: { value_type: :percentage, value: 5 } },
        { categories: "S!$A$1:$A$1", values: "S!$C$1:$C$1", secondary_axis: true, trendlines: [trendline], data_points: [{ index: 0, explosion: 5 }] }
      ]
    }
  end

  # The keywords that a combo chart has no place for, by a type that has one.
  def chart_keywords_of_other_types
    {
      surface: { series_axis: { tick_label_position: :next_to, tick_label_skip: 3 }, band_formats: [{ index: 0 }] },
      bubble: { show_negative_bubbles: true }, of_pie: { split_type: :custom, split_position: 2, custom_split: [1] }, line: { high_low_lines: true }
    }
  end

  test "a series name is written as a reference when it refers to a cell and as text otherwise, and is read back" do
    references = {
      "S!$B$1" => "S!$B$1", "s!B1" => "s!B1", "Other!$A$1:$B$1" => "Other!$A$1:$B$1", "'S'!$B$1" => "'S'!$B$1", "'It''s'!A1" => "'It''s'!A1", "=S!$B$1" => "S!$B$1", "[0]!Total" => "[0]!Total",
      "S!Total" => "S!Total", "(S!$A$1,S!$B$1)" => "(S!$A$1,S!$B$1)", "[1]Book!$A$1" => "[1]Book!$A$1", "#REF!" => "#REF!", "S!#REF!" => "S!#REF!", :"S!$B$1" => "S!$B$1"
    }
    texts = ["Total Sales", "Revenue", "Q1", "$B$1", "Wow! Sales", "Wow!Sales", "S! x", "Sales (all!)", "'24", "[Draft] A", "=Total", "売上 & <b>", :Revenue]
    names = references.keys + texts
    book = lambda do |w|
      w.sheet("S") do |s|
        s.row(%w[x Header])
        s.row(["a", 1])
        s.chart(:line, series: names.map { |name| { name: name, categories: "S!$A$2", values: "S!$B$2" } })
      end
    end
    [Xlsxrb.write(Xlsxrb.build(&book)), StringIO.new("".b).tap { |io| Xlsxrb.write(io, &book) }.string].each do |bytes|
      series = zip_entry(bytes, "xl/charts/chart1.xml").scan(%r{<c:tx>(.*?)</c:tx>}m).flatten
      assert_equal(references.values, series.first(references.size).map { |tx| tx[%r{\A<c:strRef><c:f>(.*?)</c:f>}, 1].gsub("&apos;", "'") })
      assert_equal(texts.map { |text| "<c:v>#{text.to_s.gsub("&", "&amp;").gsub("<", "&lt;").gsub(">", "&gt;").gsub("'", "&apos;")}</c:v>" }, series.drop(references.size))
      expected = references.values + texts.map(&:to_s)
      loaded = Xlsxrb.load(StringIO.new(bytes))
      assert_equal(expected, loaded.sheets.first.charts.first.series.map(&:name))
      assert_equal(expected, Xlsxrb.read(StringIO.new(bytes)) { |sheet| break sheet.charts.first.series.map(&:name) })
      again = zip_entry(Xlsxrb.write(without_kept_parts(loaded)), "xl/charts/chart1.xml").scan(%r{<c:tx>(.*?)</c:tx>}m).flatten
      assert_equal(series.map { |tx| tx[%r{<c:(?:f|v)>.*?</c:(?:f|v)>}] }, again.map { |tx| tx[%r{<c:(?:f|v)>.*?</c:(?:f|v)>}] })
    end
  end

  test "header_footer raises for a text of the first or even pages without the flag that shows it" do
    {
      { first_header: "F" } => "header_footer first_header: is shown only with different_first: true",
      { first_header: "F", first_footer: "G" } => "header_footer first_header: and first_footer: is shown only with different_first: true",
      { even_footer: "E", first_footer: "G" } => "header_footer first_footer: is shown only with different_first: true",
      { even_header: "E", different_first: true } => "header_footer even_header: is shown only with different_odd_even: true"
    }.each do |given, message|
      assert_rejected(message) { |s, _w| s.header_footer(**given) }
      assert_rejected(message, before: ->(s, _w) { s.header_footer(odd_header: "O") }) { |s, _w| s.header_footer = given }
    end
    # A flag that is given as false is meant, and a header that was read may have a text that its file does not show.
    [{ first_header: "F", different_first: true }, { first_header: "F", different_first: false }, { even_header: "E", different_odd_even: true }, { odd_header: "O" },
     { different_first: true }, { first_header: nil }].each do |given|
      write = ->(w) { [->(s) { s.header_footer(**given) }, ->(s) { s.header_footer = given }].each_with_index { |set, index| w.sheet("S#{index}", &set) } }
      Xlsxrb.build(&write)
      Xlsxrb.write(StringIO.new, &write)
    end
    read = ->(w) { w.sheet("S") { |s| s.header_footer = Xlsxrb::Elements::HeaderFooter.new(first_header: "F") } }
    [Xlsxrb.build(&read), Xlsxrb.load(StringIO.new(Xlsxrb.write(&read)))].each { |workbook| assert_equal("F", workbook[0].header_footer.first_header) }
  end

  test "pivot_table takes its column_fields as a list" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    rows = ->(s, _w) { [%w[R Q V], ["a", "q", 1]].each { |row| s.row(row) } }
    call = ->(columns) { ->(s, _w) { s.pivot_table("S!A1:C2", field_names: %w[R Q V], row_fields: ["R"], column_fields: columns, data_fields: ["V"], destination: "E1") } }
    ["Q", 1].each { |columns| assert_rejected("pivot_table column_fields: takes an Array of fields, got #{columns.inspect}", before: rows, &call.call(columns)) }
    [->(block) { Xlsxrb.write(Xlsxrb.build(&block)) }, ->(block) { Xlsxrb.write(&block) }].each do |write|
      listed, set, none, empty = [["Q"], Set["Q"], nil, []].map { |columns| zip_entry(write.call(->(w) { w.sheet("S") { |s| [rows, call.call(columns)].each { |part| part.call(s, w) } } }), "xl/pivotTables/pivotTable1.xml") }
      assert_equal([listed, none], [set, empty])
      assert_not_equal(listed, none)
    end
  end

  test "a series takes grouping in every form a chart takes a series, and writes it for its group" do
    bars = { type: :bar, values: "S!$B$1", grouping: :stacked }
    line = { type: :line, values: "S!$C$1" }
    forms = {
      "keyword" => ->(s) { s.chart(:bar, bar_direction: :column, series: [bars, line]) },
      "series" => ->(s) { s.chart(:bar, bar_direction: :column) { |c| [bars, line].each { |ser| c.series(**ser) } } },
      "series=" => ->(s) { s.chart(:bar, bar_direction: :column) { |c| c.series = [bars, line] } },
      "block" => lambda do |s|
        s.chart(:bar, bar_direction: :column) do |c|
          c.series(type: :bar, values: "S!$B$1") do |ser|
            ser.grouping = :stacked
            assert_equal(:stacked, ser.grouping)
          end
          c.series(**line) { |ser| assert_nil(ser.grouping) }
        end
      end
    }
    parts = forms.transform_values { |form| zip_entry(Xlsxrb.write(Xlsxrb.build(&one_sheet_with_chart(&form))), "xl/charts/chart1.xml") }
    parts.each do |name, xml|
      assert_equal(%w[stacked standard], xml.scan(/<c:grouping val="(\w+)"/).flatten, name)
      assert_equal(parts["keyword"], xml, name)
    end
    rejected = {
      "keyword" => ->(s) { s.chart(:bar, bar_direction: :column, series: [{ **bars, grouping: :piled }]) },
      "series" => ->(s) { s.chart(:bar, bar_direction: :column) { |c| c.series(**bars, grouping: :piled) } },
      "block" => ->(s) { s.chart(:bar, bar_direction: :column) { |c| c.series { |ser| ser.grouping = :piled } } }
    }
    rejected.each { |name, form| assert_match(/grouping/, assert_raises(ArgumentError, name) { Xlsxrb.build(&one_sheet_with_chart(&form)) }.message) }
  end

  test "read gives a threaded comment as load does, whether or not it is resolved" do
    io = StringIO.new("".b)
    Xlsxrb.write(io) do |w|
      w.sheet("S") do |s|
        s.threaded_comment("A1", "open")
        s.threaded_comment("A2", "closed", resolved: true)
      end
    end
    bytes = io.string
    loaded = Xlsxrb.load(StringIO.new(bytes)).sheets.first.threaded_comments
    read = Xlsxrb.read(StringIO.new(bytes)) { |sheet| break sheet.threaded_comments }
    assert_equal(loaded.map(&:to_h), read.map(&:to_h))
    assert_equal([false, true], read.map(&:resolved?))
    assert_equal([false, true], read.map { |comment| comment.to_h.key?(:resolved) })
  end

  test "show_data_as of a pivot table takes a Symbol for each value of the file format" do
    symbols = {
      normal: "normal", difference: "difference", percent: "percent", percent_difference: "percentDiff", run_total: "runTotal",
      percent_of_row: "percentOfRow", percent_of_column: "percentOfCol", percent_of_total: "percentOfTotal", index: "index"
    }
    written = lambda do |form, value|
      sheets = lambda do |w|
        w.sheet("S") do |s|
          [%w[R V], ["a", 1]].each { |row| s.row(row) }
          s.pivot_table("S!A1:B2", field_names: %w[R V], row_fields: ["R"], data_fields: [{ field: "V", show_data_as: value, base_field: "R" }], destination: "D1")
        end
      end
      io = StringIO.new("".b)
      form == :build ? Xlsxrb.write(io, Xlsxrb.build(&sheets)) : Xlsxrb.write(io, &sheets)
      io.string
    end
    shown = ->(bytes) { zip_entry(bytes, "xl/pivotTables/pivotTable1.xml")[/showDataAs="(\w+)"/, 1] }
    %i[build stream].each do |form|
      symbols.each do |symbol, token|
        bytes = nil
        assert_equal("", capture_warnings { bytes = written.call(form, symbol) })
        assert_equal(token, shown.call(bytes))
        again = nil
        assert_equal("", capture_warnings { again = Xlsxrb.write(without_kept_parts(Xlsxrb.load(StringIO.new(bytes)))) })
        assert_equal(token, shown.call(again))
      end
      assert_raise(ArgumentError.new('Invalid show_data_as: "runTotal" of pivot_table data_fields; use :run_total')) { written.call(form, "runTotal") }
    end
  end

  test "a build and a stream write the same for an option that is nil, false, empty, or under its old name" do
    before = lambda do |options|
      lambda do |w|
        w.sheet("S") { |s| options.call(s, w) || [%w[a b], [1, 2], [nil, nil]].each { |row| s.row(row) } }
      end
    end
    after = lambda do |options|
      lambda do |w|
        w.sheet("S") { |s| [%w[a b], [1, 2], [nil, nil]].each { |row| s.row(row) } && options.call(s, w) }
      end
    end
    styled = ->(**options) { ->(w) { w.style("h", **options) || w.sheet("S") { |s| s.row([1], cell_styles: [:h]) } } }
    sheet = "xl/worksheets/sheet1.xml"
    styles = "xl/styles.xml"
    table = "xl/tables/table1.xml"
    {
      styled.call(font_name: nil) => [styles, '<fonts count="1">'], styled.call(font_name: nil, bold: true) => [styles, '<font><b/><sz val="11"/><name val="Calibri"/></font>'],
      styled.call(wrap_text: false) => [styles, 'xfId="0"/></cellXfs>'], styled.call(align_horizontal: nil, indent: 1) => [styles, '<alignment indent="1"/>'],
      after.call(->(s, _w) { s.header_footer(odd_header: nil, odd_footer: "") }) => [sheet, "</sheetData></worksheet>"],
      after.call(->(s, _w) { s.header_footer(odd_header: "", odd_footer: "x") }) => [sheet, "<headerFooter><oddFooter>x</oddFooter></headerFooter>"],
      before.call(->(s, _w) { s.sheet_properties(code_name: "", sync_ref: "") }) => [sheet, "relationships\"><sheet"],
      after.call(->(s, _w) { s.conditional_format("A1", type: :duplicate_values, bold: nil, italic: true) }) => [styles, "<dxf><font><i/></font></dxf>"],
      ->(w) { w.sheet("S") { |s| s.row([1], custom_height: true) } } => [sheet, '<row r="1" customHeight="1">'],
      after.call(->(s, _w) { s.sheet_protection(sheet: nil, allow_sort: true) }) => [sheet, '<sheetProtection sheet="1"'],
      after.call(->(s, _w) { s.table("A1:B3", columns: %w[a b], style_info: nil) }) => [table, 'showRowStripes="1"'],
      after.call(->(s, _w) { s.table("A1:B3", columns: %w[a b], totals_row_shown: true) }) => [table, 'totalsRowCount="1"'],
      after.call(->(s, _w) { s.sparkline_group(sparklines: [{ sqref: "C1", formula: "S!A1:B1" }], manual_max: 9, manual_min: 1, display_empty_cells_as: :zero) }) => [sheet, 'displayEmptyCellsAs="zero" manualMax="9" manualMin="1"']
    }.each_with_index do |(define, (part, expected)), index|
      files = []
      capture_warnings { files.push(Xlsxrb.write(Xlsxrb.build(&define)), Xlsxrb.write(&define)) }
      built, streamed = files.map { |bytes| zip_entry(bytes, part).sub(%r{<sheetViews>.*</sheetViews>}, "") }
      assert_equal(built, streamed, "case #{index}")
      assert_include(built, expected)
    end
  end

  test "a pane that was split before it was frozen is read as frozen, and a split keeps its fraction" do
    bytes = Xlsxrb.write do |w|
      w.sheet("F") { |s| s.freeze_pane(row: 1, column: 2) }
      w.sheet("S") { |s| s.split_pane(x_split: 60.025, y_split: 15) }
    end
    frozen = rewrite_entry(bytes, "xl/worksheets/sheet1.xml") { |xml| xml.sub('state="frozen"', 'state="frozenSplit"') }
    read = lambda do |file, &block|
      streamed = []
      Xlsxrb.read(StringIO.new(file)) { |sheet| streamed << block.call(sheet) }
      Xlsxrb.load(StringIO.new(file)).sheets.map { |sheet| block.call(sheet) }.tap { |loaded| assert_equal(loaded, streamed) }
    end
    panes = ->(sheet) { [sheet.freeze_pane&.then { |pane| [pane.row, pane.column, pane.state] }, sheet.split_pane&.then { |pane| [pane.x_split, pane.y_split, pane.state] }] }
    assert_equal([[[1, 2, :frozen], nil], [nil, [60.025, 15, :split]]], read.call(bytes, &panes))
    # It was read as a split at 2 and 1 twentieths of a point.
    assert_equal([[1, 2, :frozen_split], nil], read.call(frozen, &panes)[0])
    saved = Xlsxrb.write(Xlsxrb.load(StringIO.new(frozen)))
    assert_include(zip_entry(saved, "xl/worksheets/sheet1.xml"), 'state="frozenSplit"')
    assert_include(zip_entry(saved, "xl/worksheets/sheet2.xml"), '<pane xSplit="1200.5" ySplit="300" state="split"/>')
  end

  test "a table that is built has the values of the one read from its file" do
    workbook = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        [["a", "b", nil, "c", "d"], [1, 2, nil, 3, 4]].each { |values| s.row(values) }
        s.table("A1:B2", columns: [{ name: "a" }, "b"], totals_row_count: 0, auto_filter: false)
        s.table("D1:E2") do |t|
          t.column("c")
          t.column("d", totals_row_label: "x")
        end
        s.print_options(grid_lines: false)
        s.sheet_protection(allow_select_locked_cells: true, allow_select_unlocked_cells: true)
      end
    end
    held = [workbook, Xlsxrb.load(StringIO.new(Xlsxrb.write(workbook)))].map { |book| book.sheet(0) }
    assert_equal([[[1, 2], [1, 2]]] * 2, held.map { |sheet| sheet.tables.map { |table| table.columns.map(&:id) } })
    assert_equal([[nil, nil]] * 2, held.map { |sheet| [sheet.tables[0].totals_row_count, sheet.tables[0].auto_filter] })
    assert_equal([[nil, nil, nil]] * 2, held.map { |sheet| [sheet.print_options.to_h[:grid_lines], sheet.sheet_protection.to_h[:allow_select_locked_cells], sheet.sheet_protection.to_h[:allow_select_unlocked_cells]] })
  end

  test "the distances of a split are in points in build, stream, load, and read" do
    { 33.3 => "666", 0.07 => "1.4", 100 => "2000", 12.345 => "246.9", 0.01 => "0.2", 1584.05 => "31681" }.each do |points, stored|
      definition = ->(w) { w.sheet("S") { |s| s.split_pane(x_split: points, y_split: points) } }
      assigned = ->(w) { w.sheet("S") { |s| s.split_pane = Xlsxrb::Elements::SplitPane.new(x_split: points, y_split: points) } }
      built = Xlsxrb.build(&definition)
      files = [built, Xlsxrb.build(&assigned)].map { |workbook| Xlsxrb.write(workbook) } + [definition, assigned].map { |block| Xlsxrb.write(&block) }
      files << Xlsxrb.write(without_kept_parts(Xlsxrb.load(StringIO.new(files.first))))
      assert_equal([%(<pane xSplit="#{stored}" ySplit="#{stored}" state="split"/>)] * 5, files.map { |file| zip_entry(file, "xl/worksheets/sheet1.xml")[%r{<pane[^>]*/>}] })
      Xlsxrb.read(StringIO.new(files.first)) do |streamed|
        [built.sheet(0), Xlsxrb.load(StringIO.new(files.last)).sheet(0), streamed].each { |sheet| assert_equal([points.to_f] * 2, [sheet.split_pane.x_split, sheet.split_pane.y_split]) }
      end
    end
  end

  test "print_options writes that the grid lines are not set" do
    [true, false].zip([nil, '<printOptions gridLinesSet="0"/>']).each do |value, xml|
      definition = ->(w) { w.sheet("S") { |s| s.print_options(grid_lines_set: value) } }
      [Xlsxrb.write(Xlsxrb.build(&definition)), Xlsxrb.write(&definition)].each do |bytes|
        assert_equal(xml, zip_entry(bytes, "xl/worksheets/sheet1.xml")[/<printOptions[^>]*>/])
        assert_equal(value, Xlsxrb.load(StringIO.new(bytes)).sheet("S").print_options&.grid_lines_set? != false)
      end
    end
  end

  test "sheet_view raises for a view and a zoom that are not written" do
    messages = { workbook_view_id: 1, zoom_scale_normal: 9, zoom_scale_page_layout_view: 1, zoom_scale_sheet_layout_view: 5 }.to_h do |key, value|
      problem = key == :workbook_view_id ? "a workbook has one view, 0" : "a zoom is 10 to 400, or 0 for none"
      [{ key => value }, "sheet_view #{key}: #{value} is not written; #{problem}"]
    end
    messages.each do |options, message|
      assert_rejected(message) { |s, _w| s.sheet_view(**options) }
      assert_rejected(message) { |s, _w| s.sheet_view = options }
    end
    [{ workbook_view_id: 0, zoom_scale_normal: 0, zoom_scale_page_layout_view: 10 }, { zoom_scale: 10 }].each { |options| assert_equal([], sheet_notes { |s| s.sheet_view(**options) }) }
  end

  test "the edit_as of a loaded shape is the Symbol that a shape takes" do
    bytes = Xlsxrb.write { |w| w.sheet("S") { |s| s.shape(edit_as: :one_cell) } }
    shape = Xlsxrb.load(StringIO.new(bytes)).sheet("S").shapes[0]
    assert_equal(:one_cell, shape.to_h[:edit_as])
  end

  test "a built table has the names that it is written with" do
    [{}, { name: "T" }, { display_name: "D" }, { name: "T", display_name: "D" }].zip([%w[Table2 Table2], %w[T T], %w[Table2 D], %w[T D]]).each do |options, names|
      built = Xlsxrb.build do |w|
        w.sheet("S") do |s|
          s.row(%w[a b])
          s.row([1, 2])
          s.table("A1:A2", columns: ["a"])
          s.table("B1:B2", columns: ["b"], **options)
        end
      end
      assert_equal(names, built.sheet("S").tables[1].then { |table| [table.name, table.display_name] })
      assert_equal(built.sheet("S").tables, Xlsxrb.load(StringIO.new(Xlsxrb.write(built))).sheet("S").tables)
    end
  end

  test "a table is written without a style, as it is read" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    style = ->(bytes) { zip_entry(bytes, "xl/tables/table1.xml")[/<tableStyleInfo[^>]*>/] }
    definition = ->(w) { w.sheet("S") { |s| s.row(["a"]) || s.row([1]) || s.table("A1:A2", columns: ["a"], name: "T", style_info: false) } }
    built = Xlsxrb.build(&definition)
    [Xlsxrb.write(built), Xlsxrb.write(&definition)].each do |bytes|
      assert_nil(style.call(bytes))
      loaded = Xlsxrb.load(StringIO.new(bytes))
      assert_nil(loaded.sheet("S").tables[0].style_info)
      assert_equal(built.sheet("S").tables, loaded.sheet("S").tables)
      # It took the default style when it was written again.
      assert_nil(style.call(Xlsxrb.write(loaded)))
    end
    # A style can have flags and no name.
    bytes = Xlsxrb.write { |w| w.sheet("S") { |s| s.row(["a"]) || s.row([1]) || s.table("A1:A2", columns: ["a"]) } }
    loaded = Xlsxrb.load(StringIO.new(bytes))
    sheet = loaded.sheet("S")
    unnamed = loaded.with(sheets: [sheet.with(tables: [sheet.tables[0].with(style_info: { show_row_stripes: false })])])
    assert_equal('<tableStyleInfo showRowStripes="0"/>', style.call(Xlsxrb.write(unnamed)))
    # It has none either when the table is made again.
    table = Xlsxrb.load(StringIO.new(Xlsxrb.write(unnamed))).sheet("S").tables[0]
    again = ->(w) { w.sheet("S") { |s| s.row(["a"]) || s.row([1]) || s.table(**table.to_h) } }
    assert_equal(table, Xlsxrb.build(&again).sheet("S").tables[0])
    assert_equal(['<tableStyleInfo showRowStripes="0"/>'] * 2, [Xlsxrb.write(Xlsxrb.build(&again)), Xlsxrb.write(&again)].map(&style))
    # A table without an id is a new one, and gets the default name.
    fresh = ->(w) { w.sheet("S") { |s| s.row(["a"]) || s.row([1]) || s.table(**table.to_h.except(:id)) } }
    assert_equal(['<tableStyleInfo name="TableStyleMedium2" showRowStripes="0"/>'] * 2, [Xlsxrb.write(Xlsxrb.build(&fresh)), Xlsxrb.write(&fresh)].map(&style))
  end

  test "a file whose table has attributes that a table does not hold is read" do
    bytes = Xlsxrb.write { |w| w.sheet("S") { |s| s.row(["a"]) || s.row([1]) || s.table("A1:A2", columns: ["a"], name: "T") } }
    given = rewrite_entry(bytes, "xl/tables/table1.xml") { |xml| xml.sub(" ref=", ' published="1" insertRow="1" insertRowShift="1" connectionId="2" tableType="queryTable" ref=') }
    tables = Xlsxrb.load(StringIO.new(bytes)).sheet("S").tables
    assert_equal(tables, Xlsxrb.load(StringIO.new(given)).sheet("S").tables)
    streamed = nil
    Xlsxrb.read(StringIO.new(given)) { |sheet| streamed = sheet.tables }
    assert_equal(tables, streamed)
  end

  test "an unknown option in the style of a table and an id that is no number raise" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    rows = ->(s, _w) { s.row(["a"]) || s.row([1]) }
    { { style_info: { zz: 1, "name" => "TableStyleLight1" } } => "keyword :zz for table style_info is not written to the file", { id: 0 } => "table id: takes an Integer in 1..4294967295, got 0" }.each do |options, message|
      assert_rejected(message, before: rows) { |s, _w| s.table("A1:A2", columns: ["a"], **options) }
    end
    [->(definition) { Xlsxrb.write(Xlsxrb.build(&definition)) }, ->(definition) { Xlsxrb.write(&definition) }].each do |write|
      xml = zip_entry(write.call(->(w) { w.sheet("S") { |s| rows.call(s, w) || s.table("A1:A2", columns: ["a"], style_info: { "name" => "TableStyleLight1" }) } }), "xl/tables/table1.xml")
      assert_include(xml, '<tableStyleInfo name="TableStyleLight1" showRowStripes="1"/>')
      assert_include(xml, '<autoFilter ref="A1:A2"/>')
    end
  end

  test "a drawing that gives only its start ends after it" do
    calls = {
      chart: ->(s, **place) { s.chart(type: :line, series: [{ values: "S!$A$1:$A$2" }], **place) },
      image: ->(s, **place) { s.image(DRAWING_TEST_PNG, **place) }, shape: ->(s, **place) { s.shape(**place) }
    }
    calls.zip([[[0, 20, 10, 35], [30, 0, 40, 15]], [[0, 20, 5, 30], [30, 0, 35, 10]], [[0, 20, 5, 25], [30, 0, 35, 5]]]).each do |(kind, call), expected|
      definition = lambda do |w|
        w.sheet("S") do |s|
          call.call(s, from_row: 20)
          call.call(s, from_column: 30)
        end
      end
      [Xlsxrb.write(Xlsxrb.build(&definition)), Xlsxrb.write(&definition)].each do |bytes|
        drawings = Xlsxrb.load(StringIO.new(bytes)).sheet("S").public_send(:"#{kind}s")
        assert_equal(expected, drawings.map { |drawing| [drawing.from_column, drawing.from_row, drawing.to_column, drawing.to_row] }, kind.to_s)
      end
    end
  end

  test "a mistake in the format of a conditional format is reported where it is given" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    rule = { type: :cell_is, operator: :equal, formulas: ["1"] }
    build = ->(definition) { Xlsxrb.write(Xlsxrb.build(&definition)) }
    stream = ->(definition) { Xlsxrb.write(&definition) }
    { { font_color: "zz" } => 'invalid color rgb: "zz"', { fill_color: "zz" } => 'invalid color rgb: "zz"', { font: { color: "zz" } } => 'invalid color rgb: "zz"', { fill: { foreground_color: "zz" } } => 'invalid color rgb: "zz"',
      { differential_format: { number_format: "0.0" } } => 'conditional_format differential_format number_format: takes a Hash of number_format_id: and format_code:, got "0.0"',
      { font: { zz: 1 } } => "unknown keyword: :zz for Xlsxrb::Elements::Font", { fill: { zz: 1 } } => "unknown keyword: :zz for Xlsxrb::Elements::Fill", { differential_format: { zz: 1 } } => "unknown keyword: :zz for Xlsxrb::Elements::DifferentialFormat",
      { differential_format: { border: { "zz" => 1 } } } => "unknown keyword: :zz for Xlsxrb::Elements::Border", { differential_format: { font: { color: "zz" }, border: {} } } => 'invalid color rgb: "zz"' }.each do |options, message|
      assert_rejected(message) { |s, _w| s.conditional_format("A1", **rule, **options) }
    end
    { { font: { "bold" => true } } => "<font><b/></font>", { differential_format: { "border" => { "top" => { "style" => :thin } } } } => '<border><top style="thin"/></border>' }.each do |options, xml|
      [build, stream].each { |write| assert_include(zip_entry(write.call(->(w) { w.sheet("S") { |s| s.row([1]) || s.conditional_format("A1", **rule, **options) } }), "xl/styles.xml"), xml) }
    end
  end

  test "the format of a conditional format takes the border and rejects the values that a style does" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    outcomes = lambda do |**options|
      write = ->(w) { w.sheet("S") { |s| s.row([1]) || s.conditional_format("A1", type: :expression, formulas: "A1>0", **options) } }
      [-> { Xlsxrb.write(Xlsxrb.build(&write)) }, -> { Xlsxrb.write(&write) }].map do |run|
        bytes = nil
        warnings = capture_warnings { bytes = run.call }
        [zip_entry(bytes, "xl/styles.xml")[%r{<dxfs.*</dxfs>}m], warnings.scan(/DEPRECATION\] (.*)/).flatten]
      end
    end
    # A side given by its line alone, and all sides at once, as border: of a style takes them.
    long = { left: { style: :thin }, right: { style: :thin }, top: { style: :thin }, bottom: { style: :thin } }
    assert_equal(outcomes.call(differential_format: { border: long }), outcomes.call(differential_format: { border: { all: :thin } }))
    assert_equal(outcomes.call(differential_format: { border: { top: { style: :thin } } }), outcomes.call(differential_format: { border: { top: :thin } }))
    assert_equal([[]] * 2, outcomes.call(differential_format: { border: { top: :thin, left: { style: :thin, color: "FF0000" } } }).map(&:last))
    [{ border: { top: "x" } }, { border: { top: 1.5 } }, { border: { top: :zzz } }, { border: "x" }, { font: 5 }, { alignment: [1] }, { protection: true }].each do |dxf|
      assert_raise(ArgumentError, dxf.inspect) { outcomes.call(differential_format: dxf) }
    end
    { { font: { size: "big" } } => "font: ", { differential_format: { border: { top: { style: "thin" } } } } => "border: ", { differential_format: { alignment: { wrap_text: 1 } } } => "alignment: ", { differential_format: { protection: { locked: "no" }, border: {} } } => "protection: " }.each do |options, part|
      messages = %i[build write].map { |way| rejection { Xlsxrb.public_send(way) { |w| w.sheet("S") { |s| s.conditional_format("A1", type: :expression, formulas: "A1>0", **options) } } } }
      assert_equal(1, messages.uniq.size, options.inspect)
      assert_match(/\Aconditional_format #{part}/, messages[0])
    end
  end

  test "a threshold without type: raises, since Excel does not open a file with it" do
    { color_scale: { thresholds: [{ value: 1 }, { type: :max }], colors: %w[FF0000 00FF00] }, data_bar: { thresholds: [{ value: 1 }, { type: :max }] } }.each do |type, part|
      assert_refused_by_excel("The conditional format on A1 has an entry of thresholds: without type:") { |s, _w| s.conditional_format("A1", type: type, type => part) }
    end
  end

  test "a table takes the columns that were read, and checks the options of a column" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    outcomes = lambda do |options = {}, &block|
      write = ->(w) { w.sheet("S") { |s| s.row(%w[a b]) || s.row([1, 2]) || s.table("A1:B2", **options, &block) } }
      [-> { Xlsxrb.write(Xlsxrb.build(&write)) }, -> { Xlsxrb.write(&write) }].map do |run|
        bytes = nil
        warnings = capture_warnings { bytes = run.call }
        [zip_entry(bytes, "xl/tables/table1.xml"), warnings.scan(/DEPRECATION\] (.*)/).flatten]
      end
    end
    given = [{ name: "a", calculated_column_formula: "1+1", totals_row_label: "Total" }, { name: "b", totals_row_function: :sum }]
    expected = outcomes.call({ columns: given })
    assert_equal([[], []], expected.map(&:last))
    read = Xlsxrb.load(StringIO.new(Xlsxrb.write { |w| w.sheet("S") { |s| s.row(%w[a b]) || s.row([1, 2]) || s.table("A1:B2", columns: given) } })).sheets[0].tables[0]
    assert_equal(expected, outcomes.call({ columns: read.columns }))
    assert_equal(expected, outcomes.call { |table| table.columns = read.columns })
    assert_equal(expected, outcomes.call { |table| read.columns.each { |column| table.column(column) } })

    on = 'column "a" of the table on A1:B2'
    {
      { id: "7" } => 'table column id: takes an Integer in 1..4294967295, got "7"',
      { data_differential_format_id: "1" } => 'table column data_differential_format_id: takes an Integer in 0..4294967295, got "1"',
      { totals_row_label: false } => "table column totals_row_label: takes a String or a Symbol, got false"
    }.each { |options, message| assert_rejected(message) { |s, _w| s.table("A1:B2", columns: [{ name: "a", **options }, "b"]) } }
    {
      { header_row_differential_format_id: 0 } => "The #{on} has header_row_differential_format_id:, a format of its header cell; format the cell itself",
      { header_row_cell_style: "Normal" } => "The #{on} has header_row_cell_style:, a format of its header cell; format the cell itself",
      { formula: "SUM(1;2)" } => "The formula \"SUM(1;2)\" of the #{on} has a semicolon, where a file has a comma between arguments",
      { totals_row_formula: "" } => "The #{on} has an empty formula",
      { unique_name: "x" * 256 } => "The unique_name of the #{on} has 256 characters, more than 255",
      { totals_row_label: "x" * 32_768 } => "The totals_row_label of the #{on} has 32768 characters, more than 32767"
    }.each { |options, problem| assert_refused_by_excel(problem, before: ->(s, _w) { s.row(%w[a b]) && nil }) { |s, _w| s.table("A1:B2", columns: [{ name: "a", **options }, "b"]) } }
    assert_equal([true, true], outcomes.call({ columns: [{ name: "a", formula: false, totals_row_formula: true }, "b"] }).map { |xml, _| xml.include?("<calculatedColumnFormula>FALSE</calculatedColumnFormula><totalsRowFormula>TRUE</totalsRowFormula>") })
    assert_rejected("table style_info show_row_stripes: takes true or false, got 1") { |s, _w| s.table("A1:B2", columns: %w[a b], style_info: { name: "TableStyleLight1", show_row_stripes: 1 }) }
  end

  test "an index of a differential format that the workbook does not have raises" do
    write = lambda do |formats|
      lambda do |w|
        w.sheet("S") do |s|
          s.row(%w[a b c]) || s.row([1, 2, 3])
          s.conditional_format("A2", type: :expression, formulas: "A2>0", differential_format_id: 1)
          s.table("A1:B2", columns: [{ name: "a", data_differential_format_id: 1 }, { name: "b", totals_row_differential_format_id: 2 }])
        end
        w.sheet("T") do |s|
          s.auto_filter = "A1:B3"
          s.filter_column(1, { type: :color_filter, differential_format_id: 1 })
          s.sort_state("A2:B3", conditions: [{ ref: "A2:A3", sort_by: :cell_color, differential_format_id: 1 }])
          # A later sheet adds the formats that an earlier one names.
          formats.each { |color| s.conditional_format("C1", type: :expression, formulas: "C1>0", font: { color: color }) }
        end
      end
    end
    run = ->(strict, formats) { %i[build write].map { |way| rejection { Xlsxrb.public_send(way, strict_excel_mode: strict, &write.call(formats)) } } }
    named = ["The conditional format on A2 has differential_format_id: 1", 'The column "a" of the table on A1:B2 has data_differential_format_id: 1', 'The column "b" of the table on A1:B2 has totals_row_differential_format_id: 2',
             "The filter of column 1 has differential_format_id: 1", "The sort condition on A2:A3 has differential_format_id: 1"]
    refused = ". Excel does not open a file with it"
    assert_equal(["#{named[0]}, and the workbook has no such format#{refused}"] * 2, run.call(true, []))
    assert_equal(["#{named[0]}, and the workbook has the formats 0..0#{refused}"] * 2, run.call(true, %w[FF0000]))
    assert_equal(["#{named[2]}, and the workbook has the formats 0..1#{refused}"] * 2, run.call(true, %w[FF0000 00FF00]))
    assert_equal([nil] * 2, run.call(true, %w[FF0000 00FF00 0000FF]))
    assert_equal([nil] * 2, run.call(false, []))
    book = nil
    Xlsxrb.build(strict_excel_mode: false) { |w| w.sheet("S") }.then { |empty| book = empty }
    sheets = Xlsxrb.build(strict_excel_mode: false, &write.call([])).sheets
    assert_equal(named.map { |text| "#{text}, and the workbook has no such format" }, book.with(sheets: sheets).errors.map(&:message))
  end

  # Returns what the block writes when built and when streamed, each with its warnings, without
  # the names of the methods that give them.
  def built_and_streamed(part, &block)
    write = lambda do |w|
      w.sheet("S") do |s|
        s.row(%w[a b])
        s.row([1, 2])
        block.call(s)
      end
    end
    [-> { Xlsxrb.write(Xlsxrb.build(&write)) }, -> { Xlsxrb.write(&write) }].map do |call|
      file = nil
      warnings = capture_warnings { file = call.call }.scan(/DEPRECATION\] (.*)/).flatten
      [read_part(file, part), warnings]
    end
  end

  def read_part(file, part)
    Xlsxrb::Ooxml::ZipReader.open(StringIO.new(file)) { |zip| zip.read_entry(part) }
  end

  test "a value set in the block of a rule or a table is checked as the one of the keyword is" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    rows = ->(s) { [%w[a b], [1, 2]].each { |row| s.row(row) } }
    rule = { type: :top10, rank: 3 }
    {
      ->(o, s, &b) { s.table("A1:B2", columns: %w[a b], **o, &b) } => ["xl/tables/table1.xml", { auto_filter: 1, totals_row_shown: "x" }],
      ->(o, s, &b) { s.conditional_format("A2", **rule, **o, &b) } => ["xl/worksheets/sheet1.xml", { stop_if_true: 1, pivot: 1, percent: "x", bottom: 1 }],
      ->(o, s, &b) { s.conditional_format("A2", type: :contains_text, text: "x", **o, &b) } => ["xl/worksheets/sheet1.xml", { font_name: 5 }],
      ->(o, s, &b) { s.data_validation("A2", type: :custom, formula1: "1", **o, &b) } => ["xl/worksheets/sheet1.xml", { allow_blank: 1, hide_drop_down: 1, show_input_message: 1, show_error_message: 1, prompt: 1, prompt_title: 1, error: 1, error_title: 1 }]
    }.each do |call, (part, values)|
      values.each do |key, value|
        message = rejection { Xlsxrb.build { |w| w.sheet("S") { |s| call.call({ key => value }, s) } } }
        assert_not_nil(message, key)
        assert_rejected(message, before: ->(s, _w) { rows.call(s) }) { |s, _w| call.call({ key => value }, s) }
        assert_rejected(message, before: ->(s, _w) { rows.call(s) }) { |s, _w| call.call({}, s) { |b| b.public_send(:"#{key}=", value) } }
      end
      # nil is no value, as it is for the keyword.
      (values.keys - [:auto_filter]).each do |key|
        assert_equal(built_and_streamed(part) { |s| call.call({}, s) }, built_and_streamed(part) { |s| call.call({}, s) { |b| b.public_send(:"#{key}=", nil) } }, key)
      end
    end
  end

  test "a rule without a type has the one that its options tell" do
    part = "xl/worksheets/sheet1.xml"
    { color_scale: { color_scale: { colors: %w[FF0000 00FF00] } }, data_bar: { data_bar: { color: "FF0000" } }, icon_set: { icon_set: { icon_style: :three_arrows } },
      cell_is: { operator: :equal, formulas: "1" }, expression: { formulas: "A2>1", fill: { foreground_color: "FFFF00" } } }.each do |type, options|
      expected = built_and_streamed(part) { |s| s.conditional_format("A2", type: type, **options) }
      assert_equal([[], []], expected.map(&:last), type)
      assert_equal(expected, built_and_streamed(part) { |s| s.conditional_format("A2", **options) }, type)
    end
  end

  test "a table takes its range as ref: alone" do
    options = { columns: %w[a b], name: "T" }
    expected = built_and_streamed("xl/tables/table1.xml") { |s| s.table("A1:B2", **options) }
    assert_equal([[], []], expected.map(&:last))
    assert_equal(expected, built_and_streamed("xl/tables/table1.xml") { |s| s.table(ref: "A1:B2", **options) })
    assert_equal(expected, built_and_streamed("xl/tables/table1.xml") { |s| s.table(ref: "A1:B2", **options) { |b| b.name = "T" } })
    assert_raise(ArgumentError.new("table ref must be provided")) { Xlsxrb.build { |w| w.sheet("S") { |s| s.table(**options) } } }
  end

  # Returns the links, the comments, and the threaded comments of a sheet that is built and one
  # that is streamed, and the warnings.
  def written_notes(&block)
    write = lambda do |w|
      w.sheet("S") do |s|
        s.row(["v"])
        block.call(s)
      end
    end
    [-> { Xlsxrb.write(Xlsxrb.build(&write)) }, -> { Xlsxrb.write(&write) }].map do |call|
      file = nil
      warnings = capture_warnings { file = call.call }.scan(/DEPRECATION\] (.*)/).flatten
      sheet = Xlsxrb.load(StringIO.new(file)).sheet(0)
      [sheet.hyperlinks, sheet.comments, sheet.threaded_comments, warnings]
    end
  end

  test "a comment, a threaded comment, and a link that were read give their options" do
    note = Xlsxrb.comment("t", author: "B", visible: true)
    id = "{11111111-2222-3333-4444-555555555555}"
    first = written_notes do |s|
      s.comment("A1", "t", author: "B", visible: true, from_column: 2, from_column_offset: 0, from_row: 1, from_row_offset: 0, to_column: 5, to_column_offset: 3, to_row: 6, to_row_offset: 4)
      s.threaded_comment("B1", "q", author: "C", created: Time.utc(2024, 1, 2, 3, 4, 5), id: id, resolved: true)
      s.hyperlink("A1", "https://example.com/", display: "D", tooltip: "T")
    end
    again = written_notes do |s|
      s.comment("A1", first[0][1][0])
      s.threaded_comment("B1", first[0][2][0])
      s.hyperlink("A1", first[0][0][0])
    end
    assert_equal(first, again)
    assert_equal([[]] * 4, (first + again).map(&:last))
    assert_equal([["t", "B", true], ["C", id, true]], [[note.text, note.author, note.visible?], [first[0][2][0].author, first[0][2][0].id, first[0][2][0].resolved?]])
    assert_equal([[["t", "B", true]]] * 2, written_notes { |s| s.comment("A1", note) }.map { |_, comments| comments.map { |comment| [comment.text, comment.author, comment.visible?] } })
    # A keyword gives what the object lacks. One that differs from it is not written.
    link = Xlsxrb.hyperlink("https://example.com/", tooltip: "T")
    assert_equal([["https://example.com/", "D", "T"]] * 2, written_notes { |s| s.hyperlink("A1", link, tooltip: "T", display: "D") }.map { |links, *| [links[0].url, links[0].display, links[0].tooltip] })
    assert_rejected("keyword :tooltip for hyperlink is not written to the file; use that of the hyperlink given") { |s, _w| s.hyperlink("A1", link, tooltip: "U") }
    assert_rejected("keyword :author for comment is not written to the file; use that of the comment given") { |s, _w| s.comment("A1", note, author: "Z") }
  end

  test "a comment or a link of another type raises" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    text = "takes a String or a Symbol or a finite number"
    [true, [1], {}].each do |value|
      assert_rejected("comment text: #{text}, got #{value.inspect}") { |s, _w| s.comment("A1", value) }
      assert_rejected("threaded_comment text: #{text}, got #{value.inspect}") { |s, _w| s.threaded_comment("A1", value) }
      assert_rejected("hyperlink url: takes a String or a Symbol, got #{value.inspect}") { |s, _w| s.hyperlink("A1", value) }
      %i[display tooltip location].each { |key| assert_rejected("hyperlink #{key}: #{text}, got #{value.inspect}") { |s, _w| s.hyperlink("A1", "https://example.com/", key => value) } }
    end
    require "uri"
    taken = written_notes do |s|
      s.hyperlink("A1", URI("https://example.com/"), display: 5)
      s.comment("A1", 5)
      s.threaded_comment("B1", :word)
    end
    assert_equal([["https://example.com/", "5", ["5"], ["word"], []]] * 2, taken.map { |links, comments, threads, warnings| [links[0].url, links[0].display, comments.map(&:text), threads.map(&:text), warnings] })
    built = Xlsxrb.build { |w| w.sheet("S") { |s| s.hyperlink("A1", URI("https://example.com/"), display: 5) } }
    assert_equal(["https://example.com/", "5"], built.sheets[0].hyperlinks.flat_map { |link| [link.url, link.display] })
  end

  test "a comment, a link, and an image are found by each form of the reference of their cell" do
    file = Xlsxrb.write do |w|
      w.sheet("S") do |s|
        s.row([1, 2, 3])
        s.hyperlink("B2:C3", "https://example.com/range")
        s.hyperlink("C3", "https://example.com/cell")
        s.comment("A1", "t")
        s.threaded_comment("C1", "q")
        s.image(MINIMAL_PNG, extension: "png", from_column: 0, from_row: 0)
      end
    end
    loaded = Xlsxrb.load(StringIO.new(file)).sheet(0)
    Xlsxrb.read(StringIO.new(file)) do |streamed|
      [loaded, streamed].each do |sheet|
        warnings = capture_warnings do
          [["A1"], ["$a$1"], [:A1], [0, 0], [0, "A"]].each do |place|
            assert_equal(["t", 1], [sheet.comment(*place).text, sheet.images_at(*place).size], place.inspect)
          end
          [["C1"], ["$C$1"], [0, 2]].each { |place| assert_equal(%w[q q], [sheet.threaded_comment(*place).text, sheet.threaded_comments_at(*place)[0].text]) }
          urls = [["B2"], ["$C$2"], [2, 1], ["B2:C3"], ["$b$2:$c$3"], ["C3"], ["A2"], ["D2"], ["B1"], ["B4"], ["B2:B3"]].map { |place| sheet.hyperlink(*place) }.map { |link| link.url[/\w+\z/] if link }
          assert_equal((["range"] * 5) + ["cell"] + ([nil] * 5), urls)
        end
        assert_equal("", warnings)
      end
    end
  end

  test "asking a sheet about what is no cell raises" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    file = Xlsxrb.write { |w| w.sheet("S") { |s| s.row([1]) } }
    loaded = Xlsxrb.load(StringIO.new(file)).sheet(0)
    Xlsxrb.read(StringIO.new(file)) do |streamed|
      [loaded, streamed].each do |sheet|
        %i[comment hyperlink threaded_comment threaded_comments_at images_at].each do |name|
          kind = name == :hyperlink ? "a cell or a range" : "a cell"
          [nil, "", 0, "A", "S!A1", "A1:", "A1:B2:C3", ("A1:B2" unless name == :hyperlink)].uniq.each do |place|
            assert_equal("#{name} takes the reference of #{kind}, got #{place.inspect}", rejection { sheet.public_send(name, place) })
          end
          [-1, nil, "0"].each do |row|
            assert_equal("#{name} takes the index of a row from 0 with a column, got #{row.inspect}", rejection { sheet.public_send(name, row, 0) })
          end
        end
      end
    end
  end

  test "a row is padded without losing a cell" do
    row = Xlsxrb.build { |w| w.sheet("S") { |s| s.row([1, nil, 3]) } }.sheet(0).rows[0]
    assert_equal([[1, nil, 3]] * 5, [nil, 0, 2, "A", :c].map { |last| row.padded(max_column: last).cells.map(&:value) })
    assert_equal([[1, nil, 3, nil, nil]] * 3, [4, "E", :e].map { |last| row.padded(max_column: last).cells.map(&:value) })
  end

  test "a defined name is found by a Symbol" do
    workbook = Xlsxrb.build do |w|
      w.sheet("S") { |s| s.row([1]) }
      w.defined_name("Total", "S!$A$1")
    end
    assert_equal(["Total"] * 2, ["Total", :Total].map { |name| workbook.defined_name(name).name })
  end

  test "each, each_row, each_row_values, and each_cell return their receiver with a block, and an Enumerator that does without one" do
    file = Xlsxrb.write { |w| %w[S T].each { |name| w.sheet(name) { |s| [1, nil, 3].each { |value| s.row([value].compact) } } } }
    workbook = Xlsxrb.load(StringIO.new(file))
    rows = %i[each each_row each_row_values each_cell]
    receivers = [[workbook, %i[each]], [workbook.sheet(0), rows], [workbook.sheet(0).rows.first, %i[each each_cell]], [Xlsxrb::Elements::RichText.new(runs: [{ text: "a" }]), %i[each]]]
    check = lambda do |receiver, methods|
      methods.each do |name|
        given = 0
        assert_same(receiver, receiver.public_send(name) { given += 1 }, "#{receiver.class}##{name}")
        assert_operator(given, :>, 0)
        assert_same(receiver, receiver.public_send(name).each { given -= 1 }, "#{receiver.class}##{name}")
        assert_equal(0, given)
      end
    end
    receivers.each { |receiver, methods| check.call(receiver, methods) }
    assert_equal(2, workbook.each.size)
    [{ trim_empty_rows: true, pad_empty_rows: true, pad_empty_cells: true }, {}].each do |options|
      rows.each { |name| assert_same(workbook.sheet(0), workbook.sheet(0).public_send(name, **options) { |part| part }) }
      Xlsxrb.read(StringIO.new(file)) { |sheet| rows.each { |name| assert_same(sheet, sheet.public_send(name, **options) { |part| part }) } }
      Xlsxrb.read(StringIO.new(file), max_cells: 100) { |sheet| rows.each { |name| assert_same(sheet, sheet.public_send(name, **options) { |part| part }) } }
    end
    Xlsxrb.read(StringIO.new(file)) do |sheet|
      check.call(sheet, rows)
      sheet.each_row(pad_empty_cells: true) { |row| assert_same(row, row.each { |cell| cell }) }
      sheet.each_row { |row| 2.times { [-> { row.each { |cell| cell } }, -> { row.each_cell { |cell| cell } }].each { |use| assert_same(row, use.call) } && row.cells } }
    end
  end

  test "a defined name of a workbook has the name of the sheet that it is local to" do
    build = lambda do |w|
      %w[A B C].each { |name| w.sheet(name) { |s| s.print_area = "A1:B2" } }
      w.defined_name("Local", "B!$A$1", scope: "B")
      w.defined_name("Global", "A!$A$1")
    end
    built = Xlsxrb.build(&build)
    read = Xlsxrb.load(StringIO.new(Xlsxrb.write(&build)))
    scopes = ->(workbook) { workbook.defined_names.to_h { |name| [name.value, [name.local_sheet_id, name.local_sheet_name]] } }
    areas = %w[A B C].each_with_index.to_h { |name, index| ["'#{name}'!$A$1:$B$2", [index, name]] }
    [built, read].each { |workbook| assert_equal({ "B!$A$1" => [1, "B"], "A!$A$1" => [nil, nil], **areas }, scopes.call(workbook)) }
    assert_equal([[1, "New"], [1, "New"]], scopes.call(read.rename_sheet("B", "New")).values_at("New!$A$1", "'New'!$A$1:$B$2"))
    assert_equal([[1, "B"], [2, "A"], [0, "C"]], scopes.call(read.with(sheets: read.sheets.reverse)).values_at("B!$A$1", "'A'!$A$1:$B$2", "'C'!$A$1:$B$2"))

    # The index and the name say the same, so one that is given replaces both.
    local = read.defined_name("Local", scope: "B")
    { { local_sheet_id: 2 } => [2, "C"], { local_sheet_name: "C" } => [2, "C"], { local_sheet_id: nil } => [nil, nil], { local_sheet_name: nil } => [nil, nil], { comment: "x" } => [1, "B"] }.each do |change, scope|
      workbook = read.with(defined_names: [local.with(**change)])
      assert_equal(scope, scopes.call(Xlsxrb.load(StringIO.new(Xlsxrb.write(workbook))))["B!$A$1"], change.inspect)
      assert_empty(workbook.errors)
    end
    # The scope that is given by its name follows its sheet as one that is given by the index does.
    named = read.with(defined_names: [local.with(local_sheet_name: "c")])
    renamed = named.with(sheets: [*named.sheets[0, 2], named.sheets[2].with(name: "New")])
    assert_equal([{ "B!$A$1" => [2, "C"] }, { "B!$A$1" => [2, "New"] }, {}], [named, renamed, named.with(sheets: named.sheets[0, 2])].map { |workbook| scopes.call(workbook).slice("B!$A$1") })
    # An index that is not that of a sheet has no name, and is reported.
    [-1, 3].each do |index|
      workbook = Xlsxrb::Elements::Workbook.new(sheets: read.sheets, defined_names: [{ name: "Out", value: "A!$A$1", local_sheet_id: index }])
      assert_nil(workbook.defined_names.first.local_sheet_name)
      assert_equal(["defined name \"Out\" references out-of-bounds local_sheet_id #{index}"], workbook.errors.map(&:to_s))
    end
  end

  test "print areas stay with sheets that change their names with each other" do
    workbook = Xlsxrb.load(StringIO.new(Xlsxrb.write { |w| { "A" => "A1:B2", "B" => "C3:D4" }.each { |name, area| w.sheet(name) { |s| s.print_area = area } } }))
    first, second = workbook.sheets
    changed = workbook.with(sheets: [first.with(name: "B"), second.with(name: "A")])
    names = Xlsxrb.load(StringIO.new(Xlsxrb.write(changed))).defined_names
    assert_equal([["'B'!$A$1:$B$2", 0, "B"], ["'A'!$C$3:$D$4", 1, "A"]], names.map { |name| [name.value, name.local_sheet_id, name.local_sheet_name] }.sort_by { |_, index, _| index })
  end

  test "a chart series holds the numbers of its cells, and the text of an error" do
    texts = ["1", "-2.50", "+3", ".5", "5.", "1E+20", "1.0000000000000001E-5", "#N/A", "1_0", " 1", "", "1e999", "9" * 401, nil, 7, 0.25]
    numbers = [1, -2.5, 3, 0.5, 5.0, 1e20, 1.0000000000000001e-05, "#N/A", "1_0", " 1", "", "1e999", "9" * 401, nil, 7, 0.25]
    series = Xlsxrb::Elements::ChartSeries.new(values: "S!A1:A16", values_cache: texts, bubble_sizes_cache: texts, categories_cache: texts.first(3), name_cache: ["1"])
    [series.values_cache, series.bubble_sizes_cache].each do |held|
      assert_equal(numbers, held)
      assert_equal(numbers.map(&:class), held.map(&:class))
      assert_true(Ractor.shareable?(held))
    end
    assert_equal([["1", "-2.50", "+3"], ["1"]], [series.categories_cache, series.name_cache])
    assert_equal(series, series.with(values_cache: numbers))

    built = Xlsxrb.build { |w| w.sheet("S") { |s| [[1, 2.5], ["x", 1e-7]].each { |row| s.row(row) } && s.chart(:bubble, series: [{ categories: "S!A1:A2", values: "S!A1:A2", bubble_sizes: "S!B1:B2" }]) } }
    [built, Xlsxrb.load(StringIO.new(Xlsxrb.write(built)))].each do |workbook|
      held = workbook.sheet(0).charts.first.series.first
      assert_equal([[1], [2.5, 1e-7]], [held.values_cache, held.bubble_sizes_cache])
    end
  end

  test "to_s of a hyperlink is a String for each link" do
    links = [{ url: "http://example.com/" }, { location: "S!A1" }, { url: "http://example.com/", location: "S!A1" }, { tooltip: "x" }, {}]
    assert_equal(["http://example.com/", "S!A1", "http://example.com/", "", ""], links.map { |link| Xlsxrb::Elements::Hyperlink.new(**link).to_s })
  end

  test "a sheet of a file raises after the block, whatever the source is" do
    file = Xlsxrb.write { |w| %w[S T].each { |name| w.sheet(name) { |s| s.row([1]) } } }
    closed = Xlsxrb::Error.new("A sheet of Xlsxrb.read is used after the block, when its file is closed; use it in the block, or load the workbook with Xlsxrb.load")
    Dir.mktmpdir do |directory|
      path = File.join(directory, "a.xlsx")
      File.binwrite(path, file)
      [path, Pathname.new(path), StringIO.new(file), [file].each, :open_file, :closed_file].each do |given|
        source = given.is_a?(Symbol) ? File.new(path, "rb") : given
        held = unread = nil
        Xlsxrb.read(source) { |sheet| sheet.name == "S" ? (held = sheet.tap(&:merged_cells)) : (unread = sheet) }
        source.close if given == :closed_file
        [-> { held.each_row.to_a }, -> { held.each_row { |row| row } }, -> { unread.columns }].each { |use| assert_raise(closed, given.inspect) { use.call } }
        # What was read in the block, and what the sheet was made with, stay.
        assert_equal([[], "S", :visible], [held.merged_cells, held.name, held.state])
        source.close if given == :open_file
      end
    end
  end

  test "a size limit of nil is none" do
    file = Xlsxrb.write { |w| w.sheet("S") { |s| 50.times { |index| s.row(["text #{index}"]) } } }
    reads = [->(**limits) { Xlsxrb.load(StringIO.new(file), **limits).sheet(0).rows.size }, ->(**limits) { [].tap { |rows| Xlsxrb.read(StringIO.new(file), **limits) { |sheet| sheet.each_row { |row| rows << row } } }.size }]
    reads.each do |read|
      assert_equal([50, 50], [read.call, read.call(max_uncompressed_size: nil, max_total_uncompressed_size: nil)])
      assert_raise(Xlsxrb::ZipBombError.new("ZIP bomb detected: Uncompressed size exceeds 100 bytes")) { read.call(max_uncompressed_size: 100) }
    end
    assert_nil(Xlsxrb::Ooxml::ZipReader.check_entry_size(10**12, nil))
    assert_nil(Xlsxrb::Ooxml::ZipReader.check_entry_size(9, 9))
    assert_raise(Xlsxrb::ZipBombError) { Xlsxrb::Ooxml::ZipReader.check_entry_size(10, 9) }
  end

  test "the size limit of an entry is a positive Integer" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    file = Xlsxrb.write { |w| w.sheet("S") { |s| s.row([1]) } }
    calls = [->(limit) { Xlsxrb.load(StringIO.new(file), max_uncompressed_size: limit).size }, ->(limit) { Xlsxrb.read(StringIO.new(file), max_uncompressed_size: limit) { |sheet| sheet.each_row.to_a } }]
    calls.each do |call|
      [0, -1, 1.5, "9", true, false].each { |limit| assert_raise(ArgumentError.new("max_uncompressed_size must be a positive Integer")) { call.call(limit) } }
      [nil, 1_000_000].each(&call)
    end
  end

  test "a flag of a whole file takes true or false" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    rows = ->(w) { w.sheet("S") { |s| s.row(["a"]) } }
    workbook = Xlsxrb.build(&rows)
    strict = [->(flag) { Xlsxrb.build(strict_excel_mode: flag, &rows) }, ->(flag) { Xlsxrb.write(strict_excel_mode: flag, &rows) }]
    shared = [->(flag) { Xlsxrb.write(shared_strings: flag, &rows) }, ->(flag) { Xlsxrb.write(workbook, shared_strings: flag) }]
    { "strict_excel_mode" => strict, "shared_strings" => shared }.each do |name, calls|
      calls.each do |call|
        [true, false].each(&call)
        [nil, "false", 0].each do |flag|
          assert_equal("#{name}: takes true or false, got #{flag.inspect}", rejection { call.call(flag) })
        end
      end
    end
  end

  # Returns a workbook that was read, with one sheet of two rows, and the cells of the file it is
  # written to after its rows are changed: the reference, the formula, and the value of each.
  def rewritten_rows
    file = Xlsxrb.write do |w|
      w.sheet("S") do |s|
        s.row([1, Xlsxrb.formula("A1*2", cached_value: 2)])
        s.row([3, "x"])
      end
    end
    workbook = Xlsxrb.load(StringIO.new(file))
    changed = workbook.with(sheets: [workbook.sheet(0).with(rows: yield(*workbook.sheet(0).rows))])
    xml = read_part(Xlsxrb.write(changed), "xl/worksheets/sheet1.xml")
    [changed, xml.scan(%r{<c r="(\w+)"[^>]*>(?:<f>([^<]*)</f>)?<v>([^<]*)</v>})]
  end

  test "a new value of a cell with a formula is written as its result" do
    _, cells = rewritten_rows { |row, _| [row.with(cells: [row.cells[0], row.cells[1].with(value: 9)])] }
    assert_equal([["A1", nil, "1"], ["B1", "A1*2", "9"]], cells)
    _, cells = rewritten_rows { |row, _| [row.with(cells: [row.cells[1].with(value: 9, formula: nil)])] }
    assert_equal([["B1", nil, "9"]], cells)
    given = Xlsxrb.formula("A1*3", cached_value: 4)
    _, cells = rewritten_rows { |row, _| [row.with(cells: [row.cells[1].with(value: 9, formula: given)])] }
    assert_equal([["B1", "A1*3", "4"]], cells)
    assert_equal(["1", "1", nil, "5"], rewritten_rows { |row, _| [row] }[0].sheet(0).rows[0].cells[0].then { |cell| [cell, cell.with(value: 1), cell.with(value: 2), cell.with(value: 2, raw_value: "5")].map(&:raw_value) })
  end

  test "a link or a comment given to a cell raises, as it is not written" do
    cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 1, hyperlink: "https://example.com/")
    assert_equal(cell.with(value: 2), cell.with(value: 2, hyperlink: cell.hyperlink, comment: nil, threaded_comments: []))
    { hyperlink: ["https://example.com/b", :hyperlinks], comment: [Xlsxrb.comment("t"), :comments], threaded_comments: [[{ text: "t" }], :threaded_comments] }.each do |name, (value, held)|
      assert_equal("The #{name} given to Elements::Cell#with is not written; give it to the worksheet with Elements::Worksheet#with(#{held}:)", rejection { cell.with(name => value) })
    end
  end

  test "a number format given to a cell raises, as it is not written" do
    cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 1, number_format: "0.0")
    assert_equal([2, "0.00", 3], cell.with(number_format: "0.0", value: 2).with(number_format: "0.00", style_index: 3).then { |changed| [changed.value, changed.number_format, changed.style_index] })
    message = "The number_format given to Elements::Cell#with is not written; give style_index: the index of a style of the workbook that has the number format"
    assert_equal(message, rejection { cell.with(number_format: "0.00") })
  end

  test "the content type of an image follows its filename, and another one raises" do
    image = Xlsxrb::Elements::Image.new(filename: "a.png")
    assert_equal(%w[image/jpeg image/png], [image.with(filename: "b.JPG"), image.with(name: "b", content_type: "image/png")].map(&:content_type))
    assert_equal('The content_type given to Elements::Image#with is not written; the extension of filename: gives it, "image/png"', rejection { image.with(content_type: "image/jpeg") })
    assert_equal("application/octet-stream", image.with(filename: "b").content_type)
  end

  test "a row that is given another index moves its cells" do
    workbook, cells = rewritten_rows { |row, other| [other.with(index: 0), row.with(index: 4)] }
    assert_equal([%w[A1 B1], %w[A5 B5]], cells.map(&:first).each_slice(2).to_a)
    assert_equal([true, []], [workbook.valid?, workbook.errors])
    row = workbook.sheet(0).rows[0]
    assert_equal([[2, 2], [0, 0]], [row.with(index: 2), row.with(index: 2, cells: row.cells)].map { |moved| moved.cells.map(&:row_index) })
  end

  test "a workbook with rows or cells out of place is not valid" do
    order = "the cells of a row must be in the order of their columns, one for each, and this one is after column"
    [
      [->(row, other) { [other, row] }, "row 0: rows must be in the order of their index, and this one is after row 1"],
      [->(row, _) { [row.with(cells: row.cells.reverse)] }, "row 0, column 0: #{order} 1"],
      [->(row, _) { [row.with(cells: [row.cells[0], row.cells[0]])] }, "row 0, column 0: #{order} 0"],
      [->(row, other) { [row.with(cells: [row.cells[0], *other.cells])] }, "row 0, column 0: the cell is in another row, 1"]
    ].each do |change, message|
      workbook, = rewritten_rows(&change)
      assert_include(workbook.errors.map(&:to_s), "Sheet \"S\" (index 0), #{message}".sub("), row", "): row"), message)
      assert_false(workbook.valid?)
    end
  end

  test "a workbook is not valid with what a builder refuses for a sheet" do
    build = lambda do |&more|
      Xlsxrb.build do |w|
        w.sheet("S") do |s|
          s.row(%w[a b])
          s.row([1, Xlsxrb.formula("A2*2", cached_value: 2)])
          s.table("A1:B2", columns: %w[a b])
          s.comment("D1", "note")
          s.hyperlink("D2", "https://example.com/")
        end
        more&.call(w)
      end
    end
    workbook = build.call
    sheet = workbook.sheet(0)
    header, data = sheet.rows
    table = "The table on A1:B2 has a column \"a\", but its header cell A1"
    style = "style_index 99 is not in the styles of the workbook (0..0)"
    held = data.cells[0]
    group = Xlsxrb::Elements::SparklineGroup.new(sparklines: [])
    {
      { comments: sheet.comments * 2 } => ": A second comment on D1 is not possible",
      { rows: [data] } => ": #{table} is empty",
      { rows: [header.with(cells: [header.cells[0].with(value: 7), header.cells[1]]), data] } => ": #{table} holds 7 (Integer)",
      { rows: [header.with(cells: [header.cells[0].with(value: "new"), header.cells[1]]), data] } => ": #{table} holds \"new\"",
      { rows: [header, data.with(cells: [held.with(style_index: 99)])] } => ", row 1, column 0: #{style}",
      { rows: [header, data.with(style_index: 99)] } => ", row 1: #{style}",
      { columns: [Xlsxrb::Elements::Column.new(index: 3, style_index: 99)] } => ", column 3: #{style}",
      { rows: [header, data.with(cells: [held.with(value: Xlsxrb.formula("SUM("))])] } => ", row 1, column 0: The formula \"SUM(\" has a \"(\" that is not closed",
      { hyperlinks: [sheet.hyperlinks_by_ref["D2"].with(tooltip: "t" * 300)] } => ": The tooltip of the link on D2 has 300 characters, more than 255",
      { sparkline_groups: [group] } => ": A sparkline_group has no sparklines",
      { auto_filter: "A1:B2" } => ": The auto_filter on A1:B2 is on the table on A1:B2, which has its own filter"
    }.each do |change, message|
      changed = workbook.with(sheets: [sheet.with(**change)])
      assert_equal(["Sheet \"S\" (index 0)#{message}".sub("), ", "): ")], changed.errors.map(&:to_s), message)
    end
    assert_equal([], workbook.errors)
  end

  test "a workbook is not valid with a name, a number format, or an index of a format that a builder refuses" do
    workbook = Xlsxrb.build { |w| w.sheet("S") { |s| s.conditional_format("A1", type: :expression, formulas: ["A1>1"], font: { bold: true }) } }
    sheet = workbook.sheet(0)
    rule = sheet.conditional_formats[0]
    {
      workbook.with(defined_names: [Xlsxrb::Elements::DefinedName.new(name: "n", value: "SUM(")]) => "The formula \"SUM(\" of the defined name n has a \"(\" that is not closed",
      workbook.with(styles: workbook.styles.with(number_formats: { 164 => "0;0;0;0;0" })) => "The number format \"0;0;0;0;0\" has 5 sections, more than 4",
      workbook.with(sheets: [sheet.with(conditional_formats: [rule.with(differential_format_id: 4)])]) => "The conditional format on A1 has differential_format_id: 4, and the workbook has the formats 0..0"
    }.each { |changed, message| assert_equal([message], changed.errors.map(&:to_s)) }
    assert_equal([], workbook.errors)
  end

  test "the table styles, the palette, and the flags of cell formats in a stylesheet are read and written" do
    elements = Xlsxrb::Elements
    parts = [{ type: :whole_table, differential_format_id: 1 }, { type: :first_row_stripe, size: 2, differential_format_id: 0 }]
    table_styles = { default_table_style: "Mine", default_pivot_style: "PivotStyleLight16", styles: [{ name: "Mine", pivot: false, elements: parts }, { name: "None" }] }
    palette = elements::ColorPalette.new(indexed: %w[FF010203 FF040506], recent: [{ rgb: "FFABCDEF" }, { theme: 4, tint: 0.5 }])
    workbook = Xlsxrb.build { |w| w.sheet("S") { |s| s.row([1]) } }
    format = elements::CellFormat.new(number_format_id: 9, font_id: 0, fill_id: 0, border_id: 0)
    formats = [format, format.with(quote_prefix: true, apply_number_format: false), format.with(pivot_button: true, apply_font: false, apply_fill: true)]
    changed = workbook.styles.with(table_styles: elements::TableStyles.new(**table_styles), colors: palette, cell_formats: formats)
    file = StringIO.new
    Xlsxrb.write(file, workbook.with(styles: changed))
    file.rewind
    styles = Xlsxrb.load(file).styles
    assert_equal(table_styles, styles.table_styles.to_h)
    assert_equal([palette, %w[FF010203 FF040506], palette.recent], [styles.colors, styles.indexed_colors, styles.recent_colors])
    assert_equal(elements::TableStyles.new(**table_styles), styles.table_styles)
    assert_equal([1, 1, 1], ['<tableStyle name="Mine" pivot="0" count="2">', '<tableStyleElement type="wholeTable" dxfId="1"/>', '<tableStyleElement type="firstRowStripe" size="2" dxfId="0"/>'].map { |tag| read_part(file.string, "xl/styles.xml").scan(tag).size })
    assert_equal([{ apply_number_format: true }, { quote_prefix: true }, { apply_number_format: true, pivot_button: true, apply_fill: true }],
                 styles.cell_formats.map { |held| held.to_h.select { |_, value| value == true } })
    assert_match('<xf numFmtId="9" fontId="0" fillId="0" borderId="0" applyNumberFormat="0" quotePrefix="1"/>', read_part(file.string, "xl/styles.xml"))
    again = StringIO.new
    Xlsxrb.write(again, Xlsxrb.load(file.tap(&:rewind)))
    assert_equal(*[file, again].map { |written| read_part(written.string, "xl/styles.xml") })
  end

  test "a stylesheet without table styles and a palette is written without them" do
    file = StringIO.new
    Xlsxrb.write(file) { |w| w.sheet("S") { |s| s.row([1]) } }
    styles = Xlsxrb.load(file.tap(&:rewind)).styles
    assert_equal([[], [], {}], [styles.indexed_colors, styles.recent_colors, styles.table_styles.to_h.compact])
    assert_not_match(/tableStyles|colors/, read_part(file.string, "xl/styles.xml"))
  end

  test "Styles takes an entry by the name of its reader and raises for one that is not written" do
    styles = Xlsxrb::Elements::Styles.new
    assert_equal({ 164 => "0.0" }, styles.with(number_formats: { 164 => "0.0" }).number_formats)
    assert_equal({ number_formats: { 164 => "0.0" } }, styles.with(number_formats: { 164 => "0.0" }).to_h)
    assert_equal("keyword :font for Elements::Styles is not written to the file", rejection { styles.with(font: [], fonts: []) })
    assert_nil(rejection { Xlsxrb::Elements::Styles.new(fonts: [], colors: { indexed: %w[FF000000] }) })
  end

  test "a sheet name is made of text in any encoding" do
    names = ["a:b".encode("UTF-16LE"), "\u65E5/\u672C".encode("Shift_JIS"), "\u65E5".b, "a\xFFb"]
    assert_equal(%w[a_b 日_本 日 a_b], names.map { |name| Xlsxrb.sanitize_sheet_name(name) })
    assert_equal("ab", Xlsxrb.sanitize_sheet_name("a\xFFb", replace_char: ""))
  end

  test "a cell error and a cell text of another type raise ArgumentError" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    [nil, 0, true].each do |value|
      assert_match("invalid error code: #{value.to_s.inspect} ", assert_raise(ArgumentError) { Xlsxrb.cell_error(value) }.message)
      assert_raise(ArgumentError.new("truncate_cell_text takes a String, got #{value.inspect}")) { Xlsxrb.truncate_cell_text(value) }
    end
  end

  test "a flag that a block sets to nil has no value, as a keyword that is nil has none" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    nils = {
      ["TableBuilder", :auto_filter] => ->(s, &b) { s.table("A1:B2", columns: %w[a b], &b) },
      ["TableBuilder", :header_row_shown] => ->(s, &b) { s.table("A1:B2", columns: %w[a b], &b) },
      ["ConditionalFormatBuilder", :bold] => ->(s, &b) { s.conditional_format("A2", type: :expression, formulas: "1", &b) },
      ["ConditionalFormatBuilder", :italic] => ->(s, &b) { s.conditional_format("A2", type: :expression, formulas: "1", &b) },
      ["ConditionalFormatBuilder", :above_average] => ->(s, &b) { s.conditional_format("A2", type: :above_average, &b) }
    }
    nils.each do |(builder, name), call|
      part = { "TableBuilder" => "xl/tables/table1.xml" }.fetch(builder, name == :above_average ? "xl/worksheets/sheet1.xml" : "xl/styles.xml")
      write = ->(*values) { built_and_streamed(part) { |s| call.call(s) { |b| values.each { |value| b.public_send(:"#{name}=", value) } } } }
      left_out = write.call
      assert_equal([[], []], left_out.map(&:last), name)
      assert_equal([left_out] * 2, [write.call(nil), write.call(false, nil)], name)
      shown = %i[bold italic].include?(name) || false
      assert_not_equal(left_out, write.call(shown), name)
      assert_equal([[], []], write.call(shown).map(&:last), name)
    end
  end

  test "a setter of a number in a block takes an Integer" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    builders = {
      Xlsxrb::ConditionalFormatBuilder => %i[priority standard_deviation rank differential_format_id], Xlsxrb::TableBuilder => %i[totals_row_count]
    }
    builders.each do |type, names|
      names.each do |name|
        builder = type.new
        set = ->(value) { builder.public_send(:"#{name}=", value) }
        [2, nil].each { |value| assert_equal([value, value], [set.call(value), builder.public_send(name)]) }
        set.call(2)
        ["3", true].each { |value| assert_equal("#{type.name.split("::").last}##{name}=: takes an Integer, got #{value.inspect}", rejection { set.call(value) }) }
        assert_equal(2, builder.public_send(name))
      end
    end
  end

  test "a block replaces the range and the names that a rule and a table are given" do
    sheet = nil
    warnings = capture_warnings do
      sheet = Xlsxrb.build do |w|
        w.sheet("S") do |s|
          s.row(["a", "b", "c", nil, "a", "b"])
          s.conditional_format("A1", type: :expression, formulas: "1") { |b| b.sqref = "B1" }
          s.conditional_format(sqref: "A1", type: :expression, formulas: "1") { |b| b.sqref = "C1" }
          s.conditional_format("A1", type: :expression, formulas: "1") do |b|
            b.sqref = nil
            b.columns = 3
          end
          s.data_validation("A1", list: %w[x]) { |b| b.sqref = :B1 }
          s.table("A1:B3", columns: %w[x y], name: "N", display_name: "D", style_info: "TableStyleLight1") do |b|
            b.ref = :"E1:F3"
            b.columns = [Xlsxrb::Elements::TableColumn.new(id: 7, name: "a"), "b"]
            b.name = nil
            b.display_name = nil
          end
        end
      end.sheets[0]
    end
    assert_equal("", warnings)
    assert_equal(["B1", "C1", "D1:D1048576"], sheet.conditional_formats.map(&:sqref))
    assert_equal(["B1"], sheet.data_validations.map(&:sqref))
    assert_equal([["E1:F3", "Table1", "Table1", %w[a b], "TableStyleLight1"]], sheet.tables.map { |table| [table.ref, table.name, table.display_name, table.columns.map(&:name), table.style_info.name] })
  end

  test "a range given twice to a rule or a table raises with a block as without one" do
    rows = ->(s, _w) { [%w[a b], [1, 2]].each { |row| s.row(row) } }
    {
      'keyword :sqref for conditional format is not written to the file; use the first argument, "A2", or sqref: alone' => ->(s, &b) { s.conditional_format("A2", sqref: "B2", type: :expression, formulas: "1", &b) },
      'keyword :sqref for data validation is not written to the file; use the first argument, "A2", or sqref: alone' => ->(s, &b) { s.data_validation("A2", sqref: "B2", type: :custom, formula1: "1", &b) },
      "table is given the range A1:A2 and the range A1:B2; give one of them" => ->(s, &b) { s.table("A1:A2", ref: "A1:B2", columns: %w[a b], &b) }
    }.each do |message, call|
      assert_rejected(message, before: rows) { |s, _w| call.call(s) }
      assert_rejected(message, before: rows) { |s, _w| call.call(s) { |b| b } }
    end
  end

  test "the block of a series sets what its keywords give" do
    line = { color: "FF0000" }
    values = {
      name: "N", categories: "S!$B$1:$B$2", category_ref_type: :number, type: :line, grouping: :stacked, secondary_axis: true, order: 3,
      fill: { color: "00FF00" }, line: line, marker: { symbol: :circle }, smooth: true, shape: :cone, invert_if_negative: true, explosion: 5,
      bubble_sizes: "S!$B$1:$B$2", data_points: [{ index: 0, fill: { color: "0000FF" } }], data_labels: { show_value: true },
      trendlines: [{ type: :linear, line: line }], error_bars: [{ direction: :y, value_type: :percentage, value: 5 }]
    }
    types = { smooth: :line, marker: :line, shape: :bar3d, explosion: :pie, bubble_sizes: :bubble }
    write = lambda do |type, given, &block|
      result = nil
      warnings = capture_warnings do
        result = built_and_streamed("xl/charts/chart1.xml") do |s|
          s.chart(type) do |c|
            c.series(values: "S!$A$1:$A$2")
            c.series(values: "S!$A$1:$A$2", **given, &block)
          end
        end
      end
      assert_equal("", warnings)
      result
    end
    values.each do |key, value|
      type = types.fetch(key, :column)
      # The type of a reference is that of the categories.
      given = key == :category_ref_type ? values.slice(:categories) : {}
      expected = write.call(type, { **given, key => value })
      assert_equal([[], []], expected.map(&:last), key)
      assert_not_equal(write.call(type, given), expected, key)
      assert_equal(expected, write.call(type, given) { |ser| ser.public_send(:"#{key}=", value) }, key)
      read = nil
      write.call(type, { key => value }) { |ser| read = ser.public_send(value == true ? :"#{key}?" : key) }
      assert_equal(value, read, key) unless value.is_a?(Hash) || value.is_a?(Array)
    end
    # Every other keyword of a series is part of one of these.
    keys = Xlsxrb::DslHelpers.const_get(:CHART_PARTS).fetch(:series).fetch(:keys)
    caches = keys.grep(/_cache\z/)
    assert_equal([[], []], [keys - caches - [:values] - values.keys, values.keys - keys])
  end

  test "the block of a chart reads the keywords and changes what they give" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    series = { values: "S!$A$2:$B$2" }
    read = nil
    given = { title: "T", series: [series], legend: false }
    changes = {
      title: ->(b) { b.title = "U" }, series: ->(b) { b.series(**series) }, legend: ->(b) { b.legend = { position: :top } }, type: ->(b) { b.type = :area }
    }
    plain = built_and_streamed("xl/charts/chart1.xml") { |s| s.chart(:line, **given) }
    same = built_and_streamed("xl/charts/chart1.xml") do |s|
      s.chart(:line, **given) do |b|
        read = [b.type, b.title, b.series, b.legend]
        b.title = "T"
      end
    end
    assert_equal([:line, "T", [series], false], read)
    assert_equal([[], []], plain.map(&:last))
    assert_equal(plain, same)
    expected = { title: { title: "U" }, series: { series: [series, series] }, legend: { legend: { position: :top } }, type: { type: :area } }
    changes.each do |key, change|
      changed = built_and_streamed("xl/charts/chart1.xml") { |s| s.chart(:line, **given, &change) }
      assert_equal(built_and_streamed("xl/charts/chart1.xml") { |s| s.chart(type: :line, **given, **expected.fetch(key)) }, changed, key)
      assert_equal([[], []], changed.map(&:last), key)
      assert_not_equal(plain, changed, key)
    end
    # What the block takes away is not written, and the Hashes of the caller stay as they are.
    without = built_and_streamed("xl/charts/chart1.xml") { |s| s.chart(:line, **given) { |b| b.title = nil } }
    assert_equal(built_and_streamed("xl/charts/chart1.xml") { |s| s.chart(:line, **given, title: nil) }, without)
    assert_equal({ title: "T", series: [{ values: "S!$A$2:$B$2" }], legend: false }, given)
    ["x", 1, [1]].each do |value|
      assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.chart(:line) { |b| b.series = value } } } }
    end
    # A chart without a series has an empty one in the file, which has to have one or more.
    [nil, []].each do |value|
      assert_equal([[Xlsxrb::Elements::ChartSeries.new(order: 0)]], Xlsxrb.build { |w| w.sheet("S") { |s| s.chart(:line) { |b| b.series = value } } }.sheets[0].charts.map(&:series))
      assert_equal([[1, 1]] * 2, [->(s) { s.chart(:line, series: value) }, ->(s) { s.chart(:line) { |b| b.series = value } }].map { |give| built_and_streamed("xl/charts/chart1.xml", &give).map { |xml, _warnings| xml.scan("<c:ser>").size } })
    end
  end

  test "the options of a row or a column style given as a Hash are read where they are given" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    [->(s, style) { s.row([1], row_style: style) }, ->(s, style) { s.column("A", column_style: style) }, ->(s, style) { s.group_columns("A".."B", column_style: style) }].each do |call|
      [->(definition) { Xlsxrb.build(&definition) }, ->(definition) { Xlsxrb.write(&definition) }].each do |write|
        write.call(->(w) { w.sheet("S") { |s| assert_include(call_error { call.call(s, { zz: 1 }) }, "Unknown style option :zz") } })
      end
    end
    # The caller can change the Hash after the call.
    style = { font: { bold: true } }
    book = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.column("A", column_style: style)
        s.row([1], row_style: style)
        style[:font][:italic] = true
        s.row([2], row_style: style)
      end
    end
    xml = zip_entry(Xlsxrb.write(book), "xl/worksheets/sheet1.xml")
    column, *rows = [xml[/<col [^>]*style="(\d+)"/, 1], *xml.scan(/<c r="A\d" s="(\d+)"/).flatten]
    fonts = zip_entry(Xlsxrb.write(book), "xl/styles.xml")[%r{<cellXfs.*</cellXfs>}].scan(/<xf [^>]*fontId="(\d+)"/).flatten.map { |id| book.styles.fonts[Integer(id)] }
    assert_equal([[true, false], [true, false], [true, true]], [column, *rows].map { |index| fonts[Integer(index)].then { |font| [font.bold?, font.italic?] } })
  end

  # Returns the message of the ArgumentError that the block raises, or nil.
  def call_error
    yield
    nil
  rescue ArgumentError => e
    e.message
  end

  test "a value that the schema of a file does not take raises, and nothing given writes nothing" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    base64 = ->(name) { "#{name}: takes a String in Base64, got \"x!\"" }
    count = "conditional_format rank: takes an Integer in 0..4294967295, got -1"
    hash = { algorithm_name: "SHA-512", hash_value: "YQ==", salt_value: "YQ==", spin_count: 1 }
    {
      ->(s, _) { s.conditional_format("A1:A2", type: :cell_is, operator: :equal, formulas: ["1"], rank: -1, bold: true) } => count,
      ->(s, _) { s.conditional_format("A1:A2", type: :top10, rank: -1, bold: true) } => count,
      ->(_, w) { w.app_properties(heading_pairs: ["x"]) } => 'app_properties heading_pairs: takes an Array of the name and the number of each kind of parts, got ["x"]',
      ->(_, w) { w.app_properties(titles_of_parts: [nil]) } => "app_properties titles_of_parts: takes an Array of names, got [nil]"
    }.each { |call, message| assert_rejected(message, &call) }
    %i[hash_value salt_value].each do |key|
      assert_rejected(base64.call("sheet_protection #{key}")) { |s, _w| s.sheet_protection(**hash, key => "x!") }
      assert_rejected(base64.call("protected_range #{key}")) { |s, _w| s.protected_range("p", "A1:A2", **hash, key => "x!") }
      assert_rejected(base64.call("workbook_protection #{key}")) { |_s, w| w.workbook_protection(**hash, key => "x!") }
    end
    assert_equal([], sheet_notes { |s| s.sheet_protection(**hash) })
    assert_equal([], workbook_notes { |w| w.app_properties(heading_pairs: [["Worksheets", 1]], titles_of_parts: %w[S T]) })

    plain = ->(w) { w.sheet("S") { |s| s.row([1]) } }
    none = lambda do |w|
      w.default_font(scheme: nil)
      w.app_properties(company: nil, heading_pairs: nil)
      w.core_properties(title: nil)
      plain.call(w)
    end
    empty = lambda do |w|
      w.app_properties(company: "C", heading_pairs: [], titles_of_parts: [])
      plain.call(w)
    end
    company = lambda do |w|
      w.app_properties(company: "C")
      plain.call(w)
    end
    parts = ->(block, stream) { Xlsxrb::Ooxml::ZipReader.open(StringIO.new(stream ? Xlsxrb.write(&block) : Xlsxrb.write(Xlsxrb.build(&block))), &:read_all) }
    [false, true].each do |stream|
      assert_equal(parts.call(plain, stream), parts.call(none, stream))
      assert_equal(parts.call(company, stream), parts.call(empty, stream))
    end
  end

  test "sort_state takes its range as ref:, too" do
    states = [->(s) { s.sort_state(ref: "A1:B2", conditions: [{ ref: "A1:A2", descending: true }]) }, ->(s) { s.sort_state("A1:B2", [{ ref: "A1:A2", descending: true }]) }]
    xml = states.flat_map do |state|
      block = lambda do |w|
        w.sheet("S") do |s|
          [[1, 2], [3, 4]].each { |values| s.row(values) }
          assert_nil(state.call(s))
          assert_equal("A1:B2", s.sort_state.ref)
        end
      end
      [Xlsxrb.write(Xlsxrb.build(&block)), Xlsxrb.write(&block)].map { |bytes| zip_entry(bytes, "xl/worksheets/sheet1.xml")[%r{<sortState.*</sortState>}] }
    end
    assert_equal(['<sortState ref="A1:B2"><sortCondition ref="A1:A2" descending="1"/></sortState>'], xml.uniq)
  end

  # The warnings, and the filter or sort state in the sheet, that a call of the block gives in a
  # build and in a stream, which are the same.
  def filter_results(auto_filter: "A1:C3", **options, &call)
    block = lambda do |w|
      w.sheet("S") do |s|
        [%w[a b c], [1, 2, 3], [4, 5, 6]].each { |values| s.row(values) }
        s.auto_filter = auto_filter
        call.call(s)
      end
    end
    results = [-> { Xlsxrb.write(Xlsxrb.build(**options, &block)) }, -> { Xlsxrb.write(**options, &block) }].map do |write|
      bytes = nil
      warnings = option_warnings { bytes = write.call }
      [warnings, zip_entry(bytes, "xl/worksheets/sheet1.xml")[%r{(?<=<autoFilter ref="#{auto_filter}">).*(?=</autoFilter>)}]]
    end
    assert_equal(1, results.uniq.size, results.inspect)
    results.first
  end

  test "filter_column writes the same criteria for each form that gives them, in build and stream" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    custom = '<filterColumn colId="1"><customFilters><customFilter operator="greaterThan" val="5"/></customFilters></filterColumn>'
    read = loaded_object(Xlsxrb::Elements::FilterColumn, column_id: 0, custom_filters: [{ operator: "greaterThan", value: "5" }])
    [{ type: :custom, operator: :greater_than, value: 5 }, { "type" => "custom", "operator" => :greater_than, "value" => "5" },
     { custom_filters: [{ operator: :greater_than, value: 5 }] }, { "custom_filters" => [{ "operator" => :greater_than, value: 5 }] }, read, { custom_filters: read.custom_filters }].each do |filter|
      assert_equal([[], custom], filter_results { |s| s.filter_column("B", filter) }, filter.inspect)
    end
    shown = ->(*values) { "<filterColumn colId=\"0\"><filters>#{values.map { |value| "<filter val=\"#{value}\"/>" }.join}</filters></filterColumn>" }
    { { filters: [1, 2] } => shown.call(1, 2), { filters: [] } => '<filterColumn colId="0"></filterColumn>', [1, "x", true, :y] => shown.call(1, "x", true, "y"), 7 => shown.call(7), {} => '<filterColumn colId="0"></filterColumn>',
      { type: :filters, blank: true } => '<filterColumn colId="0"><filters blank="1"/></filterColumn>' }.each do |filter, xml|
      assert_equal([[], xml], filter_results { |s| s.filter_column(0, filter) }, filter.inspect)
    end

    values = nil
    assert_equal([[], shown.call("x")], filter_results { |s| s.filter_column(0, values = ["x"]) || (values << "y") })
  end

  test "filter_column raises for what it does not write, and for values that a file does not hold" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    unwritten = ->(key, context, hint = "") { "keyword #{key.inspect} for filter_column type: #{context} is not written to the file#{hint}" }
    takes = ->(what, form, value) { "filter_column#{what}: takes #{form}, got #{value.inspect}" }
    calendar = { date_time_grouping: :month, year: 2024, month: 1 }
    {
      { type: :filters, filters: ["b"] } => unwritten.call(:filters, ":filters", "; use :filters without type:"), { type: :custom, operator: :equal, value: 1, values: [1] } => unwritten.call(:values, ":custom"),
      { type: :top10, value: 3, filters: 1 } => unwritten.call(:filters, ":top10"), { type: :top10, value: 3, hidden_button: 1 } => takes.call(" type: :top10 hidden_button", "true or false", 1),
      { type: :custom, operator: :bigger, value: 1 } =>
        takes.call(" type: :custom operator", "one of :equal, :less_than, :less_than_or_equal, :not_equal, :greater_than_or_equal, :greater_than", :bigger),
      { custom_filters: [{ operator: :equal, value: 1 }] * 3 } => takes.call(" custom_filters", "one or two conditions", [{ operator: :equal, value: "1" }] * 3),
      ["a", nil] => takes.call(" filters", "an Array of texts and numbers", ["a", nil]),
      { type: :filters, date_group_items: [{ **calendar, hour: "1" }] } => takes.call(" date_group_items hour", "an Integer in 0..65535", "1"),
      { type: :color_filter, differential_format_id: -1 } => takes.call(" type: :color_filter differential_format_id", "an Integer in 0..4294967295", -1),
      nil => takes.call("", "a Hash of criteria, an Array of values, or one value", nil), (1..2) => takes.call("", "a Hash of criteria, an Array of values, or one value", 1..2)
    }.each { |filter, message| assert_rejected(message, before: ->(s, _w) { s.auto_filter = "A1:C3" }) { |s, _w| s.filter_column(0, filter) } }

    {
      { type: :filters, date_group_items: 1 } => "filter_column date_group_items: takes an Array of Hashes of date_time_grouping:, year:, month:, day:, hour:, minute:, second:, got 1"
    }.each do |filter, message|
      %i[build write].each { |entry| assert_raise(ArgumentError.new(message)) { Xlsxrb.public_send(entry) { |w| w.sheet("S") { |s| s.filter_column(0, filter) } } } }
    end
    [-1, 1.5, nil].each do |column|
      %i[build write].each { |entry| assert_raise(ArgumentError, column.inspect) { Xlsxrb.public_send(entry) { |w| w.sheet("S") { |s| s.filter_column(column, ["a"]) } } } }
    end
  end

  test "filter_column raises for criteria with which Excel does not open a file, unless strict_excel_mode is off" do
    dates = ->(**parts) { { type: :filters, date_group_items: [{ date_time_grouping: :second, year: 2024, **parts }] } }
    {
      { type: :dynamic } => "is of type :dynamic and has no dynamic_filter: { type: }", { type: :top10 } => "is of type :top10 and has no value:", { type: :icon_filter } => "is of type :icon_filter and has no icon_set:",
      { type: :top10, value: 0 } => "is of type :top10 and has value: 0, which is not in 1..500", { type: :top10, value: 500.5 } => "is of type :top10 and has value: 500.5, which is not in 1..500",
      { type: :icon_filter, icon_set: :four_arrows, icon_id: 4 } => "has icon_id: 4, but its icons are 0 to 3",
      { type: :filters, date_group_items: [{ date_time_grouping: :year }] } => "has a date group without year:", { type: :filters, date_group_items: [{ year: 2024 }] } => "has a date group without date_time_grouping:",
      dates.call(month: 13) => "has a date group with month: 13, which is not in 1..12", dates.call(day: 0) => "has a date group with day: 0, which is not in 1..31",
      dates.call(hour: 24) => "has a date group with hour: 24, which is not in 0..23", dates.call(minute: 60) => "has a date group with minute: 60, which is not in 0..59",
      dates.call(second: 60) => "has a date group with second: 60, which is not in 0..59", dates.call(year: 10_000) => "has a date group with year: 10000, which is not in 0..9999"
    }.each do |filter, problem|
      told = "The filter of column 2 #{problem}"
      assert_refused_by_excel(told, before: ->(s, _w) { (s.auto_filter = "A1:C3") && nil }) { |s, _w| s.filter_column(2, filter) }
    end
    [{ type: :top10, value: 1 }, { type: :top10, value: 500 }, { type: :icon_filter, icon_set: :five_rating, icon_id: 4 }, { type: :icon_filter, icon_set: :three_arrows }, { dynamic_filter: { type: :q1 } },
     { type: :color_filter }, dates.call(month: 12, day: 31, hour: 23, minute: 59, second: 59), dates.call(year: 0, month: 1, day: 1, hour: 0, minute: 0, second: 0)].each do |filter|
      assert_equal([], filter_results { |s| s.filter_column(2, filter) }.first, filter.inspect)
    end
  end

  test "filter_column takes the letter of a column of the sheet, wherever the auto_filter starts" do
    filters = lambda do |range, &setup|
      define = ->(w) { w.sheet("S") { |s| (s.auto_filter = range) && setup.call(s) } }
      %i[build write].map do |way|
        made = nil
        assert_equal("", capture_warnings { made = Xlsxrb.public_send(way, &define) })
        sheet = Xlsxrb.load(StringIO.new(way == :build ? Xlsxrb.write(made) : made))[0]
        assert_equal(made[0].filter_columns, sheet.filter_columns) if way == :build
        sheet.filter_columns.to_h { |index, filter| [index, filter.filters] }
      end
    end
    assert_equal([{ 1 => ["1"] }] * 2, filters.call("B1:C3") { |s| s.filter_column("C", ["1"]) })
    assert_equal([{ 0 => ["1"] }] * 2, filters.call("B1:C3") { |s| s.filter_column(:b, ["1"]) })
    assert_equal([{ 2 => ["1"] }] * 2, filters.call("A1:C3") { |s| s.filter_column("C", ["1"]) })
    # The column is the same one, whichever way it is given, and the last call for it counts.
    assert_equal([{ 1 => ["3"] }] * 2, filters.call("B1:C3") { |s| s.filter_column("C", ["1"]) || s.filter_column(1, ["2"]) || s.filter_column("C", ["3"]) })
    assert_equal([{ 1 => ["2"], 0 => ["3"] }] * 2, filters.call("B1:C3") { |s| s.filter_column("C", ["1"]) || s.filter_column(1, ["2"]) || s.filter_column("B", ["3"]) })
    # The range may be given after the column, and be another one at the end.
    seen = []
    moved = filters.call("A1:C3") do |s|
      s.filter_column("C", ["1"])
      seen << s.filter_columns.keys
      s.auto_filter = nil
      seen << s.filter_columns.keys
      s.auto_filter = "C1:D3"
      seen << s.filter_columns.keys
    end
    assert_equal([[{ 0 => ["1"] }] * 2, [[2], [2], [0]] * 2], [moved, seen])
  end

  test "filter_column raises for a column that filters nothing" do
    message = "filter_column 2 filters nothing; the auto_filter on B1:C3 has 2 columns, counted from 0"
    [
      ->(s) { s.filter_column(2, ["1"]) || (s.auto_filter = "B1:C3") }, ->(s) { (s.auto_filter = "B1:C3") && s.filter_column(2, ["1"]) }
    ].each { |call| assert_equal(message, sheet_notes(&call)) }
    assert_equal([], filter_results(auto_filter: "B1:C3") { |s| s.filter_column(1, ["1"]) }.first)
    %w[A D].each do |letter|
      assert_equal("filter_column \"#{letter}\" filters nothing; the auto_filter on B1:C3 has the columns B to C", sheet_notes { |s| (s.auto_filter = "B1:C3") && s.filter_column(letter.downcase.to_sym, ["1"]) })
    end

    %i[build write].each do |way|
      message = rejection { Xlsxrb.public_send(way) { |w| w.sheet("S") { |s| s.row([1]) || s.filter_column(0, ["1"]) } || w.sheet("T") } }
      assert_equal("filter_column is given on a sheet without an auto_filter, and is not written", message)
    end
  end

  test "sort_state takes sort_by: as a Symbol, and raises for conditions that Excel does not open or a file does not hold" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    sorted = ->(conditions, ref: "A2:C3", **options, &setup) { filter_results { |s| setup&.call(s) || s.sort_state(ref, conditions: conditions, **options) } }
    { cell_color: "cellColor", font_color: "fontColor", icon: "icon", value: "value" }.each do |by, xml|
      assert_equal([[], "<sortState ref=\"A2:C3\"><sortCondition ref=\"A2:A3\" sortBy=\"#{xml}\"/></sortState>"], sorted.call([{ ref: "A2:A3", sort_by: by }]))
    end
    assert_equal(:cell_color, loaded_object(Xlsxrb::Elements::SortCondition, sort_by: "cellColor").sort_by)
    { sort_by: ["one of :value, :cell_color, :font_color, :icon", "color"], descending: ["true or false", 1], custom_list: ["a String", 1], differential_format_id: ["an Integer in 0..4294967295", "1"],
      icon_id: ["an Integer in 0..4294967295", 1.5] }.each do |key, (form, value)|
      assert_rejected("sort_state conditions #{key}: takes #{form}, got #{value.inspect}") { |s, _w| s.sort_state("A2:C3", conditions: [{ ref: "A2:A3", key => value }]) }
    end

    {
      [{ ref: "A2:B3" }] => " with the condition on A2:B3 is not in one column", [{ ref: "E2:E3" }] => " with the condition on E2:E3 is outside of the range",
      [{ ref: "A2:A3" }, { ref: "B2:B3" }, { ref: "A2:A3" }] => " has two conditions for A2:A3", [{ descending: true }] => " has a condition without ref:",
      [{ ref: "A2:A3", icon_id: 3 }] => " with the condition on A2:A3 has icon_id: 3, but its icons are 0 to 2",
      [{ ref: "A2:A3", icon_set: :four_arrows, icon_id: 4 }] => " with the condition on A2:A3 has icon_id: 4, but its icons are 0 to 3"
    }.each { |conditions, problem| assert_refused_by_excel("The sort_state on A2:C3#{problem}") { |s, _w| s.sort_state("A2:C3", conditions: conditions) } }
    many = (2..66).map { |row| { ref: "A#{row}" } }
    assert_refused_by_excel("The sort_state on A2:C99 has 65 conditions, more than 64") { |s, _w| s.sort_state("A2:C99", conditions: many) }
    assert_equal([], sorted.call(many.drop(1), ref: "A2:C99").first)
    assert_equal([], sorted.call([{ ref: "A2" }, { ref: "B1:B9", icon_set: :four_arrows, icon_id: 3 }]).first)

    columns = "The sort_state on A2:C3 has column_sort: on a sheet with an auto_filter, which sorts rows"
    filtered = ->(s, _w) { (s.auto_filter = "A1:C3") && nil }
    assert_refused_by_excel(columns, before: filtered) { |s, _w| s.sort_state("A2:C3", conditions: [{ ref: "A2:C2" }], column_sort: true) }
    assert_refused_by_excel(columns, before: filtered) { |s, _w| s.sort_state = { ref: "A2:C3", column_sort: true } }
    assert_refused_by_excel(columns, before: ->(s, _w) { s.sort_state("A2:C3", conditions: [{ ref: "A2:C2" }], column_sort: true) }) { |s, _w| s.auto_filter = "A1:C3" }
    assert_refused_by_excel("The sort_state on A2:C3 with the condition on A2:A3 is not in one row") { |s, _w| s.sort_state("A2:C3", column_sort: true, conditions: [{ ref: "A2:A3" }]) }
  end

  test "the cached values of a chart hold only the numbers of its cells" do
    values = ["head", 1, 1.5, "5", true, Xlsxrb.formula("1+1", cached_value: 2), Xlsxrb.formula('"a"', cached_value: "a"), Xlsxrb.rich_text("r"), Xlsxrb::Elements::CellError.new(code: "#N/A"), nil, Date.new(2024, 1, 1)]
    numbers = [%w[1 1], ["2", "1.5"], %w[5 2], %w[10 45292]]
    rows = ->(s) { values.each { |value| s.row([value]) } }
    series = { values: "'It''s'!$A$1:$A$11", categories: "'It''s'!$A$1:$A$11" }
    chart_first = ->(w) { w.sheet("It's") { |s| s.chart(type: :scatter, series: [series]) || rows.call(s) } }
    other_sheet = ->(w) { w.sheet("It's", &rows) && w.sheet("Chart") { |s| s.chart(type: :scatter, series: [series]) } }
    [Xlsxrb.write(Xlsxrb.build(&chart_first)), Xlsxrb.write(&chart_first), Xlsxrb.write(Xlsxrb.build(&other_sheet))].each do |bytes|
      caches = zip_entry(bytes, "xl/charts/chart1.xml").scan(%r{<c:numCache>.*?</c:numCache>})
      assert_equal([numbers] * 2, caches.map { |cache| cache.scan(%r{<c:pt idx="(\d+)"><c:v>([^<]*)</c:v>}) })
      assert_equal([%w[11]] * 2, caches.map { |cache| cache.scan(/<c:ptCount val="(\d+)"/).flatten })
    end
  end

  test "a table that has shown its totals row once has none when it is read without a number" do
    bytes = Xlsxrb.write { |w| w.sheet("S") { |s| [["a"], [1], [2]].each { |row| s.row(row) } && s.table("A1:A3", columns: ["a"], totals_row_shown: true, totals_row_count: 0) } }
    assert_match(/totalsRowShown="1"/, zip_entry(bytes, "xl/tables/table1.xml"))
    loaded = Xlsxrb.load(StringIO.new(bytes))
    assert_equal([0, true], [loaded.sheet(0).tables.first.totals_row_count, loaded.sheet(0).tables.first.totals_row_shown?])
    assert_not_match(/totalsRowCount/, zip_entry(Xlsxrb.write(loaded), "xl/tables/table1.xml"))
  end

  test "an option that is not written raises in a build and in a stream" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    image = MINIMAL_PNG
    unwritten = ->(key, context, use = nil) { "keyword #{key.inspect} for #{context} is not written to the file#{"; use #{use}" if use}" }
    style = "the name of a style, its index, or a Hash of its options"
    either = "either the range A1 or columns:, rows:, and except_rows:"
    table = ->(**options) { ->(s, _w) { [%w[a b], [1, 2]].each { |row| s.row(row) } && s.table("A1:B2", columns: %w[a b], **options) } }
    {
      ->(s, _w) { s.conditional_format("A1", rows: 1..2, type: :duplicate_values, bold: true) } => unwritten.call(:rows, "conditional format", either),
      ->(s, _w) { s.data_validation("A1", columns: 0, type: :whole, operator: :equal, formula1: 1) } => unwritten.call(:columns, "data validation", either),
      ->(s, _w) { s.data_validation("A1", except_rows: [1], type: :whole, operator: :equal, formula1: 1) } => unwritten.call(:except_rows, "data validation", either),
      ->(s, _w) { s.conditional_format("A1", sqref: "B1", type: :duplicate_values, bold: true) } => unwritten.call(:sqref, "conditional format", 'the first argument, "A1", or sqref: alone'),
      ->(s, _w) { s.ignored_error("A1", sqref: "B1", number_stored_as_text: true) } => unwritten.call(:sqref, "ignored_error", "the first argument"),
      ->(s, _w) { s.ignored_error("A1", sqref: "A1", number_stored_as_text: true) } => nil,
      ->(s, _w) { s.image(image, file_data: "other") } => unwritten.call(:file_data, "image", "the first argument"),
      ->(s, _w) { s.image(image, data: "other") } => unwritten.call(:data, "image", "the first argument"),
      ->(s, _w) { s.image(image, content_type: "image/gif") } => unwritten.call(:content_type, "image", "the first argument"),
      ->(s, _w) { s.image(image, filename: "a.jpg", extension: "png") } => unwritten.call(:filename, "image", "extension: \"png\""),
      ->(s, _w) { s.image(image, filename: "a.gif") } => 'Image extension "gif" does not match detected image format "png"',
      ->(s, _w) { s.image(image, filename: "logo") || s.image(image, data: image, filename: "a.PNG", content_type: "image/png") } => nil,
      ->(s, _w) { s.image(image, file_data: image) || s.image(image, file_data: nil) } => nil,
      ->(s, _w) { s.defined_name("N", "1+1", sheet: "S") } => 'defined_name sheet: "S" is not written, because 1+1 is not a range of cells without a sheet',
      ->(_s, w) { w.defined_name("N", "S!A1", sheet: "S") } => 'defined_name sheet: "S" is not written, because S!A1 is not a range of cells without a sheet',
      ->(_s, w) { w.defined_name("N", "A1", sheet: "S") } => nil,
      ->(s, _w) { s.defined_name("N", "A1") && s.defined_name("M", "1+1") } => nil,
      ->(_s, w) { w.defined_name("N", "S!A1", range: "S!A2") } => "defined_name takes one of the value and range:, not both",
      ->(_s, w) { w.defined_name("N", range: "A2", rows: 1, sheet: "S") } => "defined_name takes one of range: and columns: or rows:, not both",
      ->(_s, w) { w.workbook_protection(hash_value: "YQ==") } => "workbook_protection hash_value: is not written without algorithm_name:",
      ->(_s, w) { w.workbook_protection(spin_count: 1) } => "workbook_protection spin_count: is not written without algorithm_name:",
      ->(_s, w) { w.workbook_protection(revisions_salt_value: "YQ==") } => "workbook_protection revisions_salt_value: is not written without revisions_algorithm_name:",
      ->(_s, w) { w.workbook_protection(algorithm_name: "SHA-512", hash_value: "YQ==", salt_value: "YQ==", spin_count: 1) } => nil,
      ->(s, _w) { s.page_setup(id: "rId1") } => unwritten.call(:id, "page_setup"),
      ->(s, _w) { s.page_setup = { id: "rId1" } } => unwritten.call(:id, "page_setup"),
      ->(s, _w) { s.page_setup = Xlsxrb::Elements::PageSetup.new(id: "rId1") } => nil,
      ->(s, _w) { s.column("A", column_style: 1.5) } => "column column_style: takes #{style}, got 1.5",
      ->(s, _w) { s.group_columns("A", column_style: -1) } => "column column_style: takes #{style}, got -1",
      ->(s, _w) { s.row([1], row_style: true) } => "row row_style: takes #{style}, got true",
      ->(s, _w) { s.row([1, 2], cell_styles: [nil, -1]) } => "row cell_styles: takes a style, or an Array or a Hash of styles, where a style is its name, its index, or a Hash of its options, got -1",
      ->(s, _w) { s.row([1], cell_styles: false) } => "row cell_styles: takes a style, or an Array or a Hash of styles, where a style is its name, its index, or a Hash of its options, got false",
      ->(s, _w) { s.row([1], cell_styles: [0], row_style: :default) && s.row([1], cell_styles: { A: { bold: true } }, row_style: { bold: true }) } => nil,
      table.call(id: 3) => nil, table.call(connection_id: 1) => unwritten.call(:connection_id, "table"), table.call(published: nil) => nil,
      table.call(auto_filter: "A1") => 'table auto_filter: takes true, false, an Elements::AutoFilter, or a Hash of ref:, got "A1"',
      table.call(auto_filter: { ref: "A1:B2" }) => nil, table.call(auto_filter: true) => nil
    }.each_with_index do |(options, message), index|
      define = ->(w) { w.sheet("S") { |s| options.call(s, w) } }
      assert_equal([message] * 2, %i[build write].map { |way| rejection { Xlsxrb.public_send(way, &define) } }, index)
    end
  end

  test "sheet_format writes the row height that a file needs, and custom_height for one that is given" do
    {
      { default_column_width: 20 } => '<sheetFormatPr defaultRowHeight="15" defaultColWidth="20"/>', { default_row_height: 30 } => '<sheetFormatPr defaultRowHeight="30" customHeight="1"/>'
    }.each do |options, element|
      [->(s) { s.sheet_format(**options) }, ->(s) { s.sheet_format = options }].each do |set|
        define = ->(w) { w.sheet("S") { |s| set.call(s) || s.row([1]) } }
        built = Xlsxrb.build(&define)
        [Xlsxrb.write(built), Xlsxrb.write(&define)].each do |bytes|
          assert_equal(element, zip_entry(bytes, "xl/worksheets/sheet1.xml")[/<sheetFormatPr[^>]*>/].gsub(".0", ""))
          assert_equal(built.sheet(0).sheet_format, Xlsxrb.load(StringIO.new(bytes)).sheet(0).sheet_format)
        end
      end
    end
    sheet = Xlsxrb::Elements::Worksheet.new(name: "S", sheet_format: Xlsxrb::Elements::SheetFormat.new(default_column_width: 20))
    bytes = Xlsxrb.write(Xlsxrb::Elements::Workbook.new(sheets: [sheet]))
    assert_include(zip_entry(bytes, "xl/worksheets/sheet1.xml"), '<sheetFormatPr defaultRowHeight="15" defaultColWidth="20.0"/>')
  end

  test "the filter of a table leaves out its totals row" do
    define = lambda do |w|
      w.sheet("S") do |s|
        [%w[N], [1], [2], [nil]].each { |row| s.row(row) }
        s.table("A1:A4", columns: ["N"], totals_row_count: 1)
      end
    end
    built = Xlsxrb.build(&define)
    assert_equal("A1:A3", built.sheet(0).tables.first.auto_filter.ref)
    [Xlsxrb.write(built), Xlsxrb.write(&define)].each do |bytes|
      assert_equal([["A1:A4", "A1:A3"]], zip_entry(bytes, "xl/tables/table1.xml").scan(/ ref="([^"]+)".*<autoFilter ref="([^"]+)"/))
      assert_equal("A1:A3", Xlsxrb.load(StringIO.new(bytes)).sheet(0).tables.first.auto_filter.ref)
    end
  end

  test "a 3-D chart shows the series axis that it is given, and keeps it when it is loaded and written" do
    axis = lambda do |bytes|
      zip_entry(bytes, "xl/charts/chart1.xml").then { |xml| [xml[%r{<c:serAx>.*?<c:delete val="(\d)"/>.*</c:serAx>}, 1], xml[/3DChart>.*3DChart>/].scan("<c:axId ").size] }
    end
    {
      [:line3d, {}] => ["1", 3], [:line3d, { series_axis: {} }] => ["0", 3], [:line3d, { series_axis: { delete: true } }] => ["1", 3], [:column3d, {}] => [nil, 2],
      [:column3d, { grouping: :standard, series_axis: { tick_label_position: :low } }] => ["0", 3], [:area3d, { series_axis: {} }] => ["0", 3]
    }.each do |(type, options), expected|
      define = one_sheet_with_chart { |s| s.chart(type, series: [{ values: "S!$B$1:$C$1" }], **options) }
      warnings = capture_warnings do
        [Xlsxrb.write(Xlsxrb.build(&define)), Xlsxrb.write(&define)].each do |bytes|
          assert_equal(expected, axis.call(bytes), [type, options].inspect)
          assert_equal(expected, axis.call(Xlsxrb.write(without_kept_parts(Xlsxrb.load(StringIO.new(bytes))))), [type, options].inspect)
        end
      end
      assert_equal("", warnings)
    end
  end

  def one_sheet_with_chart
    lambda do |w|
      w.sheet("S") do |s|
        s.row(["x", 1, 2])
        yield s
      end
    end
  end

  # Asserts that +held+, the Hash of a part of a chart, has what +given+ has. A chart also holds what is written for
  # an option that is not given.
  def assert_held(given, held, path = [])
    case given
    when Hash
      given.each { |key, value| key == :number_format ? assert_equal(value, held.dig(key, :format_code), path.inspect) : assert_held(value, held && held[key], [*path, key]) }
    when Array
      assert_equal(given.size, held&.size, path.inspect)
      given.each_index { |index| assert_held(given[index], held[index], [*path, index]) }
    when true then assert_true(held == true || held.is_a?(Hash), path.inspect)
    else assert_equal(given, held, path.inspect)
    end
  end

  test "a chart takes each keyword under its spelled-out name in build and stream" do
    options = chart_keywords_with_spelled_out_names
    definition = one_sheet_with_chart { |s| s.chart(:combo, **options) }
    built = Xlsxrb.build(&definition)
    written = [Xlsxrb.write(built), Xlsxrb.write(&definition)].map { |bytes| zip_entry(bytes, "xl/charts/chart1.xml") }
    chart_keywords_of_other_types.each do |type, given|
      given.each_key { |key| assert_rejected("keyword #{key.inspect} for chart with series of type :bar is not written to the file") { |s, _w| s.chart(:combo, **options, key => given.fetch(key)) } unless key == :split_type }
      other = one_sheet_with_chart { |s| s.chart(type, series: [{ values: "S!$B$1:$C$1" }], **given) }
      assert_held(given, Xlsxrb.build(&other).sheet(0).charts.first.to_h)
      assert_nil(rejection { Xlsxrb.write(&other) })
    end
    # One Hash of error bars is held as an Array of it.
    options[:series].first[:error_bars] = [options[:series].first[:error_bars]]
    held = built.sheet(0).charts.first.to_h
    # The labels of the chart are written into each series without labels of its own.
    assert_held(options.except(:legend, :data_labels), held)
    assert_held(options[:data_labels], held[:series].last[:data_labels])
    assert_equal({ position: :right, layout: { x: 0.7, width: 0.2, height_mode: :edge }, entries: [{ index: 1, delete: true }] }, held[:legend])
    ["<c:barDir val=\"bar\"/>", "<c:showVal val=\"1\"/><c:showCatName val=\"1\"/><c:showSerName val=\"1\"/>", "<c:tickLblPos val=\"low\"/>",
     "<c:lblAlgn val=\"l\"/><c:lblOffset val=\"50\"/><c:tickLblSkip val=\"2\"/><c:noMultiLvlLbl val=\"1\"/>",
     "<c:builtInUnit val=\"thousands\"/>", "<c:custUnit val=\"500\"/>", "<c:dispRSqr val=\"1\"/><c:dispEq val=\"1\"/>",
     "<c:rotX val=\"10\"/><c:hPercent val=\"80\"/><c:rotY val=\"20\"/><c:rAngAx val=\"1\"/>",
     "<c:showHorzBorder val=\"1\"/><c:showVertBorder val=\"0\"/>", "formatCode=\"0.00\""].each { |xml| written.each { |chart| assert_include(chart, xml) } }
  end

  test "pivot_table takes its keywords under their spelled-out names in build and stream" do
    pivot = lambda do |options|
      lambda do |w|
        w.sheet("S") do |s|
          s.row(%w[Region Product Amount])
          s.row(["East", "Widget", 100])
          s.pivot_table("S!$A$1:$C$2", row_fields: ["Region"], data_fields: [{ field: "Amount" }], field_names: %w[Region Product Amount], **options)
        end
      end
    end
    xml = ->(bytes) { Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.read_entry("xl/pivotTables/pivotTable1.xml") } }
    current = { column_fields: ["Product"], destination: "H3", column_grand_totals: false, first_data_column: 2, column_page_count: 3,
                style_info: { name: "PivotStyleLight16", show_column_headers: true, show_column_stripes: false } }

    built = stream = nil
    assert_equal("", capture_warnings { built = xml.call(Xlsxrb.write(Xlsxrb.build(&pivot.call(current)))) })
    assert_equal("", capture_warnings { stream = xml.call(Xlsxrb.write(&pivot.call(current))) })
    [built, stream].each do |written|
      assert_include(written, '<location ref="H3" firstHeaderRow="1" firstDataRow="1" firstDataCol="2" colPageCount="3"/>')
      assert_include(written, 'colGrandTotals="0"')
      assert_include(written, '<colFields count="1"><field x="1"/></colFields>')
      assert_include(written, '<pivotTableStyleInfo name="PivotStyleLight16" showColHeaders="1" showColStripes="0"/>')
    end
  end

  # A value for each option of a chart title or axis, by the name the option has in the Hash of the title or of the axis.
  CHART_NESTED_OPTION_VALUES = {
    title: "T", font: { bold: true }, layout: { x: 0.1, y: 0.1, width: 0.5, height: 0.5 }, color: "FF0000", none: true, width: 2, dash: :dash,
    rotation: -90, overlay: true, tick_label_position: :low, major_gridlines: true, minor_gridlines: true,
    delete: true, orientation: :max_min, number_format: "0.00", major_tick_mark: :cross, minor_tick_mark: :in, crosses: :min,
    crosses_at: 2, tick_label_skip: 2, tick_mark_skip: 3, label_offset: 50, auto: false, label_alignment: :left,
    no_multi_level_labels: true, cross_between: :mid_category, major_unit: 5, minor_unit: 1, max: 100, min: 1, log_base: 10,
    display_units: :thousands, position: :top, label_rotation: -45, type: :date, base_time_unit: :days,
    major_time_unit: :months, minor_time_unit: :days
  }.freeze
  # Options that are written only together with another option of the same Hash.
  CHART_NESTED_OPTION_COMPANIONS = { base_time_unit: { type: :date }, major_time_unit: { type: :date }, minor_time_unit: { type: :date } }.freeze

  # The keywords of the options of the parts of a chart, which 0.4.0 removed.
  CHART_FLAT_KEYWORDS = %i[
    title_overlay title_font title_fill_color title_no_fill title_line_color title_line_width title_line_dash title_rotation cat_axis_title val_axis_title
    cat_axis_title_font cat_axis_title_fill cat_axis_title_no_fill cat_axis_title_line_color cat_axis_title_line_width cat_axis_title_line_dash cat_axis_title_rotation
    val_axis_title_font val_axis_title_fill val_axis_title_no_fill val_axis_title_line_color val_axis_title_line_width val_axis_title_line_dash val_axis_title_rotation
    cat_axis_tick_lbl_pos val_axis_tick_lbl_pos cat_axis_major_gridlines val_axis_major_gridlines cat_axis_minor_gridlines val_axis_minor_gridlines cat_axis_delete
    val_axis_delete cat_axis_orientation val_axis_orientation cat_axis_num_fmt val_axis_num_fmt cat_axis_major_tick_mark cat_axis_minor_tick_mark
    val_axis_major_tick_mark val_axis_minor_tick_mark cat_axis_crosses val_axis_crosses cat_axis_crosses_at val_axis_crosses_at cat_axis_tick_lbl_skip
    cat_axis_tick_mark_skip cat_axis_lbl_offset cat_axis_auto cat_axis_lbl_algn cat_axis_no_multi_lvl_lbl val_axis_cross_between val_axis_major_unit val_axis_minor_unit
    cat_axis_scaling_max cat_axis_scaling_min val_axis_scaling_max val_axis_scaling_min cat_axis_log_base val_axis_log_base val_axis_disp_units cat_axis_pos val_axis_pos
    plot_area_fill plot_area_no_fill plot_area_line_color plot_area_line_width plot_area_line_dash plot_area_layout cat_axis_label_rotation val_axis_label_rotation
    cat_axis_font val_axis_font cat_axis_line_color cat_axis_line_width cat_axis_line_dash val_axis_line_color val_axis_line_width val_axis_line_dash cat_axis_fill
    cat_axis_no_fill val_axis_fill val_axis_no_fill cat_axis_type cat_axis_base_time_unit cat_axis_major_time_unit cat_axis_minor_time_unit cat_axis_major_unit
    cat_axis_minor_unit chart_fill chart_no_fill chart_line_color chart_line_width chart_line_dash chart_font sec_val_axis_delete sec_val_axis_orientation
    sec_val_axis_log_base sec_val_axis_scaling_max sec_val_axis_scaling_min sec_val_axis_pos sec_val_axis_major_gridlines sec_val_axis_minor_gridlines sec_val_axis_title
    sec_val_axis_num_fmt sec_val_axis_title_font sec_val_axis_title_fill sec_val_axis_title_no_fill sec_val_axis_title_line_color sec_val_axis_title_line_width
    sec_val_axis_title_line_dash sec_val_axis_title_rotation sec_val_axis_major_tick_mark sec_val_axis_minor_tick_mark sec_val_axis_tick_lbl_pos sec_val_axis_line_color
    sec_val_axis_fill sec_val_axis_no_fill sec_val_axis_line_dash sec_val_axis_line_width sec_val_axis_label_rotation sec_val_axis_font sec_val_axis_crosses
    sec_val_axis_crosses_at sec_val_axis_cross_between sec_val_axis_major_unit sec_val_axis_minor_unit sec_val_axis_disp_units ser_axis_orientation ser_axis_delete
    ser_axis_pos ser_axis_major_tick_mark ser_axis_minor_tick_mark ser_axis_tick_lbl_pos ser_axis_tick_lbl_skip ser_axis_tick_mark_skip
  ].freeze

  test "every chart keyword that gives an option of a part outside its Hash raises and names a Hash form that is written" do
    flat_keywords = CHART_FLAT_KEYWORDS.to_h { |key| [key, Xlsxrb::DslHelpers.removed_chart_keyword(:chart, key)] }
    assert_equal("plot_area: { layout: }", flat_keywords.fetch(:plot_area_layout))
    assert_equal("chart_space: { font: }", flat_keywords.fetch(:chart_font))
    assert_equal("title: { font: }", flat_keywords.fetch(:title_font))
    assert_equal("category_axis: { number_format: }", flat_keywords.fetch(:cat_axis_num_fmt))
    assert_equal("value_axis: { max: }", flat_keywords.fetch(:val_axis_scaling_max))
    assert_equal("secondary_value_axis: { title: { fill: { color: } } }", flat_keywords.fetch(:sec_val_axis_title_fill))
    assert_equal("series_axis: { position: }", flat_keywords.fetch(:ser_axis_pos))
    assert_equal("plot_area: { line: { width: } }, which takes points", flat_keywords.fetch(:plot_area_line_width))
    assert_equal("chart_space: { fill: { none: true } }", flat_keywords.fetch(:chart_no_fill))
    in_emu = flat_keywords.select { |_, replacement| replacement.end_with?(", which takes points") }.keys
    assert_equal(%i[plot_area_line_width cat_axis_line_width val_axis_line_width sec_val_axis_line_width], in_emu)

    series = [{ categories: "S!$A$1:$A$1", values: "S!$B$1:$B$1" }, { categories: "S!$A$1:$A$1", values: "S!$C$1:$C$1" }]
    chart_xml = lambda do |type, options|
      given = type == :combo ? [series.first, series.last.merge(secondary_axis: true)] : series
      zip_entry(Xlsxrb.write(Xlsxrb.build(&one_sheet_with_chart { |s| s.chart(type, series: given, **options) })), "xl/charts/chart1.xml")
    end
    flat_keywords.each do |flat, replacement|
      path = replacement.scan(/(\w+):/).flatten.map(&:to_sym)
      leaf = path.last
      drawing = path.index { |key| %i[line fill].include?(key) }
      part = path[0...(drawing || -1)]
      nest = ->(options) { part.reverse.reduce(options) { |inner, key| { key => inner } } }
      date_axis = part == [:category_axis] && %i[major_unit minor_unit].include?(leaf)
      with = if part.last == :title then { text: "T" }
             elsif date_axis then { type: :date }
             else CHART_NESTED_OPTION_COMPANIONS.fetch(leaf, {})
             end
      type = { series_axis: :surface3d, secondary_value_axis: :combo }.fetch(path.first) { with[:type] ? :line : :column }
      value = CHART_NESTED_OPTION_VALUES.fetch(leaf)
      # A width is written with a color only.
      colored = leaf == :width ? { color: "FF0000" } : {}
      nested = drawing ? { path[drawing] => { leaf => value, **colored } } : { leaf => value }
      base = if with.empty? && colored.empty?
               {}
             else
               nest.call(colored.empty? ? with : { **with, line: colored })
             end

      message = "unknown keyword: #{flat.inspect} for chart; use #{replacement}"
      %i[build write].each do |way|
        assert_raise(ArgumentError.new(message)) { Xlsxrb.public_send(way, &one_sheet_with_chart { |s| s.chart(type, series: series, **base, flat => value) }) }
      end
      assert_equal("", capture_warnings { assert_not_equal(chart_xml.call(type, base), chart_xml.call(type, nest.call(with.merge(nested))), flat.inspect) })
    end
  end

  test "a chart of type :bar or :bar3d has horizontal bars and any other one vertical bars, unless the direction is given" do
    series = [{ values: "S!$B$1:$C$1" }]
    line = [{ type: :bar, **series[0] }, { type: :line, **series[0] }]
    direction = ->(bytes) { zip_entry(bytes, "xl/charts/chart1.xml")[/<c:barDir val="(\w+)"/, 1] }
    {
      ->(s) { s.chart(:bar, series: series) } => "bar",
      ->(s) { s.chart(type: :bar, series: series) } => "bar",
      ->(s) { s.chart(:bar) { |c| c.series = series } } => "bar",
      ->(s) { s.chart(series: series) { |c| c.type = :bar } } => "bar",
      ->(s) { s.chart(:bar3d, series: series) } => "bar",
      ->(s) { s.chart(:bar, series: series, bar_direction: :bar) } => "bar",
      ->(s) { s.chart(:bar, series: series, bar_direction: :column) } => "col",
      ->(s) { s.chart(:bar, series: series, bar_direction: nil) } => "bar",
      ->(s) { s.chart(:column, series: series) } => "col",
      ->(s) { s.chart(series: series) } => "col",
      ->(s) { s.chart(:combo, series: line) } => "col",
      ->(s) { s.chart(series: line) } => "col",
      ->(s) { s.chart(:column3d, series: series) } => "col",
      ->(s) { s.chart(series: series) { |c| c.type = :column3d } } => "col",
      ->(s) { s.chart(:bar3d, series: series, bar_direction: :bar) } => "bar",
      ->(s) { s.chart(:bar3d, series: series, bar_direction: :column) } => "col"
    }.each_with_index do |(chart, expected), index|
      [->(definition) { Xlsxrb.write(Xlsxrb.build(&definition)) }, ->(definition) { Xlsxrb.write(&definition) }].each do |write|
        bytes = nil
        assert_equal("", capture_warnings { bytes = write.call(one_sheet_with_chart(&chart)) }, index.to_s)
        loaded = Xlsxrb.load(StringIO.new(bytes))
        assert_equal([expected, expected], [direction.call(bytes), direction.call(Xlsxrb.write(without_kept_parts(loaded)))], index.to_s)
        assert_equal(expected == "bar" ? :bar : :column, loaded[0].charts[0].to_h[:bar_direction], index.to_s)
      end
    end
  end

  test "a file whose bar chart leaves out the direction has vertical bars, and is written with them" do
    bytes = Xlsxrb.write(&one_sheet_with_chart { |s| s.chart(:bar, series: [{ values: "S!$B$1:$C$1" }]) })
    ["<c:barDir/>", ""].each do |element|
      loaded = Xlsxrb.load(StringIO.new(rewrite_entry(bytes, "xl/charts/chart1.xml") { |xml| xml.sub('<c:barDir val="bar"/>', element) }))
      assert_equal(:column, loaded[0].charts[0].to_h[:bar_direction])
      assert_include(zip_entry(Xlsxrb.write(without_kept_parts(loaded)), "xl/charts/chart1.xml"), '<c:barDir val="col"/>')
    end
  end

  test "a chart of type :column3d takes and writes what one of type :bar3d with vertical bars does, and is read as one" do
    series = [{ values: "S!$B$1:$C$1", shape: :cone, trendlines: [{ type: :linear }] }]
    options = { series: series, bar_shape: :cylinder, gap_width: 50, gap_depth: 60, grouping: :clustered, data_labels: { show_value: true }, view_3d: { rotation_x: 10 } }
    written, expected = [{ type: :column3d }, { type: :bar3d, bar_direction: :column }].map { |type| built_and_streamed("xl/charts/chart1.xml") { |s| s.chart(**type, **options) } }
    assert_equal([[], []], written.map(&:last))
    assert_equal(expected, written)
    assert_include(written[0][0], "<c:bar3DChart>")
    book = Xlsxrb.build(&one_sheet_with_chart { |s| s.chart(:column3d, **options) })
    read = Xlsxrb.load(StringIO.new(Xlsxrb.write(book)))
    assert_equal(%i[bar3d bar3d], [book, read].map { |workbook| workbook[0].charts[0].type })
    # A chart that was read has its direction, so that it does not warn.
    chart = read[0].charts[0]
    assert_equal("", capture_warnings { Xlsxrb.write(without_kept_parts(read)) })
    assert_equal("", capture_warnings { Xlsxrb.write(without_kept_parts(read.with(sheets: [read[0].with(charts: [chart.with(title: "T")])]))) })
  end

  test "ChartBuilder accepts chart keywords under their spelled-out names" do
    options = chart_keywords_with_spelled_out_names
    configure = lambda do |chart|
      chart.data_labels(**options[:data_labels])
      chart.category_axis(**options[:category_axis])
      chart.value_axis = options[:value_axis]
      chart.secondary_value_axis(**options[:secondary_value_axis])
      chart.view_3d(**options[:view_3d])
      chart.data_table(**options[:data_table])
      chart.series(**options[:series].first)
      chart.series(categories: "S!$A$1:$A$1", values: "S!$C$1:$C$1", secondary_axis: true) do |series|
        series.data_labels(**options[:series].first[:data_labels])
        series.trendlines = options[:series].first[:trendlines]
      end
    end
    builders = %i[data_labels category_axis value_axis secondary_value_axis view_3d data_table series]
    definition = -> { one_sheet_with_chart { |s| s.chart(:combo) { |chart| configure.call(chart) } } }
    built = Xlsxrb.build(&definition.call)
    options[:series].first[:error_bars] = [options[:series].first[:error_bars]]
    stored = built.sheet(0).charts.first.to_h
    assert_held(options.slice(*builders - %i[data_labels series]), stored)
    assert_held(options[:data_labels].except(:labels), stored[:data_labels])
    assert_held(options[:series].first, stored[:series].first)
    assert_held(options[:series].first.slice(:data_labels, :trendlines), stored[:series].last)
  end

  # The keywords of a chart that took the place of a second one in 0.4.0.
  def chart_keywords_of_each_kind
    data = { categories: "S!$A$1:$A$1", values: "S!$B$1:$C$1" }
    bars = [{ direction: :x, value_type: :percentage, value: 1 }, { direction: :y, value_type: :percentage, value: 5 }]
    { view_3d: { rotation_x: 10 }, secondary_value_axis: { delete: true }, style: 5, rounded_corners: true, protection: { chart_object: true },
      print_settings: { page_setup: { orientation: :landscape } }, plot_area: { layout: { x: 0.1, y: 0.1 } }, chart_space: { font: { bold: true } },
      category_axis: { label_rotation: 1 }, series: [data, { **data, trendlines: { type: :linear }, error_bars: bars, secondary_axis: true }] }
  end

  test "chart takes its settings, its plot area, and the trendlines and error bars of a series in build and stream" do
    options = chart_keywords_of_each_kind
    definition = one_sheet_with_chart { |s| s.chart(:scatter, **options) }
    built = written = nil
    assert_equal("", capture_warnings do
      built = Xlsxrb.build(&definition)
      written = [Xlsxrb.write(built), Xlsxrb.write(&definition)].map { |bytes| zip_entry(bytes, "xl/charts/chart1.xml") }
    end)
    series = built.sheet(0).charts.first.to_h[:series].last
    assert_held({ trendlines: [{ type: :linear }], error_bars: options[:series].last[:error_bars], secondary_axis: true }, series)
    ['<c:style val="5"/>', '<c:roundedCorners val="1"/>', '<c:rotX val="10"/>', '<c:protection><c:chartObject val="1"/></c:protection>',
     '<c:pageSetup orientation="landscape"/>', '<c:x val="0.1"/>', '<a:defRPr b="1"/>', '<a:bodyPr rot="60000"/>', '<c:trendlineType val="linear"/>',
     '<c:errDir val="x"/>', '<c:errDir val="y"/>', '<c:delete val="1"/>'].each { |xml| written.each { |chart| assert_include(chart, xml) } }
  end

  test "ChartBuilder takes view_3d, and one or more trendlines and error bars of a series" do
    options = chart_keywords_of_each_kind
    definition = one_sheet_with_chart do |s|
      s.chart(:scatter, **options.slice(:style, :rounded_corners, :protection, :print_settings)) do |chart|
        chart.view_3d(**options[:view_3d])
        chart.view_3d = options[:view_3d]
        chart.chart_space(**options[:chart_space])
        chart.category_axis(**options[:category_axis])
        chart.series(**options[:series].last)
        chart.series { |series| options[:series].first.each { |key, value| series.public_send(:"#{key}=", value) } }
      end
    end
    built = written = nil
    assert_equal("", capture_warnings do
      built = Xlsxrb.build(&definition)
      written = [Xlsxrb.write(built), Xlsxrb.write(&definition)].map { |bytes| zip_entry(bytes, "xl/charts/chart1.xml") }
    end)
    held = built.sheet(0).charts.first.to_h
    assert_held({ view_3d: { rotation_x: 10 }, category_axis: options[:category_axis] }, held)
    assert_held({ trendlines: [{ type: :linear }], error_bars: options[:series].last[:error_bars] }, held[:series].first)
    written.each { |xml| assert_equal([2, 4], [xml.scan("<c:ser>").size, xml.scan("<c:errBars>").size * 2]) }
  end

  test "chart raises for a keyword that is not written, in build and stream" do
    bars = { direction: :y, value_type: :fixed_value, value: 1 }
    series = { values: "S!$B$1:$C$1", type: :bar, error_bars: bars, data_points: [{ index: 0, explosion: 5 }] }
    line = { values: "S!$B$1:$C$1", type: :line }
    written = { series: [series, line],
                title: { text: "T", layout: { x: 0.1, width: 0.5 } }, category_axis: { fill: { color: "FF0000" }, title: { text: "X" }, major_gridlines: { line: { color: "00FF00" } } },
                data_labels: { show_legend_key: true, show_value: true, labels: [{ index: 0, layout: { x: 0.1 } }] }, plot_area: { layout: { x: 0.1 } } }
    definition = one_sheet_with_chart { |s| s.chart(:combo, **written) }
    [Xlsxrb.write(Xlsxrb.build(&definition)), Xlsxrb.write(&definition)].each do |bytes|
      xml = zip_entry(bytes, "xl/charts/chart1.xml")
      assert_include(xml, '<c:showLegendKey val="1"/><c:showVal val="1"/>')
      assert_equal(1, xml.scan("<c:lineChart>").size)
    end
    unwritten = ->(key, part) { "keyword #{key.inspect} for chart #{part} is not written to the file" }
    axis = written.fetch(:category_axis)
    {
      { series: [{ **series, bogus: 1 }, line] } => unwritten.call(:bogus, "series"), { series: [{ **series, error_bars: { **bars, scale: 2 } }, line] } => unwritten.call(:scale, "series error_bars"),
      { series: [{ **series, data_points: [{ index: 0, explosion: 5, position: :top }] }, line] } => unwritten.call(:position, "series data_points"),
      { title: { text: "T", bogus: 1 } } => unwritten.call(:bogus, "title"), { title: { text: "T", layout: { x: 0.1, target: :inner } } } => unwritten.call(:target, "title layout"),
      { category_axis: { **axis, fill_color: "0000FF" } } => "unknown keyword: :fill_color for chart category_axis; use fill: { color: }",
      { category_axis: { **axis, title: { text: "X", overlay: true } } } => unwritten.call(:overlay, "category_axis title"),
      { category_axis: { **axis, major_gridlines: { fill_color: "0000FF" } } } => unwritten.call(:fill_color, "category_axis major_gridlines"),
      { data_labels: { show_value: true, bogus: 1 } } => unwritten.call(:bogus, "data_labels"),
      { data_labels: { labels: [{ index: 0, layout: { x: 0.1, width: 0.5 } }] } } => unwritten.call(:width, "data_labels labels layout"),
      { plot_area: { layout: { x: 0.1 }, bogus: 1 } } => unwritten.call(:bogus, "plot_area")
    }.each { |options, message| assert_rejected(message) { |s, _w| s.chart(:combo, **written, **options) } }
  end

  test "chart raises for a keyword of a font and of the print settings that is not written, in build and stream" do
    a_font = { font: { name: "Arial", size: 9, bold: true, italic: true, color: "FF0000" } }
    options = {
      series: [{ values: "S!$B$1:$C$1", trendlines: { type: :linear, label: a_font }, data_labels: { labels: [{ index: 0, **a_font }], **a_font } }],
      title: { text: "T", **a_font }, legend: { entries: [{ index: 0, **a_font }], **a_font }, category_axis: { title: { text: "X", **a_font }, **a_font },
      value_axis: { display_units: { built_in_unit: :thousands, label: a_font }, **a_font }, chart_space: a_font, data_table: { show_keys: true, **a_font },
      print_settings: {
        header_footer: { odd_header: "H", odd_footer: "F", even_header: "H", even_footer: "F", first_header: "H", first_footer: "F" },
        page_margins: { left: 0.5, right: 0.5, top: 0.5, bottom: 0.5, header: 0.1, footer: 0.1 },
        page_setup: { paper_size: 9, first_page_number: 1, orientation: :landscape, horizontal_dpi: 300, vertical_dpi: 300, copies: 1 }
      }
    }
    %i[build write].each { |way| assert_nil(rejection { Xlsxrb.public_send(way, &one_sheet_with_chart { |s| s.chart(:line, **options) }) }) }
    with_underline = lambda do |held, (key, *rest)|
      next { **held, underline: :single } if key.nil?

      held.dup.tap { |changed| changed[key] = with_underline.call(held[key], rest) }
    end
    [
      [:series, 0, :trendlines, :label, :font], [:series, 0, :data_labels, :labels, 0, :font], [:series, 0, :data_labels, :font], %i[title font], [:legend, :entries, 0, :font], %i[legend font],
      %i[category_axis title font], %i[category_axis font], %i[value_axis display_units label font], %i[value_axis font], %i[chart_space font], %i[data_table font],
      %i[print_settings header_footer], %i[print_settings page_margins], %i[print_settings page_setup], %i[print_settings]
    ].each do |path|
      assert_rejected("keyword :underline for chart #{path.grep(Symbol).join(" ")} is not written to the file") { |s, _w| s.chart(:line, **with_underline.call(options, path)) }
    end
  end

  test "ChartBuilder raises for a keyword of a part that is not written, and keeps the part as it was" do
    unwritten = ->(key, part) { "keyword #{key.inspect} for chart #{part} is not written to the file" }
    bars = { direction: :y, value_type: :fixed_value, value: 1 }
    {
      unwritten.call(:target, "title layout") => ->(chart) { chart.title(text: "U", layout: { target: :inner }) },
      unwritten.call(:overlay, "category_axis title") => ->(chart) { chart.category_axis(title: { text: "X", overlay: true }) },
      unwritten.call(:height, "data_labels labels layout") => ->(chart) { chart.data_labels = { show_value: true, labels: [{ index: 0, layout: { x: 0.1, height: 0.5 } }] } },
      unwritten.call(:scale, "series error_bars") => ->(chart) { chart.series(values: "S!$C$1:$C$1", error_bars: { **bars, scale: 2 }) },
      unwritten.call(:position, "series trendlines label") => ->(chart) { chart.series(values: "S!$C$1:$C$1") { |series| series.trendlines = { type: :linear, label: { number_format: "0.0", position: :top } } } }
    }.each do |message, call|
      files = [true, false].map do |with_call|
        definition = one_sheet_with_chart do |s|
          s.chart(:line, title: "T", series: { values: "S!$B$1:$C$1" }) { |chart| assert_equal(message, rejection { call.call(chart) }) if with_call }
        end
        [Xlsxrb.write(Xlsxrb.build(&definition)), Xlsxrb.write(&definition)].map { |bytes| zip_entry(bytes, "xl/charts/chart1.xml") }
      end
      assert_equal(files[1], files[0], message)
    end
  end

  # The parts of a chart that have a line, each with the line and the fill that +forms+ gives for
  # its kind: +box+ (a line in points and a fill), +rule+ (a line and no fill), +area+ (a line in
  # EMU and a fill), +axis+, and +space+ (the chart space). The charts are keyed by their type.
  def charts_with_every_drawing_part(forms)
    data = { categories: "Data!$A$1:$A$1", values: "Data!$B$1:$C$1" }
    box, rule, area, axis, space = forms.values_at(:box, :rule, :area, :axis, :space)
    an_axis = { title: { text: "Axis", **box }, major_gridlines: rule, minor_gridlines: rule, **axis }
    series = {
      **data, trendlines: [{ type: :linear, label: { number_format: "0.0", **box }, **rule }],
              error_bars: { direction: :y, value_type: :fixed_value, value: 1, **box },
              data_labels: { show_value: true, labels: [{ index: 0, **box }], leader_lines: rule, **box }
    }
    {
      line: {
        series: [series], title: { text: "Title", **box }, legend: { position: :right, **box }, category_axis: an_axis,
        value_axis: { display_units: { built_in_unit: :thousands, label: box }, **an_axis }, plot_area: area, chart_space: space,
        drop_lines: rule, high_low_lines: rule, up_down_bars: { up_bars: box, down_bars: box }, data_table: { show_keys: true, **box },
        pivot_formats: [{ index: 0, **box }]
      },
      bar3d: { series: [data], bar_direction: :column, floor: area, side_wall: area, back_wall: area },
      surface: { series: [data], band_formats: [{ index: 0, **box }] },
      bar: { series: [data, data.merge(secondary_axis: true)], grouping: :stacked, bar_direction: :column, series_lines: rule, secondary_value_axis: an_axis }
    }
  end

  CHART_DRAWING_FORMS = {
    box: { line: { color: "FF0000", width: 1.5, dash: :system_dash }, fill: { color: { scheme: :accent1, alpha: 50 } } },
    rule: { line: { color: "FF0000", width: 1.5, dash: :system_dash } },
    area: { line: { color: "FF0000", width: 1.5, dash: :system_dash }, fill: { none: true } },
    axis: { line: { color: "FF0000", width: 1.5, dash: :system_dash }, fill: { color: "00FF00" } },
    space: { line: { color: "FF0000", width: 1.5, dash: :system_dash }, fill: { color: "00FF00" } }
  }.freeze

  # The charts of a built workbook and of a stream. The cells the charts refer to are on another
  # sheet than the one named, so that neither holds a cache of their values.
  def written_charts(charts, &write)
    definition = one_sheet_with_chart { |s| charts.each { |type, options| write ? write.call(s, type, options) : s.chart(type, **options) } }
    [Xlsxrb.write(Xlsxrb.build(&definition)), Xlsxrb.write(&definition)].map do |bytes|
      (1..charts.size).map { |index| zip_entry(bytes, "xl/charts/chart#{index}.xml") }
    end
  end

  test "every chart part takes line: and fill:, in build and stream" do
    nested = nil
    assert_equal("", capture_warnings { nested = written_charts(charts_with_every_drawing_part(CHART_DRAWING_FORMS)) })
    assert_equal(nested.first, nested.last)
    line = '<a:ln w="19050"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:prstDash val="sysDash"/></a:ln>'
    assert_equal([25, 3, 1, 6], nested.first.map { |chart| chart.scan(line).size })
    assert_equal([13, 0, 1, 1], nested.first.map { |chart| chart.scan('<a:solidFill><a:schemeClr val="accent1"><a:alpha val="50000"/></a:schemeClr></a:solidFill>').size })
    assert_equal([1, 3, 0, 0], nested.first.map { |chart| chart.scan("<a:noFill/>").size })
    assert_equal([3, 0, 0, 1], nested.first.map { |chart| chart.scan('<a:solidFill><a:srgbClr val="00FF00"/></a:solidFill>').size })
  end

  test "every chart part raises for a flat keyword of its line or its fill and names the key of line: or fill: to use" do
    names = { line_color: "line: { color: }", line_width: "line: { width: }", line_dash: "line: { dash: }", no_line: "line: { none: true }", fill_color: "fill: { color: }", no_fill: "fill: { none: true }" }
    in_points = %w[plot_area category_axis value_axis secondary_value_axis floor side_wall back_wall]
    raised = Hash.new { |hash, key| hash[key] = [] }
    kinds = { box: %i[line_color line_width line_dash no_line fill_color no_fill], rule: %i[line_color line_width line_dash no_line],
              area: %i[line_color line_width line_dash no_line fill_color no_fill], axis: %i[line_color line_width line_dash no_line no_fill],
              space: %i[line_color line_width line_dash no_line fill_color no_fill] }
    message_of = lambda do |way, type, options|
      Xlsxrb.public_send(way, &one_sheet_with_chart { |s| s.chart(type, **options) })
      nil
    rescue ArgumentError => e
      e.message
    end
    kinds.each do |kind, keys|
      keys.each do |key|
        # Only the parts of one kind have the flat keyword, and the first of them that is checked raises.
        charts_with_every_drawing_part(CHART_DRAWING_FORMS.merge(kind => { key => 1 })).each do |type, options|
          options.each do |keyword, part|
            given = keyword == :secondary_value_axis ? { keyword => part, series: options.fetch(:series) } : { keyword => part }
            messages = %i[build write].map { |way| message_of.call(way, type, given) }.uniq
            next if messages == [nil]

            context = messages.first[/ for chart (.*); use /, 1]
            assert_equal(["unknown keyword: #{key.inspect} for chart #{context}; use #{names.fetch(key)}#{", which takes points" if key == :line_width && in_points.include?(context)}"], messages)
            raised[key] << context
          end
        end
      end
    end
    parts = %w[back_wall band_formats category_axis chart_space data_table drop_lines floor high_low_lines legend pivot_formats plot_area secondary_value_axis series_lines side_wall title value_axis]
    assert_empty(parts - raised.fetch(:line_color))
    assert_empty(parts - raised.fetch(:line_width))
    ["FF0000", { scheme: :accent1 }].product(%i[plot_area chart_space category_axis value_axis secondary_value_axis]).each do |color, keyword|
      error = ArgumentError.new("chart #{keyword} fill: takes a Hash, got #{color.inspect}; use fill: { color: }")
      assert_raise(error) { Xlsxrb.build(&one_sheet_with_chart { |s| s.chart(:line, keyword => { fill: color }) }) }
    end
  end

  test "every chart part takes line: { none: true }, which a loaded chart keeps apart from the fill" do
    none = { line: { none: true } }
    boxed = { **none, fill: { color: "00FF00" } }
    forms = { box: boxed, rule: none, area: boxed, axis: boxed, space: boxed }
    nested = nil
    assert_equal("", capture_warnings { nested = written_charts(charts_with_every_drawing_part(forms)) })
    assert_equal(nested.first, nested.last)
    assert_equal([25, 3, 1, 6], nested.first.map { |chart| chart.scan("<a:ln><a:noFill/></a:ln>").size })
    assert_equal([25, 3, 1, 6], nested.first.map { |chart| chart.scan("<a:noFill/>").size })

    definition = one_sheet_with_chart { |s| charts_with_every_drawing_part(forms).each { |type, options| s.chart(type, **options) } }
    bytes = Xlsxrb.write(Xlsxrb.build(&definition))
    loaded = Xlsxrb.load(StringIO.new(bytes))
    rewritten = Xlsxrb.write(without_kept_parts(loaded))
    # The value of the error bars is read as a Float.
    chart_xml = ->(file) { (1..nested.first.size).map { |index| zip_entry(file, "xl/charts/chart#{index}.xml").sub('<c:val val="1.0"/>', '<c:val val="1"/>') } }
    assert_equal(chart_xml.call(bytes), chart_xml.call(rewritten))
    read = nil
    Xlsxrb.read(StringIO.new(bytes)) { |sheet| read = sheet.charts if sheet.charts.any? }
    charts = loaded.sheets.flat_map(&:charts)
    assert_equal(charts.map(&:to_h), read.map(&:to_h))
    assert_equal([true, Xlsxrb::Elements::DrawingFill.new(color: "00FF00")], [charts.first.legend.line.none?, charts.first.legend.fill])
    assert_equal([true, "00FF00"], charts.first.plot_area.then { |area| [area.line.none?, area.fill.color.rgb] })
  end

  test "ChartBuilder takes line: and fill: in the setters of the chart parts, and raises for the flat keywords" do
    setters = %i[title legend category_axis value_axis plot_area chart_space data_table data_labels]
    configured = lambda do |forms|
      options = charts_with_every_drawing_part(forms).fetch(:line)
      series = options.fetch(:series).first
      { line: options.merge(data_labels: series.fetch(:data_labels)) }.then do |charts|
        written_charts(charts) do |s, type, given|
          s.chart(type, **given.except(*setters, :series)) do |chart|
            setters.each_with_index { |name, index| index.even? ? chart.public_send(name, **given.fetch(name)) : chart.public_send(:"#{name}=", given.fetch(name)) }
            chart.series(**series.slice(:categories, :values, :error_bars)) do |builder|
              builder.trendlines = series.fetch(:trendlines)
              builder.data_labels = series.fetch(:data_labels)
            end
            chart.series(**series)
          end
        end
      end
    end
    nested = nil
    assert_equal("", capture_warnings { nested = configured.call(CHART_DRAWING_FORMS) })
    assert_equal(nested.first, nested.last)
    assert_equal([31], nested.first.map { |chart| chart.scan('<a:prstDash val="sysDash"/>').size })

    names = { line_color: "line: { color: }", line_dash: "line: { dash: }", no_line: "line: { none: true }", no_fill: "fill: { none: true }", line_width: "line: { width: }" }
    (setters + %i[secondary_value_axis]).product(names.to_a).each do |setter, (key, replacement)|
      replacement += ", which takes points" if key == :line_width && %i[category_axis value_axis secondary_value_axis plot_area].include?(setter)
      builder = Xlsxrb::ChartBuilder.new
      { "" => -> { builder.public_send(setter, key => 1) }, "=" => -> { builder.public_send(:"#{setter}=", { key => 1 }) } }.each do |ending, call|
        assert_raise(ArgumentError.new("unknown keyword: #{key.inspect} for ChartBuilder##{setter}#{ending}; use #{replacement}"), &call)
      end
    end
    built = Xlsxrb::ChartBuilder.new
    built.title(text: "T", line: { color: "#ff0000", width: 2 }, fill: { none: true })
    built.legend = { line: { dash: :dash }, fill: { none: true } }
    assert_equal({ text: "T", line: { color: "#ff0000", width: 2 }, fill: { none: true } }, built.title)
    assert_equal({ line: { dash: :dash }, fill: { none: true } }, built.legend)
  end

  test "legend: false writes a chart without a legend, and a chart without legend: has one" do
    charts = {
      false => [->(s) { s.chart(:line, legend: false) }, ->(s) { s.chart(:line) { |chart| chart.legend = false } }],
      true => [->(s) { s.chart(:line) }, ->(s) { s.chart(:line, legend: nil) }, ->(s) { s.chart(:line, legend: {}) }, ->(s) { s.chart(:line) { |chart| chart.legend = nil } }]
    }
    assert_equal("", capture_warnings do
      charts.each do |shown, definitions|
        definitions.each do |definition|
          built = Xlsxrb.build(&one_sheet_with_chart(&definition))
          [Xlsxrb.write(built), Xlsxrb.write(&one_sheet_with_chart(&definition))].each { |bytes| assert_equal(shown, zip_entry(bytes, "xl/charts/chart1.xml").include?("<c:legend>")) }
          chart = built.sheets.first.charts.first
          assert_equal(shown, chart.to_h[:legend] != false)
          assert_equal(chart, chart.with(name: chart.name))
          assert_nil(chart.legend) unless shown
        end
      end
      Xlsxrb.build(&one_sheet_with_chart { |s| s.chart(:line) { |chart| assert_equal([false, false], [chart.legend = false, chart.legend]) } })
    end)
    chart = Xlsxrb::Elements::Chart.new(type: :bar, legend: false)
    assert_equal([{ type: :bar, legend: false }, nil], [chart.to_h, chart.legend])
    assert_equal({ type: :bar, legend: { position: :right } }, chart.with(legend: nil).to_h)
    assert_equal(:top, chart.with(legend: { position: :top }).legend.position)
    message = "legend must be an Elements::ChartLegend, a Hash, false, or nil (got true)"
    assert_raise(ArgumentError.new(message)) { Xlsxrb.build(&one_sheet_with_chart { |s| s.chart(:line, legend: true) }) }
  end

  test "the legend of a built and of a loaded chart returns its border and its fill as value objects" do
    legend = { position: :top, line: { color: "FF0000", width: 1.5, dash: :system_dash }, fill: { color: { scheme: :accent1 } } }
    definition = one_sheet_with_chart { |s| s.chart(:line, legend: legend) }
    built = Xlsxrb.build(&definition)
    [built, Xlsxrb.load(StringIO.new(Xlsxrb.write(built))), Xlsxrb.load(StringIO.new(Xlsxrb.write(&definition)))].each do |workbook|
      assert_equal("", capture_warnings do
        held = workbook.sheets.first.charts.first.legend
        assert_equal(Xlsxrb::Elements::DrawingLine.new(**legend.fetch(:line)), held.line)
        assert_equal(Xlsxrb::Elements::DrawingFill.new(**legend.fetch(:fill)), held.fill)
      end)
    end
  end

  NESTED_CHART_SERIES = {
    line: { color: "FF0000", width: 1.5, dash: :system_dash, cap: :round, join: :miter, miter_limit: 800 }, fill: { color: { scheme: :accent1, alpha: 50 } },
    marker: { symbol: :circle, size: 7, line: { color: "0000FF", width: 1, dash: :dash }, fill: { color: "00FF00" } },
    data_points: [
      { index: 0, line: { color: "FF0000", width: 2, dash: :dot }, fill: { color: "00FF00" }, marker: { symbol: :square, size: 5, line: { none: true }, fill: { none: true } } },
      { index: 1, line: { none: true }, fill: { none: true }, marker: { size: 9 } }
    ]
  }.freeze

  test "a series and a data point take line:, fill:, and marker:, in build, stream, and ChartBuilder, and raise for the flat keywords" do
    data = { categories: "Data!$A$1:$A$1", values: "Data!$B$1:$C$1" }
    plain = { line: { none: true }, fill: { none: true }, marker: { symbol: :none } }
    nested = built = blocks = nil
    assert_equal("", capture_warnings { nested = written_charts({ line: { series: [{ **data, **NESTED_CHART_SERIES }, { **data, **plain }] } }) })
    assert_equal(nested.first, nested.last)
    assert_include(nested.first.first, '<c:spPr><a:solidFill><a:schemeClr val="accent1"><a:alpha val="50000"/></a:schemeClr></a:solidFill><a:ln w="19050" cap="rnd">' \
                                       '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:prstDash val="sysDash"/><a:miter lim="800000"/></a:ln></c:spPr>' \
                                       '<c:marker><c:symbol val="circle"/><c:size val="7"/><c:spPr><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill><a:ln w="12700">' \
                                       '<a:solidFill><a:srgbClr val="0000FF"/></a:solidFill><a:prstDash val="dash"/></a:ln></c:spPr></c:marker>')

    assert_equal("", capture_warnings do
      built = written_charts({ line: {} }) do |s, type, _|
        s.chart(type) { |chart| [NESTED_CHART_SERIES, plain].each { |series| chart.series(**data, **series) } }
      end
      blocks = written_charts({ line: {} }) do |s, type, _|
        s.chart(type) do |chart|
          chart.series(**data, **NESTED_CHART_SERIES, line: { color: "123456" }) do |series|
            series.line(**NESTED_CHART_SERIES.fetch(:line))
            series.fill(**NESTED_CHART_SERIES.fetch(:fill))
            series.marker(**NESTED_CHART_SERIES.fetch(:marker))
          end
          chart.series(**data) do |series|
            series.line = Xlsxrb::Elements::DrawingLine.new(none: true)
            series.fill = Xlsxrb::Elements::DrawingFill.new(none: true)
            series.marker = { symbol: :none }
          end
        end
      end
    end)
    assert_equal([nested, nested], [built, blocks])

    replacements = {
      line_color: "line: { color: }", line_width: "line: { width: }", line_dash: "line: { dash: }", line_cap: "line: { cap: }", line_join: "line: { join: }",
      line_miter_limit: "line: { miter_limit: }, which takes percent", no_line: "line: { none: true }", fill_color: "fill: { color: }", no_fill: "fill: { none: true }",
      marker_symbol: "marker: { symbol: }", marker_size: "marker: { size: }", marker_fill: "marker: { fill: { color: } }", marker_no_fill: "marker: { fill: { none: true } }",
      marker_line_color: "marker: { line: { color: } }", marker_line_width: "marker: { line: { width: } }", marker_line_dash: "marker: { line: { dash: } }",
      marker_no_line: "marker: { line: { none: true } }"
    }
    points = replacements.except(:line_cap, :line_join, :line_miter_limit)
    { [{}, "series"] => replacements, [{ data_points: [] }, "series data_points"] => points }.each do |(given, part), flat|
      flat.each do |key, replacement|
        series = given.empty? ? { **data, key => 1 } : { **data, data_points: [{ index: 0, key => 1 }] }
        %i[build write].each do |way|
          assert_raise(ArgumentError.new("unknown keyword: #{key.inspect} for chart #{part}; use #{replacement}")) { Xlsxrb.public_send(way, &one_sheet_with_chart { |s| s.chart(:line, series: [series]) }) }
          context = given.empty? ? "ChartBuilder#series" : "chart series data_points"
          assert_raise(ArgumentError.new("unknown keyword: #{key.inspect} for #{context}; use #{replacement}")) { Xlsxrb.public_send(way, &one_sheet_with_chart { |s| s.chart(:line) { |c| c.series(**series) } }) }
        end
      end
    end
  end

  test "a chart holds the line, the fill, and the marker of a series as value objects, and a loaded chart is equal to the built one" do
    data = { categories: "S!$A$1:$A$1", values: "S!$B$1:$C$1" }
    built = Xlsxrb.build(&one_sheet_with_chart { |s| s.chart(:line, series: [{ **data, **NESTED_CHART_SERIES }]) })
    held = built.sheets.first.charts.first.series.first
    elements = Xlsxrb::Elements
    assert_equal(elements::DrawingLine.new(**NESTED_CHART_SERIES.fetch(:line)), held.line)
    assert_equal(elements::DrawingFill.new(**NESTED_CHART_SERIES.fetch(:fill)), held.fill)
    assert_equal(elements::ChartMarker.new(**NESTED_CHART_SERIES.fetch(:marker)), held.marker)
    assert_equal(NESTED_CHART_SERIES.fetch(:data_points).map { |point| elements::ChartDataPoint.new(**point) }, held.data_points)
    assert_equal(built.sheets.first.charts, Xlsxrb.load(StringIO.new(Xlsxrb.write(built))).sheets.first.charts)
  end

  test "the setters of a series write what they are given, and raise for the flat names of the keys" do
    data = { categories: "Data!$A$1:$A$1", values: "Data!$B$1:$C$1" }
    configured = ->(&block) { written_charts({ line: {} }) { |s, type, _| s.chart(type) { |chart| chart.series(**data, &block) } } }
    short = configured.call do |series|
      series.line(color: "FF0000", width: 2, dash: :dash, cap: :flat, join: :miter, miter_limit: 800)
      series.fill(none: true)
      series.marker(symbol: :circle, line: { color: "FF0000", width: 1, dash: :dot }, fill: { color: "00FF00" })
    end
    line = '<a:ln w="25400" cap="flat"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:prstDash val="dash"/><a:miter lim="800000"/></a:ln>'
    assert_equal([1, 1], short.map { |charts| charts.first.scan(line).size })
    {
      line: { line_color: ":color", line_width: ":width", line_dash: ":dash", line_cap: ":cap", line_join: ":join", line_miter_limit: ":miter_limit", no_line: ":none" },
      fill: { fill_color: ":color", no_fill: ":none" },
      marker: { line_color: "line: { color: }", line_width: "line: { width: }", line_dash: "line: { dash: }", no_line: "line: { none: true }", fill_color: "fill: { color: }", no_fill: "fill: { none: true }" }
    }.each do |setter, names|
      names.each do |key, replacement|
        series = Xlsxrb::ChartBuilder::SeriesBuilder.new
        part = setter == :marker ? "chart series marker" : "chart series: [{ #{setter}: }]"
        [-> { series.public_send(setter, key => 1) }, -> { series.public_send(:"#{setter}=", { key => 1 }) }].each do |call|
          assert_raise(ArgumentError.new("unknown keyword: #{key.inspect} for #{part}; use #{replacement}"), &call)
        end
      end
    end
    assert_raise(ArgumentError.new('chart series marker fill: takes a Hash, got "#00FF00"; use fill: { color: }')) { Xlsxrb::ChartBuilder::SeriesBuilder.new.marker = { fill: "#00FF00" } }

    # A value of another kind is not written.
    {
      line: ["dashed", 'Invalid chart series: [{ line: }] "dashed" (expected a Hash)'], fill: ["FF0000", 'chart series fill: takes a Hash, got "FF0000"; use fill: { color: }'],
      marker: ["none", 'chart series marker: takes a Hash, got "none"']
    }.each do |key, (value, message)|
      left = configured.call { |series| assert_equal(message, rejection { series.public_send(:"#{key}=", value) }) }
      assert_equal(configured.call { |series| series.public_send(:"#{key}=", nil) }, left)
      assert_rejected(message) { |s, _w| s.chart(:line, series: [{ **data, key => value }]) }
    end
  end

  test "the marker of a series whose type has no marker in the file raises, wherever the type is set" do
    data = { categories: "Data!$A$1:$A$1", values: "Data!$B$1:$C$1", data_points: [{ index: 0, marker: { symbol: :circle } }] }
    marked = { **data, marker: { symbol: :circle } }
    [
      ->(s, _w) { s.chart(:column, series: [marked]) },
      ->(s, _w) { s.chart(series: [marked]) { |chart| chart.type = :column } },
      lambda do |s, _w|
        s.chart do |chart|
          chart.series(**data) { |series| series.marker(symbol: :circle) }
          chart.type = :column
        end
      end
    ].each { |call| assert_rejected("keyword :marker for a series of type :column is not written to the file", &call) }
    combo = written_charts({ combo: { series: [{ **data, type: :column }, { **marked, type: :line }] } }).first.first
    assert_equal(3, combo.scan("<c:marker>").size)
  end

  test "a series raises for a line:, a fill:, or a marker: that it cannot write" do
    {
      { line: { color: "FF0000", compound: :double } } => "chart series: [{ line: { compound: } }] is not available for that part yet; that part takes none:, color:, width:, dash:, cap:, join:, miter_limit:",
      { fill: { pattern: { preset: :percent5 } } } => "chart series: [{ fill: { pattern: } }] is not available for that part yet; that part takes color:, none:",
      { marker: { line: { color: "FF0000", cap: :round } } } => "chart series: [{ marker: { line: { cap: } } }] is not available for that part yet; that part takes none:, color:, width:, dash:",
      { data_points: [{ line: { color: "FF0000", cap: :round } }] } => "chart series: [{ data_points: [{ line: { cap: } }] }] is not available for that part yet; that part takes none:, color:, width:, dash:",
      { marker: { symbol: :bogus } } => "Invalid symbol: :bogus"
    }.each do |given, message|
      [->(definition) { Xlsxrb.build(&definition) }, ->(definition) { Xlsxrb.write(&definition) }].each do |write|
        error = assert_raise(ArgumentError, message) { write.call(one_sheet_with_chart { |s| s.chart(:line, series: [{ values: "S!$B$1:$C$1", **given }]) }) }
        assert_true(error.message.start_with?(message), error.message)
      end
    end
    Xlsxrb::ChartBuilder.new.series do |series|
      assert_raise(ArgumentError.new("chart series: [{ line: { compound: } }] is not available for that part yet; that part takes none:, color:, width:, dash:, cap:, join:, miter_limit:")) { series.line(color: "FF0000", compound: :double) }
      assert_raise(ArgumentError.new("keyword :bogus for chart series marker is not written to the file")) { series.marker = { bogus: 1 } }
      assert_raise(ArgumentError) { series.marker(symbol: :bogus) }
      assert_equal([nil, nil], [series.line, series.marker])
    end
  end

  test "chart raises for a line: or a fill: that a part cannot write" do
    {
      { category_axis: { major_gridlines: { fill: { color: "FF0000" } } } } => "chart category_axis: { major_gridlines: { fill: } } is not a keyword of that part, which has no fill",
      { value_axis: { minor_gridlines: { fill: {} } } } => "chart value_axis: { minor_gridlines: { fill: } } is not a keyword of that part, which has no fill",
      { drop_lines: { fill: { none: true } } } => "chart drop_lines: { fill: } is not a keyword of that part, which has no fill",
      { high_low_lines: { fill: "FF0000" } } => "chart high_low_lines: { fill: } is not a keyword of that part, which has no fill",
      { series_lines: { fill: {} } } => "chart series_lines: { fill: } is not a keyword of that part, which has no fill",
      { series: [{ values: "S!$B$1:$C$1", trendlines: [{ type: :linear, fill: {} }] }] } => "chart series: [{ trendlines: [{ fill: }] }] is not a keyword of that part, which has no fill",
      { data_labels: { leader_lines: { fill: {} } } } => "chart data_labels: { leader_lines: { fill: } } is not a keyword of that part, which has no fill",
      { title: { text: "T", line: { none: true, color: "FF0000" } } } => "chart title: { line: } takes none: true or color:, not both",
      { legend: { line: { color: "FF0000", cap: :round } } } => "chart legend: { line: { cap: } } is not available for that part yet; that part takes none:, color:, width:, dash:",
      { data_table: { line: { compound: :double } } } => "chart data_table: { line: { compound: } } is not available for that part yet; that part takes none:, color:, width:, dash:",
      { plot_area: { fill: { pattern: { preset: :percent5 } } } } => "chart plot_area: { fill: { pattern: } } is not available for that part yet; that part takes color:, none:",
      { series_axis: { line: { color: "FF0000" } } } => "chart series_axis: { line: { color: } } is not available for that part yet",
      { series_axis: { fill: { none: true } } } => "chart series_axis: { fill: { none: } } is not available for that part yet",
      { pivot_formats: [{ index: 0, marker: { line: { color: "FF0000" } } }] } => "chart pivot_formats: [{ marker: { line: { color: } } }] is not available for that part yet",
      { title: { text: "T", line: { dash: :sys_dash } } } => "Invalid chart title: { line: { dash: } }: :sys_dash"
    }.each do |options, message|
      [->(definition) { Xlsxrb.build(&definition) }, ->(definition) { Xlsxrb.write(&definition) }].each do |write|
        error = assert_raise(ArgumentError, message) { write.call(one_sheet_with_chart { |s| s.chart(:line, **options) }) }
        assert_true(error.message.start_with?(message), error.message)
      end
    end
    builder = Xlsxrb::ChartBuilder.new
    assert_raise(ArgumentError.new("chart category_axis: { major_gridlines: { fill: } } is not a keyword of that part, which has no fill")) { builder.category_axis(major_gridlines: { fill: {} }) }
    assert_raise(ArgumentError.new("chart legend: { fill: { gradient: } } is not available for that part yet; that part takes color:, none:")) do
      builder.legend = { fill: { gradient: { stops: [{ position: 0, color: "FF0000" }, { position: 100, color: "00FF00" }] } } }
    end
    assert_raise(ArgumentError.new("chart series_axis: { line: { color: } } is not available for that part yet")) { builder.series_axis(line: { color: "FF0000" }) }
  end

  test "ChartBuilder takes width, height, their modes, and index in a layout and an entry" do
    options = { layout: { x: 0.1, y: 0.2, width: 0.5, height: 0.3, width_mode: :edge, height_mode: :factor }, entries: [{ index: 0, delete: true }], points: [{ index: 1, explosion: 5 }] }
    definition = one_sheet_with_chart do |s|
      s.chart(:line) do |chart|
        chart.title(text: "T", layout: options[:layout])
        chart.legend = { layout: options[:layout], entries: options[:entries] }
        chart.plot_area(layout: options[:layout])
        chart.category_axis(title: { text: "X", layout: options[:layout] })
        chart.series(values: "S!$B$1:$C$1", data_points: options[:points])
      end
    end
    written = nil
    assert_equal("", capture_warnings { written = [Xlsxrb.write(Xlsxrb.build(&definition)), Xlsxrb.write(&definition)].map { |bytes| zip_entry(bytes, "xl/charts/chart1.xml") } })
    assert_equal(4, written.first.scan('<c:w val="0.5"/><c:h val="0.3"/>').size)
    assert_equal(4, written.first.scan('<c:wMode val="edge"/><c:hMode val="factor"/>').size)
    assert_include(written.first, '<c:legendEntry><c:idx val="0"/><c:delete val="1"/></c:legendEntry>')
    assert_include(written.first, '<c:dPt><c:idx val="1"/>')
  end

  test "crosses_at of the secondary value axis is written in place of the default crossing in build and stream" do
    series = [{ categories: "S!$A$1:$A$1", values: "S!$B$1:$B$1" }, { categories: "S!$A$1:$A$1", values: "S!$C$1:$C$1", secondary_axis: true }]
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.row(["x", 1, 2])
        s.chart(:combo, series: series, secondary_value_axis: { crosses_at: 2 })
        s.chart(:combo, series: series, secondary_value_axis: { crosses_at: 3 })
        s.chart(:combo, series: series, secondary_value_axis: { crosses: :min })
        s.chart(:combo, series: series, secondary_value_axis: { title: "T" })
      end
    end

    [Xlsxrb.write(Xlsxrb.build(&definition)), Xlsxrb.write(&definition)].each do |bytes|
      crossings = (1..4).map { |index| zip_entry(bytes, "xl/charts/chart#{index}.xml").scan(%r{<c:valAx>.*?</c:valAx>}m).last.scan(/<c:crosses(?:At)? [^>]*>/) }
      assert_equal([['<c:crossesAt val="2"/>'], ['<c:crossesAt val="3"/>'], ['<c:crosses val="min"/>'], ['<c:crosses val="max"/>']], crossings)
    end
  end

  DRAWING_TEST_PNG = ["89504E470D0A1A0A0000000D49484452000000010000000108060000001F15C4890000000D49444154789C6300010000000500010D0A2DB40000000049454E44AE426082"].pack("H*").freeze

  test "line_width without line_color is written for a shape and an image in build and stream" do
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.row([1])
        s.shape(preset: :rect, text: "hi", line: { width: 1 })
        s.image(DRAWING_TEST_PNG, from_column: 1, from_row: 8, to_column: 3, line: { width: 2 })
      end
    end

    [Xlsxrb.write(Xlsxrb.build(&definition)), Xlsxrb.write(&definition)].each do |bytes|
      drawing = zip_entry(bytes, "xl/drawings/drawing1.xml")
      assert_equal(['<a:ln w="12700">', '<a:ln w="25400">'], drawing.scan(/<a:ln[^>]*>/).sort)
      sheet = Xlsxrb.load(StringIO.new(bytes)).sheet(0)
      assert_equal(Xlsxrb::Elements::DrawingLine.new(width: 1), sheet.shapes.first.line)
      assert_equal(Xlsxrb::Elements::DrawingLine.new(width: 2), sheet.images.first.line)
    end
  end

  test "transforms of an image's scheme line color are kept on load and written back" do
    color = { scheme: :accent1, transforms: [{ type: :luminance_modulation, value: 75.0 }, { type: :luminance_offset, value: 25.0 }] }
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.row([1])
        s.image(DRAWING_TEST_PNG, from_column: 1, from_row: 1, to_column: 3, line: { color: color })
        s.image(DRAWING_TEST_PNG, from_column: 5, from_row: 1, to_column: 7, line: { color: { scheme: :accent2 } })
        s.image(DRAWING_TEST_PNG, from_column: 9, from_row: 1, to_column: 11, line: { color: "FF0000" })
      end
    end
    expected_xml = '<a:schemeClr val="accent1"><a:lumMod val="75000"/><a:lumOff val="25000"/></a:schemeClr>'

    [Xlsxrb.write(Xlsxrb.build(&definition)), Xlsxrb.write(&definition)].each do |bytes|
      assert_include(zip_entry(bytes, "xl/drawings/drawing1.xml"), expected_xml)
      loaded = Xlsxrb.load(StringIO.new(bytes))
      assert_equal([color, { scheme: :accent2 }, "FF0000"].map { |given| Xlsxrb::Elements::DrawingColor.normalize(given) }, loaded.sheet(0).images.map { |image| image.line.color })
      assert_include(zip_entry(Xlsxrb.write(without_kept_parts(loaded)), "xl/drawings/drawing1.xml"), expected_xml)
    end
  end

  test "every valued transform of an image's scheme line color is kept on load and written back" do
    types = %w[tint shade alpha alphaOff alphaMod hue hueOff hueMod sat satOff satMod lum lumOff lumMod red redOff redMod green greenOff greenMod blue blueOff blueMod]
    degrees = %w[hue hueOff]
    color = { scheme: :accent1, transforms: types.each_with_index.map { |type, index| { type: Xlsxrb::Elements::Enums.from_xml(:color_transform, type), value: (index + 1).fdiv(degrees.include?(type) ? 60 : 1) } } }
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.row([1])
        s.image(DRAWING_TEST_PNG, from_column: 1, from_row: 1, to_column: 3, line: { color: color })
      end
    end
    expected_xml = "<a:schemeClr val=\"accent1\">#{types.each_with_index.map { |type, index| "<a:#{type} val=\"#{(index + 1) * 1000}\"/>" }.join}</a:schemeClr>"

    [Xlsxrb.write(Xlsxrb.build(&definition)), Xlsxrb.write(&definition)].each do |bytes|
      assert_include(zip_entry(bytes, "xl/drawings/drawing1.xml"), expected_xml)
      loaded = Xlsxrb.load(StringIO.new(bytes))
      assert_equal([Xlsxrb::Elements::DrawingColor.new(**color)], loaded.sheet(0).images.map { |image| image.line.color })
      assert_include(zip_entry(Xlsxrb.write(without_kept_parts(loaded)), "xl/drawings/drawing1.xml"), expected_xml)
    end
  end

  test "a transform of an image's scheme line color that takes no value is written without one and kept on load" do
    types = %w[comp inv gray gamma invGamma]
    color = { scheme: :accent1, transforms: [{ type: :luminance_modulation, value: 75.0 }, *types.map { |type| { type: Xlsxrb::Elements::Enums.from_xml(:color_transform, type) } }] }
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.row([1])
        s.image(DRAWING_TEST_PNG, from_column: 1, from_row: 1, to_column: 3, line: { color: color })
        s.image(DRAWING_TEST_PNG, from_column: 5, from_row: 1, to_column: 7, line: { color: { scheme: :accent2, transforms: [{ type: :gray }] } })
        s.shape(preset: :rect, fill: { color: { rgb: "FF0000", transforms: [{ type: :gray }] } }, line: { color: { scheme: :accent3, transforms: [{ type: :inverse }] } })
      end
    end
    expected_xml = "<a:schemeClr val=\"accent1\"><a:lumMod val=\"75000\"/>#{types.map { |type| "<a:#{type}/>" }.join}</a:schemeClr>"

    [Xlsxrb.write(Xlsxrb.build(&definition)), Xlsxrb.write(&definition)].each do |bytes|
      drawing = zip_entry(bytes, "xl/drawings/drawing1.xml")
      assert_include(drawing, expected_xml)
      assert_include(drawing, '<a:schemeClr val="accent2"><a:gray/></a:schemeClr>')
      assert_include(drawing, '<a:srgbClr val="FF0000"><a:gray/></a:srgbClr>')
      assert_include(drawing, '<a:schemeClr val="accent3"><a:inv/></a:schemeClr>')
      loaded = Xlsxrb.load(StringIO.new(bytes))
      assert_equal([color, { scheme: :accent2, transforms: [{ type: :gray }] }].map { |given| Xlsxrb::Elements::DrawingColor.new(**given) }, loaded.sheet(0).images.map { |image| image.line.color })
      assert_include(zip_entry(Xlsxrb.write(without_kept_parts(loaded)), "xl/drawings/drawing1.xml"), expected_xml)
    end
  end

  test "a value that no file can be written with raises ArgumentError where it is given" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    row = "defined_name rows: takes the 0-based index of a row, or a Range of them, got "
    chart = { type: :column, series: [{ values: "S!$B$1:$B$2" }] }
    sheet = "the 0-based index of a sheet, or its name, got "
    of_sheet = {
      [:freeze_pane, { row: "1" }] => 'freeze_pane row: takes a number of rows, an Integer, got "1"', [:freeze_pane, { row: 1.5 }] => "freeze_pane row: takes a number of rows, an Integer, got 1.5",
      [:split_pane, { x_split: "9" }] => 'split_pane x_split: takes a number of at least 0.0, got "9"', [:split_pane, { y_split: true }] => "split_pane y_split: takes a number of at least 0.0, got true",
      [:sparkline_group, { sparklines: 5 }] => "sparkline_group sparklines: takes an Array of Hashes of formula: and sqref:, got 5",
      [:table, "A1:B2", { columns: %w[a b], style_info: [1] }] => "table style_info: takes the name of a table style, or a Hash of name: and the flags of the style, got [1]",
      [:pivot_table, "A1:B2", { row_fields: ["a"], data_fields: ["b"], field_names: 5 }] => "pivot_table field_names: takes an Array of names, got 5",
      [:chart, { **chart, series: 1..2 }] => "chart series: takes a Hash, or an Array of them for more than one series, got 1..2",
      [:shape, { adjust_values: [1] }] => "Invalid shape adjust_values: 1 (expected a Hash)", [:shape, { line: { custom_dash: 5 } }] => "Invalid shape line: { custom_dash: }: 5",
      [:shape, { fill: { gradient: 5 } }] => "Invalid shape fill: { gradient: } 5 (expected a Hash)", [:shape, { fill: { pattern: true } }] => "Invalid shape fill: { pattern: } true (expected a Hash)",
      [:shape, { line: { head_end: :arrow } }] => "Invalid shape line: { head_end: } :arrow (expected a Hash)"
    }
    of_workbook = {
      [:defined_name, "N", { rows: "1" }] => %(#{row}"1"), [:defined_name, "N", { rows: -1 }] => "#{row}-1", [:defined_name, "N", { rows: 0..1.5 }] => "#{row}0..1.5",
      [:workbook_view, { active_sheet_index: -1 }] => "workbook_view active_sheet_index: takes #{sheet}-1", [:workbook_view, { first_sheet_index: true }] => "workbook_view first_sheet_index: takes #{sheet}true",
      [:active_sheet=, 1.5] => "active_sheet=: takes #{sheet}1.5", [:first_sheet=, [1]] => "first_sheet=: takes #{sheet}[1]",
      [:app_properties, { heading_pairs: 5 }] => "app_properties heading_pairs: takes an Array of the name and the number of each kind of parts, got 5", [:app_properties, { titles_of_parts: "S" }] => 'app_properties titles_of_parts: takes an Array of names, got "S"'
    }
    others = lambda do |target, calls|
      calls.filter_map do |call, message|
        options = call.last.is_a?(Hash) ? call.last : {}
        raised = nil
        capture_warnings { raised = assert_raise(ArgumentError, call.inspect) { target.public_send(*(options.empty? ? call : call[..-2]), **options) }.message }
        [call, raised] unless raised.start_with?(message)
      end
    end
    check = lambda do |w|
      w.sheet("S") { |s| assert_equal([], others.call(s, of_sheet)) }
      assert_equal([], others.call(w, of_workbook))
    end
    Xlsxrb.build(&check)
    Xlsxrb.write(StringIO.new, &check)
  end

  test "an option given as a value of another type raises with what the option takes" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    flag = "true or false"
    text = "a String"
    named = "a String or a Symbol"
    count = "an Integer in 0..4294967295"
    integer = "an Integer in -2147483648..2147483647"
    size = "a number in 1.0..409.0"
    formula = "a formula, a number, a date, or true or false"
    hashes = { algorithm_name: text, hash_value: "a String in Base64", salt_value: "a String in Base64", spin_count: count }
    drawing = { title: text, description: text, macro: text, hidden: flag, published: flag, locks_with_sheet: flag, prints_with_sheet: flag, name: text }
    allowed = %i[
      objects scenarios format_cells format_columns format_rows insert_columns insert_rows insert_hyperlinks delete_columns delete_rows
      select_locked_cells select_unlocked_cells sort auto_filter pivot_tables
    ].to_h { |name| [:"allow_#{name}", flag] }
    errors = %i[
      evaluation_error two_digit_text_year number_stored_as_text formula formula_range unlocked_formula empty_cell_reference list_data_validation calculated_column
    ].to_h { |name| [name, flag] }
    table = [["A1:B3"], { columns: %w[a b] }]
    options = {
      sheet: {
        conditional_format: [
          [["A1"], { type: :top10, rank: 1 }],
          { bold: flag, italic: flag, stop_if_true: flag, above_average: flag, equal_average: flag, percent: flag, bottom: flag, pivot: flag, font_name: text,
            font_size: size, text: "a String or a Symbol or a finite number", priority: integer, standard_deviation: integer, rank: count, differential_format_id: count }
        ],
        data_validation: [
          [["A1"], { type: :whole, operator: :between, formula1: 1, formula2: 2 }],
          { allow_blank: flag, show_input_message: flag, show_error_message: flag, hide_drop_down: flag, prompt: named, prompt_title: named, error: named,
            error_title: named, formula1: formula, formula2: formula }
        ],
        sheet_protection: [[[], {}], { sheet: flag, **hashes, **allowed }],
        protected_range: [[%w[r A1], {}], { **hashes, security_descriptor: text }],
        ignored_error: [[["A1"], { evaluation_error: true }], errors],
        outline_properties: [[[], {}], { summary_below: flag, summary_right: flag, show_outline_symbols: flag, apply_styles: flag }],
        table: [table, { name: named, display_name: named, totals_row_shown: flag, totals_row_count: count }],
        comment: [[%w[A1 text], {}], { author: named, visible: flag }],
        threaded_comment: [[%w[A1 text], {}], { author: text, author_id: text, provider_id: text, parent_id: text, resolved: flag }],
        defined_name: [[%w[n A1], {}], { hidden: flag, sheet: named }],
        sort_state: [[["A1:B3", [{ ref: "A1:A3" }]], {}], { column_sort: flag, case_sensitive: flag }],
        image: [[[DRAWING_TEST_PNG], {}], { **drawing, no_change_aspect: flag, no_crop: flag }],
        shape: [[[], {}], { **drawing, text: "a String or a Symbol or a finite number" }]
      },
      workbook: {
        workbook_protection: [
          [[], { algorithm_name: "SHA-512", revisions_algorithm_name: "SHA-512" }],
          { lock_structure: flag, lock_windows: flag, lock_revision: flag, workbook_password_character_set: text, revisions_password_character_set: text,
            **hashes, **hashes.transform_keys { |name| :"revisions_#{name}" } }
        ],
        core_properties: [
          [[], {}],
          { title: text, subject: text, creator: text, keywords: text, description: text, last_modified_by: text, category: text, content_status: text,
            language: text, revision: "a String or an Integer in 0..4294967295" }
        ],
        app_properties: [
          [[], {}],
          { app_name: text, app_version: text, manager: text, company: text, hyperlink_base: text, scale_crop: flag, links_up_to_date: flag, shared_document: flag,
            hyperlinks_changed: flag, document_security: integer }
        ],
        default_font: [[[], {}], { bold: flag, italic: flag, strike: flag, size: size, name: named, family: "an Integer in 0..14", charset: "an Integer in 0..255", color: "a color" }],
        cell_style: [[["c"], {}], { hidden: flag, custom_builtin: flag, builtin_id: count, outline_level: "an Integer in 0..7" }],
        sheet: [[["T"], {}], { active: flag, hidden: flag, code_name: named }],
        custom_property: [[["p", 1], {}], { link_target: text }]
      }
    }
    value = Object.new.freeze
    options.each do |scope, methods|
      methods.each do |method, ((arguments, keywords), forms)|
        forms.each do |option, form|
          given = method == :table ? { totals_row_count: "1", totals_row_shown: 1 }.fetch(option, Comparable) : value
          message = "#{method} #{option}: takes #{form}, got #{given.inspect}"
          call = ->(target) { target.public_send(method, *arguments, **keywords, option => given) }
          if scope == :workbook
            assert_equal([message] * 2, %i[build write].map { |way| rejection { Xlsxrb.public_send(way, &call) } }, "#{method} #{option}")
          else
            # A stream takes the settings of a sheet before its rows.
            rows = method == :outline_properties ? nil : ->(s, _w) { [%w[a b], [1, 2], [3, 4]].each { |values| s.row(values) } }
            assert_rejected(message, before: rows) { |s, _w| call.call(s) }
          end
        end
      end
    end
  end

  test "options of the types they take give no warning" do
    definition = lambda do |w|
      w.default_font(:Arial, 12, bold: true, color: "FF0000", family: 2, charset: 128)
      w.core_properties(title: "T", revision: 2)
      w.app_properties(company: "C", document_security: 0)
      w.sheet("S", code_name: :Code) do |s|
        [%w[a b], [1, 2], [3, 4]].each { |values| s.row(values) }
        s.table("A1:B3", columns: %w[a b], name: :T, header_row_count: 1)
        s.comment("A1", "text", author: :me, visible: false)
        s.conditional_format("A1:A3", type: :contains_text, text: 2024, bold: true, font_size: 9.5)
        s.conditional_format("B1:B3", type: :contains_text, text: :x)
        [Date.new(2024, 1, 2), Time.new(2024, 1, 2), 1, 1.5, 1r, BigDecimal("1.5"), :name, "=A1", true].each_with_index do |formula, i|
          s.data_validation("D#{i + 1}", type: :custom, formula1: formula)
        end
        s.shape(text: 5, rotation: 1.5)
      end
    end
    assert_equal([], option_warnings { Xlsxrb.build(&definition) })
    assert_equal([], option_warnings { Xlsxrb.write(&definition) })
  end

  test "default_font: of a new workbook raises for what is not written as it is given" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    fonts = {
      { zz: 1, size: 12 } => "keyword :zz for default_font is not written to the file",
      { "size" => "x" } => "default_font size: takes a number in 1.0..409.0, got \"x\"",
      { color: "zz" } => "default_font color: takes a color, got \"zz\"",
      5 => "default_font: takes a name, a Hash, or a font, got 5",
      :Arial => nil, "Arial" => nil, nil => nil, Xlsxrb::Elements::Font.new(name: "Arial") => nil
    }
    fonts.each do |font, message|
      definition = ->(w) { w.sheet { |s| s.row([1]) } }
      assert_equal(message, rejection { Xlsxrb.build(default_font: font, &definition) }, font.inspect)
      assert_equal(message, rejection { Xlsxrb.write(StringIO.new, default_font: font, &definition) }, font.inspect)
    end
    # The names of the options may be Strings, as in the Hash that the method default_font takes.
    built = Xlsxrb.build(default_font: { "name" => "Arial", "size" => 14 }) { |w| w.sheet { |s| s.row([1]) } }
    assert_include(zip_entry(Xlsxrb.write(built), "xl/styles.xml"), '<font><sz val="14"/><name val="Arial"/></font>')
  end

  test "outline_properties takes apply_styles alone" do
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.outline_properties(apply_styles: true)
        s.row([1])
        assert_true(s.outline_properties.apply_styles?)
      end
    end
    [Xlsxrb.write(Xlsxrb.build(&definition)), Xlsxrb.write(&definition)].each do |bytes|
      assert_include(zip_entry(bytes, "xl/worksheets/sheet1.xml"), '<outlinePr applyStyles="1"/>')
    end
  end

  test "a built sheet holds its settings without the values that a file leaves out" do
    definition = lambda do |w|
      w.core_properties(title: "", creator: "me")
      w.sheet("S", code_name: "") do |s|
        s.print_options(grid_lines: false, headings: true)
        s.page_setup(orientation: :landscape, draft: false, use_first_page_number: false, fit_to_width: 1)
        s.header_footer(odd_header: "", odd_footer: "f", different_first: false, scale_with_document: true)
        s.sheet_format(zero_height: false, thick_top: true)
        s.sheet_view(zoom_scale_normal: 0, workbook_view_id: 0, zoom_scale: 90)
        s.sheet_protection(allow_sort: true, allow_format_cells: false, allow_objects: true)
        s.outline_properties(summary_below: false, summary_right: true)
        s.row(%w[a b])
        s.row([1, 2])
        s.table("A1:B2", columns: %w[a b], header_row_count: 1, totals_row_count: 0, auto_filter: true)
        s.data_validation("C1", type: :whole, operator: :equal, formula1: 1, allow_blank: false)
        s.conditional_format("C2", type: :above_average, above_average: true, stop_if_true: false, bold: false)
        s.shape(text: "x", hidden: false, macro: "", title: "", no_group: false, locks_text: false)
      end
    end
    built = Xlsxrb.build(&definition)
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(built)))
    assert_equal(loaded.core_properties, built.core_properties)
    parts = %i[print_options page_setup header_footer sheet_format sheet_view sheet_protection sheet_properties tables data_validations conditional_formats shapes]
    parts.each { |part| assert_equal(loaded.sheet(0).public_send(part), built.sheet(0).public_send(part), part.to_s) }
    assert_equal([false, true], built.sheet(0).sheet_properties.to_h.values_at(:summary_below, :summary_right))
    assert_nil(built.sheet(0).print_options.to_h[:grid_lines])
    assert_false(built.styles.differential_formats[0].font.to_h[:bold], "a rule may make the text of a cell regular")
  end

  test "a built sheet has no protection when it is off and says no more" do
    { { sheet: false } => nil, { sheet: false, allow_sort: true } => false, { allow_sort: true } => true, { sheet: true } => true }.each do |options, on|
      definition = ->(w) { w.sheet("S") { |s| s.sheet_protection(**options) } }
      built = Xlsxrb.build(&definition)
      loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(built)))
      assert_equal(loaded.sheet(0).sheet_protection, Xlsxrb.load(StringIO.new(Xlsxrb.write(&definition))).sheet(0).sheet_protection)
      assert_equal([on, on], [built, loaded].map { |book| book.sheet(0).sheet_protection&.sheet? }, options.inspect)
      assert_equal(loaded.sheet(0).sheet_protection, built.sheet(0).sheet_protection)
    end
  end

  test "a cell takes the numbered style of its row or column, as the loaded cell has it" do
    calls = {
      column: ->(s) { s.column(0, column_style: 0) || s.row([1, 2]) }, row: ->(s) { s.row([1, 2], row_style: 0) },
      group: ->(s) { s.group_columns(1, column_style: 0) || s.row([1, 2]) }, none: ->(s) { s.row([1, 2]) }
    }
    indexes = calls.transform_values do |call|
      built = Xlsxrb.build { |w| w.sheet("S", &call) }
      loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(built)))
      held = [built, loaded].map { |book| book.sheet(0).rows.flat_map { |row| row.cells.map { |cell| [cell.style_index, cell.to_h] } } }
      assert_equal(held[1], held[0])
      held[0].map(&:first)
    end
    assert_equal({ column: [0, nil], row: [0, 0], group: [nil, 0], none: [nil, nil] }, indexes)
  end

  test "a number or a flag given for a text or a formula is held as the text of the file" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    definition = lambda do |w|
      w.core_properties(revision: 3)
      w.sheet("S") do |s|
        s.data_validation("A1", type: :decimal, operator: :between, formula1: 1, formula2: 2.5)
        s.data_validation("A2", type: :custom, formula1: true)
        s.conditional_format("A3", type: :contains_text, text: 5, bold: true)
        s.shape(text: 12)
      end
    end
    built = Xlsxrb.build(&definition)
    [built, Xlsxrb.load(StringIO.new(Xlsxrb.write(built))), Xlsxrb.load(StringIO.new(Xlsxrb.write(&definition)))].each do |book|
      sheet = book.sheet(0)
      assert_equal([["1", "2.5"], ["TRUE", nil]], sheet.data_validations.map { |rule| [rule.formula1, rule.formula2] })
      assert_equal(%w[5 12 3], [sheet.conditional_formats[0].text, sheet.shapes[0].text, book.core_properties.revision])
    end
  end

  test "the locks of a shape that are off are written, and stay off in a loaded workbook" do
    bytes = Xlsxrb.write { |w| w.sheet("S") { |s| s.shape(text: "x", locks_text: false, no_group: false, no_rotation: false) } }
    2.times do
      drawing = zip_entry(bytes, "xl/drawings/drawing1.xml")
      assert_include(drawing, 'fLocksText="0"')
      assert_include(drawing, '<a:spLocks noGrp="0" noRot="0"/>')
      bytes = Xlsxrb.write(without_kept_parts(Xlsxrb.load(StringIO.new(bytes))))
    end
  end

  test "a second range given as a keyword is checked, and raises when it differs" do
    calls = {
      "table" => ->(s, range) { s.table("A1:B2", columns: %w[a b], ref: range) },
      "protected_range" => ->(s, range) { s.protected_range("n", "A1:B2", sqref: range) }
    }
    calls.each do |method, call|
      write = ->(range) { ->(w) { w.sheet("S") { |s| s.row(%w[a b]) || s.row([1, 2]) || s.row([1, 2]) || call.call(s, range) } } }
      [->(definition) { Xlsxrb.write(Xlsxrb.build(&definition)) }, ->(definition) { Xlsxrb.write(&definition) }].each do |path|
        assert_equal([], option_warnings { path.call(write.call("$A$1:$B$2")) })
        assert_equal("#{method} is given the range A1:B2 and the range A1:B3; give one of them", rejection { path.call(write.call("A1:B3")) })
        error = assert_raise(ArgumentError) { path.call(write.call("x")) }
        assert_equal("Invalid #{method} range: \"x\"", error.message)
      end
    end
  end

  test "conditional_format raises for an option that a rule of its type is written without" do
    expression = { type: :expression, formulas: ["A1>1"] }
    {
      { type: :color_scale, formulas: ["1"] } => :formulas, { type: :icon_set, data_bar: { show_value: true } } => :data_bar, { type: :icon_set, color_scale: { colors: %w[FF0000 00FF00] } } => :color_scale,
      { **expression, icon_set: { icon_style: :three_flags } } => :icon_set, { **expression, above_average: false } => :above_average
    }.each do |options, key|
      assert_rejected("keyword :#{key} for a conditional_format of type #{options[:type].inspect} is not written to the file") { |s, _w| s.conditional_format("A1:A3", **options) }
    end
    [{ **expression, above_average: true }, { type: :above_average, above_average: false }, { type: :data_bar, formulas: [] }].each do |options|
      built = Xlsxrb.build { |w| w.sheet("S") { |s| s.conditional_format("A1:A3", **options) } }
      assert_equal(Xlsxrb.load(StringIO.new(Xlsxrb.write(built))).sheet(0).conditional_formats, built.sheet(0).conditional_formats, options.inspect)
    end
  end

  test "threaded_comment raises for ids that Excel does not open a file with" do
    first, second, third = %w[1 2 3].map { |digit| "{#{[8, 4, 4, 4, 12].map { |size| digit * size }.join("-")}}" }
    refused = ->(problem) { "The threaded comment on A1 #{problem}" }
    {
      [{ id: first }, { id: second, parent_id: first }, { id: third, parent_id: first }] => nil,
      [{ id: first.delete("{}") }, { parent_id: first }] => nil,
      [{ id: "x" }] => refused.call("has the id {X}, which is no GUID"),
      [{ id: first }, { id: first, parent_id: first }] => refused.call("has the id of another comment, #{first}"),
      [{ parent_id: first }] => refused.call("answers #{first}, which is no comment before it that starts a thread"),
      [{ id: first }, { id: second, parent_id: first }, { parent_id: second }] => refused.call("answers #{second}, which is no comment before it that starts a thread")
    }.each do |comments, expected|
      give = ->(s, list) { list.each { |comment| s.threaded_comment("A1", "t", **comment) } && nil }
      if expected
        assert_refused_by_excel(expected, before: ->(s, _w) { give.call(s, comments[...-1]) }) { |s, _w| give.call(s, comments.last(1)) }
      else
        definition = ->(w) { w.sheet("S") { |s| give.call(s, comments) } }
        assert_equal([nil, nil], [rejection { Xlsxrb.build(&definition) }, rejection { Xlsxrb.write(&definition) }], comments.inspect)
      end
    end
    assert_rejected('threaded_comment parent_id: takes the GUID of the comment that it answers, got "x"') { |s, _w| s.threaded_comment("A1", "t", parent_id: "x") }
  end

  test "threaded_comment takes a time, a date, and an ISO 8601 text, and raises for another created" do
    id = "11111111-aaaa-4111-8111-111111111111"
    write = ->(created) { ->(w) { w.sheet("S") { |s| s.threaded_comment("A1", "t", id: id, created: created) } } }
    paths = [->(definition) { Xlsxrb.write(Xlsxrb.build(&definition)) }, ->(definition) { Xlsxrb.write(&definition) }]
    {
      Time.utc(2024, 1, 31, 9, 30) => "2024-01-31T09:30:00Z", Date.new(2024, 1, 31) => "2024-01-31T00:00:00Z",
      DateTime.new(2024, 1, 31, 9, 30, 0, "+9") => "2024-01-31T00:30:00Z", "2024-01-31T09:30:00.12" => "2024-01-31T09:30:00.12Z"
    }.each do |created, written|
      assert_equal([], option_warnings { paths.each { |path| assert_include(zip_entry(path.call(write.call(created)), "xl/threadedComments/threadedComment1.xml"), %(dT="#{written}")) } })
    end
    comment = Xlsxrb.build(&write.call(Date.new(2024, 1, 31))).sheet(0).threaded_comments.first
    assert_equal(["{#{id.upcase}}", Time.utc(2024, 1, 31)], [comment.id, comment.created])
    { "x" => '"x"', "" => '""', true => "true" }.each do |created, shown|
      assert_rejected("threaded_comment created: takes a Time, a Date, or a String in ISO 8601, got #{shown}") { |s, _w| s.threaded_comment("A1", "t", created: created) }
    end
  end

  test "the box of a comment on the last cells of a sheet is inside the sheet" do
    { "XFD1" => "16381, 15, 0, 10, 16383, 15, 4, 4", "A1048576" => "1, 15, 1048571, 10, 3, 15, 1048575, 4", "XFC1048572" => "16381, 15, 1048571, 10, 16383, 15, 1048575, 4",
      "XFA1048571" => "16381, 15, 1048570, 10, 16383, 15, 1048574, 4" }.each do |cell, box|
      bytes = Xlsxrb.write { |w| w.sheet("S") { |s| s.comment(cell, "t") } }
      assert_include(zip_entry(bytes, "xl/drawings/vmlDrawing1.vml"), "<x:Anchor>#{box}</x:Anchor>")
      assert_nil(Xlsxrb.load(StringIO.new(bytes)).sheet(0).comments.first.from_row)
    end
  end

  test "the box of a comment takes the place and the size of the default box for what is not given" do
    {
      {} => "2, 15, 1, 10, 4, 15, 5, 4", { from_row: 20 } => "2, 15, 20, 0, 4, 15, 24, 4", { from_column: 3 } => "3, 0, 1, 10, 5, 15, 5, 4",
      { from_column: 3, from_row: 2, from_row_offset: 12 } => "3, 0, 2, 16, 5, 15, 6, 4", { to_row: 9 } => "2, 15, 1, 10, 4, 15, 9, 0",
      { to_column: 6, to_column_offset: 3, from_column_offset: 10 } => "2, 13, 1, 10, 6, 4, 5, 4",
      { from_column: 3, from_row: 2, to_column: 6, to_row: 8 } => "3, 0, 2, 0, 6, 0, 8, 0", { from_row: 1_048_574 } => "2, 15, 1048574, 0, 4, 15, 1048575, 4"
    }.each do |box, written|
      definition = ->(w) { w.sheet("S") { |s| s.comment("B2", "t", **box) } }
      [Xlsxrb.write(Xlsxrb.build(&definition)), Xlsxrb.write(&definition)].each do |bytes|
        assert_include(zip_entry(bytes, "xl/drawings/vmlDrawing1.vml"), "<x:Anchor>#{written}</x:Anchor>", box.inspect)
        # What is read is what was built, in points.
        assert_equal(Xlsxrb.build(&definition).sheet(0).comments, Xlsxrb.load(StringIO.new(bytes)).sheet(0).comments)
      end
    end
    assert_nil(Xlsxrb.build { |w| w.sheet("S") { |s| s.comment("B2", "t") } }.sheet(0).comments.first.from_row)
    { { to_column: 1 } => "Invalid comment anchor: to_column (1) must be >= from_column (2)", { from_row: -1 } => "Invalid comment from_row: -1 (expected non-negative Integer)" }.each do |box, message|
      definition = ->(w) { w.sheet("S") { |s| s.comment("B2", "t", **box) } }
      assert_raise(ArgumentError.new(message)) { Xlsxrb.build(&definition) }
      assert_raise(ArgumentError.new(message)) { Xlsxrb.write(&definition) }
    end
  end

  test "a value that a part of a chart cannot hold raises" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    series = { values: "S!$A$1:$A$2" }
    label = "ab"
    warned = ->(what, form, given) { "chart #{what} takes #{form}, got #{given.inspect}" }
    text = "a String or a Symbol"
    title = "a String, a Symbol, or a Hash"
    {
      { title: 2024 } => warned.call("title:", title, 2024), { title: { text: 1 } } => warned.call("title text:", text, 1), { value_axis: { title: [1] } } => warned.call("value_axis title:", title, [1]),
      { value_axis: { number_format: 1 } } => warned.call("value_axis number_format:", "a String or a Hash", 1), { category_axis: { type: "date" } } => warned.call("category_axis type:", ":date", "date"),
      { title: { text: label, fill: "FF0000" } } => "#{warned.call("title fill:", "a Hash", "FF0000")}; use fill: { color: }", { name: 1 } => warned.call("name:", "a String", 1), { description: 1 } => warned.call("description:", "a String", 1),
      { data_labels: { show_value: true, separator: 1 } } => warned.call("data_labels separator:", text, 1),
      { series: [{ **series, trendlines: { type: :linear, name: 1 } }] } => warned.call("series trendlines name:", text, 1),
      { print_settings: { header_footer: { odd_header: 1 } } } => warned.call("print_settings header_footer odd_header:", "a String", 1),
      { type: :line, up_down_bars: { gap_width: 501 } } => warned.call("up_down_bars gap_width:", "an Integer in 0..500", 501), { legend: { font: { size: "x" } } } => 'chart legend font size: takes a finite number, got "x"',
      { value_axis: { display_units: { label: { font: { bold: true } } } } } => "chart value_axis display_units has no built_in_unit: and no custom_unit:, and is not written to the file",
      { value_axis: { display_units: [] } } => "chart value_axis display_units: takes a Symbol or a Hash, got []",
      { value_axis: { display_units: { built_in_unit: :thousands, label: { number_format: "0" } } } } => "keyword :number_format for chart value_axis display_units label is not written to the file"
    }.each { |options, message| assert_rejected(message) { |s, _w| s.chart(type: :column, series: [series], **options) } }
    assert_refused_by_excel("chart value_axis display_units has built_in_unit: and custom_unit:, which are two units") do |s, _w|
      s.chart(type: :column, series: [series], value_axis: { display_units: { built_in_unit: :thousands, custom_unit: 5 } })
    end
    [{ legend: { font: false } }, { title: :Sales }, { title: false }].each do |options|
      definition = ->(w) { w.sheet("S") { |s| s.chart(type: :column, series: [series], **options) } }
      assert_equal([[]] * 2, [option_warnings { Xlsxrb.build(&definition) }, option_warnings { Xlsxrb.write(&definition) }], options.inspect)
    end
  end

  test "the margins of a printed chart that are not given are the ones of Excel" do
    { { left: 0.5 } => 'b="0.75" l="0.5" r="0.7" t="0.75" header="0.3" footer="0.3"', { bottom: 1, footer: 0 } => 'b="1" l="0.7" r="0.7" t="0.75" header="0.3" footer="0"' }.each do |margins, written|
      definition = ->(w) { w.sheet("S") { |s| s.chart(type: :column, series: [{ values: "S!$A$1" }], print_settings: { page_margins: margins }) } }
      [Xlsxrb.write(Xlsxrb.build(&definition)), Xlsxrb.write(&definition)].each { |bytes| assert_include(zip_entry(bytes, "xl/charts/chart1.xml"), "<c:pageMargins #{written}/>") }
    end
  end

  test "column raises for a custom width without a width" do
    assert_rejected("column custom_width: true is not written without width:") { |s, _w| s.column(0, custom_width: true) }
    [{ custom_width: true, width: 12 }, { width: 12 }].each { |options| assert_equal([], sheet_notes { |s| s.column(0, **options) }) }
  end

  test "a range among the attributes of a value object stays one in to_h" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    assert_equal({ manager: 1..2 }, loaded_object(Xlsxrb::Elements::AppProperties, manager: 1..2).to_h)
    assert_equal({ titles_of_parts: [1..2, { a: 1 }] }, Xlsxrb::Elements::AppProperties.new(titles_of_parts: [1..2, Struct.new(:a).new(1)]).to_h)
  end

  private

  def option_warnings(&)
    capture_warnings(&).lines(chomp: true).grep(/DEPRECATION/).map { |line| line.sub(/.*\[Xlsxrb DEPRECATION\] /, "") }
  end

  def zip_entry(bytes, name)
    Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.read_entry(name).force_encoding(Encoding::UTF_8) }
  end

  test "a part of a chart or a pivot table of the wrong kind raises where it is given" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    series = { values: "S!$A$1:$A$2" }
    calls = {
      "chart title font: takes a Hash, got true" => ->(s) { s.chart(type: :line, title: { text: "T", font: true }, series: [series]) },
      "chart series data_points: takes an Array of Hashes, got 1" => ->(s) { s.chart(type: :line, series: [{ **series, data_points: 1 }]) },
      "chart data_labels: takes a Hash, got true" => ->(s) { s.chart(:line) { |c| c.data_labels = true } },
      "pivot_table items: takes a Hash of an Array for each field, got 1" => ->(s) { s.pivot_table("S!A1:B2", row_fields: [0], data_fields: [1], items: 1) }
    }
    calls.each do |message, call|
      assert_raise(ArgumentError.new(message)) { Xlsxrb.build { |w| w.sheet("S", &call) } }
      assert_raise(ArgumentError.new(message)) { Xlsxrb.write(StringIO.new) { |w| w.sheet("S", &call) } }
    end
  end

  # Returns the part of a chart that has +options+ and was built, and the part of a chart that was loaded,
  # had +before+, and was given +options+ with Elements::Chart#with.
  def built_and_changed(type, options, before: {})
    series = [{ name: "n", categories: "S!$A$2:$A$3", values: "S!$B$2:$B$3" }]
    write = lambda do |given|
      Xlsxrb.write(Xlsxrb.build do |w|
        w.sheet("S") do |s|
          [%w[a b c], [1, 2, 3], [4, 5, 6]].each { |row| s.row(row) }
          s.chart(type, series: series, **given)
        end
      end)
    end
    book = Xlsxrb.load(StringIO.new(write.call(before)))
    sheet = book.sheets.first
    changed = book.with(sheets: [sheet.with(charts: [sheet.charts.first.with(**options)])])
    [write.call({ **before, **options }), Xlsxrb.write(changed)].map { |file| read_part(file, "xl/charts/chart1.xml") }
  end

  test "a chart that was loaded takes the parts that chart takes, and writes them as a built chart does" do
    marked = {
      name: "z", categories: "S!$A$2:$A$3", values: "S!$C$2:$C$3", line: { color: "FF0000", width: 2 }, data_labels: { show_value: true },
      marker: { symbol: :circle, size: 8, fill: { color: "00FF00" } }, trendlines: [{ type: :linear, display_equation: true }]
    }
    {
      title: { text: "T", font: { bold: true } }, plot_area: { fill: { color: "FF0000" } }, chart_space: { line: { color: "0000FF", width: 2 } },
      category_axis: { title: "C", line: { color: "00FF00", width: 1 } }, value_axis: { number_format: "0.0", tick_label_position: :low },
      data_labels: { show_value: true }, legend: { position: :top }, series: [marked], high_low_lines: { line: { color: "FF0000" } }
    }.each do |key, value|
      built, changed = built_and_changed(:line, { key => value })
      assert_equal(built, changed, key)
    end
    built, changed = built_and_changed(:column, { view_3d: { rotation_x: 20 }, bar_direction: :bar })
    assert_equal(built, changed)
  end

  test "a part given to a loaded chart replaces the options the file gave for it" do
    before = {
      title: { text: "T", font: { bold: true } }, category_axis: { title: "C" }, value_axis: { title: "V" }, secondary_value_axis: { title: "W" },
      plot_area: { fill: { color: "00FF00" } }, chart_space: { fill: { color: "0000FF" }, line: { color: "0000FF" } }, data_labels: { show_value: true },
      display_blanks_as: :zero, plot_visible_only: false, series: [{ values: "S!$B$2:$B$3" }, { values: "S!$C$2:$C$3", secondary_axis: true }]
    }
    {
      category_axis: { title: "New" }, value_axis: { title: "New" }, secondary_value_axis: { title: "New" }, plot_area: { fill: { none: true } },
      chart_space: { fill: { color: "FF0000" }, line: { color: "FF0000" } }, data_labels: { show_category_name: true, show_value: false },
      display_blanks_as: :gap, plot_visible_only: true
    }.each do |key, value|
      built, changed = built_and_changed(:line, { key => value }, before: before)
      assert_equal(built, changed, key)
    end
    # A title given as a String keeps the font, and one of nil takes all of it away.
    chart = Xlsxrb::Elements::Chart.new(type: :line, title: { text: "T", font: { bold: true } }, category_axis: { title: "C" })
    assert_equal({ text: "U", font: { bold: true } }, chart.with(title: "U").title.to_h)
    assert_equal({ text: "U" }, chart.with(title: { text: "U" }).title.to_h)
    assert_equal([nil, nil], chart.with(title: nil, category_axis: nil).then { |changed| [changed.title, changed.category_axis] })
  end

  test "Elements::Chart raises for what a builder does not write or refuses" do
    chart = Xlsxrb::Elements::Chart
    assert_equal("keyword :minimum for chart value_axis is not written to the file", rejection { chart.new(value_axis: { minimum: 1 }) })
    assert_equal('chart gap_width: takes an Integer in 0..4294967295, got "a"', rejection { chart.new.with(gap_width: "a") })
    # The signature of the constructor rejects the list first under the RBS runtime checks.
    assert_equal("chart series: takes a Hash, or an Array of them for more than one series, got [1]", rejection { chart.new(series: [1]) }) unless defined?(RBS::Test)
    # The caches that a loaded chart has are keywords too.
    loaded = { value_axis: { number_format: "0", line: { color: "FF0000" } }, series: [{ name: "n", name_cache: ["n"], bubble_sizes_cache: ["1"] }], bar_direction: :bar }
    assert_nil(rejection { chart.new(**loaded) })
  end

  # Returns the source, the names of the fields, and the names of the data fields of the first pivot table, and the warnings, of both paths.
  def pivot_names(&)
    [-> { Xlsxrb.write(Xlsxrb.build(&)) }, -> { Xlsxrb.write(&) }].map do |call|
      file = nil
      warnings = capture_warnings { file = call.call }.scan(/DEPRECATION\] (.*)/).flatten
      cache = read_part(file, "xl/pivotCache/pivotCacheDefinition1.xml")
      table = read_part(file, "xl/pivotTables/pivotTable1.xml")
      [cache[/<worksheetSource[^>]*>/], cache.scan(/<cacheField name="([^"]*)"/).flatten, table.scan(/<dataField name="([^"]*)"/).flatten, warnings]
    end
  end

  test "a pivot table takes the names of its fields from the header of its source" do
    options = { row_fields: [0], data_fields: [1], destination: "F2" }
    rows = ->(s, header = %w[a b c]) { [header, ["x", 1, 2]].each { |row| s.row(row) } }
    source = '<worksheetSource ref="A1:C2" sheet="S"/>'
    names = [%w[a b c], ["Sum of b"], []]
    {
      [source, *names] => ->(w) { w.sheet("S") { |s| rows[s] && s.pivot_table("A1:C2", **options) } },
      ["#{source} ", *names] => ->(w) { w.sheet("S") { |s| rows[s] && s.pivot_table("S!A1:C2", **options, row_fields: ["a"], data_fields: ["b"]) } },
      ["#{source}  ", *names] => ->(w) { w.sheet("S") { |s| [s.pivot_table("A1:C2", **options), rows[s]] } },
      ['<worksheetSource ref="A1:C2" sheet="It&apos;s"/>', *names] => ->(w) { w.sheet("P") { |s| s.pivot_table("'It''s'!A1:C2", **options) } && w.sheet("It's") { |s| rows[s] } },
      ['<worksheetSource ref="A1:C2" sheet="d"/>', *names] => ->(w) { w.sheet("D") { |s| rows[s] } && w.sheet("P") { |s| s.pivot_table("d!A1:C2", **options) } },
      [source, %w[a b B2], ["Sum of b"], []] => ->(w) { w.sheet("S") { |s| rows[s, %w[a b B]] && s.pivot_table("A1:C2", **options) } },
      [source, %w[a 2024 TRUE], ["Sum of 2024"], []] => ->(w) { w.sheet("S") { |s| rows[s, ["a", 2024.0, true]] && s.pivot_table("A1:C2", **options) } }
    }.each { |wanted, block| pivot_names { |w| block.call(w) }.each { |got| assert_equal([wanted[0].strip, *wanted[1..]], got) } }

    deep = lambda do |w, after|
      w.sheet("S") do |s|
        s.pivot_table("A21:C22", **options) unless after
        20.times { s.row(["-"]) }
        rows[s]
        s.pivot_table("A21:C22", **options) if after
      end
    end
    assert_equal([%w[a b c]] * 2, pivot_names { |w| deep.call(w, false) }.map { |got| got[1] })
    # A stream has not kept the rows before the ones it wrote last.
    message = "The pivot table of A21:C22 has no field_names:, and not every header cell of its source is known and has a text, so Excel shows it empty"
    assert_equal([nil, message], %i[build write].map { |way| rejection { Xlsxrb.public_send(way) { |w| deep.call(w, true) } } })
  end

  test "a pivot table whose fields Excel would show empty raises, and one with a table as its source names only the table" do
    options = { row_fields: [0], data_fields: [1], destination: "F2" }
    definition = lambda do |header, reference = "A1:C2", **more|
      lambda do |w|
        w.sheet("S") do |s|
          s.row(header)
          s.row(["x", 1, 2])
          s.table("A1:C2", name: "Sales", columns: header) if more[:source_name]
          s.pivot_table(reference, **options, **more)
        end
      end
    end
    raised = ->(*given, **more) { %i[build write].map { |way| rejection { Xlsxrb.public_send(way, &definition.call(*given, **more)) } } }
    unknown = "has no field_names:, and not every header cell of its source is known and has a text, so Excel shows it empty"
    { ["a", "b", nil] => "A1:C2", ["a", Date.new(2026, 1, 2), "c"] => "A1:C2", %w[a b c] => "No!A1:C2" }.each do |header, reference|
      assert_equal(["The pivot table of #{reference} #{unknown}"] * 2, raised.call(header, reference))
    end
    assert_equal(['The pivot table of A1:C2 has the field name "d", but its source gives "c", so Excel shows the field empty'] * 2, raised.call(%w[a b c], field_names: %w[A b d]))
    pivot_names(&definition.call(%w[a b c], source_name: "Sales")).each { |got| assert_equal(['<worksheetSource name="Sales"/>', %w[a b c], ["Sum of b"], []], got) }
    { %w[a b b] => 'The field name "b" of a pivot table is given twice in field_names:', ["a", "", "c"] => "The field 1 of a pivot table has an empty name in field_names:" }.each do |names, problem|
      assert_refused_by_excel(problem) { |s, _w| s.pivot_table("No!A1:C2", **options, field_names: names) }
    end
  end

  test "a changed rule makes the formula that Excel evaluates again, and keeps one that is its own" do
    rule = lambda do |given, **changes|
      book = Xlsxrb.build { |w| w.sheet("S") { |s| s.conditional_format("A2:A7", **given) } }
      loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(book)))
      changed = [book, loaded].map { |workbook| workbook.sheet(0).conditional_formats.first.with(**changes).to_h.values_at(:operator, :formulas) }
      assert_equal(changed[0], changed[1])
      changed[0]
    end
    text = { type: :contains_text, text: "x" }
    assert_equal([:contains_text, ['NOT(ISERROR(SEARCH("y",A2)))']], rule.call(text, text: "y"))
    assert_equal([:begins_with, ['LEFT(A2,LEN("x"))="x"']], rule.call(text, type: :begins_with))
    assert_equal([:contains_text, ['NOT(ISERROR(SEARCH("x",C3)))']], rule.call(text, sqref: "C3:C7"))
    assert_equal([nil, ["LEN(TRIM(B1))=0"]], rule.call({ type: :contains_blanks }, sqref: "B1"))
    assert_equal([:contains_text, ["A2=1"]], rule.call({ **text, operator: :contains_text, formulas: ["A2=1"] }, text: "y"))
    assert_equal([:contains_text, ["B2>1"]], rule.call(text, text: "y", formulas: ["=B2>1"]))
  end

  test "a changed pivot table takes the options in the forms pivot_table does" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    book = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        [%w[a b c], ["x", 1, 2]].each { |row| s.row(row) }
        s.pivot_table("A1:C2", row_fields: [0], data_fields: [1], destination: "F2")
      end
    end
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(book)))
    written = lambda do |workbook, **changes|
      sheet = workbook.sheet(0)
      read_part(Xlsxrb.write(workbook.with(sheets: [sheet.with(pivot_tables: [sheet.pivot_tables.first.with(**changes)])])), "xl/pivotTables/pivotTable1.xml")
    end
    [book, loaded].each do |workbook|
      assert_match(/ colGrandTotals="0"/, written.call(workbook, column_grand_totals: false))
      assert_match(%r{<pivotTableStyleInfo name="PivotStyleDark1"/>}, written.call(workbook, style_info: "PivotStyleDark1"))
      assert_match(/ firstDataCol="2"/, written.call(workbook, first_data_column: 2))
      assert_match(%r{<dataField name="Sum of c" fld="2" subtotal="sum"/>}, written.call(workbook, data_fields: ["c"]))
    end
    assert_raise(ArgumentError.new("Invalid style_info: 5 (expected a style name String or a Hash)")) { loaded.sheet(0).pivot_tables.first.with(style_info: 5) }
  end

  test "the display name and the filter of a changed table follow its name and its range" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    book = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        [%w[a b], [1, 2], [3, 4]].each { |row| s.row(row) }
        s.table("A1:B3", name: "Sales", columns: %w[a b])
      end
    end
    [book, Xlsxrb.load(StringIO.new(Xlsxrb.write(book)))].each do |workbook|
      table = workbook.sheet(0).tables.first
      held = ->(**changes) { table.with(**changes).then { |changed| [changed.name, changed.display_name, changed.auto_filter&.ref] } }
      assert_equal(["Other_", "Other_", "A1:B3"], held.call(name: "Other_"))
      assert_equal(["Other_", "Shown", "A1:B2"], held.call(name: "Other_", display_name: "Shown", ref: "A1:B2"))
      assert_equal(["Sales", "Sales", "A1:B2"], held.call(totals_row_count: 1))
      assert_equal(["Sales", "Sales", "A1:B2"], held.call(totals_row_shown: true))
      assert_equal(["Sales", "Sales", nil], held.call(ref: "A1:B2", auto_filter: false))
      assert_equal(%w[c d], table.with(columns: ["c", :d]).columns.map(&:name))
    end
    own = book.sheet(0).tables.first.with(display_name: "Shown", auto_filter: { ref: "A1:A3" }).with(name: "Other_", ref: "A1:B2")
    assert_equal(["Shown", "A1:A3"], [own.display_name, own.auto_filter.ref])
  end

  test "a value object takes a formula in the forms the builders do" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    date = Date.new(2026, 1, 2)
    forms = { "=A2>1" => "A2>1", date => "DATE(2026,1,2)", 5 => "5", true => "TRUE", "A2" => "A2" }
    elements = Xlsxrb::Elements
    holders = {
      elements::DataValidation => %i[formula1 formula2], elements::DefinedName => %i[value],
      elements::Sparkline => %i[formula], elements::TableColumn => %i[calculated_column_formula totals_row_formula]
    }
    holders.each do |klass, names|
      names.product(forms.to_a).each do |name, (given, held)|
        assert_equal(held, klass.new(name => given).public_send(name), "#{klass}.new #{name} #{given.inspect}")
        assert_equal(held, klass.new(name => "A1").with(name => given).public_send(name), "#{klass}#with #{name} #{given.inspect}")
      end
    end
    assert_equal(forms.values, elements::ConditionalFormat.new(type: :expression, sqref: "A1", formulas: forms.keys).formulas)
    assert_equal(forms.values, elements::ConditionalFormat.new(type: :expression, sqref: "A1").with(formulas: forms.keys).formulas)
    time = Time.new(2026, 1, 2, 9, 30, 0)
    assert_equal("TIME(9,30,0)", elements::DataValidation.new(type: :time, formula1: time).formula1)
    assert_equal("TIME(9,30,0)", elements::DataValidation.new(type: :time).with(formula1: time).formula1)
  end

  # Returns the warnings of a call on a sheet in a build and in a stream, which are the same, or the message of its error.
  def sheet_notes(before_rows: true, &block)
    write = lambda do |w|
      w.sheet("S") do |s|
        block.call(s) if before_rows
        [%w[a b], [1, 2], [3, 4]].each { |row| s.row(row) }
        block.call(s) unless before_rows
      end
    end
    notes = [-> { Xlsxrb.build(&write) }, -> { Xlsxrb.write(&write) }].map do |call|
      message = nil
      warnings = capture_warnings do
        call.call
      rescue ArgumentError => e
        message = e.message
      end
      message || warnings.scan(/DEPRECATION\] (.*)/).flatten
    end
    assert_equal(notes[0], notes[1])
    notes[0]
  end

  test "a range of rows or columns without an end stops at the last one, and one beyond it raises" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    columns = ->(range) { Xlsxrb.build { |w| w.sheet("S") { |s| s.column(range, width: 5) } }.sheet(0).columns.map(&:index).minmax }
    assert_equal([[2, 16_383], [0, 2], [0, 1], [2, 16_383], [1, 16_383]], [2.., ..2, ...2, 2..Float::INFINITY, ("B"..)].map(&columns))
    assert_equal([0, 1, 2, 5], Xlsxrb.build { |w| w.sheet("S") { |s| s.column([0..2, "F"], width: 5) } }.sheet(0).columns.map(&:index))
    assert_equal("Column index 16384 is out of range: columns are 0-based and must be between 0 and 16383", sheet_notes { |s| s.column(0..16_384, width: 5) })
    assert_rejected("The range 3..1 of columns is empty, and nothing is written for it") { |s, _w| s.group_columns(3..1) }
    assert_refused_by_excel("The column 16384 is outside a sheet, whose last one is 16383, counted from 0", told: "index must be < 16384 (got 16384, max column is XFD=16383)") { |s, _w| s.column(16_384, width: 5) }

    book = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.defined_name("Rows", rows: 1..)
        s.defined_name("Columns", columns: ..2)
        s.print_titles(rows: ..1, columns: "B"..)
        s.data_validation(columns: 1.., rows: 2.., type: :whole, operator: :equal, formula1: 1)
      end
    end
    assert_equal(["'S'!$2:$1048576", "'S'!$A:$C"], book.defined_names.first(2).map(&:value))
    assert_equal(["1:2", "B:XFD"], book.sheet(0).print_titles.then { |titles| [titles.rows, titles.columns] })
    assert_equal("B3:XFD1048576", book.sheet(0).data_validations.first.sqref)
    assert_rejected('data validation rows takes the 0-based index of a row, a Range of them, or an Array of both, got "3"') { |s, _w| s.data_validation(columns: 0, rows: [1, "3"], type: :whole, operator: :equal, formula1: 1) }
  end

  test "group_rows takes a range with an end, and with a block the rows of the block" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    grouped = lambda do |rows|
      Xlsxrb.build { |w| w.sheet("S") { |s| 4.times { |i| s.row([i]) } && s.group_rows(rows) } }.sheet(0).rows.select(&:outline_level).map(&:index)
    end
    assert_equal([[1, 2], [0, 1], [0, 2, 3], [3]], [1..2, ..1, [0, 2..3], 3].map(&grouped))
    assert_raise_message("group_rows takes a range with an end, got 1..") { grouped.call(1..) }
    built = ->(*rows) { rejection { Xlsxrb.build { |w| w.sheet("S") { |s| 4.times { |i| s.row([i]) } && s.group_rows(*rows) } } } }
    form = "group_rows rows: takes the 0-based index of a row, a Range of them, or an Array of both"
    assert_nil(built.call([0, 2..3]))
    assert_equal("group_rows groups no rows; give it a block that writes them, or their 0-based indexes", built.call)
    assert_equal("#{form}, got \"1:2\"", built.call("1:2"))
    assert_equal("#{form}, got 1.9", built.call(1.9))
    assert_equal("#{form}, got true", built.call(true))
    assert_equal("group_rows: the index -1 is no row of a sheet, 0..1048575", built.call([-1, 0]))
    assert_equal("group_rows: the index 1048576 is no row of a sheet, 0..1048575", built.call(1_048_576))
    assert_equal("group_rows is given the row 4, which the sheet does not have; write such a row with row([])", built.call(4))
    assert_equal("group_rows is given the row 4 and 2 more, which the sheet does not have; write such a row with row([])", built.call(2..6))
    assert_rejected("group_rows with a block groups the rows written in it, and takes no rows, got 0..1") { |s, _w| s.group_rows(0..1) { |group| group.row(["x"]) } }
  end

  test "a sheet is read the same however its XML is spelled" do
    file = Xlsxrb.write do |w|
      w.sheet("S") do |s|
        s.row(["a > b & c", 1.5, true, Xlsxrb.formula('IF(A1 = "x>y",1,2)', cached_value: 2)], height: 30)
        s.row([nil, "it's", nil, Xlsxrb.rich_text({ text: "b", font: { bold: true } }, { text: " 日本" })], cell_styles: { 1 => { number_format: "0.00" } })
        s.merge("A3:B3")
        s.hyperlink("A1", "https://example.com/?a=1&b=2", tooltip: "a > b")
      end
    end
    content = lambda do |bytes|
      loaded = Xlsxrb.load(StringIO.new(bytes)).sheet(0)
      streamed = nil
      Xlsxrb.read(StringIO.new(bytes)) { |s| streamed = [s.each_row.map { |r| [r.index, r.height, r.cells.map { |c| [c.ref, c.value, c.formula_expression, c.style_index] }] }, s.hyperlinks, s.merged_cells] }
      [loaded.rows, loaded.hyperlinks, loaded.merged_cells, streamed]
    end
    tag = %r{<(?![?!/])[^<>]*?>}
    spellings = {
      quotes: ->(xml) { xml.gsub(tag) { |t| t.gsub(/"([^"']*)"/, "'\\1'") } },
      spaces: ->(xml) { xml.gsub(tag) { |t| t.gsub(/([\w:]+)=("[^"]*")/, "\\1 = \\2") } },
      lines: ->(xml) { xml.gsub(tag) { |t| t.gsub(/ (?=[\w:]+="[^"]*")/, "\n\t") } },
      open_ends: ->(xml) { xml.gsub(tag) { |t| t.sub(%r{\s*(/?)>\z}, " \\1>") } },
      close_ends: ->(xml) { xml.gsub(%r{</([\w:]+)>}, "</\\1 >") },
      comments: ->(xml) { xml.gsub(/(<(?:v|f|t(?: [^>]*)?)>)/, "\\1<!--n-->").gsub(/(<(?:row|c|si|sheetData|mergeCell|hyperlink)\b)/, '<!-- <row r="9"><c r="Z9"><v>7</v></c></row> -->\1') },
      sections: ->(xml) { xml.gsub(/(<(?:v|f|t(?: [^>]*)?)>)([^<]*)</) { "#{::Regexp.last_match(1)}<![CDATA[#{Xlsxrb::Ooxml::XmlBuilder.unescape(::Regexp.last_match(2))}]]><" } },
      references: ->(xml) { xml.gsub(%r{(?<=>)([^<>&]+)(?=</(?:v|t|f)>)}) { |text| text.each_char.map { |c| "&#x#{c.ord.to_s(16)};" }.join } },
      value_attributes: ->(xml) { xml.gsub("<v>", '<v xml:space="preserve">') }
    }
    expected = content.call(file)
    assert_equal("a > b & c", expected[0][0][0].value)
    spellings.each do |name, spelled|
      %w[xl/worksheets/sheet1.xml xl/sharedStrings.xml].each do |part|
        changed = rewrite_entry(file, part) { |xml| spelled.call(xml.dup.force_encoding(Encoding::UTF_8)) }
        assert_equal(expected, content.call(changed), "#{name} in #{part}")
      end
    end
  end

  test "the built-in date formats of East Asian Excel are date formats" do
    file = Xlsxrb.write { |w| w.sheet("S") { |s| s.row([45_351, 45_351.5, 1], cell_styles: [{ number_format: "0.0" }, { number_format: "0.00" }]) } }
    ids = { [31, 32] => [Date.new(2024, 2, 29), "mm-dd-yy", Time.utc(2024, 2, 29, 12), "h:mm"], [58, 33] => [Date.new(2024, 2, 29), "mm-dd-yy", Time.utc(2024, 2, 29, 12), "h:mm:ss"] }
    ids.each do |(first, second), expected|
      bytes = rewrite_entry(file, "xl/styles.xml") { |xml| xml.gsub(/numFmtId="(164|165)"(?= fontId)/) { %(numFmtId="#{::Regexp.last_match(1) == "164" ? first : second}") } }
      loaded = Xlsxrb.load(StringIO.new(bytes))
      cells = loaded.sheet("S").rows.first.cells
      assert_equal(expected, cells.first(2).flat_map { |cell| [cell.typed_value, cell.number_format] })
      assert_true(cells.first(2).all?(&:date_format?))
      assert_false(cells.last.date_format?)
      # The number of the format is kept, as each language shows another one.
      written = zip_entry(Xlsxrb.write(loaded), "xl/styles.xml")
      assert_equal([first, second], written[%r{<cellXfs.*</cellXfs>}m].scan(/numFmtId="(\d+)"/).flatten.map(&:to_i).last(2))
    end
  end

  test "a picture that sheets share is in the file once and read once" do
    png = "\x89PNG\r\n\x1A\n".b + [13].pack("N") + "IHDR".b + [1, 1, 8, 2, 0, 0, 0].pack("NNCCCCC") + Random.new(1).bytes(50_000)
    write = lambda do |w|
      5.times do |i|
        w.sheet("S#{i}") do |s|
          s.row([i])
          s.image(png, from_column: 1, from_row: 1)
          s.image("#{png}#{i / 3}".b, from_column: 5, from_row: 1)
        end
      end
    end
    media = ->(bytes) { Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes), &:read_all).keys.grep(%r{\Axl/media/}) }
    names = %w[xl/media/image1.png xl/media/image2.png xl/media/image3.png]
    built = Xlsxrb.write(Xlsxrb.build(&write))
    streamed = Xlsxrb.write(&write)
    assert_equal([names, names], [media.call(built), media.call(streamed)])

    # The limit counts the picture once; ten copies are more than it.
    loaded = Xlsxrb.load(StringIO.new(built), max_total_uncompressed_size: 200_000)
    data = loaded.sheets.map { |sheet| sheet.images.map(&:data) }
    assert_equal(Array.new(5) { |i| [png, "#{png}#{i / 3}".b] }, data)
    assert_equal(names, media.call(Xlsxrb.write(loaded)))
    assert_equal([], loaded.errors)
  end

  test "a formula given as a Symbol, a number as a text, and a sparkline without a type are held as a file has them" do
    write = lambda do |w|
      w.sheet("S") do |s|
        s.row([1])
        s.data_validation("A1", type: :custom, formula1: :Allowed)
        s.sparkline_group(sparklines: [{ formula: "A1:A1", sqref: "B1" }])
        s.shape(text: 5)
      end
    end
    built = Xlsxrb.build(&write).sheet("S")
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(&write))).sheet("S")
    assert_equal(["Allowed", :line], [built.data_validations[0].formula1, built.sparkline_groups[0].type])
    assert_equal([loaded.data_validations, loaded.sparkline_groups], [built.data_validations, built.sparkline_groups])
    assert_equal(%w[5 5], [built, loaded].map { |sheet| sheet.shapes[0].text })
  end

  test "a row that raises leaves nothing, and the next row takes its place" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    shared = -> { Xlsxrb.formula("A1*2", type: :shared, ref: "B3:B4", shared_index: 0, cached_value: 2) }
    fill = lambda do |sheet|
      sheet.row(["first", 1])
      assert_raise(ArgumentError) { sheet.row(["bad", Object.new]) }
      assert_raise(ArgumentError) { sheet.row(["bad", Float::NAN], cell_styles: [{ bold: true }, nil]) }
      assert_raise(ArgumentError) { sheet.row(["bad", Object.new], height: 30) }
      sheet.row(["second", 2])
      assert_raise(ArgumentError) { sheet.row([1, shared.call, {}]) }
      sheet.row([1, shared.call, 3], height: 20)
    end
    io = StringIO.new
    Xlsxrb.write(io) { |w| w.sheet("S", &fill) }
    built = Xlsxrb.build { |w| w.sheet("S", &fill) }
    [Xlsxrb.load(StringIO.new(io.string)), built].each do |workbook|
      assert_equal([[0, "first", 1], [1, "second", 2], [2, 1, 2, 3]], workbook[0].rows.map { |row| [row.index, *row.values] })
      assert_equal([nil, nil, 20.0], workbook[0].rows.map(&:height))
    end
  end

  test "a String the caller fills again does not change the cells written before" do
    fill = lambda do |sheet|
      buffer = +""
      3.times do |i|
        buffer.replace("text #{i}")
        sheet.row([buffer])
        sheet.row([buffer], cell_styles: [{ italic: true }])
      end
    end
    io = StringIO.new
    Xlsxrb.write(io) { |w| w.sheet("S", &fill) }
    [Xlsxrb.load(StringIO.new(io.string)), Xlsxrb.build { |w| w.sheet("S", &fill) }].each do |workbook|
      assert_equal(["text 0", "text 0", "text 1", "text 1", "text 2", "text 2"], workbook[0].cells.map(&:value))
    end
  end

  test "the bars of a stacked chart are drawn on each other unless the chart says otherwise" do
    overlap = lambda do |type, **options|
      series = options.delete(:series) || [{ values: "A1:A2" }]
      built, streamed = built_and_streamed("xl/charts/chart1.xml") { |s| s.chart(type, series: series, **options) }.map { |file, _| file.scan(/<c:overlap val="(-?\d+)"/).flatten }
      assert_equal(built, streamed)
      built
    end
    %i[stacked percent_stacked].each do |grouping|
      assert_equal([["100"], ["100"]], [overlap.call(:bar, bar_direction: :bar, grouping: grouping), overlap.call(:column, grouping: grouping)])
      assert_equal([["0"], ["100"]], [overlap.call(:column, grouping: grouping, overlap: 0), overlap.call(:column, grouping: grouping, overlap: nil)])
      assert_equal([[]] * 3, %i[line area bar3d].map { |type| overlap.call(type, grouping: grouping, **(type == :bar3d ? { bar_direction: :column } : {})) })
    end
    assert_equal([[], []], [overlap.call(:column), overlap.call(:column, grouping: :clustered)])
    assert_equal(["100"], overlap.call(:combo, series: [{ type: :column, values: "A1:A2", grouping: :stacked }, { type: :line, values: "B1:B2" }]))
    assert_equal([], overlap.call(:combo, series: [{ type: :column, values: "A1:A2" }, { type: :line, values: "B1:B2", grouping: :stacked }]))
  end

  test "data of a chart that names no cells raises, because Excel leaves it out" do
    raised = ->(s, **series) { s.chart(:line, series: [series]) }
    ["A1:A3", "=A1:A3", "S!A1", "s!$a$1:$a$3", "S!A:A", "S!1:1", "S!R1C1:R3C1", "'My Sheet'!A1:A3", "'It''s'!A1", "2026!A1", "日本!A1", "S!A1:A2,S!B1:B2",
     "(S!A1:A2, S!B1:B2)", "S!data", "{1,2,3}", "[1]S!A1:A3", "'[a b.xlsx]S'!A1", "=S!A1:A3", :"S!A1"].each do |cells|
      assert_equal([], sheet_notes { |s| raised.call(s, values: cells) }, cells)
    end
    ["", "hello", "My Sheet!A1:A3", "a-b!A1:A3", "S!A1:S!A3", "Tbl[x]", "OFFSET(S!A1,0,0,3,1)", "S!A1:A3 S!A2:B2", "(S!A1:A2,data)", "S!A1;S!B1", "S!#REF!"].each do |cells|
      message = ->(key) { "chart series #{key} #{cells.inspect} names no cells, and Excel leaves the data out; give a range, such as \"Sheet1!A1:A3\" or \"'My Sheet'!A1:A3\"" }
      assert_rejected(message.call(:values)) { |s, _w| raised.call(s, values: cells) }
      assert_rejected(message.call(:categories)) { |s, _w| raised.call(s, values: "A1:A3", categories: cells) }
    end
    file, = built_and_streamed("xl/charts/chart1.xml") { |s| s.chart(:line, series: [{ values: "=S!A1:A3" }]) }[0]
    assert_include(file, "<c:f>S!A1:A3</c:f>")
  end

  test "a solid fill with a background color alone raises, because Excel does not show it" do
    message = "The background_color: of a solid fill is the color behind the pattern, which Excel does not show; give foreground_color: or fill_color: for the color of the cell"
    [->(s) { s.fill(background_color: "FF0000") }, ->(s) { s.fill = { pattern_type: :solid, background_color: "FF0000" } }].each do |call|
      style = Xlsxrb::StyleBuilder.new("x")
      state = -> { style.instance_variables.map { |name| style.instance_variable_get(name) } }
      before = state.call
      assert_equal(message, rejection { call.call(style) })
      assert_equal(before, state.call)
    end
    [{ background_color: "FF0000", foreground_color: "00FF00" }, { pattern_type: :gray125, background_color: "FF0000" }].each { |fill| assert_nil(rejection { Xlsxrb::StyleBuilder.new("x").fill(**fill) }) }
    assert_rejected(message) { |s, _w| s.row([1], cell_styles: [{ fill: { background_color: "FF0000" } }]) }
    # A conditional format shows a solid fill in its background color.
    assert_equal([], sheet_notes { |s| s.conditional_format("A1", type: :expression, formulas: ["TRUE"], fill: { background_color: "FF0000" }) })
  end

  test "the rows of a group in a hidden group are hidden with it" do
    rows = built_and_streamed("xl/worksheets/sheet1.xml") do |s|
      s.group_rows(outline_level: 1, hidden: true) do
        s.row(["outer"])
        s.group_rows(outline_level: 2) { s.row(["inner"]) }
        s.row(["outer again"])
      end
      s.group_rows(outline_level: 1) do
        s.group_rows(outline_level: 2, hidden: true) { s.row(["inner"]) }
        s.row(["shown"])
      end
    end
    rows.map(&:first).each { |file| assert_equal([false, false, true, true, true, true, false], file.scan(/<row [^>]*>/).map { |row| row.include?('hidden="1"') }) }
  end

  test "names and formats that repeat are found without going through the ones before" do
    # The large numbers show that the time does not grow with the square. RBS runtime checks need only the calls.
    sheets, formats, items = defined?(RBS::Test) ? [40, 100, 150] : [400, 1000, 1500]
    fill = lambda do |w|
      items.times { |i| w.custom_property("p#{i}", i) }
      sheets.times do |i|
        w.sheet("S#{i}") do |s|
          s.print_area = "A1:B2"
          s.row([1])
        end
      end
      w.sheet("many") do |s|
        s.row([1])
        items.times do |i|
          s.conditional_format("A#{i + 1}", type: :expression, formulas: ["TRUE"], fill: { background_color: format("FF%06X", i % formats) })
          s.protected_range("r#{i}", "A#{i + 1}")
          s.threaded_comment("B#{i + 1}", "text", author: "author #{i}")
        end
      end
    end
    [Xlsxrb.write(Xlsxrb.build(&fill)), Xlsxrb.write(&fill)].each do |file|
      loaded = Xlsxrb.load(StringIO.new(file))
      assert_equal(["A1:B2"] * sheets, loaded.sheets.first(sheets).map(&:print_area))
      many = loaded["many"]
      ids = many.conditional_formats.map(&:differential_format_id)
      assert_equal([formats, ids.first(items - formats)], [loaded.styles.differential_formats.size, ids.last(items - formats)])
      assert_equal(Array.new(items) { |i| "author #{i}" }, many.threaded_comments.map(&:author))
      assert_equal(Array.new(items) { |i| ["p#{i}", i] }, loaded.custom_properties.map { |name, property| [name, property.value] })
    end
  end

  test "a protected range that is refused leaves its name free" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    built_and_streamed("xl/worksheets/sheet1.xml") do |s|
      assert_raise(ArgumentError) { s.protected_range("a", "A1", spin_count: "x", unknown: 1) }
      assert_nil(rejection { s.protected_range("a", "A1") })
      assert_equal('The protected range "A" has the name of another one. Excel does not open a file with it', rejection { s.protected_range("A", "A2") })
    end
  end

  test "a text cell without a formula keeps the spaces around its text" do
    file = Xlsxrb.write { |w| w.sheet("S") { |s| s.row(["a"]) } }
    file = rewrite_entry(file, "xl/worksheets/sheet1.xml") do |xml|
      xml.sub(%r{<c r="A1".*</c>}, '<c r="A1" t="str"><v> 001 </v></c><c r="B1" t="str"><v xml:space="preserve">  </v></c><c r="C1" t="str"><v></v></c><c r="D1" t="str"/><c r="E1"><v> 5 </v></c>')
    end
    values = [" 001 ", "  ", "", nil, 5]
    assert_equal(values, Xlsxrb.load(StringIO.new(file))[0].rows[0].cells.map(&:value))
    Xlsxrb.read(StringIO.new(file)) do |sheet|
      sheet.each_row do |row|
        assert_equal(values, row.values)
        assert_equal(values, row.cells.map(&:value))
      end
    end
  end

  test "a formula given as the value of a cell is its formula" do
    formula = Xlsxrb.formula("A1*3", cached_value: 6)
    workbook = Xlsxrb.build { |w| w.sheet("S") { |s| s.row([2, 5, Xlsxrb.formula("A1*2", cached_value: 4)]) } }
    sheet = workbook[0]
    replaced = [sheet["A1"], sheet["B1"].with(value: formula), sheet["C1"].with(value: formula)]
    replaced.last(2).each { |cell| assert_equal([6, formula, nil], [cell.value, cell.formula, cell.raw_value]) }
    given = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 3, value: formula)
    assert_equal([6, "A1*3"], [given.value, given.formula_expression])
    changed = workbook.with(sheets: [sheet.with(rows: [sheet.rows[0].with(cells: [*replaced, given])])])
    assert(changed.valid?)
    assert_equal([nil, "A1*3", "A1*3", "A1*3"], Xlsxrb.load(StringIO.new(Xlsxrb.write(changed)))[0].rows[0].cells.map(&:formula_expression))
    other = Xlsxrb.formula("A1*9")
    assert_equal([6, other], [given.with(value: formula, formula: other).value, given.with(value: formula, formula: other).formula])
  end

  test "a table takes the names of its columns, as the table of a builder does" do
    table = Xlsxrb::Elements::Table.new(ref: "A1:C2", name: "Sales", columns: ["a", :b, { name: "c", id: 7 }])
    assert_equal([[1, "a"], [2, "b"], [7, "c"]], table.columns.map { |column| [column.id, column.name] })
  end

  test "a cell, a sheet, and styles that are the same Hash key have the same hash" do
    parts = lambda do |number|
      workbook = Xlsxrb.build { |w| w.sheet("S") { |s| s.row([1], height: 9) } }
      cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: number)
      styles = Xlsxrb::Elements::Styles.new(fonts: [{ size: number }])
      [cell, workbook[0].with(rows: [workbook[0].rows[0].with(cells: [cell])]), styles]
    end
    parts.call(1).zip(parts.call(1.0), parts.call(1)).each do |one, other, same|
      assert_equal([true, false], [one == other, one.eql?(other)], one.class)
      assert_equal([true, true, true], [one == same, one.eql?(same), one.hash == same.hash], one.class)
      assert_equal([false, false], [one == 1, one.eql?(1)])
      assert_equal(2, { one => 1, other => 2, same => 3 }.size)
    end
  end

  test "the links of a sheet are found whatever way their cells are written" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    sheet = Xlsxrb.build { |w| w.sheet("S") { |s| s.row(%w[a b]) } }[0].with(hyperlinks: { "a1" => "https://example.com/a", "$B$1": "https://example.com/b" })
    assert_equal(%w[A1 B1], sheet.hyperlinks.map(&:ref))
    assert_equal(%w[https://example.com/a https://example.com/b], %w[A1 B1].map { |ref| sheet[ref].hyperlink.url })
  end

  test "errors reports a cell format, a column, and a table that Excel does not open" do
    workbook = Xlsxrb.load(StringIO.new(Xlsxrb.write { |w| w.sheet("S") { |s| s.row(%w[a b]) } }))
    messages = ->(changed) { changed.errors.map(&:message) }
    formats = workbook.styles.cell_formats
    broken = workbook.styles.with(cell_formats: [*formats, formats[0].with(font_id: 1), formats[0].with(fill_id: 2, border_id: -1)])
    assert_equal(
      [
        "cell format 1: font_id 1 is not in the fonts of the workbook (0..0)",
        "cell format 2: fill_id 2 is not in the fills of the workbook (0..1)",
        "cell format 2: border_id -1 is not in the borders of the workbook (0..0)"
      ],
      messages.call(workbook.with(styles: broken))
    )
    sheet = ->(changes) { messages.call(workbook.with(sheets: [workbook[0].with(**changes)])) }
    column = ->(last) { Xlsxrb::Elements::Column.new(index: 5, end_index: last, width: 9) }
    assert_equal([[], [], []], [nil, 5, 6].map { |last| sheet.call({ columns: [column.call(last)] }) })
    assert_equal(["end_index 4 is before the index of the column, 5"], sheet.call({ columns: [column.call(4)] }))
    assert_equal(['table "Sales" has no columns'], sheet.call({ tables: [Xlsxrb::Elements::Table.new(ref: "A1:B2", name: "Sales")] }))
  end

  test "a sheet takes Hashes for its parts, and errors reports objects of another class" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    workbook = Xlsxrb.load(StringIO.new(Xlsxrb.write { |w| w.sheet("S") { |s| s.row(%w[a b]) } }))
    sheet = workbook[0]
    messages = ->(changes) { workbook.with(sheets: [sheet.with(**changes)]).errors.map(&:message) }
    { rows: "Row", columns: "Column", images: "Image", tables: "Table", conditional_formats: "ConditionalFormat", sparkline_groups: "SparklineGroup" }.each do |name, klass|
      assert_equal(["#{name} must hold Xlsxrb::Elements::#{klass} objects only (got String, Array)"], messages.call({ name => ["x", [1], "y"] }))
    end
    assert_equal(["cells must hold Xlsxrb::Elements::Cell objects only (got Integer)"], messages.call({ rows: [sheet.rows[0].with(cells: [1])] }))
    changed = sheet.with(columns: [{ index: 0, width: 30 }], images: [{ data: "x", filename: "a.png" }], conditional_formats: [{ sqref: "A1", type: :unique_values }])
    assert_equal([30, "a.png", :unique_values], [changed.columns[0].width, changed.images[0].filename, changed.conditional_formats[0].type])
    %i[columns images tables conditional_formats sparkline_groups merged_cells row_breaks column_breaks cell_watches].each do |name|
      ["A1", 1, { index: 0 }].each do |value|
        assert_raise(ArgumentError.new("#{name} must be an Array (got #{value.inspect})")) { sheet.with(name => value) }
      end
    end
    assert_raise(ArgumentError.new('hyperlinks must be an Array of links, or a Hash with cell references as keys (got "A1")')) { sheet.with(hyperlinks: "A1") }
  end

  test "expand_formula takes the references that parse_ref takes, and whole numbers of rows and columns" do
    [["B2", "B3"], %i[B2 B3], ["$B$2", "b3"]].each { |from, to| assert_equal("A3*2", Xlsxrb.expand_formula("A2*2", from_ref: from, to_ref: to)) }
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    [["B2", nil], [nil, "B2"], %w[B B2], ["B2", [1, 1]], [0, 1]].each do |from, to|
      assert_raise(ArgumentError.new("invalid from_ref/to_ref: #{from.inspect}, #{to.inspect}")) { Xlsxrb.expand_formula("A2", from_ref: from, to_ref: to) }
    end
    [[1.0, 0], [0, "1"]].each do |row, column|
      assert_raise(ArgumentError.new("row_delta and column_delta must be Integers (got #{row.inspect}, #{column.inspect})")) { Xlsxrb.expand_formula("A2", row_delta: row, column_delta: column) }
    end
  end

  test "a sheet that is read as a stream shows a short summary" do
    file = Xlsxrb.write { |w| w.sheet("S", state: :visible) { |s| s.row(["a"]) } }
    Xlsxrb.read(StringIO.new(file)) { |sheet| assert_equal('#<Xlsxrb::StreamSheet name="S", state=:visible>', sheet.inspect) }
  end

  test "a formula without a result is calculated when the file is opened" do
    formula = Xlsxrb::Elements::Formula.new(expression: "A1*2")
    built_and_streamed("xl/worksheets/sheet1.xml") { |s| s.row([2, formula, Xlsxrb.formula("A1*3", cached_value: 6)]) }.map(&:first).each do |xml|
      assert_match(%r{<f ca="1">A1\*2</f><v>0</v></c><c r="C\d"><f>A1\*3</f><v>6</v></c>}, xml)
    end
    # Other libraries write a formula without a result, for the program that opens the file.
    file = Xlsxrb.write { |w| w.sheet("S") { |s| s.row([2, Xlsxrb.formula("A1*2", cached_value: 4)]) } }
    file = rewrite_entry(file, "xl/worksheets/sheet1.xml") { |xml| xml.sub("<v>4</v>", "") }
    loaded = Xlsxrb.load(StringIO.new(file))
    assert_equal([nil, nil], [loaded[0]["B1"].value, loaded[0]["B1"].formula.cached_value])
    assert_include(zip_entry(Xlsxrb.write(loaded), "xl/worksheets/sheet1.xml"), '<c r="B1"><f ca="1">A1*2</f><v>0</v></c>')
  end

  test "a formula without a result is calculated when the file is opened, whatever its style and the cells next to it are" do
    formula = Xlsxrb::Elements::Formula.new(expression: "A1*2")
    shared = Xlsxrb::Elements::Formula.new(expression: "", type: :shared, shared_index: 0)
    array = Xlsxrb::Elements::Formula.new(expression: "A1*3", type: :array, ref: "B1")
    first = Xlsxrb.formula("A1*2", type: :shared, shared_index: 0, ref: "A1:B1", cached_value: 1)
    bold = { bold: true }
    xml = lambda do |row|
      write = ->(w) { w.sheet("S") { |s| row.call(s) } }
      [Xlsxrb.write(&write), Xlsxrb.write(Xlsxrb.build(&write))].map { |file| zip_entry(file, "xl/worksheets/sheet1.xml") }
    end
    rows = {
      "a style of the cell" => ->(s) { s.row([2, formula], cell_styles: [nil, bold]) },
      "a style of the row" => ->(s) { s.row([2, formula], row_style: bold) },
      "a style of the column" => ->(s) { s.column(1, column_style: bold) || s.row([2, formula]) },
      "a height of the row" => ->(s) { s.row([2, formula], height: 20) },
      "a formula with a date" => ->(s) { s.row([Xlsxrb.formula("TODAY()", cached_value: Date.new(2026, 1, 2)), formula]) },
      "an array formula" => ->(s) { s.row([2, array], row_style: bold) },
      "a shared formula" => ->(s) { s.row([first, shared], row_style: bold) }
    }
    rows.each do |name, row|
      cells = xml.call(row).map { |text| text[%r{<c r="B1".*?</c>}] }
      assert_equal([1, 1], cells.map { |cell| cell.scan(' ca="1"').size }, "#{name}: #{cells}")
      assert_true(cells.all? { |cell| cell.end_with?("<v>0</v></c>") }, name)
    end
    # A formula with a result has none, and one that asks for it has one.
    row = ->(s) { s.row([Xlsxrb.formula("1*2", cached_value: 0), Xlsxrb::Elements::Formula.new(expression: "1*3", cached_value: 3, calculate_always: true)], row_style: bold) }
    xml.call(row).each { |text| assert_equal(["<f>1*2</f>", '<f ca="1">1*3</f>'], text.scan(%r{<f.*?</f>})) }
  end

  test "a record given as a row says that the keys are columns" do
    message = ->(key) { "the keys of a row given as a Hash are columns, such as \"A\" or 0, and #{key.inspect} is none; give the values of a record as an Array" }
    { { name: "x" } => :name, { "description" => 1, "price" => 2 } => "description", { "A" => 1, XFE: 2 } => :XFE }.each do |record, key|
      assert_raise(ArgumentError.new(message.call(key))) { Xlsxrb.build { |w| w.sheet("S") { |s| s.row(record) } } }
      assert_raise(ArgumentError.new(message.call(key))) { Xlsxrb.write { |w| w.sheet("S") { |s| s.row(record) } } }
    end
    sheet = Xlsxrb.build { |w| w.sheet("S") { |s| s.row({ "A" => 1, xfd: 2 }) } }[0]
    assert_equal(%w[A1 XFD1], sheet.rows[0].cells.map(&:ref))
  end

  test "a date or a time given as text to a rule raises, and a Date or a Time is compared" do
    { "2026-01-02" => "a calculation", "2026/1/2" => "a calculation", "1/2/2026" => "a calculation", "17:30" => "a range of rows", "09:30" => "a range of rows" }.each do |text, meaning|
      [
        ["formula1: of a data validation", ->(s) { s.data_validation("A1", type: :date, operator: :equal, formula1: text) }],
        ["formulas: of a conditional format", ->(s) { s.conditional_format("A1", type: :cell_is, operator: :equal, formulas: text, fill: { foreground_color: "FF0000" }) }]
      ].each do |where, rule|
        assert_rejected("#{text.inspect} in #{where} is no date or time but #{meaning}; give a Date or a Time") { |s, _w| rule.call(s) }
      end
    end
    notes = sheet_notes do |s|
      s.data_validation("A1", type: :date, operator: :between, formula1: Date.new(2026, 1, 2), formula2: "=2026-1-2+A2")
      s.data_validation("A2", type: :time, operator: :equal, formula1: Time.new(2026, 1, 2, 17, 30, 0))
      s.data_validation("A3", type: :whole, operator: :equal, formula1: "2026-1")
    end
    assert_equal([], notes)
  end

  test "a source that is not at its start and the format of a rule are explained" do
    io = StringIO.new
    Xlsxrb.write(io) { |w| w.sheet("S") { |s| s.row([1]) } }
    [-> { Xlsxrb.load(io) }, -> { Xlsxrb.read(io) { |sheet| sheet } }].each do |read|
      io.seek(0, IO::SEEK_END)
      assert_match(/\AInvalid magic number: .*; it is read from its position #{io.size}, so rewind it if the file starts before that\z/, assert_raise(Xlsxrb::ZipError, &read).message)
    end
    io.rewind
    assert_equal(1, Xlsxrb.load(io).sheets.size)
    assert_not_include(assert_raise(Xlsxrb::ZipError) { Xlsxrb.load(StringIO.new("no file")) }.message, "position")
    %i[format style].each do |key|
      error = assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.conditional_format("A1", type: :unique_values, key => { bold: true }) } } }
      assert_equal("unknown keyword: #{key.inspect} for conditional_format; use font: and fill:", error.message)
    end
  end

  test "a formula has no equals sign before it, whether it is built or loaded" do
    built = Xlsxrb.build { |w| w.sheet("S") { |s| s.row([1, Xlsxrb.formula("=A1*2", cached_value: 2), Xlsxrb::Elements::Formula.new(expression: "=A1*3", cached_value: 3)]) } }
    [built, Xlsxrb.load(StringIO.new(Xlsxrb.write(built)))].each do |workbook|
      assert_equal([nil, "A1*2", "A1*3"], workbook[0].rows[0].cells.map(&:formula_expression))
    end
    assert_equal(Xlsxrb.formula("A1"), Xlsxrb.formula("=A1"))
  end

  test "a theme color of a chart is read with its transforms" do
    built = Xlsxrb.write { |w| w.sheet("S") { |s| s.chart(type: :line, title: { text: "T", font: { color: "112233" } }, chart_space: { line: { color: "445566" } }, series: [{ values: "B1:B1", line: { color: "778899" } }]) } }
    gray = '<a:schemeClr val="tx1"><a:lumMod val="15000"/><a:lumOff val="85000"/><a:gray/></a:schemeClr>'
    bytes = rewrite_entry(built, "xl/charts/chart1.xml") { |xml| xml.gsub(%r{<a:srgbClr val="(?:112233|445566)"/>}, gray).sub('<a:srgbClr val="778899"/>', '<a:schemeClr val="accent1"/>') }
    loaded = Xlsxrb.load(StringIO.new(bytes))
    color, accent = [{ scheme: :text1, transforms: [{ type: :luminance_modulation, value: 15 }, { type: :luminance_offset, value: 85 }, { type: :gray }] }, { scheme: :accent1 }].map { |given| Xlsxrb::Elements::DrawingColor.new(**given) }
    [loaded, Xlsxrb.load(StringIO.new(Xlsxrb.write(without_kept_parts(loaded))))].each do |workbook|
      chart = workbook[0].charts[0]
      assert_equal([color, color, accent], [chart.title.font.color, chart.chart_space.line.color, chart.series[0].line.color])
    end
  end

  test "a title of a chart is read with all of its text, its font, and the text of the cells it is linked to" do
    built = Xlsxrb.write do |w|
      w.sheet("S") do |s|
        s.row(["a", 1])
        s.chart(type: :line, title: "TITLE", category_axis: { title: "CATEGORY" }, value_axis: { title: "VALUE" },
                series: [{ name: "N", values: "B1:B1", data_labels: { show_value: true, labels: [{ index: 0, text: "LABEL", show_value: true }] } }])
      end
    end
    run = ->(text, attributes = "") { "<a:r><a:rPr#{attributes}/><a:t>#{text}</a:t></a:r>" }
    rich = ->(paragraphs) { "<c:tx><c:rich><a:bodyPr/><a:lstStyle/>#{paragraphs}</c:rich></c:tx>" }
    linked = '<c:tx><c:strRef><c:f>S!$A$1:$B$1</c:f><c:strCache><c:ptCount val="2"/><c:pt idx="0"><c:v>a</c:v></c:pt><c:pt idx="1"><c:v>1</c:v></c:pt></c:strCache></c:strRef></c:tx>'
    font = '<a:pPr><a:defRPr sz="1400" b="1"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:latin typeface="Arial"/></a:defRPr></a:pPr>'
    read = lambda do |replaced|
      bytes = rewrite_entry(built, "xl/charts/chart1.xml") do |xml|
        xml = xml.dup.force_encoding(Encoding::UTF_8)
        replaced.each { |text, tx| xml = xml.sub(%r{<c:tx><c:rich>(?:(?!</c:rich>).)*#{text}.*?</c:tx>}m) { tx } }
        xml
      end
      loaded = Xlsxrb.load(StringIO.new(bytes))
      [loaded, Xlsxrb.load(StringIO.new(Xlsxrb.write(without_kept_parts(loaded))))].map { |workbook| workbook[0].charts[0] }
    end

    whole = rich.call("<a:p>#{font}#{run.call("Sales ")}#{run.call("2026", ' sz="900" b="0"')}</a:p><a:p>#{run.call("in")}<a:br/>#{run.call("EUR")}</a:p>")
    read.call("TITLE" => whole, "CATEGORY" => whole, "VALUE" => whole, "LABEL" => whole).each do |chart|
      text = "Sales 2026\nin\nEUR"
      assert_equal([text] * 4, [chart.title, chart.category_axis.title, chart.value_axis.title, chart.series[0].data_labels.labels[0]].map(&:text))
      held = Xlsxrb::Elements::DrawingFont.new(size: 14, bold: true, color: "FF0000", name: "Arial")
      assert_equal([held] * 3, [chart.title, chart.category_axis.title, chart.value_axis.title].map(&:font))
    end
    read.call("TITLE" => linked, "CATEGORY" => linked, "VALUE" => linked, "LABEL" => linked).each do |chart|
      assert_equal(["a 1"] * 4, [chart.title, chart.category_axis.title, chart.value_axis.title, chart.series[0].data_labels.labels[0]].map(&:text))
      assert_equal("N", chart.series[0].name)
    end
    # The run after the paragraph font can take a part of it away.
    chart, = read.call("TITLE" => rich.call("<a:p>#{font}#{run.call("x", ' b="0" i="1"')}</a:p>"))
    assert_equal(Xlsxrb::Elements::DrawingFont.new(size: 14, bold: false, italic: true, color: "FF0000", name: "Arial"), chart.title.font)
  end

  test "dates among the items of a pivot table are written and read as dates" do
    date = Date.new(2026, 1, 2)
    time = Time.utc(2026, 1, 5, 3, 4, 5)
    file = lambda do |items|
      workbook = Xlsxrb.build do |w|
        w.sheet("S") do |s|
          [%w[Day Qty], [date, 1]].each { |row| s.row(row) }
          s.pivot_table("A1:B2", destination: "F1", row_fields: ["Day"], data_fields: ["Qty"], items: { 0 => items })
        end
      end
      Xlsxrb.write(workbook)
    end
    part = "xl/pivotCache/pivotCacheDefinition1.xml"
    shared = ->(bytes) { zip_entry(bytes, part)[%r{<sharedItems.*?</sharedItems>}] }
    bytes = file.call([date, time])
    assert_equal('<sharedItems containsSemiMixedTypes="0" containsNonDate="0" containsDate="1" containsString="0" minDate="2026-01-02T00:00:00" maxDate="2026-01-05T03:04:05" count="2">' \
                 '<d v="2026-01-02T00:00:00"/><d v="2026-01-05T03:04:05"/></sharedItems>', shared.call(bytes))
    loaded = Xlsxrb.load(StringIO.new(bytes))
    assert_equal([date, time], loaded[0].pivot_tables[0].to_h[:cache][:fields][0][:shared_items])
    assert_equal(shared.call(bytes), shared.call(Xlsxrb.write(without_kept_parts(loaded))))
    assert_include(shared.call(file.call([date, "x", nil, 1])), 'containsDate="1" containsBlank="1" containsMixedTypes="1" containsNumber="1" containsInteger="1" minValue="1" maxValue="1" ')
    odd = rewrite_entry(bytes, part) { |xml| xml.sub('<d v="2026-01-02T00:00:00"/>', '<d v="2026-02-30T00:00:00"/>') }
    assert_equal(["2026-02-30T00:00:00", time], Xlsxrb.load(StringIO.new(odd))[0].pivot_tables[0].to_h[:cache][:fields][0][:shared_items])
  end

  test "the base field of a pivot table data field is taken by its name, and one that Excel does not open raises" do
    pivot = lambda do |data_field, **options|
      build = lambda do |w|
        w.sheet("S") do |s|
          [%w[Region Qty], ["a", 1], ["b", 2]].each { |row| s.row(row) }
          s.pivot_table("A1:B3", destination: "F1", row_fields: ["Region"], data_fields: [{ field: "Qty", **data_field }], **options)
        end
      end
      [-> { Xlsxrb.write(Xlsxrb.build(&build)) }, -> { Xlsxrb.write(&build) }].map do |write|
        zip_entry(write.call, "xl/pivotTables/pivotTable1.xml")[/<dataField .*?>/]
      rescue ArgumentError => e
        e.message
      end
    end
    items = { 0 => %w[a b] }
    pivot.call({ show_data_as: :difference, base_field: "Region", base_item: 1 }, items: items).each { |xml| assert_include(xml, 'baseField="0" baseItem="1"') }
    [{ show_data_as: :percent, base_field: :Region, base_item: 1_048_828 }, { show_data_as: :run_total, base_field: 0, base_item: 5 }, { show_data_as: :percent_of_total }].each do |field|
      pivot.call(field).each { |xml| assert_match(/\A<dataField /, xml) }
    end
    { { show_data_as: :difference, base_field: 0, base_item: 0 } => "has base_item: 0, but items: gives 0 items for the field 0; 1048828 is the previous item, and 1048829 the next one",
      { show_data_as: :run_total } => "has no base_field:",
      { show_data_as: :difference, base_field: 2 } => "has base_field: 2, but the pivot table has 2 fields" }.each do |field, problem|
      assert_refused_by_excel("show_data_as: #{field[:show_data_as].inspect} of a pivot table data field #{problem}") do |s, _w|
        s.pivot_table("X!A1:B3", destination: "F1", field_names: %w[Region Qty], row_fields: ["Region"], data_fields: [{ field: "Qty", **field }])
      end
    end
    pivot.call({ show_data_as: :difference, base_field: "None" }).each { |message| assert_match(/"None"/, message) }
  end

  test "lines over clustered columns are written, and a line chart with the grouping of columns raises" do
    mixed = [{ values: "A1:A2" }, { type: :line, values: "A1:A2" }]
    built_and_streamed("xl/charts/chart1.xml") { |s| s.chart(:column, grouping: :clustered, series: mixed) }.each do |xml, warnings|
      assert_equal(%w[clustered standard], xml.scan(/<c:grouping val="(\w+)"/).flatten)
      assert_equal([], warnings)
    end
    message = ->(what, type) { "chart #{what}: :clustered is not written for type #{type.inspect}; it is that of bars and columns" }
    assert_rejected(message.call("grouping", :area)) { |s, _w| s.chart(type: :area, grouping: :clustered, series: [{ values: "A1:A2" }]) }
    mixed[1][:grouping] = :clustered
    assert_rejected(message.call("series grouping", :line)) { |s, _w| s.chart(:column, series: mixed) }
  end

  test "the amounts of error bars and the name of a series given as a formula are cells of the sheet" do
    series = [
      { name: "=B1", values: "A1:A2", error_bars: { plus: "=B1:B2", minus: "Other!B1:B2" } },
      { name: "= text", values: "A1:A2", error_bars: [{ value_type: :custom, minus: "B1:B2" }, { value: 1 }] }
    ]
    built_and_streamed("xl/charts/chart1.xml") { |s| s.chart(type: :line, series: series) }.each do |xml, warnings|
      sheet = xml[%r{<c:val><c:numRef><c:f>(.*?)!A1:A2</c:f>}, 1]
      assert_equal(["#{sheet}!B1"], xml.scan(%r{<c:tx><c:strRef><c:f>(.*?)</c:f>}).flatten)
      assert_equal(["#{sheet}!B1:B2", "Other!B1:B2", "#{sheet}!B1:B2"], xml.scan(%r{<c:(?:plus|minus)><c:numRef><c:f>(.*?)</c:f>}).flatten)
      assert_equal(%w[cust cust fixedVal], xml.scan(/<c:errValType val="(\w+)"/).flatten)
      assert_equal([], warnings)
    end
    [[{ value_type: :custom }, "error_bars: of value_type: :custom has no amounts; give plus: or minus:"],
     [{ value_type: :percentage, value: 5, plus: "B1:B2" }, "is not used by value_type: :percentage; it takes value_type: :custom"],
     [{ plus: "hello world" }, 'error_bars plus: "hello world" names no cells; give a range, such as "Sheet1!A1:A3", or one amount as value:']].each do |bars, message|
      call = ->(s, _w = nil) { s.chart(type: :line, series: [{ values: "A1:A2", error_bars: bars }]) }
      raised = sheet_notes(&call)
      assert_include(raised, message)
      assert_rejected(raised, &call)
    end
  end

  test "the text of a shape is read with its runs and line breaks, and a new text or new paragraphs replace it" do
    bytes = Xlsxrb.write do |w|
      w.sheet("S") do |s|
        s.row([1])
        s.shape(preset: :rect, paragraphs: [{ runs: [{ text: "plain " }, { text: "bold", font: { bold: true } }] }])
        s.shape(preset: :rect, paragraphs: [{ text: "one" }, { text: "two" }])
      end
    end
    drawing = "xl/drawings/drawing1.xml"
    runs, both = Xlsxrb.load(StringIO.new(bytes))[0].shapes
    assert_equal([["plain ", nil], ["bold", true]], runs.paragraphs[0].runs.map { |run| [run.text, run.font&.bold?] })
    assert_equal("plain bold", runs.text)
    assert_equal(zip_entry(bytes, drawing), zip_entry(Xlsxrb.write(without_kept_parts(Xlsxrb.load(StringIO.new(bytes)))), drawing))

    [runs, both].each do |shape|
      changed = shape.with(text: "new")
      assert_equal(["new", ["new"]], [changed.text, changed.paragraphs.map(&:text)])
    end
    changed = both.with(paragraphs: [{ text: "x" }])
    assert_equal(["x", ["x"]], [changed.text, changed.paragraphs.map(&:text)])
    assert_equal(true, both.with(text: "new", font: { bold: true }).font.bold?)
    assert_raise(ArgumentError) { both.with(font: { bold: true }) }

    # A font replaces the ones of the parts, and the rest of the paragraph leaves them.
    changed = runs.with(font: { italic: true })
    assert_equal([nil, "plain bold", true], [changed.to_h[:paragraphs], changed.text, changed.font.italic?])
    changed = runs.with(paragraph_properties: { level: 2 })
    assert_equal([2, [nil, true]], [changed.paragraphs[0].paragraph_properties.level, changed.paragraphs[0].runs.map { |run| run.font&.bold? }])
    ended = runs.with(end_paragraph_font: { bold: true }).paragraphs[0]
    assert_equal([true, 2], [ended.end_paragraph_font.bold?, ended.runs.size])

    broken = rewrite_entry(bytes, drawing) { |xml| xml.sub("<a:t>one</a:t></a:r>", "<a:t>one</a:t></a:r><a:br/><a:r><a:t>more</a:t></a:r>").sub("<a:r><a:t>plain ", "<a:br/><a:r><a:t>plain ") }
    first, second = Xlsxrb.load(StringIO.new(broken))[0].shapes
    assert_equal("\nplain bold", first.text)
    assert_equal("one\nmore\ntwo", second.text)
  end

  test "a size that is given to a drawing that was read takes the place of its end" do
    png = "\x89PNG\r\n\x1A\n".b
    workbook = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.row([1])
        s.shape(preset: :rect, text: "x")
        s.image(png)
        s.chart(:line, series: [{ values: "A1:A1" }])
      end
    end
    sheet = Xlsxrb.load(StringIO.new(Xlsxrb.write(workbook)))[0]
    size = { width_emu: 952_500, height_emu: 476_250 }
    drawings = %i[shapes images charts].to_h { |name| [name, sheet.public_send(name).map { |drawing| drawing.with(**size) }] }
    changed = Xlsxrb.load(StringIO.new(Xlsxrb.write(workbook.with(sheets: [sheet.with(**drawings)]))))[0]
    drawings.each_key do |name|
      drawing = changed.public_send(name)[0]
      assert_equal([nil, nil, 952_500, 476_250], [drawing.to_column, drawing.to_row, drawing.width_emu, drawing.height_emu], name.to_s)
      assert_equal(952_500, drawing.with(height_emu: 1).width_emu)
    end
    image = sheet.images[0]
    assert_equal(9, image.with(**size, to_column: 9, to_row: 9).to_column)
    assert_equal("height_emu: 5 is not written for a drawing that ends at a cell; give width_emu: too", rejection { image.with(height_emu: 5) })
  end

  test "a new grouping of a chart sets the overlap that stacked bars need" do
    workbook = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.row([1, 2])
        [nil, :stacked].each { |grouping| s.chart(:column, grouping: grouping, series: [{ values: "A1:A1" }, { values: "B1:B1" }]) }
        s.chart(:line, series: [{ values: "A1:A1" }])
      end
    end
    columns, stacked, line = Xlsxrb.load(StringIO.new(Xlsxrb.write(workbook)))[0].charts
    assert_equal([nil, 100], [columns.overlap, columns.with(grouping: :stacked).overlap])
    assert_equal(5, columns.with(grouping: :stacked, overlap: 5).overlap)
    assert_equal(20, columns.with(overlap: 20).with(grouping: :stacked).overlap)
    assert_equal([100, nil, 100], [stacked.overlap, stacked.with(grouping: :clustered).overlap, stacked.with(grouping: :percent_stacked).overlap])
    assert_equal(100, stacked.with(title: "T").overlap)
    assert_nil(line.with(grouping: :stacked).overlap)
  end

  test "the link of the text of a shape may start with an equals sign" do
    built_and_streamed("xl/drawings/drawing1.xml") { |s| s.shape(preset: :rect, text: "x", text_link: "=$A$1") }.each do |xml, warnings|
      assert_include(xml, 'textlink="$A$1"')
      assert_equal([], warnings)
    end
    assert_equal("A1", Xlsxrb::Elements::Shape.new(text_link: "=A1").text_link)
  end

  test "the axes of sparklines are written as Excel uses them, and read back" do
    data = [{ formula: "A1:B1", sqref: "C1" }]
    groups = {
      { manual_max: 5, color_axis: "FF0000", right_to_left: true } => 'manualMax="5" maxAxisType="custom" displayXAxis="1" rightToLeft="1"',
      { manual_min: 0, max_axis_type: :group, display_hidden: true } => 'manualMin="0" minAxisType="custom" maxAxisType="group" displayHidden="1"',
      { manual_min: 1, min_axis_type: :individual, color_axis: "FF0000", display_x_axis: false } => 'manualMin="1" minAxisType="individual" displayXAxis="0"'
    }
    groups.each do |options, attributes|
      built_and_streamed("xl/worksheets/sheet1.xml") { |s| s.sparkline_group(sparklines: data, **options) }.each do |xml, warnings|
        assert_equal("<x14:sparklineGroup #{attributes}>", xml[/<x14:sparklineGroup .*?>/])
        assert_equal([], warnings)
      end
      workbook = Xlsxrb.build { |w| w.sheet("S") { |s| s.sparkline_group(sparklines: data, **options) } }
      bytes = Xlsxrb.write(workbook)
      loaded = Xlsxrb.load(StringIO.new(bytes))
      assert_equal(zip_entry(bytes, "xl/worksheets/sheet1.xml"), zip_entry(Xlsxrb.write(loaded), "xl/worksheets/sheet1.xml"))
      asked = ->(group) { [group.min_axis_type, group.max_axis_type, group.display_x_axis?, group.display_hidden?, group.right_to_left?] }
      assert_equal(asked.call(workbook[0].sparkline_groups[0]), asked.call(loaded[0].sparkline_groups[0]))
    end
    bytes = Xlsxrb.write { |w| w.sheet("S") { |s| s.sparkline_group(sparklines: data, manual_max: 5, color_axis: "FF0000") } }
    plain = rewrite_entry(bytes, "xl/worksheets/sheet1.xml") { |xml| xml.sub(' maxAxisType="custom" displayXAxis="1"', "").sub('manualMax="5"', 'manualMax="1.5E3"') }
    group = Xlsxrb.load(StringIO.new(plain))[0].sparkline_groups[0]
    assert_equal([1500.0, nil, false], [group.manual_max, group.max_axis_type, group.display_x_axis?])
  end

  test "an image of a header or a footer keeps its proportions, and takes a size in points" do
    head = "\x89PNG\r\n\x1A\n\x00\x00\x00\rIHDR".b
    png = ->(width, height) { head + [width, height].pack("N2") }
    styles = lambda do |data, **options|
      sizes = ->(sheet) { [sheet.header_footer_images[0].width, sheet.header_footer_images[0].height] }
      build = ->(w) { w.sheet("S") { |s| s.header_footer_image(data, **options) } }
      built = Xlsxrb.build(&build)
      files = [Xlsxrb.write(built), Xlsxrb.write(&build)]
      loaded = files.map { |bytes| Xlsxrb.load(StringIO.new(bytes)) }
      assert_equal([sizes.call(built[0])], loaded.map { |workbook| sizes.call(workbook[0]) }.uniq)
      files << Xlsxrb.write(loaded[0])
      files.map { |bytes| zip_entry(bytes, "xl/drawings/vmlDrawingHF1.vml")[/width:.*?;height:.*?;/] }.uniq
    end
    assert_equal(["width:36pt;height:36pt;"], styles.call(png.call(10, 10)))
    assert_equal(["width:72pt;height:18pt;"], styles.call(png.call(400, 100)))
    assert_equal(["width:100pt;height:25pt;"], styles.call(png.call(400, 100), width: 100))
    assert_equal(["width:42pt;height:10.5pt;"], styles.call(png.call(400, 100), height: 10.5))
    assert_equal(["width:30pt;height:20pt;"], styles.call(png.call(400, 100), width: 30, height: 20))
    [0, -1, Float::NAN, 1i, *("10" unless defined?(RBS::Test))].each { |size| assert_raise(ArgumentError) { styles.call(png.call(1, 1), width: size) } }

    bytes = Xlsxrb.write { |w| w.sheet("S") { |s| s.header_footer_image(png.call(10, 10)) } }
    { "width:1in;height:2.54cm" => [72.0, 72.0], "HEIGHT:9pt;width:96px" => [72.0, nil], "width:0;height:0pt" => [nil, nil], "width : 25.4mm ; height:1pc" => [72.0, 12.0] }.each do |style, size|
      file = rewrite_entry(bytes, "xl/drawings/vmlDrawingHF1.vml") { |xml| xml.sub("width:36pt;height:36pt", style) }
      image = Xlsxrb.load(StringIO.new(file))[0].header_footer_images[0]
      assert_equal(size, [image.width, image.height], style)
    end
  end

  test "the size of an image in pixels is read from the formats that have it at a known place" do
    jpeg = "\xFF\xD8\xFF\xE0\x00\x04AB\xFF\xFF\xC4\x00\x02\xFF\xC2\x00\x0B\x08\x00\x14\x00\x1E\x03".b
    { "GIF89a\x0A\x00\x05\x00" => [10, 5], ["BM", 0, 0, 0, 40, 7, -9].pack("a2L<4l<2") => [7, 9], jpeg => [30, 20], "\x89PNG\r\n\x1A\n" => nil, "GIF89a\x0A" => nil,
      jpeg[0, 12] => nil, "\xFF\xD8\xFF\xE0\x00\x01".b => nil, "GIF89a\x00\x00\x05\x00" => nil, "<svg/>" => nil }.each do |bytes, size|
      size.nil? ? assert_nil(Xlsxrb::DslHelpers.image_pixels(bytes)) : assert_equal(size, Xlsxrb::DslHelpers.image_pixels(bytes))
    end
  end

  test "the error for a value that a cell cannot hold names the cell and stays short" do
    long = Struct.new(:text).new("y" * 500)
    { { a: 1 } => "Hash cell values are not supported", [1] => "Array cell values are not supported", Float::NAN => "Non-finite Float NaN", BigDecimal("Infinity") => "Non-finite BigDecimal Infinity",
      long => "give its text, such as value.to_s, or a number" }.each do |value, message|
      write = ->(**options) { ->(w) { w.sheet("S") { |s| [[1], [1, nil, value]].each { |row| s.row(row, **options) } } } }
      [-> { Xlsxrb.build(&write.call) }, -> { Xlsxrb.write(&write.call) }, -> { Xlsxrb.write(&write.call(cell_styles: { "A" => { bold: true } })) }].each do |call|
        error = assert_raise(ArgumentError) { call.call }
        assert_include(error.message, message)
        assert_match(/ \(cell C2\)\z/, error.message)
        assert_operator(error.message.length, :<, 300)
      end
    end
  end

  test "a workbook is written to the block variable of an Enumerator" do
    rows = 2000.times.map { |i| ["row #{i}"] }
    build = ->(w) { w.sheet("S") { |s| rows.each { |row| s.row(row) } } }
    [->(body) { Xlsxrb.write(body, &build) }, ->(body) { Xlsxrb.write(body, Xlsxrb.build(&build)) }].each do |write|
      size = nil
      parts = Enumerator.new { |body| size = write.call(body) }.to_a
      assert_equal(rows, Xlsxrb.load(StringIO.new(parts.join.b))[0].rows.map(&:values))
      assert_equal(size, parts.sum(&:bytesize))
    end
  end

  test "a file with a long name is written, and an error names the path that was given" do
    workbook = Xlsxrb.build { |w| w.sheet("S") { |s| s.row([1]) } }
    Dir.mktmpdir do |dir|
      path = File.join(dir, "#{"n" * 250}.xlsx")
      size = Xlsxrb.write(path, workbook)
      assert_equal(File.size(path), size)
      assert_equal([File.basename(path)], Dir.children(dir))
      missing = File.join(dir, "none", "a.xlsx")
      [-> { Xlsxrb.write(missing, workbook) }, -> { Xlsxrb.write(missing) { |w| w.sheet("S") } }].each do |write|
        assert_equal("No such file or directory - #{missing}", assert_raise(Errno::ENOENT) { write.call }.message)
      end
    end
  end

  test "defined_name of a workbook takes scope: and finds the names of Excel without their prefix" do
    workbook = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.row([1])
        s.print_area = "A1:B2"
      end
      w.defined_name("Total", "S!A1")
      w.defined_name("Total", "S!B1", scope: "S")
    end
    [workbook, Xlsxrb.load(StringIO.new(Xlsxrb.write(workbook)))].each do |book|
      area = book.defined_name("_xlnm.Print_Area", scope: "S")
      assert_not_nil(area)
      assert_equal([area, area, area], [book.defined_name("Print_Area"), book.defined_name(:Print_Area, scope: "S"), book.defined_name("Print_Area", scope: 0)])
      assert_equal(["S!A1", "S!A1", "S!B1", "S!B1"], [{}, { scope: :workbook }, { scope: :S }, { scope: 0 }].map { |options| book.defined_name("Total", **options).value.delete("$'") })
      assert_nil(book.defined_name("Print_Titles"))
      assert_nil(book.defined_name("Total", scope: "None")&.local_sheet_id)
    end
  end

  test "the scope of a defined name is given by the index of its sheet too" do
    build = lambda do |*names|
      define = lambda do |w|
        names.each { |name, scope| w.defined_name(name, "S!A1", scope: scope) }
        %w[S T].each { |sheet| w.sheet(sheet) { |s| s.defined_name("Own", "A1", scope: 1) if sheet == "S" } }
      end
      [Xlsxrb.build(&define), Xlsxrb.load(StringIO.new(Xlsxrb.write(&define)))]
    end
    build.call(["Total", 1], ["Total", 0], ["Total", nil]).each do |book|
      assert_equal([["Total", 1], ["Total", 0], ["Total", nil], ["Own", 1]].sort_by(&:inspect), book.defined_names.map { |name| [name.name, name.local_sheet_id] }.sort_by(&:inspect))
      again = Xlsxrb.build do |w|
        book.each { |sheet| w.sheet(sheet.name) { |s| s.row([1]) } }
        book.defined_names.each { |name| w.defined_name(name.name, name.value, scope: name.local_sheet_id) }
      end
      assert_equal(book.defined_names, again.defined_names)
    end
    assert_raise(ArgumentError.new('Defined name "Far" references unknown scope sheet 2')) { build.call(["Far", 2]) }
    assert_raise(ArgumentError.new('Duplicate defined name "total" in scope 0')) { build.call(%w[Total S], ["total", 0]) }
    assert_raise(ArgumentError.new('Duplicate defined name "Total" in scope 0')) { build.call(["Total", 0], ["Total", 0]) }
    loose = Xlsxrb.build(strict_excel_mode: false) { |w| w.sheet("S") && ["S", 0].each { |scope| w.defined_name("Total", "S!A1", scope: scope) } }
    assert_equal([0, 0], loose.defined_names.map(&:local_sheet_id))
  end

  test "a block that is given to load or to the sheet of a workbook that was read raises" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    bytes = Xlsxrb.write { |w| w.sheet("S") { |s| s.row([1]) } }
    message = "Xlsxrb.load takes no block: it returns the workbook, and Xlsxrb.read yields the sheets to a block"
    assert_raise(ArgumentError.new(message)) { Xlsxrb.load(StringIO.new(bytes)) { |_| flunk } }
    workbook = Xlsxrb.load(StringIO.new(bytes))
    message = "Elements::Workbook#sheet takes no block: it returns a sheet that was read, and Xlsxrb.build makes one"
    assert_raise(ArgumentError.new(message)) { workbook.sheet("S") { |_| flunk } }
    assert_equal(%w[S S], [workbook.sheet("S"), workbook[0]].map(&:name))
  end

  test "the cells of a shared formula may repeat the text of the first one" do
    build = lambda do |w|
      w.sheet("S") { |s| 3.times { |i| s.row([i + 1, Xlsxrb.shared_formula("=A1*2", shared_index: 0, ref: (i.zero? ? "B1:B3" : nil))]) } }
    end
    [Xlsxrb.write(&build), Xlsxrb.write(Xlsxrb.build(&build))].each do |bytes|
      assert_equal(["A1*2", "A2*2", "A3*2"], Xlsxrb.load(StringIO.new(bytes))[0].rows.map { |row| row.cells[1].formula.expression })
      assert_equal(3, zip_entry(bytes, "xl/worksheets/sheet1.xml").scan('t="shared"').size)
    end
  end

  test "a shared formula goes on in a stream past the size at which the rows are written out" do
    [true, false].each do |text|
      row = ->(y, ref) { [y + 1, Xlsxrb.shared_formula(ref || text ? "A#{y + 1}*2" : nil, shared_index: 0, ref: ref), "x" * 200] }
      bytes = Xlsxrb.write do |w|
        %w[S T].each { |name| w.sheet(name) { |s| 600.times { |y| s.row(row.call(y, y.zero? ? "B1:B600" : nil)) } } }
        w.sheet("U") { |s| assert_raise_message(/no cell before it gives one/) { s.row([1, Xlsxrb.shared_formula(shared_index: 0)]) } }
      end
      [1, 2].each do |number|
        xml = zip_entry(bytes, "xl/worksheets/sheet#{number}.xml")
        assert_operator xml.bytesize, :>, 65_536
        assert_equal(600, xml.scan('t="shared"').size)
      end
      assert_equal(Array.new(600) { |y| "A#{y + 1}*2" }, Xlsxrb.load(StringIO.new(bytes))[1].rows.map { |r| r.cells[1].formula.expression })
    end
  end

  test "the core properties are read from the part that Excel reads when a package names two" do
    bytes = Xlsxrb.write do |w|
      w.core_properties(creator: "right")
      w.sheet("S") { |s| s.row([1]) }
    end
    other = '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/metadata/core-properties" Target="docProps/app.xml"/>'
    named = rewrite_entry(bytes, "_rels/.rels") { |xml| xml.sub("<Relationship ") { "#{other}<Relationship " } }
    assert_equal("right", Xlsxrb.load(StringIO.new(named)).core_properties.creator)
    only = rewrite_entry(bytes, "_rels/.rels") { |xml| xml.sub("package/2006/relationships/metadata/core-properties", "officeDocument/2006/relationships/metadata/core-properties") }
    assert_equal("right", Xlsxrb.load(StringIO.new(only)).core_properties.creator)
  end

  test "a stream raises for unknown criteria of filter_column as a built workbook does" do
    { { type: :color, differential_format_id: 0 } => "unknown filter type: :color (expected one of :filters, :custom, :dynamic, :top10, :color_filter, :icon_filter)", { values: ["1"] } => /unknown keyword: :values/ }.each do |criteria, message|
      rows = ->(s, _w) { [%w[N Q], ["a", 1]].each { |row| s.row(row) } && (s.auto_filter = "A1:B2") }
      raised = rejection { Xlsxrb.build { |w| w.sheet("S") { |s| rows.call(s, w) && s.filter_column(0, criteria) } } }
      assert_match(message, raised)
      assert_rejected(raised, before: rows) { |s, _w| s.filter_column(0, criteria) }
    end
  end

  test "a sheet whose panes change keeps the selections that it has a pane for" do
    selections = [{ pane: :top_right, active_cell: "C1" }, { pane: :bottom_left, active_cell: "A3" }, { pane: :bottom_right, active_cell: "C3" }]
    write = lambda do |w|
      w.sheet("S") do |s|
        s.freeze_pane(row: 1, column: 1)
        s.selection = selections
        s.row([1])
      end
    end
    bytes = nil
    assert_equal("", capture_warnings { bytes = Xlsxrb.write(&write) })
    workbook = Xlsxrb.load(StringIO.new(bytes))
    assert_equal([], workbook.errors)
    shown = ->(sheet) { zip_entry(Xlsxrb.write(workbook.with(sheets: [sheet])), "xl/worksheets/sheet1.xml").scan(/<selection [^>]*>/) }
    sheet = workbook[0]
    assert_equal(3, shown.call(sheet).size)
    assert_equal(['<selection activeCell="C3" sqref="C3"/>'], shown.call(sheet.with(freeze_pane: nil)))
    assert_equal(['<selection pane="bottomLeft" activeCell="A3" sqref="A3"/>'], shown.call(sheet.with(freeze_pane: { row: 1, column: 0 })))
    assert_equal(3, shown.call(sheet.with(freeze_pane: nil, split_pane: { x_split: 100, y_split: 100 })).size)
    given = sheet.with(freeze_pane: nil, selections: [{ pane: :bottom_left, active_cell: "A3" }])
    message = "The selection of the pane bottomLeft is in none of the panes of the sheet"
    assert_include(workbook.with(sheets: [given]).errors.map(&:message).join, message)

    %i[build write].each do |way|
      refused = rejection { Xlsxrb.public_send(way) { |w| w.sheet("S") { |s| s.selection("A3", pane: :bottom_left) || s.row([1]) } } }
      assert_equal("#{message}. Excel does not open a file with it", refused, way.to_s)
    end
  end

  test "a table with an alternative text is read as it is" do
    bytes = Xlsxrb.write { |w| w.sheet("S") { |s| s.row(%w[a b]) || s.row([1, 2]) || s.table("A1:B2", name: "T", columns: %w[a b]) } }
    extension = '<extLst><ext uri="{504A1905-F514-4f6f-8877-14C23A59335A}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:table altText="Alt"/></ext></extLst></table>'
    file = rewrite_entry(bytes, "xl/tables/table1.xml") { |xml| xml.sub("</table>", extension) }
    table = Xlsxrb.load(StringIO.new(bytes))[0].tables[0]
    assert_equal(table, Xlsxrb.load(StringIO.new(file))[0].tables[0])
    Xlsxrb.read(StringIO.new(file)) { |sheet| assert_equal([table], sheet.tables) }
  end

  test "the custom views of a sheet do not change its own settings" do
    bytes = Xlsxrb.write do |w|
      w.sheet("S") do |s|
        s.row([1, 2])
        s.page_setup(orientation: :portrait)
      end
    end
    view = '<customSheetViews><customSheetView guid="{00000000-0000-0000-0000-000000000001}" scale="50"><rowBreaks count="1" manualBreakCount="1"><brk id="3" max="16383" man="1"/></rowBreaks>' \
           '<printOptions gridLines="1"/><pageSetup scale="50"/><headerFooter><oddHeader>view</oddHeader></headerFooter>' \
           '<autoFilter ref="A1:B2"><filterColumn colId="0"><filters><filter val="1"/></filters></filterColumn></autoFilter></customSheetView></customSheetViews>'
    file = rewrite_entry(bytes, "xl/worksheets/sheet1.xml") { |xml| xml.sub("</sheetData>", "</sheetData>#{view}") }
    asked = ->(sheet) { [sheet.auto_filter, sheet.filter_columns, sheet.row_breaks, sheet.header_footer, sheet.print_options, sheet.page_setup] }
    expected = asked.call(Xlsxrb.load(StringIO.new(bytes))[0])
    assert_equal(expected, asked.call(Xlsxrb.load(StringIO.new(file))[0]))
    Xlsxrb.read(StringIO.new(file)) { |sheet| assert_equal(expected, asked.call(sheet)) }
    written = [bytes, file].map { |given| zip_entry(Xlsxrb.write(Xlsxrb.load(StringIO.new(given))), "xl/worksheets/sheet1.xml") }
    assert_equal(*written)
  end

  test "a print area of whole columns or rows, or of a formula, is read, renamed, and given" do
    area = ->(book) { book.defined_name("Print_Area")&.value }
    { "$A:$C" => ["A:C", "$A:$C"], "$2:$10" => ["2:10", "$2:$10"], "$A$1:$B$2,S!$D:$D" => ["A1:B2,D:D", "$A$1:$B$2,'R'!$D:$D"] }.each do |value, (text, renamed)|
      bytes = Xlsxrb.write do |w|
        w.sheet("S") { |s| s.row([1]) }
        w.defined_name("_xlnm.Print_Area", "S!#{value}", scope: "S")
      end
      workbook = Xlsxrb.load(StringIO.new(bytes))
      assert_equal([text, []], [workbook[0].print_area, workbook.errors.map(&:message)])
      Xlsxrb.read(StringIO.new(bytes)) { |sheet| assert_equal(text, sheet.print_area) }
      assert_equal("'R'!#{renamed}", area.call(workbook.with(sheets: [workbook[0].with(name: "R")])))
      given = [Xlsxrb.build { |w| w.sheet("R") { |s| s.print_area = text } }, Xlsxrb.load(StringIO.new(Xlsxrb.write { |w| w.sheet("R") { |s| s.print_area = text } }))]
      assert_equal(["'R'!#{renamed}"] * 2, given.map(&area))
    end
    formula = "OFFSET(S!$A$1,0,0,COUNTA(S!$A:$A),3)"
    bytes = Xlsxrb.write do |w|
      w.sheet("S") { |s| s.row([1]) }
      w.defined_name("_xlnm.Print_Area", formula, scope: "S")
    end
    workbook = Xlsxrb.load(StringIO.new(bytes))
    assert_equal([formula, []], [workbook[0].print_area, workbook.errors.map(&:message)])
    assert_equal(formula, area.call(workbook.with(sheets: [workbook[0].with(name: "R")])))
    %w[A:XFE 0:5 1:1048577 A:1].each { |text| assert_raise(ArgumentError, text) { Xlsxrb.build { |w| w.sheet("R") { |s| s.print_area = text } } } }
  end

  test "a password that a loaded sheet or workbook is given is hashed" do
    workbook = Xlsxrb.load(StringIO.new(Xlsxrb.write { |w| w.sheet("S") { |s| s.row([1]) } }))
    ranges = [{ name: "R", sqref: "A1", password: "secret" }]
    sheet = workbook[0].with(sheet_protection: { password: "secret", "allow_sort" => true }, protected_ranges: ranges)
    changed = workbook.with(sheets: [sheet], workbook_protection: { password: "secret", lock_structure: true })
    assert_equal([], changed.errors)
    bytes = Xlsxrb.write(changed)
    loaded = Xlsxrb.load(StringIO.new(bytes))
    [loaded[0].sheet_protection, loaded[0].protected_ranges[0], loaded.workbook_protection].each do |protection|
      assert_equal(["SHA-512", nil], [protection.algorithm_name, protection.legacy_password_hash])
    end
    assert_equal([true, true], [loaded[0].sheet_protection.sheet?, loaded[0].sheet_protection.allow_sort?])
    assert_equal([true, false], [loaded.workbook_protection.lock_structure?, bytes.include?("secret")])
    assert_equal("83AF", workbook[0].with(sheet_protection: { sheet: true, legacy_password_hash: "83AF" }).sheet_protection.legacy_password_hash)
    return if defined?(RBS::Test)

    error = assert_raise(ArgumentError) { Xlsxrb::Elements::SheetProtection.new(password: "secret") }
    assert_include(error.message, "give the password in a Hash to with or to a builder, which hash it")
  end

  test "errors tells of panes that are no numbers and of texts with bytes that are no characters" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    workbook = Xlsxrb.load(StringIO.new(Xlsxrb.write { |w| w.sheet("S") { |s| s.row(["a"]) } }))
    sheet = workbook[0]
    row = sheet.rows[0]
    {
      loaded_with(sheet, freeze_pane: { row: 0, column: "B" }) => 'freeze_pane column must be a number of 0 or more (got "B")',
      sheet.with(freeze_pane: { row: -1, column: 1 }) => "freeze_pane row must be a number of 0 or more (got -1)",
      loaded_with(sheet, split_pane: { x_split: "1" }) => 'split_pane x_split must be a number of 0 or more (got "1")',
      sheet.with(name: "caf\xE9") => "worksheet name has bytes that are no characters in UTF-8",
      sheet.with(rows: [row.with(cells: [row.cells[0].with(value: "caf\xE9")])]) => "cell text has bytes that are no characters in UTF-8"
    }.each do |changed, message|
      assert_include(workbook.with(sheets: [changed]).errors.map(&:message).join("\n"), message)
    end
    assert_equal([], workbook.with(sheets: [sheet.with(freeze_pane: { row: 1, column: 0 }, name: "é".encode("ISO-8859-1"))]).errors)
  end

  test "a page setup that is assigned scales the sheet to the pages it gives" do
    fits = lambda do |setup, **options|
      define = ->(w) { w.sheet("S") { |s| (options.each { |name, value| s.public_send(:"#{name}=", value) } && (s.page_setup = setup)) || s.row([1]) } }
      [-> { Xlsxrb.write(Xlsxrb.build(&define)) }, -> { Xlsxrb.write(&define) }].map do |write|
        bytes = nil
        assert_equal("", capture_warnings { bytes = write.call })
        zip_entry(bytes, "xl/worksheets/sheet1.xml").include?('fitToPage="1"')
      end
    end
    { { fit_to_width: 1, fit_to_height: 0 } => true, Xlsxrb::Elements::PageSetup.new(fit_to_height: 2) => true, { scale: 50 } => false, nil => false }.each do |setup, expected|
      assert_equal([expected] * 2, fits.call(setup))
    end
    assert_equal([false] * 2, fits.call({ fit_to_width: 1 }, fit_to_page: false))
    late = ->(w) { w.sheet("S") { |s| s.row([1]) || (s.page_setup = { fit_to_width: 1 }) } }
    assert_equal("fit_to_width: and fit_to_height: of page_setup= after the first row of a sheet have no effect; give them before it", rejection { Xlsxrb.write(&late) })
    assert_nil(rejection { Xlsxrb.build(&late) })
  end

  test "a password of a workbook locks its structure unless another lock is given" do
    { {} => [true, false], { lock_windows: true } => [false, true], { lock_structure: false } => [false, false] }.each do |locks, expected|
      define = lambda do |w|
        w.workbook_protection(password: "secret", **locks)
        w.sheet("S") { |s| s.row([1]) }
      end
      [Xlsxrb.build(&define), Xlsxrb.load(StringIO.new(Xlsxrb.write(&define)))].each do |workbook|
        protection = workbook.workbook_protection
        assert_equal(expected, [protection.lock_structure?, protection.lock_windows?], locks.inspect)
      end
    end
  end

  test "a formula whose result is a date shows it, with and without a style" do
    date = Date.new(2026, 1, 2)
    time = Time.utc(2026, 1, 2, 3, 4, 5)
    shown = ["2026-01-02", "2026-01-02 03:04:05"]
    {
      {} => [shown, "0"], { cell_styles: [{ bold: true }] * 2 } => [shown, "0"], { row_style: { italic: true } } => [shown, "0"],
      { cell_styles: [{ number_format: "yyyy" }] * 2 } => [%w[2026 2026], "0"]
    }.each do |options, (texts, number)|
      define = lambda do |w|
        w.sheet("S") do |s|
          s.row([Xlsxrb.formula("TODAY()", cached_value: date), Xlsxrb.formula("NOW()", cached_value: time)], **options)
          s.row([Xlsxrb.formula("1-1", cached_value: 0)])
        end
      end
      [Xlsxrb.build(&define), Xlsxrb.load(StringIO.new(Xlsxrb.write(&define)))].each do |workbook|
        assert_equal([texts, [number]], workbook[0].rows.map(&:formatted_values), options.inspect)
      end
    end
  end

  test "a date in a cell with a named style keeps the name of the style" do
    define = lambda do |w|
      w.cell_style("Input", builtin_id: 20, bold: true)
      w.style("plain", italic: true)
      w.sheet("S") do |s|
        s.column(3, column_style: "Input")
        s.row([1, Date.new(2026, 1, 2), Time.utc(2026, 1, 2)], cell_styles: ["Input"] * 3)
        s.row([Date.new(2026, 1, 2)], row_style: "Input")
        s.row([nil, nil, nil, Date.new(2026, 1, 2)])
        s.row([Date.new(2026, 1, 2)], cell_styles: ["plain"])
      end
    end
    [Xlsxrb.build(&define), Xlsxrb.load(StringIO.new(Xlsxrb.write(&define)))].each do |workbook|
      ids = workbook[0].rows.map { |row| row.cells.map { |cell| workbook.styles.cell_formats[cell.style_index].cell_style_format_id.to_i } }
      assert_equal([[1, 1, 1], [1], [1], [0]], ids)
    end
  end

  test "a workbook has one named style of a name, whatever its case" do
    define = lambda do |w|
      w.cell_style("Normal", font_size: 20)
      w.cell_style("Foo", bold: true)
      w.cell_style("Bar", italic: true)
      w.sheet("S") { |s| s.row([1, 2, 3], cell_styles: %w[Normal Foo Bar]) }
    end
    [Xlsxrb.write(Xlsxrb.build(&define)), Xlsxrb.write(&define)].each do |bytes|
      styles = zip_entry(bytes, "xl/styles.xml")
      assert_equal(['name="Normal" xfId="0" builtinId="0"', 'name="Foo" xfId="1"', 'name="Bar" xfId="2"'], styles.scan(%r{<cellStyle ([^>]*?)/?>}).flatten)
      workbook = Xlsxrb.load(StringIO.new(bytes))
      fonts = workbook[0].rows[0].cells.map { |cell| workbook.styles.fonts[workbook.styles.cell_formats[cell.style_index].font_id] }
      assert_equal([[20, false, false], [11, true, false], [11, false, true]], fonts.map { |font| [font.size, font.bold?, font.italic?] })
    end
    message = ->(name, held) { "The cell_style #{name.inspect} has the name of #{held.inspect}, as Excel ignores the case of a name; give it a name of its own" }
    named = ->(_s, w) { w.cell_style("Foo", bold: true) }
    assert_rejected(message.call("foo", "Foo"), before: named) { |_s, w| w.cell_style("foo", italic: true) }
    assert_equal([], workbook_notes { |w| %w[Foo normal].each { |name| w.cell_style(name, bold: true) } })
  end

  test "rows: without columns: means whole rows, as columns: without rows: means whole columns" do
    define = lambda do |w, places|
      w.sheet("S") do |s|
        s.row([1])
        s.conditional_format(**places, type: :duplicate_values, bold: true)
        s.data_validation(**places, type: :whole, operator: :equal, formula1: "1")
        s.defined_name("M", **places.except(:except_rows))
      end
      w.defined_name("N", sheet: "S", **places.except(:except_rows))
    end
    {
      { rows: 1..3 } => ["A2:XFD4", "$2:$4"],
      { rows: 1 } => ["A2:XFD2", "$2:$2"],
      { rows: 1..3, except_rows: 2 } => ["A2:XFD2 A4:XFD4", "$2:$4"],
      { rows: 1..3, columns: 0 } => ["A2:A4", "$A$2:$A$4"],
      { columns: 1 } => ["B1:B1048576", "$B:$B"]
    }.each do |places, (sqref, reference)|
      ways = { build: -> { Xlsxrb.write(Xlsxrb.build { |w| define.call(w, places) }) }, write: -> { Xlsxrb.write { |w| define.call(w, places) } } }
      ways.each do |way, call|
        bytes = nil
        warnings = capture_warnings { bytes = call.call }
        # Under RBS runtime checks the caller the library asks about is their wrapper.
        assert_equal("", warnings, way.to_s) unless defined?(RBS::Test)
        workbook = Xlsxrb.load(StringIO.new(bytes))
        assert_equal([sqref, sqref, "'S'!#{reference}", "'S'!#{reference}"],
                     [workbook[0].conditional_formats[0].sqref, workbook[0].data_validations[0].sqref, workbook.defined_name("M").value, workbook.defined_name("N").value], places.inspect)
      end
    end
  end

  test "a text given to row raises" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    ["ab", :ab].each { |text| assert_rejected("row expects an Array or a Hash of cell values, got #{text.inspect}") { |s, _w| s.row(text) } }
  end

  test "defined_name of a workbook finds a name whatever its case, as Excel does" do
    workbook = Xlsxrb.build do |w|
      w.sheet("S") { |s| s.print_area = "A1:B2" }
      w.defined_name("Tax_Rate", "S!$A$1")
    end
    assert_equal(["Tax_Rate", "_xlnm.Print_Area", nil], ["tax_rate", :print_area, "tax"].map { |name| workbook.defined_name(name)&.name })
  end

  test "a table whose columns have extensions is read with all of them" do
    bytes = Xlsxrb.write { |w| w.sheet("S") { |s| s.row(%w[a b]) || s.row([1, 2]) || s.table("A1:B2", name: "T", columns: %w[a b], style_info: "TableStyleMedium2") } }
    file = rewrite_entry(bytes, "xl/tables/table1.xml") { |xml| xml.sub(%r{(<tableColumn id="1"[^>]*?)/?>(</tableColumn>)?}, '\\1><extLst><ext uri="x"/></extLst></tableColumn>') }
    assert_include(zip_entry(file, "xl/tables/table1.xml"), "<extLst>")
    assert_equal(Xlsxrb.load(StringIO.new(bytes))[0].tables, Xlsxrb.load(StringIO.new(file))[0].tables)
  end

  test "a number format is one of a date only for letters that show a date" do
    {
      "_-* #,##0.00 _D_M_-" => :number, "#,##0\\ _P_t_s" => :number, "0_s" => :number, "0*d" => :number, "0.00E+00" => :number, "0.0e-0" => :number, '0"d"' => :number,
      "General_y" => :number, "_(@_)" => :text, "aaa" => :date, "aaaa" => :date, "gge" => :date, "e" => :date, "A/P" => :time, "h AM/PM" => :time, "am/pm" => :time,
      "yyyy_-mm" => :date, "[$-411]ggge\"年\"m\"月\"" => :date, "yyyy h" => :datetime
    }.each { |code, type| assert_equal(type, Xlsxrb::NumberFormatter.format_type(code), code) }
    row = Xlsxrb.build { |w| w.sheet("S") { |s| s.row([1234.5, Date.new(2026, 1, 2)], cell_styles: [{ number_format: "_-* #,##0.00 _D_M_-" }, { number_format: "aaa" }]) } }[0].rows[0]
    assert_equal([1234.5, Date.new(2026, 1, 2)], row.cells.map(&:typed_value))
  end

  test "a threaded comment that was read is made again with the time it has" do
    time = Time.utc(2026, 1, 2, 3, 4, Rational(5678, 1000))
    [->(&block) { Xlsxrb.write(Xlsxrb.build(&block)) }, ->(&block) { Xlsxrb.write(&block) }].each do |write|
      read = [time, nil].reduce(nil) do |comment, given|
        bytes = write.call { |w| w.sheet("S") { |s| s.threaded_comment("A1", "x", created: given || comment.to_h.fetch(:created)) } }
        Xlsxrb.load(StringIO.new(bytes)).sheet("S").threaded_comments.first.tap { |loaded| assert_equal(time, loaded.created) }
      end
      assert_equal("x", read.text)
    end
  end

  test "characters that XML cannot hold raise, except in cells" do
    message = ->(text, character) { "The text #{text} has #{character}, which XML cannot hold; leave it out" }
    assert_rejected(message.call('"a\\u0001b"', "U+0001")) { |_s, w| w.core_properties(title: "a\u0001b") }
    assert_rejected(message.call('"http://e/x\\uFFFEy"', "U+FFFE")) { |s, _w| s.hyperlink("A1", "http://e/x\uFFFEy") }
    text = "a\u0001b"
    series = { values: "S!$A$1:$A$2" }
    charts = [
      { title: text }, { name: text }, { description: text }, { category_axis: { title: text } }, { value_axis: { number_format: text } },
      { title: { text: "T", font: { name: text } } }, { series: [{ **series, name: text }] }, { series: [{ **series, data_labels: { labels: [{ index: 0, text: text }] } }] }
    ]
    charts.each { |options| assert_rejected(message.call('"a\\u0001b"', "U+0001")) { |s, _w| s.chart(:bar, series: [series], **options) } }
    pivot = { row_fields: [0], data_fields: [1], field_names: %w[a b] }
    style = Xlsxrb::Elements::PivotTableStyleInfo.new(name: text)
    [{ name: text }, { field_names: [text, "b"] }, { items: { 0 => [text] } }, { data_fields: [{ field: 1, name: text }] }, { style_info: { name: text } }, { style_info: text }, { style_info: style }].each do |options|
      assert_rejected(message.call('"a\\u0001b"', "U+0001")) { |s, _w| s.pivot_table("S!A1:B2", **pivot, **options) }
    end
    [text, { name: text }, { name: "a", calculated_column_formula: text }, { name: "a", data_cell_style: text }].each do |column|
      assert_rejected(message.call('"a\\u0001b"', "U+0001")) { |s, _w| s.table("A1:B2", columns: [column, "b"]) }
    end
    [[text], { type: :custom, operator: :equal, value: text }].each do |criteria|
      assert_rejected(message.call('"a\\u0001b"', "U+0001"), before: ->(s, _w) { s.auto_filter = "A1:A2" }) { |s, _w| s.filter_column(0, criteria) }
    end
    assert_rejected(message.call('"a\\u0001b"', "U+0001")) { |s, _w| s.sheet_properties(code_name: text) }
    define = ->(w) { w.sheet("S") { |s| s.row(["c\u0001d"]) } }
    [Xlsxrb.write(Xlsxrb.build(&define)), Xlsxrb.write(&define)].each { |bytes| assert_equal("c\u0001d", Xlsxrb.load(StringIO.new(bytes))[0]["A1"].value) }
  end

  test "a rich text that is longer than a cell of Excel takes raises and is reported" do
    text = ->(size) { Xlsxrb.rich_text("a" * 10, { text: "b" * (size - 10), font: { bold: true } }) }
    message = "The rich text of the cell B1 has 32768 characters, more than 32767"
    [nil, { bold: true }].each do |style|
      assert_refused_by_excel(message.sub("B1", "B2"), before: ->(s, _w) { s.row([1], row_style: style) }) { |s, _w| s.row([1, text.call(32_768)], row_style: style) }
      %i[build write].each { |way| assert_nil(rejection { Xlsxrb.public_send(way) { |w| w.sheet("S") { |s| s.row([1, text.call(32_767)], row_style: style) } } }, way.to_s) }
    end
    workbook = Xlsxrb.build(strict_excel_mode: false) { |w| w.sheet("S") { |s| s.row([1, text.call(32_768)]) } }
    assert_include(workbook.errors.map(&:message).join, message)
  end

  test "an error about a text or a date names its cell, and one about a cell says what to give" do
    cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 1)
    { cell => "An Elements::Cell is no value of a cell; give its value, as cell.value or row.values", "a" * 32_768 => "Cell text length 32768", "caf\xE9" => 'Cell text "caf\xE9"', Date.new(1800, 1, 1) => "Date is before", Time.utc(10_001, 1, 1) => "Date exceeds" }.each do |value, message|
      [{}, { row_style: { bold: true } }].each do |options|
        %i[build write].each do |entry|
          error = assert_raise(ArgumentError) { Xlsxrb.public_send(entry) { |w| w.sheet("S") { |s| s.row([1]) || s.row([1, 2, value, 3], **options) } } }
          assert_match(/\A#{Regexp.escape(message)}.* \(cell C2\)\z/, error.message, entry.to_s)
        end
      end
    end
  end

  test "a formula with a text that looks like an escaped character is read back as it is" do
    text = 'LEN("_x0041_")&"_x"'
    define = lambda do |w|
      w.sheet("S") do |s|
        s.row([Xlsxrb.formula(text)])
        s.row([Xlsxrb.formula(text)], row_style: { bold: true })
      end
    end
    [Xlsxrb.write(Xlsxrb.build(&define)), Xlsxrb.write(&define)].each do |bytes|
      assert_include(zip_entry(bytes, "xl/worksheets/sheet1.xml"), "LEN(&quot;_x005F_x0041_&quot;)&amp;&quot;_x&quot;")
      assert_equal([text, text], Xlsxrb.load(StringIO.new(bytes))[0].rows.map { |row| row.cells[0].formula.expression })
    end
  end

  test "an app_version that Excel does not open a file with raises" do
    %w[foo 16].each do |version|
      problem = "The app_version #{version.inspect} is no version such as \"16.0300\""
      assert_refused_by_excel(problem) { |_s, w| w.app_properties(app_version: version) }
      assert_refused_by_excel(problem) { |_s, w| w.app_properties = { app_version: version } }
    end
    %i[build write].each { |way| assert_nil(rejection { Xlsxrb.public_send(way) { |w| (w.app_properties = { app_version: "16.0300" }) && w.sheet("S") } }) }
  end

  test "a number of links that Excel does not open a file with raises and is reported" do
    omit "Makes the same call 131,062 times, which takes minutes under RBS runtime checks" if defined?(RBS::Test)
    %i[build write].each do |way|
      held = nil
      message = rejection { Xlsxrb.public_send(way) { |w| w.sheet("S") { |s| (1..65_531).each { |row| s.hyperlink("A#{held = row}", location: "S!A1") } } } }
      assert_equal(["A sheet with 65531 hyperlinks has more than 65530. Excel does not open a file with it", 65_531], [message, held], way.to_s)
    end
    sheet = Xlsxrb::Elements::Worksheet.new(name: "S", hyperlinks: (1..65_531).map { |row| { ref: "A#{row}", location: "S!A1" } })
    assert_include(Xlsxrb.build { |w| w.sheet("S") }.with(sheets: [sheet]).errors.map(&:message).join, "A sheet with 65531 hyperlinks")
  end

  test "a font of a rich text with a value of another type raises" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    { size: "abc", bold: "no", family: "x" }.each do |name, value|
      [["a", { name => value }], { text: "a", font: { name => value } }].each do |run|
        assert_match(/\Arich_text #{name}: takes .*, got #{value.inspect}\z/, rejection { Xlsxrb.rich_text(run) })
      end
    end
    assert_nil(rejection { Xlsxrb.rich_text(["a", { size: 11.5, bold: true, color: "FF0000", underline: :double, superscript: true }]) })
  end

  test "a String that is filled again after it is given does not change what is written" do
    define = lambda do |w|
      text = +"first"
      again = -> { text.replace("other") && text.replace("first") }
      w.core_properties(title: text)
      w.custom_property(text, 1)
      name = +"ok"
      w.sheet(name) do |s|
        name.replace("a/b")
        s.row([1])
        s.hyperlink("A1", text, tooltip: text, display: text)
        s.header_footer(odd_header: text)
        again.call
        text.replace("second")
      end
    end
    [Xlsxrb.write(Xlsxrb.build(&define)), Xlsxrb.write(&define)].each do |bytes|
      workbook = Xlsxrb.load(StringIO.new(bytes))
      link = workbook["ok"].hyperlink("A1")
      assert_equal(["first"] * 6, [workbook.core_properties.title, workbook.custom_properties.keys[0], link.url, link.tooltip, link.display, workbook[0].header_footer.odd_header])
    end
  end

  test "texts of other encodings are held in UTF-8 where they are given" do
    sjis = "日本".encode("Shift_JIS")
    rich = Xlsxrb.rich_text(["合計", { bold: true }], [sjis, {}])
    assert_equal("合計日本", rich.to_s)
    workbook = Xlsxrb.build do |w|
      w.core_properties(title: sjis)
      w.sheet("S") { |s| s.row([rich]) }
    end
    assert_equal("日本", workbook.core_properties.title)
    assert_equal(workbook.core_properties.title, Xlsxrb.load(StringIO.new(Xlsxrb.write(workbook))).core_properties.title)
  end

  test "a custom property that is a BigDecimal or a Rational is written as a number" do
    define = lambda do |w|
      w.custom_property("price", BigDecimal("1234.5"))
      w.custom_property("half", 3r / 2)
      w.sheet("S")
    end
    [Xlsxrb.build(&define), Xlsxrb.load(StringIO.new(Xlsxrb.write(&define)))].each do |workbook|
      assert_equal([[:float, 1234.5], [:float, 1.5]], workbook.custom_properties.values.map { |property| [property.type, property.value] })
    end
  end

  test "the built-in formats of currencies and accounts are known by their numbers" do
    { 5 => "$1,235", 7 => "$1,234.50", 41 => "1,235", 42 => "$1,235", 43 => "1,234.50", 44 => "$1,234.50" }.each do |number, text|
      assert_equal(text, Xlsxrb.format_value(1234.5, number).delete(" "), number.to_s)
      cell = Xlsxrb.build { |w| w.sheet("S") { |s| s.row([1234.5], row_style: { number_format: number }) } }[0]["A1"]
      assert_equal([text, false], [cell.formatted_value.delete(" "), cell.date_format?])
    end
    assert_equal(["($1,234.50)", "(1,234.50)"], [8, 43].map { |number| Xlsxrb.format_value(-1234.5, number).delete(" ") })
    assert_equal([], sheet_notes { |s| s.style(:x, number_format: 59) })
    [23, 164, 200].each do |number|
      assert_rejected("number_format #{number} is not the number of a built-in format, and Excel shows the General format for it") { |_s, w| w.style(:x, number_format: number) }
    end
  end

  test "a text that is to be above and below the line raises" do
    message = "superscript: and subscript: are given together, and a text has one of them"
    both = { superscript: true, subscript: true }
    [both, { font: both }].each { |options| assert_rejected(message) { |_s, w| w.style(:x, **options) } }
    assert_equal(message, rejection { Xlsxrb.rich_text(["a", both]) })
    assert_nil(rejection { Xlsxrb.rich_text(["a", { superscript: true, subscript: false }]) })
  end

  test "defined_name of a workbook gives no name of another scope than the one asked for" do
    workbook = Xlsxrb.build do |w|
      %w[A B].each { |name| w.sheet(name) }
      w.defined_name("Loc", "B!$A$1")
      w.defined_name("Loc", "A!$A$1", scope: "A")
      w.defined_name("Own", "A!$B$1", scope: "A")
    end
    found = ->(name, **options) { workbook.defined_name(name, **options)&.value }
    warnings = capture_warnings do
      assert_equal(["A!$A$1", "A!$A$1", "A!$A$1", nil, nil, nil], ["A", "a", 0, "B", "Zed", 9].map { |scope| found.call("Loc", scope: scope) })
      assert_equal(["B!$A$1", nil, "B!$A$1", "A!$A$1"], [found.call("Loc", scope: :workbook), found.call("Own", scope: :workbook), found.call("Loc"), found.call("Loc", scope: "a")])
    end
    assert_equal("", warnings)
    assert_raise(ArgumentError.new("unknown keyword: :sheet")) { found.call("Loc", sheet: "A") } unless defined?(RBS::Test)
  end

  test "errors tells of filter columns that are not written or filter nothing" do
    bytes = Xlsxrb.write do |w|
      w.sheet("S") do |s|
        s.auto_filter = "A1:B2"
        s.filter_column(1, ["x"])
        s.row(%w[a b])
      end
    end
    workbook = Xlsxrb.load(StringIO.new(bytes))
    errors = ->(**changes) { workbook.with(sheets: [workbook[0].with(**changes)]).errors.map(&:message) }
    assert_equal([[], []], [errors.call, errors.call(auto_filter: nil, filter_columns: {})])
    assert_equal(["filter_columns are given without an auto_filter, and are not written"], errors.call(auto_filter: nil))
    assert_equal(["filter_columns 1 is beside the auto_filter B1:B3, and filters nothing"], errors.call(auto_filter: "B1:B3"))
  end

  test "cells of the same value are equal however a file spells it" do
    bytes = Xlsxrb.write { |w| w.sheet("S") { |s| s.row([0.001]) } }
    file = rewrite_entry(bytes, "xl/worksheets/sheet1.xml") { |xml| xml.sub("<v>0.001</v>", "<v>1E-3</v>") }
    cells = [bytes, file].map { |given| Xlsxrb.load(StringIO.new(given))[0]["A1"] }
    assert_equal(["0.001", "1E-3"], cells.map(&:raw_value))
    assert_equal(1, cells.uniq.size)
    assert_equal(*cells)
    assert_equal(cells[0], cells[0].with(value: 5).with(value: 0.001))
    assert_not_equal(cells[0], cells[0].with(value: 5))
  end

  test "the link of a range is found for each cell in it" do
    links = { "B2:C3" => "http://e/1", "C3:D9" => "http://e/2", "A1" => "http://e/3", "bad:range" => "http://e/4" }
    sheet = Xlsxrb::Elements::Worksheet.new(name: "S", hyperlinks: links)
    found = %w[A1 B2 C3 D3 D9 E9 A2].map { |ref| sheet.hyperlink(ref)&.url }
    assert_equal(["http://e/3", "http://e/1", "http://e/1", "http://e/2", "http://e/2", nil, nil], found)
  end

  test "two hyperlinks of a file with the same reference both stay" do
    book = Xlsxrb.build { |w| w.sheet("S") { |s| s.row(["a"]) } }
    links = [{ ref: "a1", url: "https://example.com/1" }, { ref: "$A$1", url: "https://example.com/2", tooltip: "t" }, { ref: "B2:C3", location: "S!A1" }]
    sheet = book[0].with(hyperlinks: links)
    assert_equal([%w[A1 A1 B2:C3], %w[A1 B2:C3]], [sheet.hyperlinks.map(&:ref), sheet.hyperlinks_by_ref.keys])
    file = Xlsxrb.write(book.with(sheets: [sheet]))
    loaded = Xlsxrb.load(StringIO.new(file))[0]
    read = nil
    Xlsxrb.read(StringIO.new(file)) { |s| read = [s.hyperlinks, s.hyperlinks_by_ref, s.hyperlink("A1"), s.hyperlink("B3")] }
    [sheet, loaded].each { |held| assert_equal(read, [held.hyperlinks, held.hyperlinks_by_ref, held.hyperlink("A1"), held.hyperlink("B3")]) }
    assert_equal([sheet.hyperlinks, sheet.hyperlinks[1], sheet.hyperlinks[1], sheet.hyperlinks[2]], [read[0], read[1]["A1"], *read[2..]])
    assert_equal(sheet.hyperlinks[1], loaded["A1"].hyperlink)
  end

  test "a hyperlink holds its reference as one of its attributes" do
    link = Xlsxrb.hyperlink("https://example.com", tooltip: "t")
    held = Xlsxrb.build { |w| w.sheet("S") { |s| %w[A1 A2].each { |ref| s.hyperlink(ref, link) } } }[0].hyperlinks
    assert_equal([{ url: "https://example.com", tooltip: "t", ref: "A1" }, false, true], [held[0].to_h, held[0] == held[1], held[0] == held[1].with(ref: "A1")])
    assert_equal([link, link], held.map { |one| one.with(ref: nil) })
    assert_equal(held, held.map { |one| Xlsxrb::Elements::Hyperlink.new(**one.to_h) })
    held => [{ ref: "A1", url: }, *]
    assert_equal("https://example.com", url)
    assert_equal([true, false], [{ ref: "A1" }, { location: "S!A1" }].map { |parts| Xlsxrb::Elements::Hyperlink.new(**parts).empty? })
  end

  test "a comment that a sheet is given is on the cell whatever the case of the reference" do
    workbook = Xlsxrb.build { |w| w.sheet("S") { |s| s.row([1, 2]) } }
    sheet = workbook[0].with(comments: [{ ref: "a2", text: "x" }, { ref: "$B$1", text: "y" }])
    assert_equal([%w[A2 B1], "y"], [sheet.comments.map(&:ref), sheet["B1"].comment.text])
    assert_equal(%w[A2 B1], Xlsxrb.load(StringIO.new(Xlsxrb.write(workbook.with(sheets: [sheet]))))[0].comments.map(&:ref).sort)
  end

  test "a sheet without a name gets the next one that is free" do
    define = lambda do |w|
      w.sheet("sheet2")
      w.sheet
      w.sheet
    end
    [Xlsxrb.build(&define), Xlsxrb.load(StringIO.new(Xlsxrb.write(&define)))].each { |workbook| assert_equal(%w[sheet2 Sheet3 Sheet4], workbook.map(&:name)) }
  end

  test "a password that cannot be used is told of without its bytes" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    error = assert_raise(ArgumentError) { Xlsxrb.write(password: "secret\xE9") { |w| w.sheet("S") } }
    assert_equal(["the password has bytes that are no characters in UTF-8", nil], [error.message, error.cause])
    assert_raise(ArgumentError.new(error.message)) { Xlsxrb.build { |w| w.sheet("S") { |s| s.sheet_protection(password: "x\xE9") } } }
    file = Xlsxrb.write(password: "123") { |w| w.sheet("S") }
    assert_equal(["S"], Xlsxrb.load(StringIO.new(file), password: "123".b).map(&:name))
    assert_equal("password: takes a String, got 123", rejection { Xlsxrb.load(StringIO.new(file), password: 123) })
  end

  test "a table without a name gets one that no other table or defined name has" do
    define = lambda do |w|
      w.sheet("S") do |s|
        s.row(%w[a b c d e])
        s.row([1, 2, 3, 4, 5])
        s.table("A1:A2", columns: %w[a])
        s.table("B1:B2", columns: %w[b], name: "table2")
        s.table("C1:C2", columns: %w[c], name: "Other", display_name: "Table3")
        s.table("D1:D2", columns: %w[d])
      end
      w.defined_name("TABLE1", "S!$E$1")
    end
    built = Xlsxrb.build(&define)
    names = %w[Table4 table2 Other Table5]
    [built, Xlsxrb.load(StringIO.new(Xlsxrb.write(&define)))].each { |workbook| assert_equal([names, []], [workbook[0].tables.map(&:name), workbook.errors]) }
    added = Xlsxrb::Elements::Table.new(ref: "E1:E2", columns: %w[e])
    workbook = built.with(sheets: [built[0].with(tables: [*built[0].tables, added])])
    assert_equal([*names, "Table6"], Xlsxrb.load(StringIO.new(Xlsxrb.write(workbook)))[0].tables.map(&:name))
  end

  test "the number format of a conditional format is written with a number" do
    { { number_format_id: 170, format_code: "0.0%" } => "170", { format_code: "0.0%" } => "164", { number_format_id: 165, format_code: "0.0%" } => "165" }.each do |format, number|
      define = ->(w) { w.sheet("S") { |s| s.row([1]) || s.conditional_format("A1", type: :expression, formulas: "TRUE", differential_format: { number_format: format }) } }
      files = nil
      capture_warnings { files = [Xlsxrb.write(Xlsxrb.build(&define)), Xlsxrb.write(&define)] }
      files.each { |bytes| assert_include(zip_entry(bytes, "xl/styles.xml"), %(<dxf><numFmt numFmtId="#{number}" formatCode="0.0%"/></dxf>), format.inspect) }
    end
  end

  test "the font and the fill of a rule are written with the other parts of its format" do
    styles = lambda do |**options|
      define = ->(w) { w.sheet("S") { |s| s.row([1]) || s.conditional_format("A1", type: :cell_is, operator: :equal, formulas: 1, **options) } }
      [Xlsxrb.write(Xlsxrb.build(&define)), Xlsxrb.write(&define)].map { |bytes| zip_entry(bytes, "xl/styles.xml")[%r{<dxfs.*</dxfs>}m] }
    end
    border = { border: { top: { style: :thin } } }
    [{ bold: true, fill_color: "FF0000", differential_format: border }, { font: { bold: true }, fill: { pattern_type: :solid, foreground_color: "FF0000" }, differential_format: Xlsxrb::Elements::DifferentialFormat.new(border: { top: { style: :thin } }) }].each do |options|
      styles.call(**options).each { |xml| assert_match(%r{<font><b/></font><fill>.*FFFF0000.*</fill><border><top style="thin"/></border>}m, xml) }
    end
    styles.call(font: { italic: true }, differential_format: { font: { bold: true }, **border }).each { |xml| assert_include(xml, "<font><b/><i/></font><border>") }
    fill = { pattern_type: :solid, foreground_color: "FF0000" }
    styles.call(font: { italic: true, bold: nil }, fill: fill, differential_format: { font: { bold: true }, fill: fill, **border }).each { |xml| assert_include(xml, "<font><b/><i/></font><fill>") }
    rule = { type: :cell_is, operator: :equal, formulas: 1 }
    assert_rejected("font: of a conditional format is given with another one in differential_format:; give one of them") { |s, _w| s.conditional_format("A1", **rule, font: { color: "0000FF" }, differential_format: { font: { color: "FF0000" }, **border }) }
    assert_rejected("font: and differential_format: of a conditional format are not written next to differential_format_id:, which is the whole format") { |s, _w| s.conditional_format("A1", **rule, bold: true, differential_format: border, differential_format_id: 0) }
  end

  test "a validation that only holds a text for an error refuses nothing after it is read and written" do
    texts = { error: "no", prompt: "why", show_error_message: false, show_input_message: false }
    define = ->(w) { w.sheet("S") { |s| s.row([1]) || s.data_validation("A1", type: :whole, operator: :between, formula1: 1, formula2: 9, **texts) } }
    built = Xlsxrb.build(&define)
    files = [Xlsxrb.write(built), Xlsxrb.write(&define)]
    files << Xlsxrb.write(Xlsxrb.load(StringIO.new(files[1])))
    files.each { |bytes| assert_not_match(/show(Error|Input)Message/, zip_entry(bytes, "xl/worksheets/sheet1.xml")) }
    assert_equal([built[0].data_validations] * 3, files.map { |bytes| Xlsxrb.load(StringIO.new(bytes))[0].data_validations })
    assert_equal([false, false], built[0].data_validations[0].then { |rule| [rule.show_error_message?, rule.show_input_message?] })
    made = built.with(sheets: [built[0].with(data_validations: [Xlsxrb::Elements::DataValidation.new(sqref: "A1", type: :whole, operator: :equal, formula1: "1", error: "no")])])
    assert_include(zip_entry(Xlsxrb.write(made), "xl/worksheets/sheet1.xml"), 'showErrorMessage="1"')
  end

  test "the text of a conditional format is turned down as that of a style is" do
    { -45 => "135", 45 => "45", 135 => "135", 255 => "255" }.each do |degrees, written|
      define = ->(w) { w.sheet("S") { |s| s.row([1]) || s.conditional_format("A1", type: :expression, formulas: "TRUE", differential_format: { alignment: { text_rotation: degrees } }) } }
      [Xlsxrb.write(Xlsxrb.build(&define)), Xlsxrb.write(&define)].each { |bytes| assert_include(zip_entry(bytes, "xl/styles.xml"), %(<dxf><alignment textRotation="#{written}"/></dxf>)) }
      loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(&define)))
      assert_equal(degrees == 135 ? -45 : degrees, loaded.styles.differential_formats[0].alignment.text_rotation)
      assert_include(zip_entry(Xlsxrb.write(loaded), "xl/styles.xml"), %(<alignment textRotation="#{written}"/>))
    end
  end

  test "a rule without a priority gets none that another rule has" do
    { [nil, 1] => [2, 1], [2, nil, nil] => [2, 3, 4], [nil, nil] => [1, 2], [5, nil] => [5, 2], [nil, 2, nil] => [1, 2, 3] }.each do |given, written|
      define = lambda do |w|
        w.sheet("S") do |s|
          s.row([1])
          given.each_with_index { |priority, index| s.conditional_format("A1:A#{index + 2}", type: :expression, formulas: "TRUE", bold: true, priority: priority) }
        end
      end
      [Xlsxrb.build(&define), Xlsxrb.load(StringIO.new(Xlsxrb.write(&define)))].each { |workbook| assert_equal(written, workbook[0].conditional_formats.map(&:priority), given.inspect) }
    end
  end

  test "a rule with a number that is none raises" do
    [Float::NAN, -Float::INFINITY].each do |number|
      assert_rejected("formulas: of a conditional format has #{number}, which is no number of a sheet") { |s, _w| s.conditional_format("A1", type: :cell_is, operator: :equal, formulas: number, bold: true) }
    end
  end

  test "a format with letters next to digits or with a General of another language shows no date" do
    {
      "0 kg" => :number, "0.00 EUR" => :number, "EUR 0.00" => :number, "0e0" => :number, "G/標準" => :number, "[DBNum1][$-804]G/通用格式" => :number, "G/표준" => :number,
      '_("$"* #,##0.00_);_(@_)' => :number, "@" => :text, '"x"@' => :text, "gge" => :date, "aaa" => :date, "0 d" => :date
    }.each { |code, type| assert_equal(type, Xlsxrb::NumberFormatter.format_type(code), code) }
    assert_equal(["45000.5", "45000.5円", "R"], ["G/標準", 'G/標準"円"', "g"].map { |code| Xlsxrb.format_value(45_000.5, code) })
    assert_equal(:number, Xlsxrb.build { |w| w.sheet("S") { |s| s.row([12.5], row_style: { number_format: 44 }) } }[0]["A1"].format_type)
  end

  test "styles beside the last column of a sheet raise" do
    [{ 16_384 => { bold: true } }, { "XFE" => { bold: true } }, [{ bold: true }] * 16_385].each do |styles|
      assert_rejected("Row contains 16385 columns, exceeding Excel limit of 16_384 columns") { |s, _w| s.row([1], cell_styles: styles) }
    end
    [{ "XFD" => { bold: true } }, [{ bold: true }, *([nil] * 17_000)]].each { |styles| assert_nil(rejection { Xlsxrb.write { |w| w.sheet("S") { |s| s.row([1], cell_styles: styles) } } }) }
  end

  test "a shared formula without a text of its own is built" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    formula = Xlsxrb::Elements::Formula
    define = lambda do |w|
      w.sheet("S") do |s|
        s.row([1, formula.new(expression: "A1*2", type: :shared, ref: "B1:B2", shared_index: 0)])
        s.row([2, formula.new(expression: nil, type: :shared, shared_index: 0)])
      end
    end
    [Xlsxrb.write(Xlsxrb.build(&define)), Xlsxrb.write(&define)].each { |bytes| assert_equal("A2*2", Xlsxrb.load(StringIO.new(bytes))[0]["B2"].formula.expression) }
  end

  test "a String that is filled again after a chart, a table, a rule, a comment, or a style is made changes none of them" do
    define = lambda do |w|
      text = +"first"
      w.style(:x, font_name: text)
      code = +"0.0"
      w.style(:y, number_format: code)
      w.sheet("S") do |s|
        s.row(["first", 2], cell_styles: %i[x y])
        s.row([1, 2])
        s.chart(:line, title: text, series: [{ values: "B1:B2" }])
        s.chart(:line, title: { text: text }, series: [{ values: "B1:B2" }])
        s.threaded_comment("A1", text, author: text)
        s.table("A1:A2", columns: [{ name: text }])
        s.conditional_format("A1", type: :contains_text, text: text, bold: true)
        s.shape(preset: :rect, paragraphs: [{ text: text }])
      end
      text.replace("later")
      code.replace("0.00")
    end
    [Xlsxrb.write(Xlsxrb.build(&define)), Xlsxrb.write(&define)].each do |bytes|
      sheet = Xlsxrb.load(StringIO.new(bytes))[0]
      comment = sheet.threaded_comments[0]
      found = [*sheet.charts.map { |chart| chart.title.text }, comment.text, comment.author, sheet.tables[0].columns[0].then { |column| column.is_a?(String) ? column : column.name }, sheet.conditional_formats[0].text]
      assert_equal(["first"] * 6, found)
      assert_include(zip_entry(bytes, "xl/drawings/drawing1.xml"), "first")
      styles = zip_entry(bytes, "xl/styles.xml")
      assert_equal([true, true, false, false], [styles.include?('val="first"'), styles.include?('formatCode="0.0"'), styles.include?("later"), styles.include?("0.00")])
    end
  end

  test "a built-in number format of a conditional format is written with its code" do
    written = lambda do |format|
      define = ->(w) { w.sheet("S") { |s| s.row([1]) || s.conditional_format("A1", type: :expression, formulas: "TRUE", differential_format: { number_format: format }) } }
      [Xlsxrb.write(Xlsxrb.build(&define)), Xlsxrb.write(&define)].map { |bytes| zip_entry(bytes, "xl/styles.xml")[/<dxf>.*?<numFmt[^>]*>/] }.uniq
    end
    assert_equal(['<dxf><numFmt numFmtId="9" formatCode="0%"/>'], written.call({ number_format_id: 9 }))
    message = "number_format of a conditional format has no format_code:, and 170 is not the number of a built-in format"
    assert_rejected(message) { |s, _w| s.conditional_format("A1", type: :expression, formulas: "TRUE", differential_format: { number_format: { number_format_id: 170 } }) }
  end

  test "errors tells of a date in a cell that no file holds" do
    workbook = Xlsxrb.build { |w| w.sheet("S") { |s| s.row([1, 2]) } }
    errors = lambda do |value, **changes|
      row = workbook[0].rows[0]
      sheet = workbook[0].with(rows: [row.with(cells: [row.cells[0], row.cells[1].with(value: value)])])
      workbook.with(sheets: [sheet], **changes).errors.map { |error| [error.message, error.row_index, error.column_index] }
    end
    early = ["Date is before the 1900 date system epoch (1899-12-31)", 0, 1]
    [Date.new(1800, 1, 1), Time.utc(1800, 1, 1), DateTime.new(1800, 1, 1)].each { |value| assert_equal([early], errors.call(value), value.class.name) }
    assert_equal([["Date exceeds the maximum supported date (9999-12-31)", 0, 1]], errors.call(Date.new(12_000, 1, 1)))
    assert_equal([[], [], []], [Date.new(1900, 1, 1), Date.new(9999, 12, 31), Time.utc(2026, 1, 1)].map { |value| errors.call(value) })
    assert_equal([["Date is before the 1904 date system epoch (1904-01-01)", 0, 1]], errors.call(Date.new(1903, 1, 1), workbook_properties: { date1904: true }))
  end

  test "a link given as the value of a cell is rejected with the method that takes it" do
    message = "An Elements::Hyperlink is no value of a cell; give the text to show, and the link to hyperlink of the sheet with the reference of the cell (cell A1)"
    %i[build write].each do |entry|
      assert_raise(ArgumentError.new(message)) { Xlsxrb.public_send(entry) { |w| w.sheet("S") { |s| s.row([Xlsxrb::Elements::Hyperlink.new(url: "http://e/")]) } } }
    end
  end

  test "filter_column names its criteria in full, and rejects the short names" do
    {
      { type: :custom, operator: :greater_than, value: 5 } => ["type: :custom", { value: :val }],
      { custom_filters: [{ operator: :greater_than, value: 5 }, { "operator" => :less_than, "value" => 9 }] } => ["custom_filters", { value: :val }],
      { type: :top10, value: 3, filter_value: 7 } => ["type: :top10", { value: :val, filter_value: :filter_val }],
      { dynamic_filter: { type: :above_average, value: 1, max_value: 2 } } => ["dynamic_filter", { value: :val, max_value: :max_val }],
      { dynamic_filter: { type: :today, value_iso: "2024-01-01", max_value_iso: "2024-01-02" } } => ["dynamic_filter", { value_iso: :val_iso, max_value_iso: :max_val_iso }],
      { type: :color_filter, differential_format_id: 0 } => ["type: :color_filter", { differential_format_id: :dxf_id }],
      { custom_filters: [{ operator: :equal, value: 5 }] } => ["custom_filters", { value: :val }],
      { top10: { top: true, value: 3 } } => ["top10", { value: :val }], { color_filter: { differential_format_id: 0 } } => ["color_filter", { differential_format_id: :dxf_id }],
      { dynamic_filter: { dynamic_type: :above_average, value: 1 } } => ["dynamic_filter", { value: :val }]
    }.each do |given, (context, names)|
      assert_equal([], filter_results(strict_excel_mode: false) { |s| s.filter_column(0, given) }[0].grep(/keyword/), given.inspect)
      names.each do |name, old|
        rename = lambda do |part|
          if part.is_a?(Array)
            part.map(&rename)
          else
            (if part.is_a?(Hash)
               part.to_h { |key, value| [key.to_sym == name ? old : key, rename.call(value)] }
             else
               part
             end)
          end
        end
        %i[build write].each do |entry|
          message = "unknown keyword: #{old.inspect} for filter_column #{context}; use #{name.inspect}"
          assert_raise(ArgumentError.new(message)) { Xlsxrb.public_send(entry) { |w| w.sheet("S") { |s| s.filter_column(0, rename.call(given)) } } }
        end
      end
    end
  end

  test "the rows of a sheet are found when its attributes hold the names of elements" do
    write = lambda do |w|
      w.sheet("S", code_name: "sheetData") do |s|
        s.row([1, 2])
        s.row(%w[a b])
        s.hyperlink("A2", "https://example.com/hyperlinks", tooltip: "/hyperlinks", display: "a>b")
        s.hyperlink("B2", "https://example.com/hyperlink", tooltip: "<hyperlink")
      end
    end
    plain = Xlsxrb.write(&write)
    prefixed = rewrite_entry(plain, "xl/worksheets/sheet1.xml") { |xml| xml.gsub(%r{<(/?)(?=\w)}, '<\\1x-y:').sub("xmlns=", "xmlns:x-y=") }
    unescaped = rewrite_entry(plain, "xl/worksheets/sheet1.xml") { |xml| xml.sub("a&gt;b", "a>b") }
    [plain, prefixed, unescaped].each do |bytes|
      sheet = Xlsxrb.load(StringIO.new(bytes)).sheet("S")
      rows = []
      links = nil
      Xlsxrb.read(StringIO.new(bytes)) do |stream_sheet|
        stream_sheet.each_row { |row| rows << row.values }
        links = stream_sheet.hyperlinks
      end
      assert_equal([[[1, 2], %w[a b]]] * 2, [sheet.rows.map(&:values), rows])
      assert_equal([["/hyperlinks", "<hyperlink"]] * 2, [sheet.hyperlinks, links].map { |found| found.map(&:tooltip) })
    end
  end

  test "a sheet that is cut off or damaged is reported" do
    bytes = Xlsxrb.write { |w| w.sheet("S") { |s| 5.times { |i| s.row([i, "t"]) } } }
    damage = {
      "cut off in a row" => ->(xml) { xml.sub(/<row r="3".*/m, '<row r="3"><c r="A3">') },
      "cut off in a tag" => ->(xml) { xml.sub(/<row r="3".*/m, '<row r="3"') },
      "cut off after a row" => ->(xml) { xml.sub(/<row r="3".*/m, "") },
      "a row that is not closed" => ->(xml) { xml.sub("</row>", "") },
      "the last row is not closed" => ->(xml) { xml.sub("</row></sheetData>", "</sheetData>") },
      "no XML" => ->(_xml) { "garbage" },
      "nothing" => ->(_xml) { "" },
      "another root" => ->(_xml) { "<styleSheet/>" }
    }
    damage.each do |label, change|
      damaged = rewrite_entry(bytes, "xl/worksheets/sheet1.xml", &change)
      assert_raise(Xlsxrb::ParseError, label) { Xlsxrb.load(StringIO.new(damaged)) }
      assert_raise(Xlsxrb::ParseError, label) { Xlsxrb.read(StringIO.new(damaged)) { |sheet| sheet.each_row { |row| row } } }
    end
    empty = rewrite_entry(bytes, "xl/worksheets/sheet1.xml") { |xml| xml.sub(%r{<sheetData>.*</sheetData>}m, "") }
    assert_equal([], Xlsxrb.load(StringIO.new(empty)).sheet("S").rows)
    Xlsxrb.read(StringIO.new(empty)) { |sheet| assert_equal([], sheet.each_row.to_a) }
  end

  test "a sheet whose part is not in the file is reported, and never has the cells of another sheet" do
    bytes = Xlsxrb.write { |w| %w[A B C].each { |name| w.sheet(name) { |s| s.row([name]) } } }
    rels = "xl/_rels/workbook.xml.rels"
    values = lambda do |file|
      streamed = {}
      Xlsxrb.read(StringIO.new(file)) { |sheet| streamed[sheet.name] = sheet.each_row.map(&:values) }
      [Xlsxrb.load(StringIO.new(file)).sheets.to_h { |sheet| [sheet.name, sheet.rows.map(&:values)] }, streamed]
    end
    without = lambda do |name|
      parts = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes), &:read_all)
      io = StringIO.new("".b)
      zip = Xlsxrb::Ooxml::ZipWriter.new(io)
      parts.each { |part, data| zip.add_entry(part, data) unless part == name }
      zip.close
      io.string
    end
    {
      "the part is missing" => [without.call("xl/worksheets/sheet2.xml"), "B"],
      "another part is named" => [rewrite_entry(bytes, rels) { |xml| xml.sub("sheet2.xml", "sheet9.xml").sub("sheet3.xml", "sheet2.xml") }, "B"],
      "its number is that of another sheet" => [rewrite_entry(bytes, rels) { |xml| xml.sub(/<Relationship [^>]*sheet2.xml[^>]*>/, "").sub("sheet3.xml", "sheet2.xml") }, "B"]
    }.each do |label, (file, name)|
      message = "The file has no part for the sheet #{name.inspect}"
      assert_raise_message(message, label) { Xlsxrb.load(StringIO.new(file)) }
      assert_raise_message(message, label) { Xlsxrb.read(StringIO.new(file), &:name) }
    end
    unnamed = rewrite_entry(bytes, rels) { |xml| xml.gsub(/<Relationship [^>]*sheet2.xml[^>]*>/, "") }
    assert_equal([{ "A" => [["A"]], "B" => [["B"]], "C" => [["C"]] }] * 2, values.call(unnamed))
  end

  test "signals that arrive while a workbook is written or read do no harm" do
    omit "Windows has no signal USR1" if Gem.win_platform?

    book = Xlsxrb.build { |b| b.sheet("S") { |s| 2000.times { |i| s.row([i, "text #{i}"]) } } }
    expected = book.sheet("S").rows.map(&:values)
    previous = trap(:USR1) { nil }
    running = true
    sender = Thread.new do
      while running
        sleep 0.0005
        Process.kill(:USR1, Process.pid)
      end
    end
    10.times do
      bytes = Xlsxrb.write(book) # raised Zlib::BufError
      assert_equal(expected, Xlsxrb.load(StringIO.new(bytes)).sheet("S").rows.map(&:values))
    end
  ensure
    running = false
    sender&.join
    trap(:USR1, previous) if previous
  end

  test "an interrupted zlib stream keeps its output, and one that is cut off is reported" do
    interrupted = Class.new(Zlib::Deflate) do
      def deflate(...)
        @given = super
        raise Zlib::BufError
      end

      def flush_next_out = [@given, @given = "".b].first
    end
    stream = interrupted.new
    bytes = Xlsxrb::Ooxml::ZlibStream.run(stream, "abc" * 1000) << Xlsxrb::Ooxml::ZlibStream.finish(stream)
    assert_equal("abc" * 1000, Zlib::Inflate.inflate(bytes))

    inflater = Zlib::Inflate.new
    Xlsxrb::Ooxml::ZlibStream.run(inflater, bytes.byteslice(0, bytes.bytesize - 6))
    assert_raise(Zlib::BufError) { Xlsxrb::Ooxml::ZlibStream.finish(inflater) }
  end

  test "a zlib stream that returns its output in parts is read to its end" do
    # Ruby 3.4 returns a part without an error when a signal arrives.
    parts = Class.new(Zlib::Deflate) do
      def finish
        @rest ||= super
        @rest.slice!(0, 10)
      end

      def finished? = @rest&.empty? || false
    end
    stream = parts.new
    bytes = Xlsxrb::Ooxml::ZlibStream.run(stream, (0..500).to_a.join(" ")) << Xlsxrb::Ooxml::ZlibStream.finish(stream)
    assert_equal((0..500).to_a.join(" "), Zlib::Inflate.inflate(bytes))
  end

  test "Xlsxrb.load and Xlsxrb.read take streams that are read once, with a password too" do
    plain = Xlsxrb.write { |w| w.sheet("S") { |s| 300.times { |i| s.row([i, "text #{i}"]) } } }
    encrypted = Xlsxrb.write(password: "secret") { |w| w.sheet("S") { |s| s.row([1]) } }
    readable = Struct.new(:io) { def read(...) = io.read(...) }
    pipe = lambda do |bytes|
      reader, writer = IO.pipe
      Thread.new { writer.binmode.write(bytes) and writer.close }
      reader
    end
    sources = { pipe: pipe, readable: ->(bytes) { readable.new(StringIO.new(bytes)) }, chunks: ->(bytes) { bytes.b.scan(/.{1,1000}/mn).each } }
    sources.each do |kind, source|
      assert_equal(300, Xlsxrb.load(source.call(plain)).sheet("S").rows.size, kind)
      rows = 0
      Xlsxrb.read(source.call(plain)) { |sheet| sheet.each_row { rows += 1 } }
      assert_equal(300, rows, kind)
      assert_equal([1], Xlsxrb.load(source.call(encrypted), password: "secret").sheet("S").rows.first.values, kind)
      assert_raise(Xlsxrb::EncryptedFileError) { Xlsxrb.load(source.call(encrypted)) }
      assert_raise(Xlsxrb::ZipError) { Xlsxrb.load(source.call("no archive")) }
    end

    old = Xlsxrb::Ooxml::Cfb::Writer.write({ "Workbook" => "\x09\x08".b + ("\0" * 5000) })
    [nil, "secret"].each do |password|
      assert_raise_message("Expected an xlsx file, and this is another Compound File, such as an .xls file") { Xlsxrb.load(StringIO.new(old), password: password) }
    end

    # A stream that can seek is read from its place, and stays open.
    given = StringIO.new(plain)
    Xlsxrb.load(given)
    assert_false(given.closed?)
  end

  test "new comments and hyperlinks of a worksheet are those that its cells show" do
    book = Xlsxrb.load(StringIO.new(Xlsxrb.write do |w|
      w.sheet("S") do |s|
        3.times { |i| s.row([i, "t"]) }
        s.comment("A1", "hi", author: "Me")
        s.hyperlink("B1", "https://example.com/")
        s.threaded_comment("B2", "thread", author: "Me")
      end
    end))
    sheet = book.sheet("S")
    comment = Xlsxrb::Elements::Comment.new(ref: "A2", text: "new", author: "Me")
    links = [Xlsxrb::Elements::Hyperlink.new(ref: "A3", url: "https://example.org/"), { ref: "B3", url: "https://example.net/" }]
    changed = sheet.with(comments: [comment], hyperlinks: links, threaded_comments: [])

    shown = ->(ws) { ws.rows.flat_map(&:cells).filter_map { |cell| [cell.ref, cell.comment&.text, cell.hyperlink&.url, cell.threaded_comments.size] if cell.comment || cell.hyperlink || cell.threaded_comments.any? } }
    assert_equal([["A1", "hi", nil, 0], ["B1", nil, "https://example.com/", 0], ["B2", nil, nil, 1]], shown.call(sheet))
    expected = [["A2", "new", nil, 0], ["A3", nil, "https://example.org/", 0], ["B3", nil, "https://example.net/", 0]]
    assert_equal(expected, shown.call(changed))
    written = Xlsxrb.load(StringIO.new(Xlsxrb.write(book.with(sheets: [changed])))).sheet("S")
    assert_equal(expected, shown.call(written))
    assert_equal(changed.rows, written.rows)
    assert_equal([%w[A3 B3], %w[A3 B3]], [changed.hyperlinks.map(&:ref), changed.hyperlinks_by_ref.keys])

    assert_same(sheet.rows, sheet.with(comments: sheet.comments, hyperlinks: sheet.hyperlinks).rows)
    assert_equal([sheet.dimension, sheet.selections], [changed.dimension, changed.selections])
  end

  test "a worksheet names what it takes for a value of another type" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    sheet = Xlsxrb.build { |b| b.sheet("S") { |s| s.row([1]) } }.sheet("S")
    {
      { comments: ["x"] } => 'expected a Xlsxrb::Elements::Comment or a Hash of its attributes (got "x")',
      { comments: 1 } => "expected an Array of Xlsxrb::Elements::Comment objects or Hashes (got 1)",
      { hyperlinks: [1] } => "expected a Xlsxrb::Elements::Hyperlink or a Hash of its attributes (got 1)",
      { page_setup: 3 } => "expected a Xlsxrb::Elements::PageSetup or a Hash of its attributes (got 3)"
    }.each { |changes, message| assert_raise_message(message) { sheet.with(**changes) } }
  end

  test "auto_filter= takes a range or a whole filter, and table takes a filter that agrees with its other keywords" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    criteria = { ref: "a1:$B$3", filter_columns: { "B" => ["x"] }, sort_state: { ref: "a2:b3", conditions: [{ ref: "a2:a3", descending: false }] } }
    %i[build write].each do |entry|
      results = []
      Xlsxrb.public_send(entry) do |w|
        w.sheet("S") do |s|
          s.filter_column(0, ["old"])
          s.auto_filter = criteria
          results << s.auto_filter.to_h
          s.auto_filter = { ref: "A1:B2" }
          results << s.auto_filter.filter_columns.keys
          s.auto_filter = Xlsxrb::Elements::AutoFilter.new(ref: "A1:B2")
          results << [s.auto_filter.filter_columns, s.auto_filter.sort_state, s.sort_state]
          s.auto_filter = nil
          results << s.auto_filter
          [
            [{ filter_columns: {} }, "auto_filter has no ref:, the range that is filtered"],
            [{ ref: "A1:B2", filter_columns: ["x"] }, 'auto_filter filter_columns: takes a Hash of criteria by the index of their column in the range, or by its letter, got ["x"]'],
            [{ ref: "A1:B2", sort_state: "A1" }, 'auto_filter sort_state: takes a Hash of ref: and conditions:, or an Elements::SortState, got "A1"'],
            [{ ref: "A1:B2", range: "A1" }, /\Aunknown keyword: :range for auto_filter/],
            [{ ref: "A1:B2", filter_columns: { 0 => { type: :dynamic } } }, /has no dynamic_filter: { type: }/]
          ].each do |filter, message|
            error = assert_raise(ArgumentError, filter.inspect) { s.auto_filter = filter }
            message.is_a?(Regexp) ? assert_match(message, error.message) : assert_equal(message, error.message)
          end
          assert_nil(s.auto_filter)
        end
      end
      assert_equal(
        [{ ref: "A1:B3", filter_columns: { 1 => { column_id: 1, filters: ["x"], hidden_button: false, show_button: true } }, sort_state: { ref: "A2:B3", conditions: [{ ref: "A2:A3" }] } }, [1], [{}, nil, nil], nil],
        results
      )
    end

    filter = Xlsxrb::Elements::AutoFilter.new(ref: "A1:B3", filter_columns: { 1 => ["x"] }, sort_state: { ref: "A2:B3", conditions: [{ ref: "A2:A3" }] })
    table = lambda do |**options|
      Xlsxrb.build do |w|
        w.sheet("S") do |s|
          [%w[a b], [1, 2], [3, 4]].each { |row| s.row(row) }
          s.table("A1:B3", columns: %w[a b], **options)
        end
      end.sheets[0].tables[0]
    end
    [{ auto_filter: filter }, { auto_filter: filter.to_h }, { auto_filter: filter, filter_columns: { 1 => ["x"] }, sort_state: filter.sort_state }].each { |options| assert_equal(filter, table.call(**options).auto_filter) }
    error = assert_raise(ArgumentError) { table.call(auto_filter: filter, filter_columns: { 1 => ["y"] }) }
    assert_equal("table is given filter_columns: and an auto_filter: with other filter_columns; give one of them", error.message)
  end

  test "a table and its columns are written with the numbers that they are given, and the others with free ones" do
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.row(%w[a b c d])
        s.table("A1:A2", columns: ["a"])
        s.table("B1:C2", id: 1, columns: ["b", { name: "c", id: 1 }])
      end
      # The same number again is replaced.
      w.sheet("T") { |s| s.row(["a"]) || s.table("A1:A2", id: 1, columns: ["a"]) }
    end
    built = Xlsxrb.build(&definition)
    [Xlsxrb.write(built), Xlsxrb.write(&definition)].each do |file|
      loaded = Xlsxrb.load(StringIO.new(file))
      assert_equal([[2, [1]], [1, [2, 1]], [3, [1]]], loaded.sheets.flat_map(&:tables).map { |table| [table.id, table.columns.map(&:id)] })
      assert_equal(built.sheets.map(&:tables), loaded.sheets.map(&:tables))
      assert_equal(%w[Table1 Table2 Table3], loaded.sheets.flat_map(&:tables).map(&:name))
      moved = loaded.with(sheets: [loaded.sheets[0].with(tables: [loaded.sheets[0].tables[1].with(id: 9)])])
      assert_equal([9], Xlsxrb.load(StringIO.new(Xlsxrb.write(moved))).sheets[0].tables.map(&:id))
    end
  end

  test "a filter button stays hidden in a column without criteria" do
    file = Xlsxrb.write do |w|
      w.sheet("S") do |s|
        s.auto_filter = "A1:C3"
        s.filter_column(0, hidden_button: true)
        s.filter_column(1, show_button: false)
        s.filter_column(2, filters: ["x"], hidden_button: true)
        3.times { s.row(%w[a b c]) }
      end
      w.sheet("T") do |s|
        s.row(%w[a b])
        s.row([1, 2])
        s.table("A1:B2", name: "Items", columns: %w[a b], filter_columns: { 1 => { hidden_button: true } })
      end
    end
    loaded = Xlsxrb.load(StringIO.new(file))
    [loaded, Xlsxrb.load(StringIO.new(Xlsxrb.write(loaded)))].each do |workbook|
      assert_equal([], workbook.errors)
      columns = workbook.sheet("S").filter_columns
      assert_equal([[0, true, true, []], [1, false, false, []], [2, true, true, ["x"]]],
                   columns.map { |index, column| [index, column.hidden_button?, column.show_button?, column.filters] })
      assert_equal([[1, true]], workbook.sheet("T").tables.first.filter_columns.map { |index, column| [index, Xlsxrb::Elements::FilterColumn.from_spec(index, column.to_h).hidden_button?] })
    end
    plain = rewrite_entry(file, "xl/worksheets/sheet1.xml") { |xml| xml.sub(' showButton="0"', "") }
    assert_equal([[0, false], [1, true], [2, false]], Xlsxrb.load(StringIO.new(plain)).sheet("S").filter_columns.map { |index, column| [index, column == Xlsxrb::Elements::FilterColumn.new(column_id: index)] })
  end

  test "the text that a formula gives keeps its white space and may be empty" do
    file = Xlsxrb.write do |w|
      w.sheet("S") { |s| s.row([Xlsxrb.formula("A2", cached_value: " x "), Xlsxrb.formula("B2", cached_value: " "), Xlsxrb.formula("C2", cached_value: ""), Xlsxrb.formula("D2", cached_value: "a\n"), 1]) }
    end
    bytes = rewrite_entry(file, "xl/worksheets/sheet1.xml") { |xml| xml.sub("<v></v>", "<v/>") }
    [file, bytes].each do |source|
      expected = [" x ", " ", "", "a\n", 1]
      loaded = Xlsxrb.load(StringIO.new(source))
      assert_equal(expected, loaded.sheet("S").rows.first.values)
      assert_equal(expected.first(4), loaded.sheet("S").rows.first.cells.first(4).map { |cell| cell.formula.cached_value })
      assert_equal(expected.first(4), loaded.sheet("S").rows.first.cells.first(4).map(&:raw_value))
      Xlsxrb.read(StringIO.new(source)) do |sheet|
        sheet.each_row { |row| assert_equal(expected, row.values) }
        sheet.each_row_values { |values| assert_equal(expected, values) }
      end
      assert_equal(expected, Xlsxrb.load(StringIO.new(Xlsxrb.write(loaded))).sheet("S").rows.first.values)
    end
  end

  test "a date put into a cell of a loaded workbook is shown as a date" do
    date = Date.new(2024, 1, 2)
    time = Time.utc(2024, 1, 2, 3, 4, 5)
    built = Xlsxrb.build do |builder|
      builder.sheet("S") { |s| s.row([1, 2, 3, 4, Xlsxrb.formula("TODAY()", cached_value: 5), 6, 7], cell_styles: { 1 => { bold: true }, 2 => { number_format: "0.0" }, 6 => { number_format: "d mmm" } }) }
    end
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(built)))
    sheet = loaded.sheet("S")
    row = sheet.rows.first
    values = [date, date, date, time, date, 6, date]
    cells = row.cells.zip(values).map { |cell, value| cell.with(value: value) }
    changed = loaded.with(sheets: [sheet.with(rows: [row.with(cells: cells)])])
    file = capture_warnings { @written = Xlsxrb.load(StringIO.new(Xlsxrb.write(changed))) }

    assert_equal("", file)
    result = @written.sheet("S").rows.first.cells
    serial = 45_293
    assert_equal([date, date, serial, time, date, 6, date], result.map(&:typed_value))
    assert_equal(["yyyy-mm-dd", "yyyy-mm-dd", "0.0", "yyyy-mm-dd hh:mm:ss", "yyyy-mm-dd", nil, "d mmm"], result.map { |cell| cell.number_format unless cell.number_format == "General" })
    bold = result.map { |cell| @written.styles.font(@written.styles.cell_format(cell.style_index || 0).font_id).bold? }
    assert_equal([false, true, false, false, false, false, false], bold)
    assert_equal(result[0].style_index, result[4].style_index)
    assert_equal([], @written.errors)

    cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: date)
    made = Xlsxrb::Elements::Workbook.new(sheets: [Xlsxrb::Elements::Worksheet.new(name: "S", rows: [Xlsxrb::Elements::Row.new(index: 0, cells: [cell])])])
    assert_equal(date, Xlsxrb.load(StringIO.new(Xlsxrb.write(made))).sheet(0)["A1"].typed_value)
  end

  test "a date in ISO 8601 is read as its serial number" do
    read = lambda do |texts, date1904: false|
      file = Xlsxrb.write do |w|
        w.workbook_properties(date1904: date1904)
        w.sheet("S") { |s| s.row(texts, cell_styles: [{ number_format: "yyyy-mm-dd hh:mm" }] * texts.size) }
      end
      file = rewrite_entry(file, "xl/worksheets/sheet1.xml") do |xml|
        index = -1
        xml.gsub(%r{ t="s"><v>\d+</v>}) { %( t="d"><v>#{texts[index += 1]}</v>) }
      end
      cells = Xlsxrb.load(StringIO.new(file)).sheet(0).rows[0].cells
      values = nil
      Xlsxrb.read(StringIO.new(file)) { |s| values = s.each_row.map(&:values)[0] }
      assert_equal(cells.map(&:value), values)
      cells
    end
    # The numbers are those that Excel shows for these cells.
    assert_equal([45_351, 45_351.43090277778, 45_351.43090277778, 45_351.43090856481, 45_351.430555555555, 0.4309027777777778, 32],
                 read.call(%w[2024-02-29 2024-02-29T10:20:30 2024-02-29T10:20:30Z 2024-02-29T10:20:30.500 2024-02-29T10:20 10:20:30 1900-02-01]).map(&:value))
    assert_equal([43_889, 43_889.5], read.call(%w[2024-02-29 2024-02-29T12:00:00], date1904: true).map(&:value))
    assert_equal([Time.utc(2024, 2, 29, 10, 20, 30)] * 2, [false, true].map { |date1904| read.call(["2024-02-29T10:20:30"], date1904: date1904)[0].typed_value })
    texts = %w[2024-02-29T10:20:30+09:00 1850-01-01 45351 2024-13-01 2024-02-29T25:00 2024-02-29T 2024-02-2910:20 T10:20]
    assert_equal(texts, read.call(texts).map(&:value))
  end

  test "a cell keeps its shared formula when the cell that gives the range changes" do
    shared = ->(text, **options) { Xlsxrb.formula(text, type: :shared, shared_index: 0, cached_value: 1, **options) }
    book = Xlsxrb.load(StringIO.new(Xlsxrb.write { |w| w.sheet("S") { |s| [shared.call("A1*2", ref: "B1:B3"), shared.call("A2*2"), shared.call("A3*2")].each { |formula| s.row([1, formula]) } } }))
    sheet = book.sheet(0)
    formulas = lambda do |rows|
      changed = book.with(sheets: [sheet.with(rows: rows)])
      assert_equal([], changed.errors)
      file = Xlsxrb.write(changed)
      expected = rows.map { |row| row.cells[1].formula&.expression }
      assert_equal(expected, Xlsxrb.load(StringIO.new(file)).sheet(0).rows.map { |row| row.cells[1].formula&.expression })
      zip_entry(file, "xl/worksheets/sheet1.xml").scan(%r{<f.*?(?:/>|</f>)})
    end
    change = ->(row, **changes) { sheet.rows.map { |r| r.index == row ? r.with(cells: [r.cells[0], r.cells[1].with(**changes)]) : r } }
    master = '<f t="shared" si="0" ref="B1:B3">A1*2</f>'
    member = '<f t="shared" si="0"/>'
    assert_equal([master, member, member], formulas.call(sheet.rows))
    assert_equal(%w[<f>A2*2</f> <f>A3*2</f>], formulas.call(sheet.rows.drop(1)))
    assert_equal(%w[<f>A2*2</f> <f>A3*2</f>], formulas.call(change.call(0, value: 5, formula: nil)))
    assert_equal(%w[<f>A1*9</f> <f>A2*2</f> <f>A3*2</f>], formulas.call(change.call(0, formula: "A1*9")))
    assert_equal(["#{master.delete_suffix("A1*2</f>")}A1*9</f>", "<f>A2*2</f>", "<f>A3*2</f>"], formulas.call(change.call(0, formula: sheet["B1"].formula.with(expression: "A1*9"))))
    assert_equal([master, "<f>A2*7</f>", member], formulas.call(change.call(1, formula: sheet["B2"].formula.with(expression: "A2*7"))))
    # Outside of the range nothing gives the formula.
    assert_equal(%w[<f>A1*2</f> <f>A2*2</f> <f>A3*2</f>], formulas.call(sheet.rows.map { |row| row.with(index: row.index + 5) }))
    assert_equal([master, member, "<f>A3*2</f>"], formulas.call([*sheet.rows.first(2), sheet.rows[2].with(index: 7)]))

    # A copy of the rows is written beside them.
    assert_equal([master, member, member, "<f>A1*2</f>", "<f>A2*2</f>", "<f>A3*2</f>"], formulas.call(sheet.rows + sheet.rows.map { |row| row.with(index: row.index + 5) }))

    [{}, { cell_styles: { 1 => { bold: true } } }].each do |options|
      [->(&block) { Xlsxrb.write(Xlsxrb.build(&block)) }, ->(&block) { Xlsxrb.write(&block) }].each do |write|
        file = write.call { |w| w.sheet("S") { |s| [shared.call("=A1*2", ref: "B1:B2"), shared.call("=A2*2"), shared.call("A3*2")].each { |formula| s.row([1, formula], **options) } } }
        assert_equal(['<f t="shared" si="0" ref="B1:B2">A1*2</f>', member, "<f>A3*2</f>"], zip_entry(file, "xl/worksheets/sheet1.xml").scan(%r{<f.*?(?:/>|</f>)}))
      end
    end
  end

  test "the color of a data bar is the same in a build and in a stream" do
    { "FF0000" => 'rgb="FFFF0000"', red: 'rgb="FFFF0000"', { theme: 1 } => 'theme="1"' }.each do |color, written|
      files = built_and_streamed("xl/worksheets/sheet1.xml") { |s| s.conditional_format("A1:A2", type: :data_bar, data_bar: { color: color }) }
      assert_equal(["<color #{written}/>"] * 2, files.map { |xml, _warnings| xml[/<color [^>]*>/] })
    end
  end

  test "a split of the panes next to frozen ones raises" do
    note = "split_pane is not written next to freeze_pane; a sheet has one of them"
    freeze = { called: ->(s) { s.freeze_pane(row: 1) }, assigned: ->(s) { s.freeze_pane = { row: 1 } } }
    split = { called: ->(s) { s.split_pane(x_split: 900) }, assigned: ->(s) { s.split_pane = { x_split: 900 } } }
    freeze.values.product(split.values).each do |first, second|
      assert_equal([note] * 2, [sheet_notes { |s| [first, second].each { |set| set.call(s) } }, sheet_notes { |s| [second, first].each { |set| set.call(s) } }])
      assert_equal([[]] * 2, [sheet_notes { |s| first.call(s) }, sheet_notes { |s| second.call(s) }])
    end
    assert_equal([], sheet_notes { |s| [freeze[:called], ->(sheet) { sheet.freeze_pane = nil }, split[:called]].each { |set| set.call(s) } })
  end

  test "write without a workbook and without a block says what it takes" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    [["out.xlsx"], [Pathname("out.xlsx")], [StringIO.new]].each do |arguments|
      assert_raise_message("Xlsxrb.write takes a workbook next to its target, or a block that writes one") { Xlsxrb.write(*arguments) }
    end
    assert_raise_message("workbook must be an Elements::Workbook") { Xlsxrb.write }
  end

  test "a value of another kind given to a break, a name, or a flag of a sheet raises" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    {
      "row_break: takes a 0-based index, got \"x\"" => ->(s) { s.row_break("x") },
      "row_break(1048576) is outside a worksheet and gives no page break" => ->(s) { s.row_break(1_048_576) },
      "the name of a style: takes a String or a Symbol, got nil" => ->(s) { s.style(nil, bold: true) },
      "the name of a protected range: takes a String or a Symbol, got true" => ->(s) { s.protected_range(true, "A1") },
      "fit_to_page=: takes true or false, got \"no\"" => ->(s) { s.fit_to_page = "no" },
      "the value of a defined name: takes a formula, a number, true, false, or a date, got 0..1" => ->(s) { s.defined_name("N", 0..1) }
    }.each { |message, call| assert_rejected(message) { |s, _w| call.call(s) } }
    assert_refused_by_excel("The formula \" \" of the defined name N is empty", loaded: "The formula \"\" of the defined name N is empty") { |s, _w| s.defined_name("N", " ") }
    assert_equal([[], []], [sheet_notes { |s| s.defined_name(:N, 1) }, sheet_notes { |s| s.fit_to_page = nil }])
    assert_match(/sort_state ref|Invalid/, sheet_notes(before_rows: false) { |s| s.sort_state(Float::NAN, [{ ref: "A2:A3" }]) }.to_s)
  end

  test "a number format that Excel does not open raises wherever a style is given" do
    options = { number_format: "0;0;0;0;0" }
    problem = 'The number format "0;0;0;0;0" has 5 sections, more than 4'
    assert_refused_by_excel(problem) { |s, _w| s.style(:a, **options) }
    assert_refused_by_excel(problem) { |s, _w| s.column(0, column_style: options) }
    assert_refused_by_excel(problem) { |s, _w| s.row([1], cell_styles: [options]) }
    assert_refused_by_excel(problem) { |s, _w| s.row([1], row_style: options) }
  end

  # Returns the warnings of a call on a workbook in a build and in a stream, which are the same, or the message of its error.
  def workbook_notes(&block)
    notes = %i[build write].map do |method|
      message = nil
      warnings = capture_warnings do
        Xlsxrb.public_send(method) do |w|
          block.call(w)
          w.sheet("S") { |s| s.row([1]) }
        end
      rescue ArgumentError => e
        message = e.message
      end
      message || warnings.scan(/DEPRECATION\] (.*)/).flatten
    end
    assert_equal(notes[0], notes[1])
    notes[0]
  end

  test "a setter of options says what it takes when it is given something else" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    form = "a Hash of options, or the object that a sheet or a workbook holds for them"
    %i[core_properties app_properties workbook_properties workbook_protection workbook_view calculation_properties].each do |name|
      assert_equal("#{name}=: takes #{form}, got \"x\"", workbook_notes { |w| w.public_send(:"#{name}=", "x") })
      assert_equal("#{name}=: takes #{form}, got [1]", workbook_notes { |w| w.public_send(:"#{name}=", [1]) })
      assert_equal([[], [], []], [nil, {}, []].map { |none| workbook_notes { |w| w.public_send(:"#{name}=", none) } })
    end
    %i[page_margins page_setup header_footer print_options print_titles sheet_properties sheet_view sheet_format outline_properties sort_state].each do |name|
      assert_equal("#{name}=: takes #{form}, got 1", sheet_notes { |s| s.public_send(:"#{name}=", 1) })
    end
    assert_equal("unknown keyword: 1 for Xlsxrb::Elements::AppProperties", workbook_notes { |w| w.app_properties = { 1 => 2 } })
    held = Struct.new(:title).new("T")
    assert_equal("T", Xlsxrb.build { |w| w.sheet("S") && w.core_properties = held }.core_properties.title)
  end

  test "values that a workbook would write as they are given raise" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    {
      "tab_ratio=: takes an Integer in 0..1000, got \"a\"" => ->(w) { w.tab_ratio = "a" },
      "tab_ratio=: takes an Integer in 0..1000, got -1" => ->(w) { w.tab_ratio = -1 },
      "show_sheet_tabs=: takes true or false, got \"no\"" => ->(w) { w.show_sheet_tabs = "no" },
      "the name of a custom property: takes a String or a Symbol, got 1" => ->(w) { w.custom_property(1, "x") },
      "the value of a custom property: takes a text, a number, true, false, or a date, got [1]" => ->(w) { w.custom_property("a", [1]) }
    }.each { |message, call| assert_rejected(message) { |_s, w| call.call(w) } }
    {
      "A custom property has an empty name" => ->(w) { w.custom_property("", "x") },
      "The font name \"\" is empty" => ->(w) { w.default_font("", 11) },
      "The font name \"#{"a" * 32}\" has 32 characters, more than 31" => ->(w) { w.default_font(name: "a" * 32) },
      "The font name \"\" is empty " => ->(w) { w.style(:a, font_name: "") }
    }.each { |problem, call| assert_refused_by_excel(problem.strip) { |_s, w| call.call(w) } }
    assert_refused_by_excel("The tab_ratio 1001 is more than 1000", told: "workbook_view: Invalid tab_ratio: 1001 (expected an Integer in 0..1000)") { |_s, w| w.tab_ratio = 1001 }
    assert_equal([[], [], []], [nil, 0, 1000].map { |ratio| workbook_notes { |w| w.tab_ratio = ratio } })
    [1, 1.5, "a", :a, true, Date.new(2026, 1, 2), Time.at(0)].each { |value| assert_equal([], workbook_notes { |w| w.custom_property("a", value) }) }

    %i[build write].each do |way|
      assert_equal("The font name \"\" is empty. Excel does not open a file with it", rejection { Xlsxrb.public_send(way, default_font: "") { |w| w.sheet("S") } })
      assert_nil(rejection { Xlsxrb.public_send(way, default_font: "", strict_excel_mode: false) { |w| w.sheet("S") } })
    end
  end

  test "an empty text or list gives the same file in a build and in a stream" do
    write = lambda do |w|
      w.core_properties(category: "", title: "T")
      w.app_properties(heading_pairs: [], titles_of_parts: [])
      w.sheet("S") do |s|
        s.row([1])
        s.shape(text: "a", macro: "", text_link: "", font: {}, published: false)
      end
    end
    files = [Xlsxrb.write(Xlsxrb.build(&write)), Xlsxrb.write(&write)]
    core, drawing = ["docProps/core.xml", "xl/drawings/drawing1.xml"].map { |part| files.map { |file| read_part(file, part) } }
    assert_equal([1, 1], core.map { |xml| xml.scan(/<cp:|<dc:/).size - 1 })
    assert_equal(drawing[0], drawing[1])
    assert_not_match(/macro=|textlink=|fPublished=/, drawing[1])
    assert_equal([nil, nil], files.map { |file| Xlsxrb::Ooxml::ZipReader.open(StringIO.new(file), &:read_all)["docProps/app.xml"] })
  end

  test "a line of the border of a conditional format is given by its number as in a style" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    border = ->(sides) { Xlsxrb.build { |w| w.sheet("S") { |s| s.conditional_format("A1", type: :expression, formulas: ["TRUE"], differential_format: { border: sides }) } }.styles.differential_formats.first.border }
    assert_equal(%i[thin double], border.call({ left: { style: 1 }, top: { style: 6 } }).then { |held| [held.left.style, held.top.style] })
    assert_equal(border.call({ left: :thin }), border.call({ left: { style: 1 } }))
  end

  test "source_ref: of a pivot table is checked like the argument" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    pivot = ->(options) { sheet_notes(before_rows: false) { |s| s.pivot_table("A1:B3", row_fields: [0], data_fields: [1], **options) } }
    assert_equal([], pivot.call({ source_ref: :"A1:B3" }))
    assert_equal("pivot_table is given the range A1:B3 and the range A1:B2; give one of them", pivot.call({ source_ref: "A1:B2" }))
    assert_equal("Invalid pivot_table source_ref: 1", pivot.call({ source_ref: 1 }))
    assert_match(/\Apivot_table fields: takes an Array of Hashes/, pivot.call({ fields: [nil] }))
  end

  test "a number with more digits than Excel reads is written as the nearest Float" do
    write = ->(w) { w.sheet("S") { |s| s.row([10**253, 10**254, -(10**300), BigDecimal("1e-300"), BigDecimal("1.5"), Xlsxrb.formula("1+1", cached_value: 10**300)]) } }
    expected = [(10**253).to_s, "1.0e+254", "-1.0e+300", "1.0e-300", "1.5", "1.0e+300"]
    [Xlsxrb.write(Xlsxrb.build(&write)), Xlsxrb.write(&write)].each do |file|
      assert_equal(expected, read_part(file, "xl/worksheets/sheet1.xml").scan(%r{<v>([^<]*)</v>}).flatten)
    end
  end

  test "whole numbers around the limits of the fast paths are written with their digits" do
    numbers = [65_535, 65_536, 70_007, 655_360_000, 10**18, 2**62, 2**64, 10**252].flat_map { |limit| [limit - 1, limit, limit + 1] }.flat_map { |number| [number, -number] }
    [{}, { cell_styles: :bold }].each do |options|
      write = lambda do |w|
        w.style(:bold, bold: true)
        w.sheet("S") { |s| s.row(numbers, **options) }
      end
      [Xlsxrb.write(Xlsxrb.build(&write)), Xlsxrb.write(&write)].each do |file|
        assert_equal(numbers.map(&:to_s), read_part(file, "xl/worksheets/sheet1.xml").scan(%r{<v>([^<]*)</v>}).flatten)
      end
    end
  end

  test "a call that is refused because of Excel leaves the sheet as it was" do
    rows = ->(s, _w) { [%w[a b], [1, 2], [3, 4]].each { |row| s.row(row) } && nil }
    thread = "{00000000-0000-0000-0000-000000000001}"
    {
      "The auto_filter on A1:B2 is on the table on A1:B3, which has its own filter" =>
        [->(s, _w) { s.table("A1:B3", columns: %w[a b]) }, ->(s, _w) { s.auto_filter = "A1:B2" }],
      "The table on A1:B3 has header_row_count: 2, more than 1" => [nil, ->(s, _w) { s.table("A1:B3", columns: %w[a b], name: "T", header_row_count: 2) }],
      "The tooltip of the link on A1 has 256 characters, more than 255" => [nil, ->(s, _w) { s.hyperlink("A1", "https://example.com/", tooltip: "a" * 256) }],
      "A second comment on A1 is not possible" => [->(s, _w) { s.comment("A1", "a") }, ->(s, _w) { s.comment("A1", "b") }],
      "The threaded comment on A2 has the id of another comment, #{thread}" =>
        [->(s, _w) { s.threaded_comment("A1", "a", id: thread) }, ->(s, _w) { s.threaded_comment("A2", "b", id: thread) }],
      "copies: 32768 of a page setup is more than 32767" => [->(s, _w) { s.page_setup(copies: 2) }, ->(s, _w) { s.page_setup = { copies: 32_768, fit_to_width: 1 } }],
      "The code_name of a sheet has 32 characters, more than 31" => [nil, ->(_s, w) { w.sheet("T", active: true, tab_color: "FF0000", code_name: "a" * 32) }],
      "A freeze_pane of 1048576 rows leaves no row of the sheet" => [nil, ->(s, _w) { s.freeze_pane = { row: 1_048_576 } }],
      "The sort_state on A2:B3 with the condition on C1 is outside of the range" => [nil, ->(s, _w) { s.sort_state = { ref: "A2:B3", conditions: [{ ref: "C1" }] } }]
    }.each do |problem, (first, call)|
      # The panes and the settings of a stream come before its rows.
      before = problem.include?("pane") || problem.include?("page setup") ? first : ->(s, w) { rows.call(s, w) || first&.call(s, w) }
      assert_refused_by_excel(problem, before: before, &call)
    end
    %i[build write].each do |way|
      Xlsxrb.public_send(way) do |w|
        assert_equal("The code_name of a sheet has 32 characters, more than 31. Excel does not open a file with it", rejection { w.sheet("T", code_name: "a" * 32) }, way.to_s)
        assert_nil(rejection { w.sheet("T") { |s| [rejection { s.table("A1:B1", columns: %w[a b], name: "N") }, s.row(%w[a b]), s.row([1, 2]), s.table("A1:B2", columns: %w[a b], name: "N")] } }, way.to_s)
      end
    end
  end

  test "a number that is larger than a Float raises where it is given" do
    problem = "The number 10000000000000000000... in a cell is larger than 1.7976931348623157e+308"
    # Such a number is read as a text, and written as one again.
    assert_refused_by_excel(problem, told: "cell number is larger than #{Float::MAX}, and Excel does not open a file with it", loaded: nil) { |s, _w| s.row([10**400]) }
    assert_refused_by_excel(problem, loaded: nil) { |s, _w| s.row([Xlsxrb.formula("1+1", cached_value: 10**400)]) }
    assert_equal([], sheet_notes { |s| s.row([Float::MAX, 10**308, -(10**308)]) })
    workbook = Xlsxrb.build(strict_excel_mode: false) { |w| w.sheet("S") { |s| s.row([10**400]) } }
    assert_false(workbook.valid?)
    assert_match(/cell number is larger than/, workbook.errors.join)
  end

  test "a text or a date that no file holds is refused where it is given" do
    row = ->(value) { sheet_notes { |s| s.row([value]) } }
    assert_equal('Cell text "a\\xFFb" has bytes that are no characters in UTF-8 (cell A1)', row.call("a\xffb"))
    assert_equal('Cell text "a\\xFF" has bytes that are no characters in UTF-8 (cell A1)', row.call("a\xff".b))
    [Date.new(10_000, 1, 1), Time.utc(10_000, 1, 1)].each { |day| assert_equal("Date exceeds the maximum supported date (9999-12-31) (cell A1)", row.call(day)) }
    [Date.new(1899, 12, 30), DateTime.new(1800, 1, 1)].each { |day| assert_equal("Date is before the 1900 date system epoch (1899-12-31) (cell A1)", row.call(day)) }
    assert_equal([], row.call(Date.new(1899, 12, 31)))
    assert_equal([], row.call(Date.new(9999, 12, 31)))
  end

  test "a line break or a tab in a text that a file holds in an attribute is kept" do
    text = "a\r\nb\tc"
    held = "a\nb\tc"
    write = lambda do |w|
      w.sheet("S") do |s|
        [%W[h\nx v], ["p", 1], ["q", 2]].each { |row| s.row(row) }
        s.hyperlink("A6", "http://a.com/", tooltip: text, display: text)
        s.data_validation("A5", type: :whole, operator: :equal, formula1: 1, prompt: text, error_title: text)
        s.image(MINIMAL_PNG, name: "P", description: text)
        s.auto_filter = "A1:B3"
        s.filter_column(0, { filters: [held] })
        s.pivot_table("A1:B3", row_fields: ["h\nx"], data_fields: [{ field: "v", name: held }], destination: "E1")
      end
    end
    texts = lambda do |file|
      sheet = Xlsxrb.load(StringIO.new(file)).sheet(0)
      rule = sheet.data_validations.first
      [sheet.hyperlink("A6").tooltip, sheet.hyperlink("A6").display, rule.prompt, rule.error_title, sheet.images.first.description, sheet.pivot_tables.first.data_fields.first.name]
    end
    built = Xlsxrb.build(&write)
    [Xlsxrb.write(built), Xlsxrb.write(&write)].each do |file|
      assert_equal([held] * 6, texts.call(file))
      assert_equal([held] * 6, texts.call(Xlsxrb.write(without_kept_parts(Xlsxrb.load(StringIO.new(file))))))
      sheet = read_part(file, "xl/worksheets/sheet1.xml")
      ['tooltip="a&#10;b&#9;c"', 'prompt="a_x000a_b&#9;c"', '<filter val="a&#10;b&#9;c"/>'].each { |written| assert_include(sheet, written) }
      assert_include(read_part(file, "xl/pivotCache/pivotCacheDefinition1.xml"), 'cacheField name="h&#10;x"')
    end
    assert_equal([held, held], [built.sheet(0).data_validations.first.prompt, built.sheet(0).data_validations.first.error_title])
  end

  test "a numeric character reference in an attribute is read as its character" do
    file = Xlsxrb.write { |w| w.sheet("S") { |s| s.image(MINIMAL_PNG, name: "P", description: "DESCRIPTION") } }
    parts = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(file), &:read_all)
    read = lambda do |written|
      Dir.mktmpdir do |dir|
        path = File.join(dir, "a.xlsx")
        zip = Xlsxrb::Ooxml::ZipGenerator.new(path)
        parts.each { |name, xml| zip.add_entry(name, name.end_with?(".xml") ? xml.dup.force_encoding("UTF-8").gsub("DESCRIPTION", written) : xml) }
        zip.generate
        Xlsxrb.load(path).sheet(0).images.first.description
      end
    end
    assert_equal("A picture\n\nmade", read.call("A picture&#10;&#10;made"))
    assert_equal("\u3042&#10;\"<", read.call("&#x3042;&amp;#10;&quot;&lt;"))
    # No character that XML allows, so the text stays as it is.
    assert_equal("a&#1;b", read.call("a&#1;b"))
  end

  test "a drawing with a size and without an end keeps its size" do
    size = { width_emu: 952_500, height_emu: 476_250 }
    drawing = lambda do |sheet|
      sheet.row(["a", 1])
      sheet.image(MINIMAL_PNG, from_column: 1, from_row: 2, from_column_offset: 0.75, **size)
      sheet.chart(:line, series: [{ values: "S!B1:B1" }], from_column: 3, **size)
      sheet.shape(from_row: 4, prints_with_sheet: false, **size)
    end
    built = Xlsxrb.build { |w| w.sheet("S", &drawing) }
    files = [Xlsxrb.write(built), Xlsxrb.write { |w| w.sheet("S", &drawing) }]
    files << Xlsxrb.write(without_kept_parts(Xlsxrb.load(StringIO.new(files.first))))
    anchors = files.map do |file|
      read_part(file, "xl/drawings/drawing1.xml").scan(%r{<xdr:(\w+)Anchor><xdr:from><xdr:col>(\d+)</xdr:col><xdr:colOff>(\d+)</xdr:colOff><xdr:row>(\d+)</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="(\d+)" cy="(\d+)"/>})
    end
    assert_equal([[%w[oneCell 1 9525 2 952500 476250], %w[oneCell 3 0 0 952500 476250], %w[oneCell 0 0 4 952500 476250]]] * 3, anchors)
    sheet = Xlsxrb.load(StringIO.new(files.last)).sheet(0)
    held = [built.sheet(0), sheet].map do |from|
      [from.images, from.charts, from.shapes].map { |items| items.first.then { |item| [item.to_column, item.to_row, item.width_emu, item.height_emu, item.to_h[:edit_as]] } }
    end
    assert_equal([[[nil, nil, 952_500, 476_250, nil]] * 3] * 2, held)
    assert_predicate(sheet.images.first, :one_cell_anchor?)
    assert_equal(false, sheet.shapes.first.to_h[:prints_with_sheet])
  end

  test "a drawing has its offsets in points and its rotation in degrees" do
    offsets = { from_column_offset: 1.7, from_row_offset: 0.1, to_column_offset: 33, to_row_offset: 409.5 }
    turns = [12.3, -90, 360, 0.7, 1.0 / 3]
    drawing = lambda do |sheet|
      turns.each do |turn|
        sheet.image(MINIMAL_PNG, rotation: turn, **offsets)
        sheet.shape(text: "x", rotation: turn, **offsets)
      end
      sheet.chart(:line, series: [{ values: "S!B1:B1" }], **offsets)
    end
    built = Xlsxrb.build { |w| w.sheet("S", &drawing) }
    files = [Xlsxrb.write(built), Xlsxrb.write { |w| w.sheet("S", &drawing) }]
    files << Xlsxrb.write(without_kept_parts(Xlsxrb.load(StringIO.new(files.first))))
    xml = files.map { |file| read_part(file, "xl/drawings/drawing1.xml") }
    assert_equal([xml.first] * 3, xml)
    assert_equal([738_000, -5_400_000, 21_600_000, 42_000, 20_000].flat_map { |turn| [turn.to_s] * 2 }.tally, xml.first.scan(/rot="(-?\d+)"/).flatten.tally)
    assert_equal([%w[21590 1270 419100 5200650]], xml.first.scan(/<xdr:(?:col|row)Off>(\d+)</).flatten.each_slice(4).uniq)

    Xlsxrb.read(StringIO.new(files.first)) do |streamed|
      [built.sheet(0), Xlsxrb.load(StringIO.new(files.last)).sheet(0), streamed].each do |sheet|
        assert_equal([turns] * 2, [sheet.images.map(&:rotation), sheet.shapes.map { |shape| shape.to_h[:rotation] }])
        [*sheet.images, *sheet.shapes, *sheet.charts].each { |item| assert_equal(offsets, item.to_h.slice(*offsets.keys)) }
        assert_instance_of(Float, sheet.images[1].rotation)
      end
    end
    assert_equal([12.0, 1.0], Xlsxrb::Elements::Image.new(filename: "a.png", rotation: 12, to_row_offset: 1).then { |image| [image.rotation, image.to_row_offset] })
  end

  test "the titles and the axes of a chart have rotations in degrees and font sizes in points" do
    title = ->(turn, size) { { text: "T", rotation: turn, font: { size: size } } }
    given = {
      title: title.call(12.3, 14), category_axis: { title: title.call(-90, 10.5), label_rotation: -45, font: { size: 8.7 } },
      value_axis: { title: title.call(0.7, 409), label_rotation: 360 }, secondary_value_axis: { title: title.call(1.0 / 3, 1), label_rotation: 0.1 }
    }
    series = [{ values: "S!B1:B1" }, { values: "S!B1:B1", secondary_axis: true }]
    draw = ->(options) { ->(w) { w.sheet("S") { |s| s.chart(:line, series: series, **options) } } }
    in_block = lambda do |w|
      w.sheet("S") do |s|
        s.chart(:line) do |c|
          series.each { |item| c.series(**item) }
          given.each { |name, value| c.public_send(:"#{name}=", value) }
        end
      end
    end
    built = Xlsxrb.build(&draw.call(given))
    files = [Xlsxrb.write(built), Xlsxrb.write(&draw.call(given)), Xlsxrb.write(&in_block)]
    files << Xlsxrb.write(without_kept_parts(Xlsxrb.load(StringIO.new(files.first))))
    xml = files.map { |file| read_part(file, "xl/charts/chart1.xml") }
    assert_equal(xml[1], xml[2])
    assert_equal([%w[-2700000 -5400000 20000 21600000 42000 6000 738000]] * 4, xml.map { |part| part.scan(/rot="(-?\d+)"/).flatten.sort })
    assert_equal([%w[100 1050 1400 40900 870]] * 4, xml.map { |part| part.scan(/sz="(\d+)"/).flatten.sort })

    Xlsxrb.read(StringIO.new(files.first)) do |streamed|
      [Xlsxrb.load(StringIO.new(files.last)).sheet(0), streamed].each do |sheet|
        chart = sheet.charts.first
        axes = [chart.category_axis, chart.value_axis, chart.secondary_value_axis]
        titles = [chart.title, *axes.map(&:title)]
        assert_equal([[12.3, -90, 0.7, 1.0 / 3], [-45, 360, 0.1]], [titles.map(&:rotation), axes.map(&:label_rotation)])
        assert_equal([14, 10.5, 409, 1, 8.7], [*titles, axes.first].map { |part| part.font.size })
      end
    end
  end

  test "a rotation or a font size of a chart in the unit of the file is rejected, and kept when a file has it" do
    { rotation: 2_700_000, label_rotation: -360.5 }.each do |key, turn|
      { category_axis: "chart category_axis", value_axis: "chart value_axis" }.each do |axis, name|
        options = key == :rotation ? { axis => { title: { text: "T", key => turn } } } : { axis => { key => turn } }
        expected = "#{name}#{" title" if key == :rotation} #{key}: takes a number from -360 to 360, in degrees, got #{turn}"
        assert_equal(expected, sheet_notes { |s| s.chart(:line, **options) })
        assert_equal(expected, sheet_notes { |s| s.chart(:line) { |c| c.public_send(:"#{axis}=", options.fetch(axis)) } })
      end
    end
    [1400, 0.5, "14"].each do |size|
      { title: "chart title", value_axis: "chart value_axis title" }.each do |part, name|
        title = { text: "T", font: { size: size } }
        message = "#{name} font size: takes a number from 1 to 409, in points, got #{size.inspect}"
        assert_equal(message, sheet_notes { |s| s.chart(:line, part => part == :title ? title : { title: title }) })
      end
    end

    built = one_sheet_with_chart { |s| s.chart(:line, series: [{ values: "S!B1:B1" }], title: { text: "T", rotation: 1, font: { size: 9 } }, value_axis: { label_rotation: 2 }) }
    file = rewrite_entry(Xlsxrb.write(&built), "xl/charts/chart1.xml") { |xml| xml.sub('rot="60000"', 'rot="99999999"').sub('rot="120000"', 'rot="-99999999"').sub('sz="900"', 'sz="400000"') }
    workbook = Xlsxrb.load(StringIO.new(file))
    assert_equal([4000.0, 99_999_999 / 60_000.0], workbook.sheet(0).charts.first.title.then { |title| [title.font.size, title.rotation] })
    assert_equal([], workbook.errors)
    assert_equal([%w[99999999 -99999999 400000]] * 2, [file, Xlsxrb.write(workbook)].map { |bytes| read_part(bytes, "xl/charts/chart1.xml").scan(/(?:rot|sz)="(-?\d+)"/).flatten.sort_by { |number| %w[99999999 -99999999 400000].index(number) } })
  end

  test "an offset or a rotation in the unit of the file is rejected" do
    number = ->(kind, name, value, range, unit) { "Invalid #{kind} #{name}: #{value.inspect} (expected a number from #{range}, in #{unit})" }
    columns = [%i[from_column_offset to_column_offset], [1584.1, 9525, -1, "1"], "0 to 1584", "points"]
    rows = [%i[from_row_offset to_row_offset], [409.6, 9525, -0.5, "1"], "0 to 409.5", "points"]
    turns = [%i[rotation], [2_700_000, 360.5, -361, "45"], "-360 to 360", "degrees"]
    { image: [columns, rows, turns], shape: [columns, rows, turns], chart: [columns, rows] }.each do |kind, limits|
      draw = ->(options) { ->(s) { kind == :image ? s.image(MINIMAL_PNG, **options) : s.public_send(kind, **options) } }
      limits.each do |names, values, range, unit|
        names.product(values).each { |name, value| assert_equal(number.call(kind, name, value, range, unit), sheet_notes(&draw.call({ name => value }))) }
      end
    end
  end

  test "a drawing of a file keeps offsets and rotations outside the ranges of the keywords" do
    definition = lambda do |sheet|
      sheet.image(MINIMAL_PNG, rotation: 90, from_column_offset: 1)
      sheet.shape(text: "x", rotation: 90, from_column_offset: 1)
      sheet.chart(:line, series: [{ values: "S!B1:B1" }], from_column_offset: 1)
    end
    file = rewrite_entry(Xlsxrb.write { |w| w.sheet("S", &definition) }, "xl/drawings/drawing1.xml") do |xml|
      xml.gsub('rot="5400000"', 'rot="2147483647"').gsub("<xdr:colOff>12700<", "<xdr:colOff>99999999<").sub("<xdr:rowOff>0<", "<xdr:rowOff>-9525<")
    end
    workbook = Xlsxrb.load(StringIO.new(file))
    sheet = workbook.sheet(0)
    assert_equal([99_999_999 / 12_700.0] * 3, [sheet.images, sheet.shapes, sheet.charts].map { |items| items.first.from_column_offset })
    assert_equal([2_147_483_647 / 60_000.0, -0.75], [sheet.images.first.rotation, sheet.images.first.from_row_offset])
    assert_equal(['Sheet "S" (index 0): Invalid image from_row_offset: -0.75 (expected a non-negative number of points)'], workbook.errors.map(&:to_s))
    assert_equal(*[file, Xlsxrb.write(workbook)].map { |bytes| read_part(bytes, "xl/drawings/drawing1.xml") })
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    turned = workbook.with(sheets: [sheet.with(images: [], charts: [], shapes: [loaded_with(sheet.shapes.first, rotation: "45")])])
    assert_equal(['Sheet "S" (index 0): shape rotation: takes a finite number, got "45"'], turned.errors.map(&:to_s))
  end

  test "a rotation of the labels of a chart that Excel chooses is read as none" do
    written = Xlsxrb.write do |w|
      w.sheet("S") { |sheet| sheet.chart(:line, series: [{ values: "S!A1:A2" }], category_axis: { label_rotation: 30 }, title: { text: "t", rotation: 0 }) }
    end
    file = rewrite_entry(written, "xl/charts/chart1.xml") { |xml| xml.sub('rot="1800000"', 'rot="-60000000"') }
    chart = Xlsxrb.load(StringIO.new(file)).sheet(0).charts.first
    assert_nil(chart.category_axis.label_rotation)
    assert_equal(0, chart.title.rotation)
    assert_nothing_raised { Xlsxrb::Elements::Chart.new(**chart.to_h) }
  end

  test "an end given with a size is the end of the drawing" do
    file = Xlsxrb.write { |w| w.sheet("S") { |s| s.image(MINIMAL_PNG, width_emu: 1, height_emu: 2, to_column: 3) } }
    image = Xlsxrb.load(StringIO.new(file)).sheet(0).images.first
    assert_equal([3, 10, 1, 2, :one_cell], [image.to_column, image.to_row, image.width_emu, image.height_emu, image.edit_as])
  end

  test "the size of a one-cell anchor is the size of the image" do
    anchor = '<xdr:oneCellAnchor xmlns:xdr="x" xmlns:a="a"><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' \
             '<xdr:ext cx="30" cy="40"/><xdr:pic><xdr:spPr><a:xfrm><a:ext cx="5" cy="6"/></a:xfrm></xdr:spPr></xdr:pic></xdr:oneCellAnchor>'
    listener = Xlsxrb::Ooxml::Reader::DrawingImagesListener.new
    parser = Xlsxrb::Ooxml::XmlParser.sax2_parser(anchor)
    parser.listen(listener)
    parser.parse
    assert_equal([30, 40], listener.images.first.values_at(:cx, :cy))
  end

  test "a size of a drawing is checked and what a file cannot hold beside it raises" do
    %i[image chart shape].each do |kind|
      draw = lambda do |options|
        ->(s) { kind == :image ? s.image(MINIMAL_PNG, **options) : s.public_send(kind, **options) }
      end
      message = "Invalid #{kind} width_emu: -1 (expected non-negative Integer)"
      assert_equal(message, sheet_notes(&draw.call({ width_emu: -1, height_emu: 1 })))
      message = "#{kind} width_emu and height_emu must both be provided together"
      assert_equal(message, sheet_notes(&draw.call({ height_emu: 1 })))
      { to_row_offset: 3, edit_as: :absolute }.each do |key, value|
        message = "#{key}: #{value.inspect} of #{kind} is not written for a drawing with width_emu: and height_emu: and without to_column: and to_row:"
        assert_equal(message, sheet_notes(&draw.call({ width_emu: 1, height_emu: 27_273_042_316_900, key => value })))
      end
      assert_empty(sheet_notes(&draw.call({ width_emu: 1, height_emu: 0, edit_as: :one_cell })).grep(/not written/))
    end
  end

  test "an image without an end and without a size is written with an end" do
    workbook = Xlsxrb.build { |w| w.sheet("S") }
    image = Xlsxrb::Elements::Image.new(filename: "a.png", data: MINIMAL_PNG, from_column: 7, from_row: 1)
    changed = workbook.with(sheets: [workbook.sheet(0).with(images: [image])])
    written = Xlsxrb.load(StringIO.new(Xlsxrb.write(changed))).sheet(0).images.first
    assert_equal([7, 1, 12, 10], [written.from_column, written.from_row, written.to_column, written.to_row])
  end

  test "a shape has no attribute that no file holds, and names what replaces it" do
    shape = Xlsxrb::Elements::Shape.new(preset: :rect)
    { width: "use :width_emu", height: "use :height_emu", left: "use :from_column", top: "use :from_row", type: "a file has no type of a shape; use :preset for its outline" }.each do |key, replacement|
      error = ArgumentError.new("unknown keyword: #{key.inspect} for Xlsxrb::Elements::Shape; #{replacement}")
      assert_raise(error) { Xlsxrb::Elements::Shape.new(preset: :rect, key => 1) }
      assert_raise(error) { shape.with(key => 1) }
      assert_not_respond_to(shape, key)
    end
  end

  test "a sheet is found by a name that is its own in Excel in every setting of a workbook, built and streamed" do
    book = lambda do |w|
      w.sheet("Straße") do |s|
        s.row(%w[Name Total])
        s.row(["a", 1])
        s.print_area = "A1:B2"
      end
      w.sheet("Report") do |s|
        s.row([1])
        s.pivot_table("STRASSE!A1:B2", row_fields: ["Name"], data_fields: ["Total"], destination: "D1")
        s.chart(type: :column, series: [{ name: "strasse!Total", categories: "'Straße'!$A$2:$A$2", values: "'Straße'!$B$2:$B$2" }])
      end
      w.defined_name("_xlnm.Print_Area", "STRASSE!$A$1:$B$1", scope: "STRASSE") if w.is_a?(Xlsxrb::WorkbookBuilder)
      w.active_sheet = "ＲＥＰＯＲＴ"
      w.first_sheet = :report
    end
    built = Xlsxrb.write(Xlsxrb.build(&book))
    streamed = StringIO.new.tap { |io| Xlsxrb.write(io, &book) }.string
    [built, streamed].each do |bytes|
      loaded = Xlsxrb.load(StringIO.new(bytes))
      assert_equal([1, 1], [loaded.active_sheet_index, loaded.first_sheet_index])
      assert_equal([["_xlnm.Print_Area", 0]], loaded.defined_names.map { |name| [name.name, name.local_sheet_id] })
      assert_include(zip_entry(bytes, "xl/charts/chart1.xml"), "<c:f>strasse!Total</c:f>")
      assert_include(zip_entry(bytes, "xl/pivotCache/pivotCacheDefinition1.xml"), 'cacheField name="Total"')
    end
  end

  test "a time in a cell keeps its fraction of a second to the millisecond when it is written and read" do
    moment = Time.utc(2026, 1, 2, 3, 4, 5.6789r)
    given = [moment, DateTime.new(2026, 1, 2, 3, 4, 5.6789r), Xlsxrb.formula("NOW()", cached_value: moment), moment.floor]
    book = ->(w) { w.sheet("S") { |s| given.each { |value| s.row([value]) } } }
    kept = Time.utc(2026, 1, 2, 3, 4, 5.679r)
    [Xlsxrb.write(Xlsxrb.build(&book)), Xlsxrb.write(&book)].each do |bytes|
      loaded = Xlsxrb.load(StringIO.new(bytes))
      [loaded, Xlsxrb.load(StringIO.new(Xlsxrb.write(without_kept_parts(loaded))))].each do |workbook|
        cells = workbook[0].rows.map { |row| row.cells[0] }
        assert_equal([kept, kept, kept, moment.floor], cells.map(&:to_time))
        assert_equal([kept, moment.floor], [cells[0].typed_value, cells[3].typed_value])
        assert_equal(moment.floor(0) + 1, cells[0].to_time.round)
      end
      assert_equal([kept, kept, moment.floor], Xlsxrb.read(StringIO.new(bytes)) { |sheet| break sheet.each.map { |row| row.cells[0] }.values_at(0, 1, 3).map(&:to_time) })
    end
  end
end
