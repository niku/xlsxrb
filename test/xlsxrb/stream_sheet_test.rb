# frozen_string_literal: true

require "test_helper"

class StreamSheetTest < Test::Unit::TestCase
  cover Xlsxrb::StreamSheet

  test "stream_sheet each_row, each_cell, and load into Elements::Worksheet" do
    xml = <<~XML
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData>
          <row r="1">
            <c r="A1"><v>100</v></c>
            <c r="B1" t="s"><v>0</v></c>
          </row>
          <row r="2">
            <c r="A2"><v>200</v></c>
          </row>
        </sheetData>
      </worksheet>
    XML

    sheet = Xlsxrb::StreamSheet.new("DataSheet", xml.b, ["Hello"])

    assert_equal("DataSheet", sheet.name)

    # Enumerators
    assert_instance_of(Enumerator, sheet.each_row)
    assert_instance_of(Enumerator, sheet.each_cell)

    # each_row enumeration
    rows = sheet.each_row.to_a
    assert_equal(2, rows.size)
    assert_equal(0, rows[0].index)
    assert_equal(1, rows[1].index)

    # each_cell enumeration across rows
    cells = sheet.each_cell.to_a
    assert_equal(3, cells.size)
    assert_equal(100, cells[0].value)
    assert_equal("Hello", cells[1].value)
    assert_equal(200, cells[2].value)

    # Enumerable each delegation
    assert_equal(2, sheet.count)
    assert_equal([0, 1], sheet.map(&:index))

    # load into in-memory Worksheet
    ws = sheet.load
    assert_instance_of(Xlsxrb::Elements::Worksheet, ws)
    assert_equal("DataSheet", ws.name)
    assert_equal(100, ws["A1"].value)
    assert_equal("Hello", ws["B1"].value)
    assert_equal(200, ws["A2"].value)
  end

  test "stream_sheet feature accessors: merged_cells, auto_filter, data_validations, conditional_formats" do
    xml = <<~XML
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData/>
        <autoFilter ref="A1:E100"/>
        <mergeCells count="2">
          <mergeCell ref="A1:B2"/>
          <mergeCell ref="C3:D4"/>
        </mergeCells>
        <conditionalFormatting sqref="B2:B20">
          <cfRule type="cellIs" operator="greaterThan">
            <formula>50</formula>
          </cfRule>
        </conditionalFormatting>
        <dataValidations count="1">
          <dataValidation type="list" sqref="C2:C50" allowBlank="1">
            <formula1>"Option1,Option2"</formula1>
          </dataValidation>
        </dataValidations>
      </worksheet>
    XML

    sheet = Xlsxrb::StreamSheet.new("Features", xml.b, [])

    assert_equal(["A1:B2", "C3:D4"], sheet.merged_cells)
    assert_equal("A1:E100", sheet.auto_filter)

    assert_equal(1, sheet.data_validations.size)
    assert_equal("C2:C50", sheet.data_validations.first.sqref)
    assert_equal(:list, sheet.data_validations.first.type)
    assert_true(sheet.data_validations.first.allow_blank?)

    assert_equal(1, sheet.conditional_formats.size)
    assert_equal("B2:B20", sheet.conditional_formats.first.sqref)
    assert_equal(:cell_is, sheet.conditional_formats.first.type)
    assert_equal(:greater_than, sheet.conditional_formats.first.operator)
    assert_equal(["50"], sheet.conditional_formats.first.formulas)
  end

  test "stream_sheet structure metadata: freeze_pane, sheet_view, sheet_properties, sheet_protection, page_setup, page_margins, header_footer, print_options, breaks" do
    xml = <<~XML
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetPr>
          <tabColor rgb="FFFF0000"/>
        </sheetPr>
        <sheetViews>
          <sheetView showGridLines="0" zoomScale="125">
            <pane ySplit="1" xSplit="2" state="frozen"/>
          </sheetView>
        </sheetViews>
        <sheetProtection sheet="1"/>
        <sheetData/>
        <printOptions gridLines="1" headings="1"/>
        <pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
        <pageSetup orientation="landscape" paperSize="9"/>
        <headerFooter>
          <oddHeader>&amp;CHeader</oddHeader>
        </headerFooter>
        <rowBreaks count="1"><brk id="10" max="16383" man="1"/></rowBreaks>
        <colBreaks count="1"><brk id="5" max="1048575" man="1"/></colBreaks>
      </worksheet>
    XML

    sheet = Xlsxrb::StreamSheet.new("Structure", xml.b, [])

    assert_equal({ tab_color: { rgb: "FFFF0000" } }, sheet.sheet_properties.to_h)
    assert_equal({ show_grid_lines: false, zoom_scale: 125 }, sheet.sheet_view.to_h)
    assert_equal({ row: 1, column: 2, state: :frozen }, sheet.freeze_pane.to_h)
    assert_equal({ sheet: true }, sheet.sheet_protection.to_h)
    assert_equal({ grid_lines: true, headings: true }, sheet.print_options.to_h)
    assert_equal({ left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 }, sheet.page_margins.to_h)
    assert_equal({ orientation: :landscape, paper_size: 9 }, sheet.page_setup.to_h)
    assert_equal({ odd_header: "&CHeader" }, sheet.header_footer.to_h)
    assert_equal([{ id: 10, max: 16_383, manual: true }], sheet.row_breaks.map(&:to_h))
    assert_equal([{ id: 5, max: 1_048_575, manual: true }], sheet.column_breaks.map(&:to_h))

    # Propagation to Elements::Worksheet via load
    ws = sheet.load
    assert_equal(sheet.sheet_properties, ws.sheet_properties)
    assert_equal(sheet.sheet_view, ws.sheet_view)
    assert_equal(sheet.freeze_pane, ws.freeze_pane)
    assert_equal(sheet.sheet_protection, ws.sheet_protection)
    assert_equal(sheet.print_options, ws.print_options)
    assert_equal(sheet.page_margins, ws.page_margins)
    assert_equal(sheet.page_setup, ws.page_setup)
    assert_equal(sheet.header_footer, ws.header_footer)
    assert_equal(sheet.row_breaks, ws.row_breaks)
    assert_equal(sheet.column_breaks, ws.column_breaks)
  end

  test "stream_sheet visibility state and propagation to in-memory Worksheet on load" do
    xml = <<~XML
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData/>
      </worksheet>
    XML

    default_sheet = Xlsxrb::StreamSheet.new("Visible", xml.b, [])
    assert_equal(:visible, default_sheet.state)
    assert_true(default_sheet.visible?)
    assert_false(default_sheet.hidden?)
    assert_equal(:visible, default_sheet.load.state)
    assert_true(default_sheet.load.visible?)

    hidden_sheet = Xlsxrb::StreamSheet.new("Hidden", xml.b, [], state: :hidden)
    assert_equal(:hidden, hidden_sheet.state)
    assert_false(hidden_sheet.visible?)
    assert_true(hidden_sheet.hidden?)
    assert_equal(:hidden, hidden_sheet.load.state)
    assert_true(hidden_sheet.load.hidden?)

    very_hidden_sheet = Xlsxrb::StreamSheet.new("VeryHidden", xml.b, [], state: :very_hidden)
    assert_equal(:very_hidden, very_hidden_sheet.state)
    assert_false(very_hidden_sheet.visible?)
    assert_true(very_hidden_sheet.hidden?)
    assert_equal(:very_hidden, very_hidden_sheet.load.state)
    assert_true(very_hidden_sheet.load.hidden?)
  end

  test "stream_sheet hyperlinks and hyperlink lookup" do
    xml = <<~XML
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData>
          <row r="1">
            <c r="A1" t="str"><v>Link</v></c>
          </row>
        </sheetData>
        <hyperlinks>
          <hyperlink ref="A1" location="Sheet2!A1" display="Go to Sheet2" tooltip="Click"/>
          <hyperlink ref="B2" location="Sheet1!C3"/>
        </hyperlinks>
      </worksheet>
    XML

    sheet = Xlsxrb::StreamSheet.new("Links", xml.b, [])
    assert_equal(2, sheet.hyperlinks.size)
    assert_equal({ location: "Sheet2!A1", display: "Go to Sheet2", tooltip: "Click" }, sheet.hyperlink("A1").to_h)
    assert_equal({ location: "Sheet1!C3" }, sheet.hyperlink("B2").to_h)
    assert_nil(sheet.hyperlink("C3"))

    # A column is read as Elements::Worksheet reads it, without a warning.
    ws = sheet.load
    warnings = capture_warnings do
      [sheet, ws].each do |source|
        assert_equal({ location: "Sheet1!C3" }, source.hyperlink(1, "B").to_h)
        assert_nil(source.hyperlink(0, 16_384))
      end
    end
    assert_equal("", warnings)
    [sheet, ws].each do |source|
      warnings = capture_warnings { assert_equal({ location: "Sheet1!C3" }, source.hyperlink(1, "1").to_h) }
      assert_match(/The column "1" is taken as the index 1, which is column B/, warnings)
    end

    assert_equal(2, ws.hyperlinks.size)
    assert_equal({ location: "Sheet2!A1", display: "Go to Sheet2", tooltip: "Click" }, ws.hyperlink("A1").to_h)
    assert_true(ws["A1"].hyperlink?)
    assert_equal("Sheet2!A1", ws["A1"].url)
    assert_equal({ location: "Sheet2!A1", display: "Go to Sheet2", tooltip: "Click" }, ws["A1"].hyperlink.to_h)
  end

  test "stream_sheet comments without zip_reader returns empty and nil lookup" do
    sheet = Xlsxrb::StreamSheet.new("NoComments", "<worksheet><sheetData/></worksheet>".b, [])
    assert_equal([], sheet.comments)
    assert_nil(sheet.comment("A1"))
    assert_equal({}, sheet.comments_by_ref)

    ws = sheet.load
    assert_equal([], ws.comments)
    assert_nil(ws.comment("A1"))
  end

  test "stream_sheet formatted_value lookups and raw_values on StreamRow" do
    xml = <<~XML
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData>
          <row r="1">
            <c r="A1" s="1"><v>1042</v></c>
            <c r="B1"><f>A1*2</f><v>2084</v></c>
          </row>
        </sheetData>
      </worksheet>
    XML

    styles = {
      cell_xfs: [
        { num_fmt_id: 0 },
        { num_fmt_id: 4 } # #,##0.00
      ]
    }

    sheet = Xlsxrb::StreamSheet.new("Data", xml.b, [], styles, zip_reader: nil)
    assert_equal(styles, sheet.styles)

    row = sheet.each_row.first
    cell_a1 = row["A"]
    assert_not_nil(cell_a1)
    assert_equal("1042", cell_a1.raw_value)
    assert_equal("#,##0.00", cell_a1.number_format)
    assert_equal("1,042.00", cell_a1.formatted_value)

    assert_equal([1042, 2084], row.values)
    assert_equal(%w[1042 2084], row.raw_values)
    assert_equal(["1,042.00", "2084"], row.formatted_values)
    assert_equal([nil, "A1*2"], row.formula_expressions)

    # load into in-memory Worksheet
    ws = sheet.load
    assert_equal(styles, ws.styles)
    assert_equal("1,042.00", ws["A1"].formatted_value)
    assert_equal("1,042.00", ws.formatted_value("A1"))
    assert_equal("1,042.00", ws.formatted_value(0, 0))
    assert_equal("2084", ws.formatted_value("B1"))
    assert_nil(ws.formatted_value("C1"))
    assert_equal(%w[1042 2084], ws.rows.first.raw_values)
    assert_equal(["1,042.00", "2084"], ws.rows.first.formatted_values)
  end

  test "stream_sheet supports date1904 system flag" do
    xml = <<~XML
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData>
          <row r="1">
            <c r="A1"><v>0</v></c>
          </row>
        </sheetData>
      </worksheet>
    XML

    sheet1900 = Xlsxrb::StreamSheet.new("Sheet1900", xml.b, [], date1904: false)
    assert_equal(false, sheet1900.date1904?)
    row1900 = sheet1900.each_row.first
    assert_equal(false, row1900.date1904?)
    assert_equal(false, row1900.cells.first.date1904?)
    assert_equal(Date.new(1899, 12, 31), row1900.cells.first.to_date)

    sheet1904 = Xlsxrb::StreamSheet.new("Sheet1904", xml.b, [], date1904: true)
    assert_equal(true, sheet1904.date1904?)
    row1904 = sheet1904.each_row.first
    assert_equal(true, row1904.date1904?)
    assert_equal(true, row1904.cells.first.date1904?)
    assert_equal(Date.new(1904, 1, 1), row1904.cells.first.to_date)

    ws1904 = sheet1904.load
    assert_equal(true, ws1904.date1904?)
    assert_equal(Date.new(1904, 1, 1), ws1904["A1"].to_date)
  end

  test "stream_sheet exposes dimension and bounds" do
    xml = <<~XML
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <dimension ref="A1:Z50000"/>
        <sheetData>
          <row r="1"><c r="A1"><v>1</v></c></row>
        </sheetData>
      </worksheet>
    XML

    sheet = Xlsxrb::StreamSheet.new("Sheet1", xml.b, [])
    assert_equal("A1:Z50000", sheet.dimension)
    assert_equal(0..49_999, sheet.row_range)
    assert_equal(0..25, sheet.column_range)

    ws = sheet.load
    assert_equal("A1:Z50000", ws.dimension)
  end

  test "stream_sheet dimension bounds with non-A1 range and single cell" do
    xml_range = <<~XML
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <dimension ref="B2:D10"/>
        <sheetData/>
      </worksheet>
    XML
    sheet_range = Xlsxrb::StreamSheet.new("RangeSheet", xml_range.b, [])
    assert_equal("B2:D10", sheet_range.dimension)
    assert_equal(Xlsxrb::Elements::DimensionBounds.new(min_row: 1, max_row: 9, min_column: 1, max_column: 3), sheet_range.dimension_bounds)
    assert_same(sheet_range.dimension_bounds, sheet_range.dimension_bounds)
    assert_equal(1..9, sheet_range.row_range)
    assert_equal(1..3, sheet_range.column_range)

    xml_single = <<~XML
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <dimension ref="C5"/>
        <sheetData/>
      </worksheet>
    XML
    sheet_single = Xlsxrb::StreamSheet.new("SingleSheet", xml_single.b, [])
    assert_equal("C5", sheet_single.dimension)
    assert_equal(Xlsxrb::Elements::DimensionBounds.new(min_row: 4, max_row: 4, min_column: 2, max_column: 2), sheet_single.dimension_bounds)
    assert_equal(4..4, sheet_single.row_range)
    assert_equal(2..2, sheet_single.column_range)
  end

  test "stream_sheet dimension bounds are nil when the dimension is not a cell range" do
    ["INVALID", "INVALID:B2", "A1:INVALID", "A1:B2:C3", "A1:"].each do |ref|
      xml = %(<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="#{ref}"/><sheetData/></worksheet>)
      sheet = Xlsxrb::StreamSheet.new("Sheet", xml.b, [])
      assert_equal(ref, sheet.dimension)
      assert_nil(sheet.dimension_bounds, ref)
      assert_nil(sheet.row_range, ref)
      assert_nil(sheet.column_range, ref)
    end

    no_dimension = Xlsxrb::StreamSheet.new("Sheet", %(<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>).b, [])
    assert_nil(no_dimension.dimension_bounds)
  end

  test "stream_sheet dimension handles missing and malformed tags" do
    xml_missing = <<~XML
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData/>
      </worksheet>
    XML
    sheet_missing = Xlsxrb::StreamSheet.new("Missing", xml_missing.b, [])
    assert_nil(sheet_missing.dimension)
    assert_nil(sheet_missing.row_range)
    assert_nil(sheet_missing.column_range)

    xml_malformed = <<~XML
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <dimension ref="NOT_A_VALID_REF"/>
        <sheetData/>
      </worksheet>
    XML
    sheet_malformed = Xlsxrb::StreamSheet.new("Malformed", xml_malformed.b, [])
    assert_equal("NOT_A_VALID_REF", sheet_malformed.dimension)
    assert_nil(sheet_malformed.row_range)
    assert_nil(sheet_malformed.column_range)

    # Explicit dimension keyword argument
    sheet_explicit = Xlsxrb::StreamSheet.new("Explicit", xml_missing.b, [], dimension: "X1:Y2")
    assert_equal("X1:Y2", sheet_explicit.dimension)
    assert_equal(0..1, sheet_explicit.row_range)
    assert_equal(23..24, sheet_explicit.column_range)
  end

  test "stream_sheet lazily extracts dimension from chunk supplier without reading later chunks" do
    chunks = [
      "<worksheet><dimension ref=\"A1:F30\"/><sheetData>",
      "<row r=\"1\"><c r=\"A1\"><v>val</v></c></row>",
      "</sheetData></worksheet>"
    ]
    chunks_read = 0
    supplier = lambda do |&blk|
      chunks.each do |c|
        chunks_read += 1
        blk.call(c)
      end
    end

    sheet = Xlsxrb::StreamSheet.new("Supplier", supplier, [])
    assert_equal("A1:F30", sheet.dimension)
    assert_equal(0..29, sheet.row_range)
    assert_equal(0..5, sheet.column_range)
    # Stopped on first chunk where dimension and sheetData appeared
    assert_equal(1, chunks_read)
  end

  test "stream_sheet each_row_values yields row value arrays directly without allocating Cell objects" do
    xml = <<~XML
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData>
          <row r="1">
            <c r="A1"><v>10</v></c>
            <c r="B1" t="s"><v>0</v></c>
          </row>
          <row r="2">
            <c r="A2" s="1"><v>44927</v></c>
            <c r="C2"><v>30</v></c>
          </row>
        </sheetData>
      </worksheet>
    XML

    styles = Xlsxrb::Elements::Styles.new({
                                            cell_xfs: [
                                              { num_fmt_id: 0 },
                                              { num_fmt_id: 14 }
                                            ]
                                          })

    sheet = Xlsxrb::StreamSheet.new("Data", xml.b, ["hello"], styles, zip_reader: nil)

    enum = sheet.each_row_values
    assert_kind_of(Enumerator, enum)
    assert_equal([[10, "hello"], [44_927, nil, 30]], enum.to_a)

    collected = []
    sheet.each_row_values { |row_vals| collected << row_vals }
    assert_equal([[10, "hello"], [44_927, nil, 30]], collected)

    typecast_collected = []
    sheet.each_row_values(type_cast: true) { |row_vals| typecast_collected << row_vals }
    assert_equal([[10, "hello"], [Date.new(2023, 1, 1), nil, 30]], typecast_collected)

    # Coordinate access on loaded Worksheet
    ws = sheet.load
    assert_equal(10, ws["A1"].value)
    assert_equal("hello", ws["B1"].value)
    assert_equal(10, ws[0, 0].value)
    assert_equal("hello", ws[0, "B"].value)
    assert_nil(ws["Z99"])
    assert_nil(ws[99, 0])
  end

  test "stream_sheet trim_empty_rows omits trailing empty rows while preserving inner empty rows" do
    xml = <<~XML
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData>
          <row r="1">
            <c r="A1" t="str"><v>Row1</v></c>
          </row>
          <row r="2">
            <c r="A2"/>
          </row>
          <row r="3">
            <c r="A3" t="str"><v>Row3</v></c>
          </row>
          <row r="4">
            <c r="A4"/>
          </row>
          <row r="5">
          </row>
        </sheetData>
      </worksheet>
    XML

    sheet_default = Xlsxrb::StreamSheet.new("Data", xml.b, [])
    assert_equal(5, sheet_default.each_row.to_a.size)
    assert_equal([["Row1"], [nil], ["Row3"], [nil], []], sheet_default.each_row_values.to_a)

    sheet_trimmed = Xlsxrb::StreamSheet.new("Data", xml.b, [], trim_empty_rows: true)
    rows_trimmed = sheet_trimmed.each_row.to_a
    assert_equal(3, rows_trimmed.size)
    assert_equal(0, rows_trimmed[0].index)
    assert_equal(1, rows_trimmed[1].index)
    assert_equal(2, rows_trimmed[2].index)
    assert_equal([["Row1"], [nil], ["Row3"]], sheet_trimmed.each_row_values.to_a)

    assert_equal(5, sheet_trimmed.each_row(trim_empty_rows: false).to_a.size)
    assert_equal(3, sheet_default.each_row(trim_empty_rows: true).to_a.size)
    assert_equal([["Row1"], [nil], ["Row3"]], sheet_default.each_row_values(trim_empty_rows: true).to_a)
  end

  test "stream_sheet trim_empty_rows on sheet with only empty rows yields empty array" do
    xml = <<~XML
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData>
          <row r="1">
          </row>
          <row r="2"><c r="A2"/></row>
          <row r="3"></row>
        </sheetData>
      </worksheet>
    XML

    sheet = Xlsxrb::StreamSheet.new("Empty", xml.b, [], trim_empty_rows: true)
    assert_equal([], sheet.each_row.to_a)
    assert_equal([], sheet.each_row_values.to_a)
  end

  test "stream_sheet parses row metadata attributes collapsed, hidden, customHeight, outlineLevel" do
    xml = <<~XML
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData>
          <row r="1" ht="28.5" customHeight="1" hidden="true" collapsed="true" outlineLevel="2">
            <c r="A1"><v>100</v></c>
          </row>
          <row r="2" collapsed="1" hidden="1">
            <c r="A2"><v>200</v></c>
          </row>
        </sheetData>
      </worksheet>
    XML

    sheet = Xlsxrb::StreamSheet.new("MetaSheet", xml.b, [])
    rows = sheet.each_row.to_a
    assert_equal(2, rows.size)

    r1 = rows[0]
    assert_equal(0, r1.index)
    assert_in_delta(28.5, r1.height)
    assert_true(r1.custom_height?)
    assert_true(r1.hidden?)
    assert_true(r1.collapsed?)
    assert_equal(2, r1.outline_level)

    r2 = rows[1]
    assert_equal(1, r2.index)
    assert_nil(r2.height)
    assert_false(r2.custom_height?)
    assert_true(r2.hidden?)
    assert_true(r2.collapsed?)
    assert_nil(r2.outline_level)

    # Test conversion to Elements::Worksheet
    ws = sheet.load
    ws_rows = ws.rows
    assert_equal(2, ws_rows.size)
    assert_true(ws_rows[0].collapsed?)
    assert_true(ws_rows[0].hidden?)
    assert_in_delta(28.5, ws_rows[0].height)
    assert_true(ws_rows[1].collapsed?)
  end

  test "StreamWriter and Elements::Worksheet roundtrip row collapsed metadata" do
    buffer = StringIO.new
    Xlsxrb.write(buffer) do |wb|
      wb.sheet("CollapsedSheet") do |s|
        s.row(["Header"], collapsed: true, hidden: true, height: 35.0, outline_level: 1)
        s.row(["Data"], collapsed: false)
      end
    end

    buffer.rewind
    Xlsxrb.read(buffer) do |sheet|
      rows = sheet.each_row.to_a
      assert_equal(2, rows.size)
      assert_true(rows[0].collapsed?)
      assert_true(rows[0].hidden?)
      assert_in_delta(35.0, rows[0].height)
      assert_equal(1, rows[0].outline_level)
      assert_false(rows[1].collapsed?)
      assert_false(rows[1].hidden?)
    end
  end

  test "stream_sheet and elements worksheet configurable sparse vs padded row and cell iteration" do
    xml = <<~XML
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData>
          <row r="1">
            <c r="A1"><v>10</v></c>
            <c r="C1"><v>30</v></c>
          </row>
          <row r="3">
            <c r="B3" t="s"><v>0</v></c>
          </row>
        </sheetData>
      </worksheet>
    XML

    # 1. Default (sparse)
    sheet = Xlsxrb::StreamSheet.new("Sparse", xml.b, ["Hello"])

    rows = sheet.each_row.to_a
    assert_equal(2, rows.size)
    assert_equal(0, rows[0].index)
    assert_equal(2, rows[1].index)
    assert_equal(2, rows[0].cells.size)
    assert_equal([10, nil, 30], rows[0].values)
    assert_equal([nil, "Hello"], rows[1].values)

    # 2. Padded rows only
    padded_rows = sheet.each_row(pad_empty_rows: true).to_a
    assert_equal(3, padded_rows.size)
    assert_equal(0, padded_rows[0].index)
    assert_equal(1, padded_rows[1].index)
    assert_equal(2, padded_rows[2].index)
    assert_true(padded_rows[1].empty?)
    assert_equal([], padded_rows[1].cells)

    # 3. Padded cells only
    sheet_padded_cells = Xlsxrb::StreamSheet.new("PaddedCells", xml.b, ["Hello"], pad_empty_cells: true)
    p_rows = sheet_padded_cells.each_row.to_a
    assert_equal(2, p_rows.size)
    assert_equal(3, p_rows[0].cells.size) # A1, B1 (nil), C1
    assert_equal(10, p_rows[0].cells[0].value)
    assert_nil(p_rows[0].cells[1].value)
    assert_equal(30, p_rows[0].cells[2].value)
    assert_equal(2, p_rows[1].cells.size) # A3 (nil), B3
    assert_nil(p_rows[1].cells[0].value)
    assert_equal("Hello", p_rows[1].cells[1].value)

    # 4. Both padded rows and padded cells
    both_rows = sheet.each_row(pad_empty_rows: true, pad_empty_cells: true).to_a
    assert_equal(3, both_rows.size)
    assert_equal(3, both_rows[0].cells.size)
    assert_equal(0, both_rows[1].cells.size)
    assert_equal(2, both_rows[2].cells.size)

    # 5. elements Worksheet load inherits and respects padding
    ws = sheet_padded_cells.load
    assert_equal([true, false], ws.to_h.values_at(:pad_empty_cells, :pad_empty_rows))

    ws_both = ws.each_row(pad_empty_rows: true, pad_empty_cells: true).to_a
    assert_equal(3, ws_both.size)
    assert_equal(0, ws_both[0].index)
    assert_equal(1, ws_both[1].index)
    assert_equal(2, ws_both[2].index)
    assert_equal(3, ws_both[0].cells.size)
    assert_equal(10, ws_both[0][0].value)
    assert_nil(ws_both[0][1].value)
    assert_equal(30, ws_both[0][2].value)
    assert_equal([10, nil, 30], ws.rows[0].values)

    # 6. each_row_values with padding
    vals = sheet.each_row_values(pad_empty_rows: true).to_a
    assert_equal(3, vals.size)
    assert_equal([10, nil, 30], vals[0])
    assert_equal([], vals[1])
    assert_equal([nil, "Hello"], vals[2])
  end

  test "StreamSheet reports the row iteration options until 0.4.0 and warns when asked" do
    omit "Compares the line a warning names, which is the wrapper's under RBS runtime checks" if defined?(RBS::Test)

    xml = %(<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="B1"><v>1</v></c></row></sheetData></worksheet>)
    plain = Xlsxrb::StreamSheet.new("S", xml.b, [])
    %i[trim_empty_rows pad_empty_rows pad_empty_cells].each do |name|
      sheet = Xlsxrb::StreamSheet.new("S", xml.b, [], name => true)
      asked = nil
      line = __LINE__ + 1
      warnings = capture_warnings { asked = [sheet.public_send(:"#{name}?"), plain.public_send(:"#{name}?")] }
      message = "[Xlsxrb DEPRECATION] StreamSheet##{name}? is deprecated and will be removed in 0.4.0; pass #{name}: to each, each_row, each_cell, or each_row_values.\n"
      assert_equal("#{__FILE__}:#{line}: warning: #{message}" * 2, warnings)
      assert_equal([true, false], asked)
    end
  end

  test "stream_sheet keeps the cell that follows a self-closing empty cell" do
    xml = <<~XML
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData>
          <row r="1"><c r="A1" s="1"/><c r="B1" s="7" t="s"><v>0</v></c><c r="C1" s="8"/></row>
          <row r="2"><c r="A2" s="2"/><c r="B2" s="2"><v>1</v></c><c r="C2" s="2" t="s"><v>0</v></c></row>
        </sheetData>
      </worksheet>
    XML

    sheet = Xlsxrb::StreamSheet.new("Data", xml.b, ["Title"])

    assert_equal([[nil, "Title", nil], [nil, 1, "Title"]], sheet.each_row.map(&:values))
    assert_equal([[nil, "Title", nil], [nil, 1, "Title"]], sheet.each_row.map { |row| row.cells.map(&:value) })
    assert_equal("Title", sheet.load["B1"].value)
    assert_equal(1, sheet.load["B2"].value)
  end

  test "stream_sheet places a row-leading multi-letter column reference in its own column" do
    xml = <<~XML
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData>
          <row r="1"><c r="AB1"><v>5</v></c></row>
        </sheetData>
      </worksheet>
    XML

    sheet = Xlsxrb::StreamSheet.new("Data", xml.b, [])

    assert_equal(27, sheet.each_row.first.values.index(5))
    assert_equal([27], sheet.each_row.first.cells.map(&:column_index))
  end

  test "stream_sheet reads numeric cells strictly" do
    xml = <<~XML
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData>
          <row r="1"><c r="A1"><v>1E-3</v></c><c r="B1"><v></v></c><c r="C1"><v>1500</v></c><c r="D1" t="inlineStr"></c></row>
          <row r="2"><c r="A2" t="n"><v>abc</v></c></row>
          <row r="3"><c r="A3"><v>text_without_t</v></c></row>
        </sheetData>
      </worksheet>
    XML

    sheet = Xlsxrb::StreamSheet.new("Data", xml.b, [])
    first, second, third = sheet.each_row.to_a

    assert_equal([0.001, nil, 1500, nil], first.values)
    assert_equal([0.001, nil, 1500, nil], first.cells.map(&:value))
    assert_raise_with_message(Xlsxrb::ParseError, /"abc"/) { second.values }
    assert_raise_with_message(Xlsxrb::ParseError, /"abc"/) { second.cells }
    assert_equal(["text_without_t"], third.values)
    assert_equal(["text_without_t"], third.cells.map(&:value))
  end

  test "stream_sheet excludes phonetic readings from inline strings and shared strings" do
    sst_xml = <<~XML
      <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1">
        <si><t>部門1</t><rPh sb="0" eb="2"><t xml:space="preserve">ブモン </t></rPh><phoneticPr fontId="6"/></si>
      </sst>
    XML
    xml = <<~XML
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData>
          <row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="inlineStr"><is><t>東京</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh></is></c></row>
        </sheetData>
      </worksheet>
    XML

    shared_strings = Xlsxrb::Ooxml::SharedStringsParser.parse(sst_xml)
    sheet = Xlsxrb::StreamSheet.new("Data", xml.b, shared_strings)

    assert_equal(["部門1"], shared_strings)
    assert_equal(%w[部門1 東京], sheet.each_row.first.values)
    assert_equal(%w[部門1 東京], sheet.each_row.first.cells.map(&:value))
  end

  test "StreamSheet returns frozen values and stays unfrozen itself" do
    png = "\x89PNG\r\n\x1A\n".b + ("\x00".b * 8)
    buffer = StringIO.new
    Xlsxrb.write(buffer) do |wb|
      wb.sheet("Data") do |s|
        s.column(0, width: 12)
        s.outline_properties = { summary_below: false }
        s.print_area = "A1:B2"
        s.row(["a", 1])
        s.row(["b", 2])
        s.merge("C1:D1")
        s.auto_filter = "A1:B2"
        s.cell_watch("A1")
        s.image(png, extension: "png", from_column: 6, from_row: 0, to_column: 8, to_row: 4)
        s.threaded_comment("B2", "one", author: "Reviewer")
        s.hyperlink("A1", "https://example.com")
      end
      wb.sheet("Plain") { |s| s.row([1]) }
    end

    seen = []
    Xlsxrb.read(StringIO.new(buffer.string)) do |sheet|
      seen << sheet.name
      assert_false(sheet.frozen?)
      %i[name dimension hyperlinks images merged_cells auto_filter outline_properties cell_watches columns print_area errors unmapped_data
         comments threaded_comments threaded_comments_by_ref].each do |reader|
        assert_true(Ractor.shareable?(sheet.public_send(reader)), "#{sheet.name} #{reader}")
      end
      [sheet.images_at("G1"), sheet.images_at("Z9"), sheet.threaded_comments_at("B2"), sheet.threaded_comments_at("Z9")].each { |value| assert_true(Ractor.shareable?(value), value.inspect) }
      assert_equal([[], {}], [sheet.errors, sheet.unmapped_data])
      next unless sheet.name == "Data"

      assert_equal([["A1"], ["C1:D1"], "A1:B2", Xlsxrb::Elements::OutlineProperties.new(summary_below: false), ["A1"], "A1:B2"],
                   [sheet.hyperlinks.keys, sheet.merged_cells, sheet.auto_filter, sheet.outline_properties, sheet.cell_watches, sheet.print_area])
      assert_equal([[0], 1, 1, ["one"], ["B2"], []],
                   [sheet.columns.map(&:index), sheet.images.size, sheet.images_at("G1").size, sheet.threaded_comments_at("B2").map(&:text), sheet.threaded_comments_by_ref.keys, sheet.threaded_comments_at("Z9")])
    end
    assert_equal(%w[Data Plain], seen)

    dimension = Xlsxrb::StreamSheet.new("S", %(<worksheet><dimension ref="A1:B2"/><sheetData/></worksheet>).b, []).dimension
    assert_equal(["A1:B2", true], [dimension, dimension.frozen?])
  end
end
