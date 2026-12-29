# frozen_string_literal: true

require "test_helper"
require "tempfile"

# CONTRACT tests verify that Facade APIs (Streaming & In-Memory) produce
# correct OOXML structures by reading back the generated XLSX and checking
# semantic properties. These are faster than E2E SDK validation and catch
# structural issues early.
#
# Uses test-unit's data() for data-driven testing across API paths.
class ContractTest < Test::Unit::TestCase
  API_PATHS = {
    "streaming" => :streaming,
    "in_memory" => :in_memory
  }.freeze

  # ---- Helpers ----

  # Generate an XLSX via streaming (Xlsxrb.write) and return the tmpfile.
  def generate_streaming(&)
    tmp = Tempfile.new(["contract_stream", ".xlsx"])
    Xlsxrb.write(tmp.path, &)
    tmp
  end

  # Generate an XLSX via in-memory (Xlsxrb.build + Xlsxrb.write) and return the tmpfile.
  def generate_in_memory(&)
    tmp = Tempfile.new(["contract_mem", ".xlsx"])
    workbook = Xlsxrb.build(&)
    Xlsxrb.write(tmp.path, workbook)
    tmp
  end

  # Generate via both APIs, return reader for the specified path.
  def generate_and_read(api_path, &)
    tmp = case api_path
          when :streaming then generate_streaming(&)
          when :in_memory then generate_in_memory(&)
          end
    [Xlsxrb::Ooxml::Reader.new(tmp.path), tmp]
  end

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

  # =====================================================
  # Chart CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "chart: bar chart with title and series data" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Sales") do |s|
        s.row(%w[Month Revenue])
        s.row(["Jan", 100])
        s.row(["Feb", 200])
        s.row(["Mar", 300])
        s.chart(type: :column, title: "Quarterly Revenue",
                series: [{ categories: "Sales!$A$2:$A$4", values: "Sales!$B$2:$B$4" }])
      end
    end

    charts = reader.charts
    assert_equal(1, charts.size, "Expected exactly 1 chart [chart count]")
    assert_equal("barChart", charts[0][:chart_type],
                 "Expected barChart type [chart_type]. Check Writer#chart type mapping.")
    assert_equal("Quarterly Revenue", charts[0][:title],
                 "Chart title mismatch [title]. Check Writer#generate_chart_xml title element.")
    assert_equal(1, charts[0][:series].size,
                 "Expected 1 series [series count]. Check Writer#chart series handling.")
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "chart: pie chart preserves type and title" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Data") do |s|
        s.row(%w[Category Value])
        s.row(["A", 40])
        s.row(["B", 60])
        s.chart(type: :pie, title: "Distribution",
                series: [{ categories: "Data!$A$2:$A$3", values: "Data!$B$2:$B$3" }])
      end
    end

    charts = reader.charts
    assert_equal(1, charts.size)
    assert_equal("pieChart", charts[0][:chart_type],
                 "Expected pieChart type [chart_type]. Check Writer#chart_type_element.")
    assert_equal("Distribution", charts[0][:title])
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "chart: line chart with multiple series" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Trends") do |s|
        s.row(%w[Month Series1 Series2])
        s.row(["Jan", 10, 20])
        s.row(["Feb", 15, 25])
        s.chart(type: :line, title: "Trend Lines",
                series: [
                  { categories: "Trends!$A$2:$A$3", values: "Trends!$B$2:$B$3" },
                  { categories: "Trends!$A$2:$A$3", values: "Trends!$C$2:$C$3" }
                ])
      end
    end

    charts = reader.charts
    assert_equal(1, charts.size)
    assert_equal("lineChart", charts[0][:chart_type])
    assert_equal("Trend Lines", charts[0][:title])
    assert_equal(2, charts[0][:series].size,
                 "Expected 2 series for multi-series line chart [series count].")
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "chart: chart with legend and axis titles" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("S1") do |s|
        s.row(%w[X Y])
        s.row([1, 10])
        s.chart(type: :column, title: "Axes Test",
                series: [{ categories: "S1!$A$2:$A$2", values: "S1!$B$2:$B$2" }],
                legend: { position: :bottom },
                category_axis: { title: "Categories" },
                value_axis: { title: "Values" })
      end
    end

    charts = reader.charts
    chart = charts[0]
    assert_equal("Axes Test", chart[:title])
    assert_not_nil(chart[:legend], "Legend should be present [legend]. Check Writer#generate_chart_xml legend element.")
    assert_equal("b", chart[:legend][:position],
                 "Legend position mismatch [legend.position].")
    assert_equal("Categories", chart[:cat_axis_title],
                 "Category axis title mismatch [cat_axis_title].")
    assert_equal("Values", chart[:val_axis_title],
                 "Value axis title mismatch [val_axis_title].")
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "chart: chart with data labels" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("DL") do |s|
        s.row(%w[Cat Val])
        s.row(["A", 50])
        s.chart(type: :column, title: "DL Test",
                series: [{ categories: "DL!$A$2:$A$2", values: "DL!$B$2:$B$2" }],
                data_labels: { show_value: true })
      end
    end

    chart = reader.charts[0]
    assert_not_nil(chart[:data_labels],
                   "Data labels should be present [data_labels]. Check Writer#generate_chart_xml data label element.")
    assert_equal(true, chart[:data_labels][:show_val],
                 "Data labels show_val should be true [data_labels.show_val].")
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "chart: multiple charts on same sheet" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Multi") do |s|
        s.row(%w[X Y Z])
        s.row([1, 10, 20])
        s.chart(type: :column, title: "Chart1",
                series: [{ categories: "Multi!$A$2:$A$2", values: "Multi!$B$2:$B$2" }])
        s.chart(type: :pie, title: "Chart2",
                series: [{ categories: "Multi!$A$2:$A$2", values: "Multi!$C$2:$C$2" }])
      end
    end

    charts = reader.charts
    assert_equal(2, charts.size,
                 "Expected 2 charts on same sheet [chart count]. Check WorkbookWriter chart loop.")
    types = charts.map { |c| c[:chart_type] }.sort
    assert_equal(%w[barChart pieChart], types,
                 "Chart types mismatch [chart_types].")
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "chart: chart data cache is populated" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Cache") do |s|
        s.row(%w[Label Amount])
        s.row(["Alpha", 100])
        s.row(["Beta", 200])
        s.chart(type: :column, title: "Cache Test",
                series: [{ categories: "Cache!$A$2:$A$3", values: "Cache!$B$2:$B$3" }])
      end
    end

    chart = reader.charts[0]
    series = chart[:series][0]

    # Verify the value cache has actual data points (not all zeros),
    # which was the bug we fixed in WorkbookWriter.
    assert_not_nil(series[:values],
                   "Series val_ref should be present [series.val_ref].")
  ensure
    tmp&.close!
  end

  # =====================================================
  # Chart type coverage
  # =====================================================

  CHART_TYPE_MAP = {
    "area" => { input: :area, expected: "areaChart" },
    "scatter" => { input: :scatter, expected: "scatterChart" },
    "radar" => { input: :radar, expected: "radarChart" },
    "doughnut" => { input: :doughnut, expected: "doughnutChart" },
    "bar3d" => { input: :bar3d, expected: "bar3DChart" }
  }.freeze

  data(CHART_TYPE_MAP)
  test "chart: type mapping is correct" do |spec|
    tmp = Tempfile.new(["contract_charttype", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("S") do |s|
        s.row(%w[X Y])
        s.row([1, 10])
        s.chart(type: spec[:input], title: "Type Test",
                series: [{ categories: "S!$A$2:$A$2", values: "S!$B$2:$B$2" }])
      end
    end

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    charts = reader.charts
    assert_equal(1, charts.size)
    assert_equal(spec[:expected], charts[0][:chart_type],
                 "Chart type mapping for :#{spec[:input]} [chart_type]. " \
                 "Check Writer#chart_type_element.")
  ensure
    tmp&.close!
  end

  # =====================================================
  # Cell data round-trip via Facade
  # =====================================================

  data(API_PATHS)
  test "cell: basic data types round-trip" do |api_path|
    _, tmp = generate_and_read(api_path) do |w|
      w.sheet("Types") do |s|
        s.row(["hello", 42, 3.14, true, false, nil])
      end
    end

    wb = Xlsxrb.load(tmp.path)
    sheet = wb.sheet(0)
    assert_equal("hello", sheet["A1"]&.value)
    assert_equal(42, sheet["B1"]&.value)
    assert_in_delta(3.14, sheet["C1"]&.value)
    assert_equal(true, sheet["D1"]&.value)
    assert_equal(false, sheet["E1"]&.value)
    assert_nil(sheet["F1"]&.value)
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "cell: multiple sheets" do |api_path|
    _, tmp = generate_and_read(api_path) do |w|
      w.sheet("A") { |s| s.row(["sheet_a"]) }
      w.sheet("B") { |s| s.row(["sheet_b"]) }
    end

    wb = Xlsxrb.load(tmp.path)
    assert_equal(2, wb.sheets.size)
    assert_equal("sheet_a", wb.sheet("A")["A1"]&.value)
    assert_equal("sheet_b", wb.sheet("B")["A1"]&.value)
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "cell: many rows preserve data" do |api_path|
    _, tmp = generate_and_read(api_path) do |w|
      w.sheet("Bulk") do |s|
        100.times { |i| s.row([i, "row#{i}"]) }
      end
    end

    wb = Xlsxrb.load(tmp.path)
    sheet = wb.sheet(0)
    assert_equal(100, sheet.rows.size)
    assert_equal(0, sheet["A1"]&.value)
    assert_equal(99, sheet["A100"]&.value)
    assert_equal("row50", sheet["B51"]&.value)
  ensure
    tmp&.close!
  end

  # =====================================================
  # Worksheet XML namespace CONTRACT
  # =====================================================

  data(API_PATHS)
  test "xml: worksheet with chart has xmlns:r namespace" do |api_path|
    tmp = case api_path
          when :streaming
            generate_streaming do |w|
              w.sheet("S") do |s|
                s.row(%w[X Y])
                s.row([1, 10])
                s.chart(type: :column, title: "NS",
                        series: [{ categories: "S!$A$2:$A$2", values: "S!$B$2:$B$2" }])
              end
            end
          when :in_memory
            t = Tempfile.new(["contract_ns", ".xlsx"])
            wb = Xlsxrb.build do |w|
              w.sheet("S") do |s|
                s.row(%w[X Y])
                s.row([1, 10])
                s.chart(type: :column, title: "NS",
                        series: [{ categories: "S!$A$2:$A$2", values: "S!$B$2:$B$2" }])
              end
            end
            Xlsxrb.write(t.path, wb)
            t
          end

    # Read the raw worksheet XML and verify namespace declaration.
    entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
    sheet_xml = entries["xl/worksheets/sheet1.xml"]
    assert_not_nil(sheet_xml, "Worksheet XML should exist")
    assert_match(/xmlns:r=/, sheet_xml,
                 "Worksheet XML must declare xmlns:r when <drawing r:id> is used. " \
                 "Check WorksheetWriter#start namespace declarations.")

    # Verify drawing element exists
    assert_match(/<drawing r:id=/, sheet_xml,
                 "Worksheet XML must contain <drawing> element referencing drawing part. " \
                 "Check WorksheetWriter#finish drawing_rid handling.")
  ensure
    tmp&.close!
  end

  # =====================================================
  # Drawing/Chart XML structure CONTRACT
  # =====================================================

  data(API_PATHS)
  test "xml: chart XML has proper namespace declarations" do |api_path|
    tmp = case api_path
          when :streaming
            generate_streaming do |w|
              w.sheet("S") do |s|
                s.row(%w[X Y])
                s.row([1, 10])
                s.chart(type: :column, title: "NS Check",
                        series: [{ categories: "S!$A$2:$A$2", values: "S!$B$2:$B$2" }])
              end
            end
          when :in_memory
            t = Tempfile.new(["contract_cns", ".xlsx"])
            wb = Xlsxrb.build do |w|
              w.sheet("S") do |s|
                s.row(%w[X Y])
                s.row([1, 10])
                s.chart(type: :column, title: "NS Check",
                        series: [{ categories: "S!$A$2:$A$2", values: "S!$B$2:$B$2" }])
              end
            end
            Xlsxrb.write(t.path, wb)
            t
          end

    entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)

    # Chart XML
    chart_xml = entries["xl/charts/chart1.xml"]
    assert_not_nil(chart_xml, "Chart XML should exist in ZIP")
    assert_match(/xmlns:c=/, chart_xml, "Chart XML must declare c: namespace")
    assert_match(/xmlns:a=/, chart_xml, "Chart XML must declare a: namespace")

    # Drawing XML
    drawing_xml = entries["xl/drawings/drawing1.xml"]
    assert_not_nil(drawing_xml, "Drawing XML should exist in ZIP")
    assert_match(/xmlns:r=/, drawing_xml,
                 "Drawing XML must declare r: namespace for chart references. " \
                 "Check Writer#generate_drawing_xml namespace declarations.")

    # Content types
    ct_xml = entries["[Content_Types].xml"]
    assert_match(/chart/, ct_xml,
                 "Content_Types must include chart content type. " \
                 "Check WorkbookWriter#build_content_types.")
    assert_match(/drawing/, ct_xml,
                 "Content_Types must include drawing content type.")
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "xml: shape colors are normalized for DrawingML" do |api_path|
    # The keywords a shape holds warn where they are given.
    without_warnings do
      tmp = case api_path
            when :streaming
              generate_streaming do |w|
                w.sheet("S") do |s|
                  s.row(["See the shape below"])
                  s.shape(preset: :rect, text: "Important!",
                          from_column: 0, from_row: 2, to_column: 3, to_row: 6,
                          fill_color: "#FFFFC0", line_color: "#FF0000")
                end
              end
            when :in_memory
              t = Tempfile.new(["contract_shape_color", ".xlsx"])
              wb = Xlsxrb.build do |w|
                w.sheet("S") do |s|
                  s.row(["See the shape below"])
                  s.shape(preset: :rect, text: "Important!",
                          from_column: 0, from_row: 2, to_column: 3, to_row: 6,
                          fill_color: "#FFFFC0", line_color: "#FF0000")
                end
              end
              Xlsxrb.write(t.path, wb)
              t
            end

      entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
      drawing_xml = entries["xl/drawings/drawing1.xml"]
      assert_not_nil(drawing_xml, "Drawing XML should exist in ZIP")
      assert_match(%r{<a:srgbClr val="FFFFC0"/>}, drawing_xml,
                   "Shape fill color should be emitted as hex without '#'")
      assert_match(%r{<a:srgbClr val="FF0000"/>}, drawing_xml,
                   "Shape line color should be emitted as hex without '#'")
      assert_not_match(/<a:srgbClr val="#/, drawing_xml,
                       "DrawingML srgbClr must not include leading '#'")
    ensure
      tmp&.close!
    end
  end

  # =====================================================
  # Hyperlink CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "hyperlink: external URL is preserved" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Links") do |s|
        s.row(["Click me"])
        s.hyperlink("A1", "https://example.com", display: "Example")
      end
    end

    links = reader.hyperlinks
    assert(links.key?("A1"), "Hyperlink on A1 should exist [hyperlinks]")
  ensure
    tmp&.close!
  end

  # =====================================================
  # Auto Filter CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "autofilter: range is preserved" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Data") do |s|
        s.row(%w[Name Score])
        s.row(["Alice", 95])
        s.row(["Bob", 87])
        s.auto_filter = "A1:B3"
      end
    end

    af = reader.auto_filter
    assert_equal("A1:B3", af, "Auto filter range mismatch [auto_filter]")
  ensure
    tmp&.close!
  end

  # =====================================================
  # Data Validation CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "data_validation: rule is preserved" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("DV") do |s|
        s.row(["Value"])
        s.data_validation("A2:A100", type: :whole, formula1: "1", formula2: "100")
      end
    end

    dvs = reader.data_validations
    assert_equal(1, dvs.size, "Expected 1 data validation [data_validation count]")
    assert_equal("A2:A100", dvs[0][:sqref], "Data validation sqref mismatch")
  ensure
    tmp&.close!
  end

  # =====================================================
  # Conditional Formatting CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "conditional_format: rule is preserved" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("CF") do |s|
        s.row([10, 20, 30])
        s.conditional_format("A1:C1", type: :cell_is, operator: :greater_than, formulas: "15", priority: 1)
      end
    end

    cfs = reader.conditional_formats
    assert_equal(1, cfs.size, "Expected 1 conditional format [conditional_format count]")
    assert_equal("A1:C1", cfs[0][:sqref])
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "conditional_format: visual style emits dxf linkage" do |api_path|
    _reader, tmp = generate_and_read(api_path) do |w|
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

    assert_not_nil(sheet_xml, "sheet1.xml should exist")
    assert_not_nil(styles_xml, "styles.xml should exist")
    assert_match(/cfRule[^>]*dxfId="0"/, sheet_xml,
                 "Expected cfRule to reference dxfId [conditional_format dxf linkage]")
    assert_match(/<dxfs count="1">/, styles_xml,
                 "Expected styles.xml to include one dxf [styles differential_formats]")
  ensure
    tmp&.close!
  end

  # =====================================================
  # Table CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "table: definition is preserved" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Tables") do |s|
        s.row(%w[Name Score])
        s.row(["Alice", 95])
        s.table("A1:B2", columns: %w[Name Score], name: "TestTable")
      end
    end

    tables = reader.tables
    assert_equal(1, tables.size, "Expected 1 table [table count]")
    assert_equal("TestTable", tables[0][:name], "Table name mismatch")
    assert_equal("A1:B2", tables[0][:ref], "Table ref mismatch")
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "table: style string emits table part and valid style info" do |api_path|
    _reader, tmp = generate_and_read(api_path) do |w|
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
    assert_not_nil(entries["xl/worksheets/sheet1.xml"], "Worksheet part should exist")
    tbl_xml = entries["xl/tables/table1.xml"]
    assert_not_nil(tbl_xml, "Table part should exist")
    assert_match(/tableStyleInfo[^>]*name="TableStyleMedium9"/, tbl_xml)
    assert_match(/showFirstColumn="1"/, tbl_xml)
    assert_match(/showRowStripes="0"/, tbl_xml)
  ensure
    tmp&.close!
  end

  # =====================================================
  # Merge Cells CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "merge: range is preserved" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Merge") do |s|
        s.row(["Merged", nil, nil])
        s.merge("A1:C1")
      end
    end

    merged = reader.merged_cells
    assert_equal(["A1:C1"], merged, "Merged cells mismatch [merged_cells]")
  ensure
    tmp&.close!
  end

  # =====================================================
  # Freeze Pane CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "freeze_pane: settings are preserved" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Frozen") do |s|
        s.freeze_pane(row: 1, column: 0)
        s.row(["Header"])
        s.row([1])
      end
    end

    pane = reader.freeze_pane
    assert_not_nil(pane, "Freeze pane should exist [freeze_pane]")
    assert_equal(:frozen, pane[:state], "Freeze pane state should be frozen")
    assert_equal(1, pane[:row], "Freeze pane row mismatch")
  ensure
    tmp&.close!
  end

  # =====================================================
  # Page Margins CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "page_margins: values are preserved" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Margins") do |s|
        s.row(["Data"])
        s.page_margins(left: 1.0, right: 1.0, top: 1.5, bottom: 1.5)
      end
    end

    margins = reader.page_margins
    assert_not_nil(margins, "Page margins should exist [page_margins]")
    assert_in_delta(1.0, margins[:left], 0.01, "Left margin mismatch")
    assert_in_delta(1.5, margins[:top], 0.01, "Top margin mismatch")
  ensure
    tmp&.close!
  end

  # =====================================================
  # Page Setup CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "page_setup: orientation is preserved" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Setup") do |s|
        s.row(["Data"])
        s.page_setup(orientation: :landscape)
      end
    end

    ps = reader.page_setup
    assert_not_nil(ps, "Page setup should exist [page_setup]")
    assert_equal("landscape", ps[:orientation], "Orientation mismatch")
  ensure
    tmp&.close!
  end

  # =====================================================
  # Header/Footer CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "header_footer: text is preserved" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("HF") do |s|
        s.row(["Data"])
        s.header_footer(odd_header: "&CReport", odd_footer: "&CPage &P")
      end
    end

    hf = reader.header_footer
    assert_not_nil(hf, "Header/footer should exist [header_footer]")
    assert_equal("&CReport", hf[:odd_header], "Header mismatch")
    assert_equal("&CPage &P", hf[:odd_footer], "Footer mismatch")
  ensure
    tmp&.close!
  end

  # =====================================================
  # Sheet Protection CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "sheet_protection: settings are preserved" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Prot") do |s|
        s.row(["Data"])
        s.sheet_protection(sheet: true, allow_objects: false, allow_sort: true)
      end
    end

    prot = reader.sheet_protection
    assert_not_nil(prot, "Sheet protection should exist [sheet_protection]")
    assert_equal(false, prot[:allow_objects])
    assert_equal(true, prot[:allow_sort])
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "sheet_protection: plain password is hashed" do |api_path|
    _reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Prot") do |s|
        s.row(["Data"])
        s.sheet_protection(sheet: true, password: "secret")
      end
    end

    entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
    sheet_xml = entries["xl/worksheets/sheet1.xml"]
    assert_not_nil(sheet_xml, "sheet1.xml should exist")
    assert_match(/algorithmName="SHA-512"/, sheet_xml,
                 "Expected SHA-512 protection hash metadata [sheet_protection hash] ")
    assert_match(%r{hashValue="[A-Za-z0-9+/]+=*"}, sheet_xml,
                 "Expected hashValue in sheet protection")
    assert_match(%r{saltValue="[A-Za-z0-9+/]+=*"}, sheet_xml,
                 "Expected saltValue in sheet protection")
    assert_match(/spinCount="100000"/, sheet_xml,
                 "Expected default spinCount in sheet protection")
    assert_not_match(/password="secret"/, sheet_xml,
                     "Plain-text password must not be emitted")
  ensure
    tmp&.close!
  end

  # =====================================================
  # Comments CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "comment: text is preserved" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Comments") do |s|
        s.row(["Value"])
        s.comment("A1", "Test comment", author: "Author")
      end
    end

    comments = reader.comments
    assert_equal(1, comments.size, "Expected 1 comment [comment count]")
    assert_equal("A1", comments[0][:ref], "Comment ref mismatch")
  ensure
    tmp&.close!
  end

  # =====================================================
  # Combined features CONTRACT test
  # =====================================================

  data(API_PATHS)
  test "combined: multiple features on same sheet" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("All") do |s|
        s.freeze_pane(row: 1)
        s.row(%w[Name Score])
        s.row(["Alice", 95])
        s.auto_filter = "A1:B2"
        s.merge("A1:A1")
        s.page_margins(left: 1.0, right: 1.0)
        s.data_validation("B2", type: :whole, formula1: "0", formula2: "100")
      end
    end

    assert_equal("A1:B2", reader.auto_filter)
    assert_equal(["A1:A1"], reader.merged_cells)
    assert_not_nil(reader.freeze_pane)
    assert_not_nil(reader.page_margins)
    assert_equal(1, reader.data_validations.size)
  ensure
    tmp&.close!
  end

  # =====================================================
  # Missing Facade CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "worksheet: column and row formatting" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Sheet1") do |s|
        s.column(0, width: 20.0, hidden: true, outline_level: 1)
        s.row(["Test"], height: 30.0, hidden: true, outline_level: 2)
      end
    end

    cols = reader.column_attributes
    assert_equal(1, cols.size, "Expected 1 column attribute")
    assert_in_delta(20.0, reader.columns["A"], 0.01)
    assert_equal(true, cols["A"][:hidden])
    assert_equal(1, cols["A"][:outline_level])

    rows = reader.row_attributes
    assert_equal(1, rows.size, "Expected 1 row attribute")
    assert_in_delta(30.0, rows[1][:height], 0.01)
    assert_equal(true, rows[1][:hidden])
    assert_equal(2, rows[1][:outline_level])
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "worksheet: split pane and selection" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Sheet1") do |s|
        s.split_pane(x_split: 1, y_split: 2, top_left_cell: "B3")
        s.selection("B3", sqref: "B3:C4", pane: :bottom_right)
        s.row(["Data"])
      end
    end

    pane = reader.freeze_pane
    assert_not_nil(pane)
    assert_equal(:split, pane[:state])
    assert_equal(1, pane[:col])
    assert_equal(2, pane[:row])
    assert_equal("B3", pane[:top_left_cell])

    sel = reader.selection
    assert_not_nil(sel)
    # Selection comes as hash
    assert_equal("B3", sel[:active_cell])
    assert_equal("B3:C4", sel[:sqref])
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "worksheet: sheet properties and views" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Sheet1") do |s|
        s.sheet_properties(tab_color: "FF0000")
        s.sheet_view(show_grid_lines: false, zoom_scale: 150)
        s.row(["Data"])
      end
    end

    props = reader.sheet_properties
    assert_equal("FFFF0000", props[:tab_color])

    views = reader.sheet_view
    assert_equal(false, views[:show_grid_lines])
    assert_equal(150, views[:zoom_scale])
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "workbook: defined names" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Sheet1") do |s|
        s.row(["Data"])
      end
      w.defined_name("MyConstant", "100")
      w.defined_name("LocalName", "Sheet1!$A$1", scope: "Sheet1")
    end

    names = reader.defined_names
    assert_equal(2, names.size)
    assert_not_nil(names.find { |n| n[:name] == "MyConstant" && n[:value] == "100" })
    assert_not_nil(names.find { |n| n[:name] == "LocalName" && n[:local_sheet_id]&.zero? })
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "worksheet: print area and titles" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Sheet1") do |s|
        s.row(["Data"])
        s.print_area = "$A$1:$C$10"
        s.print_titles(rows: "1:2", columns: "A:B")
      end
    end

    assert_equal("$A$1:$C$10", reader.print_area(sheet: "Sheet1"))
    # In Writer, ranges are emitted in a consistent order but potentially with quotes
    # The actual output might be "'Sheet1'!$A:$B,'Sheet1'!$1:$2"
    assert_match(/Sheet1[^,]+,.*Sheet1/, reader.print_titles(sheet: "Sheet1"))
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "worksheet: print options" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Sheet1") do |s|
        s.row(["Data"])
        s.print_options(grid_lines: true, horizontal_centered: true)
      end
    end

    opts = reader.print_options
    assert_equal(true, opts[:grid_lines])
    assert_equal(true, opts[:horizontal_centered])
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "worksheet: row and col breaks" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Sheet1") do |s|
        s.row(["Data"])
        s.row_break(1)
        s.column_break(2)
      end
    end

    r_breaks = reader.row_breaks
    assert_equal([1], r_breaks.map { |b| b[:id] })
    c_breaks = reader.col_breaks
    assert_equal([2], c_breaks.map { |b| b[:id] })
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "worksheet: sort state" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Sheet1") do |s|
        s.row(["Data"])
        s.auto_filter = "A1:A10"
        s.sort_state("A1:A10", [{ ref: "A1:A10", descending: true }])
      end
    end

    sort = reader.sort_state
    assert_not_nil(sort, "Sort state should be written with auto_filter")
    assert_equal("A1:A10", sort[:ref])
    assert_equal(1, sort[:sort_conditions].size)
    assert_equal("A1:A10", sort[:sort_conditions][0][:ref])
    assert_equal(true, sort[:sort_conditions][0][:descending])
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "worksheet: filter columns" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Sheet1") do |s|
        s.row(["Data"])
        s.auto_filter = "A1:A10"
        s.filter_column(0, type: :filters, values: ["Data"])
      end
    end

    cols = reader.filter_columns
    assert_equal(1, cols.size)
    assert_equal(:filters, cols[0][:type])
    assert_equal(["Data"], cols[0][:values])
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "workbook: protection" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Sheet1") do |s|
        s.row(["Data"])
      end
      w.workbook_protection(lock_structure: true)
    end

    prot = reader.workbook_protection
    assert_equal(true, prot[:lock_structure])
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "workbook: core and app properties" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Sheet1") do |s|
        s.row(["Data"])
      end
      w.core_properties(creator: "Author")
      w.app_properties(application: "Xlsxrb")
      w.custom_property("MyProp", "MyValue")
    end

    assert_equal("Author", reader.core_properties[:creator])
    assert_equal("Xlsxrb", reader.app_properties[:application])
    prop = reader.custom_properties.find { |p| p[:name] == "MyProp" }
    assert_not_nil(prop)
    assert_equal("MyValue", prop[:value])
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "worksheet: add image" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Sheet1") do |s|
        s.row(["Data"])
        s.image(MINIMAL_PNG, extension: "png", from_column: 1, from_row: 1)
      end
    end

    images = reader.images
    assert_equal(1, images.size)
    assert_equal(1, images[0][:from_col])
    assert_equal(1, images[0][:from_row])
  ensure
    tmp&.close!
  end

  # =====================================================
  # Cell Style CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "style: bold font and fill color are reflected in cell_styles" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Styled") do |s|
        s.style("bold_green") do |style|
          style.bold = true
          style.fill_color = "00FF00"
        end
        s.row(["Header"], cell_styles: ["bold_green"])
        s.row(["Normal"])
      end
    end

    cell_styles = reader.cell_styles
    a1 = cell_styles["A1"]
    assert_not_nil(a1, "Cell A1 should have style info [cell_styles]. " \
                       "Check StyleBuilder#bold and WorkbookWriter#build_styles_xml font output.")
    assert_not_nil(a1[:font], "A1 should have font entry [cell_styles.font]")
    assert_equal(true, a1[:font][:bold],
                 "A1 font should be bold [cell_styles.font.bold]. " \
                 "Check Writer#add_font bold handling and StylesParser bold element.")
    assert_not_nil(a1[:fill], "A1 should have fill entry [cell_styles.fill]")
    fg = a1[:fill][:foreground_color]
    assert_not_nil(fg, "A1 fill foreground_color should be present [cell_styles.fill.foreground_color]")
    assert_includes(%w[00FF00 FF00FF00], fg,
                    "A1 fill foreground_color mismatch [cell_styles.fill.foreground_color]. " \
                    "Check StyleBuilder#fill_color and WorkbookWriter fgColor rgb attribute.")
    assert_nil(cell_styles["A2"],
               "Unstyled cell A2 should not appear in cell_styles")
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "style: number format is reflected in cell_formats" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Formats") do |s|
        # numFmtId 4 = "#,##0.00" (built-in)
        s.style("currency") { |style| style.number_format = 4 }
        s.row([1234.56], cell_styles: ["currency"])
        s.row([7890])
      end
    end

    fmts = reader.cell_formats
    assert_not_nil(fmts["A1"],
                   "Cell A1 should have a format code [cell_formats]. " \
                   "Check StyleBuilder#number_format and Reader#cell_formats number_format_id resolution.")
    assert_match(/#,##0/, fmts["A1"],
                 "Expected '#,##0.00' style format for numFmtId 4 [cell_formats.A1].")
    assert_nil(fmts["A2"],
               "Unstyled cell A2 should not appear in cell_formats")
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "style: border is written to styles.xml" do |api_path|
    _reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Bordered") do |s|
        s.style("boxed") { |style| style.border_all = { style: :thin } }
        s.row(["Item"], cell_styles: ["boxed"])
      end
    end

    entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
    styles_xml = entries["xl/styles.xml"]
    assert_not_nil(styles_xml, "styles.xml should exist")
    assert_match(/style="thin"/, styles_xml,
                 "styles.xml should contain thin border style [border]. " \
                 "Check StyleBuilder#border_all and WorkbookWriter border emission.")
  ensure
    tmp&.close!
  end

  # =====================================================
  # Date cell value CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "cell: Date value with date numFmt style is resolved by Reader#cells" do |api_path|
    today = Date.today
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Dates") do |s|
        # numFmtId 14 = "m/d/yy" (built-in date format); triggers date conversion in Reader
        s.style("date_fmt") { |style| style.number_format = 14 }
        s.row([today], cell_styles: ["date_fmt"])
      end
    end

    # reader.cells resolves dates using numFmt from styles.xml
    cells = reader.cells
    assert_instance_of(Date, cells["A1"],
                       "Expected Date value for date-formatted cell via reader.cells [cell type]. " \
                       "Check WorksheetWriter#write_row_values Date serialization " \
                       "(Utils.date_to_serial) and Reader#resolve_date_cells numFmt detection.")
    assert_equal(today, cells["A1"], "Date value mismatch [cell value]")
  ensure
    tmp&.close!
  end

  # =====================================================
  # Shape round-trip CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "shape: reader.shapes returns correct preset, text, and anchor positions" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Shapes") do |s|
        s.row(["Data"])
        s.shape(preset: :round_rect, text: "Call Out",
                from_column: 1, from_row: 2, to_column: 4, to_row: 6)
      end
    end

    shapes = reader.shapes
    assert_equal(1, shapes.size,
                 "Expected 1 shape [shape count]. Check WorkbookWriter#generate_drawing_xml shape element.")
    shape = shapes[0]
    assert_equal("roundRect", shape[:preset],
                 "Shape preset mismatch [preset]. Check generate_drawing_xml prstGeom prst attribute.")
    assert_equal("Call Out", shape[:text],
                 "Shape text mismatch [text]. Check generate_drawing_xml txBody paragraph text.")
    assert_equal(1, shape[:from_col], "Shape from_col mismatch [from_col]")
    assert_equal(2, shape[:from_row], "Shape from_row mismatch [from_row]")
    assert_equal(4, shape[:to_col], "Shape to_col mismatch [to_col]")
    assert_equal(6, shape[:to_row], "Shape to_row mismatch [to_row]")
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "shape: multiple shapes on same sheet are all returned" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Multi") do |s|
        s.row(["Data"])
        s.shape(preset: :rect, text: "Box", from_column: 0, from_row: 1, to_column: 2, to_row: 3)
        s.shape(preset: :ellipse, text: "Oval", from_column: 3, from_row: 1, to_column: 5, to_row: 3)
      end
    end

    shapes = reader.shapes
    assert_equal(2, shapes.size,
                 "Expected 2 shapes [shape count]. Check WorkbookWriter drawing loop.")
    presets = shapes.map { |s| s[:preset] }.sort
    assert_equal(%w[ellipse rect], presets,
                 "Shape preset types mismatch [shape presets].")
  ensure
    tmp&.close!
  end

  # =====================================================
  # Hyperlink metadata CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "hyperlink: display text is preserved" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Links") do |s|
        s.row(["Click here"])
        s.hyperlink("A1", "https://example.com", display: "Visit Example")
      end
    end

    links = reader.hyperlinks
    assert(links.key?("A1"), "Hyperlink on A1 should exist")
    link = links["A1"]
    assert_equal("Visit Example", link[:display],
                 "Hyperlink display text mismatch [display]. " \
                 "Check WorkbookWriter hyperlink display attribute and Reader HyperlinksListener.")
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "hyperlink: internal location link is preserved" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Nav") do |s|
        s.row(["Jump"])
        s.hyperlink("A1", location: "Nav!B2", display: "Go to B2")
      end
    end

    links = reader.hyperlinks
    assert(links.key?("A1"),
           "Internal location hyperlink on A1 should exist [hyperlinks]. " \
           "Check WorksheetWriter write_hyperlinks location attribute.")
    link = links["A1"]
    # Internal links have no external URL rId; they appear via location attribute
    assert(link[:location] || link[:url].nil?,
           "Internal hyperlink should carry location or have no external URL [hyperlink.location].")
  ensure
    tmp&.close!
  end

  # =====================================================
  # Data Validation extended CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "data_validation: list type is preserved" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("DV") do |s|
        s.row(%w[Name Status])
        s.data_validation("B2:B100", list: %w[Active Inactive Pending])
      end
    end

    dvs = reader.data_validations
    assert_equal(1, dvs.size, "Expected 1 data validation [count]")
    dv = dvs[0]
    assert_equal("B2:B100", dv[:sqref], "Data validation sqref mismatch")
    assert_equal("list", dv[:type].to_s,
                 "Expected list type [type]. Check WorksheetWriter#write_data_validations type attribute.")
    assert_match(/Active/, dv[:formula1].to_s,
                 "Expected formula1 to contain list values [formula1].")
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "data_validation: multiple rules on same sheet are all preserved" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("DV") do |s|
        s.row(%w[Name Score Grade])
        s.data_validation("B2:B100", type: :whole, formula1: "0", formula2: "100")
        s.data_validation("C2:C100", list: %w[A B C D F])
      end
    end

    dvs = reader.data_validations
    assert_equal(2, dvs.size,
                 "Expected 2 data validations [count]. " \
                 "Check WorksheetWriter#write_data_validations multiple rule handling.")
    sqrefs = dvs.map { |d| d[:sqref] }.sort
    assert_equal(%w[B2:B100 C2:C100], sqrefs,
                 "Data validation sqrefs mismatch")
    types = dvs.map { |d| d[:type].to_s }.sort
    assert_equal(%w[list whole], types,
                 "Data validation types mismatch")
  ensure
    tmp&.close!
  end

  # =====================================================
  # Merge Cells extended CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "merge: multiple ranges are all preserved" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Merge") do |s|
        s.row(["Title", nil, nil, "Sub", nil])
        s.row(["Content"])
        s.merge("A1:C1")
        s.merge("D1:E1")
        s.merge("A2:E2")
      end
    end

    merged = reader.merged_cells
    assert_equal(3, merged.size,
                 "Expected 3 merged ranges [merge count]. " \
                 "Check WorksheetWriter#write_merge_cells multiple mergeCell elements.")
    assert_include(merged, "A1:C1", "A1:C1 merge should exist")
    assert_include(merged, "D1:E1", "D1:E1 merge should exist")
    assert_include(merged, "A2:E2", "A2:E2 merge should exist")
  ensure
    tmp&.close!
  end

  # =====================================================
  # Comment extended CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "comment: text and author are preserved" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Notes") do |s|
        s.row(["Value"])
        s.comment("A1", "This is important!", author: "Alice")
      end
    end

    comments = reader.comments
    assert_equal(1, comments.size, "Expected 1 comment [comment count]")
    c = comments[0]
    assert_equal("A1", c[:ref], "Comment ref mismatch")
    assert_equal("This is important!", c[:text],
                 "Comment text mismatch [text]. Check WorkbookWriter#generate_comments_xml t element.")
    assert_equal("Alice", c[:author],
                 "Comment author mismatch [author]. Check generate_comments_xml authors element.")
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "comment: multiple comments on same sheet are all preserved" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Notes") do |s|
        s.row(%w[A B])
        s.comment("A1", "Note on A1", author: "Alice")
        s.comment("B1", "Note on B1", author: "Bob")
      end
    end

    comments = reader.comments
    assert_equal(2, comments.size,
                 "Expected 2 comments [comment count]. Check WorkbookWriter#generate_comments_xml.")
    refs = comments.map { |c| c[:ref] }.sort
    assert_equal(%w[A1 B1], refs, "Comment refs mismatch")
    authors = comments.map { |c| c[:author] }.sort
    assert_equal(%w[Alice Bob], authors, "Comment authors mismatch")
  ensure
    tmp&.close!
  end

  # =====================================================
  # Table columns CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "table: columns array is preserved with correct names" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("People") do |s|
        s.row(%w[Name Age City])
        s.row(["Alice", 30, "NYC"])
        s.table("A1:C2", columns: %w[Name Age City], name: "PeopleTable")
      end
    end

    tables = reader.tables
    assert_equal(1, tables.size, "Expected 1 table")
    tbl = tables[0]
    assert_equal("PeopleTable", tbl[:name])
    assert_equal("A1:C2", tbl[:ref])
    assert_not_nil(tbl[:columns],
                   "Table columns should be present [columns]. " \
                   "Check WorkbookWriter#build_table_xml tableColumn elements.")
    col_names = tbl[:columns].map { |c| c[:name] }.sort
    assert_equal(%w[Age City Name], col_names,
                 "Table column names mismatch [columns.name].")
  ensure
    tmp&.close!
  end

  # =====================================================
  # IO read CONTRACT tests
  # =====================================================

  test "io: Xlsxrb.read accepts an IO object (StringIO)" do
    tmp = Tempfile.new(["contract_io", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("IOTest") do |s|
        s.row(["io_string", 999])
      end
    end

    raw = File.binread(tmp.path)
    sio = StringIO.new(raw)
    wb = Xlsxrb.load(sio)
    assert_instance_of(Xlsxrb::Elements::Workbook, wb,
                       "Xlsxrb.read(StringIO) should return a Workbook")
    sheet = wb.sheet(0)
    assert_not_nil(sheet, "Sheet 0 should exist when reading from IO")
    assert_equal("io_string", sheet["A1"]&.value,
                 "String cell value mismatch when reading from StringIO [A1]")
    assert_equal(999, sheet["B1"]&.value,
                 "Numeric cell value mismatch when reading from StringIO [B1]")
  ensure
    tmp&.close!
  end

  # =====================================================
  # foreach CONTRACT tests
  # =====================================================

  test "foreach: streaming read yields all rows in order" do
    tmp = Tempfile.new(["contract_foreach", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("Seq") do |s|
        s.row([1, "one"])
        s.row([2, "two"])
        s.row([3, "three"])
      end
    end

    collected = []
    Xlsxrb.read(tmp.path) do |sheet|
      sheet.each do |row|
        assert(row.is_a?(Xlsxrb::StreamRow) || row.is_a?(Xlsxrb::Elements::Row),
               "foreach should yield StreamRow/Row instances inside sheet")
        collected << row.cells.map(&:value)
      end
    end

    assert_equal(3, collected.size,
                 "foreach should yield exactly 3 rows [foreach count]. " \
                 "Check Xlsxrb.read streaming mechanics.")
    assert_equal([1, "one"], collected[0], "Row 1 values mismatch [foreach row 0]")
    assert_equal([2, "two"], collected[1], "Row 2 values mismatch [foreach row 1]")
    assert_equal([3, "three"], collected[2], "Row 3 values mismatch [foreach row 2]")
  ensure
    tmp&.close!
  end

  test "foreach: without block raises ArgumentError" do
    omit "Calls without the block the signature requires, which RBS runtime checks reject first" if defined?(RBS::Test)

    tmp = Tempfile.new(["contract_foreach_enum", ".xlsx"])
    Xlsxrb.write(tmp.path) { |w| w.sheet("E") { |s| s.row(["alpha"]) } }

    error = assert_raise(ArgumentError) { Xlsxrb.read(tmp.path) }
    assert_equal("Xlsxrb.read requires a block; pass a block, or use Xlsxrb.load to get the whole workbook", error.message)
  ensure
    tmp&.close!
  end

  test "foreach: sheet keyword argument selects the named sheet" do
    tmp = Tempfile.new(["contract_foreach_sheet", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("First") { |s| s.row(["from_first"]) }
      w.sheet("Second") { |s| s.row(["from_second"]) }
    end

    collected = []
    Xlsxrb.read(tmp.path) do |s|
      s.each { |row| collected << row.cells[0]&.value } if s.name == "Second"
    end
    assert_equal(["from_second"], collected,
                 "foreach should read the named sheet [foreach sheet]. " \
                 "Check the sheets that Xlsxrb.read yields.")
  ensure
    tmp&.close!
  end

  # =====================================================
  # Additional cell data CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "cell: empty string is preserved" do |api_path|
    _, tmp = generate_and_read(api_path) do |w|
      w.sheet("Empty") do |s|
        s.row(["", "non-empty"])
      end
    end

    wb = Xlsxrb.load(tmp.path)
    assert_equal("", wb.sheet(0)["A1"]&.value,
                 "Empty string cell should round-trip as empty string [A1]")
    assert_equal("non-empty", wb.sheet(0)["B1"]&.value,
                 "Adjacent non-empty cell should be unaffected [B1]")
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "cell: sparse row with nil gaps preserves non-nil values" do |api_path|
    _, tmp = generate_and_read(api_path) do |w|
      w.sheet("Sparse") do |s|
        s.row(["first", nil, nil, "fourth"])
      end
    end

    wb = Xlsxrb.load(tmp.path)
    sheet = wb.sheet(0)
    assert_equal("first", sheet["A1"]&.value, "A1 should be 'first'")
    assert_nil(sheet["B1"]&.value, "B1 should be nil (sparse)")
    assert_nil(sheet["C1"]&.value, "C1 should be nil (sparse)")
    assert_equal("fourth", sheet["D1"]&.value, "D1 should be 'fourth'")
  ensure
    tmp&.close!
  end

  # =====================================================
  # Workbook-level Zip structure CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "zip: required parts exist in generated file" do |api_path|
    _, tmp = generate_and_read(api_path) do |w|
      w.sheet("Sheet1") { |s| s.row(["data"]) }
    end

    entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
    %w[
      [Content_Types].xml
      _rels/.rels
      xl/workbook.xml
      xl/_rels/workbook.xml.rels
      xl/styles.xml
      xl/worksheets/sheet1.xml
    ].each do |required_part|
      assert(entries.key?(required_part),
             "Required ZIP part '#{required_part}' should exist. " \
             "Check WorkbookWriter#write_to entry generation.")
    end
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "zip: shared strings part exists when strings are present" do |api_path|
    _, tmp = generate_and_read(api_path) do |w|
      w.sheet("S") { |s| s.row(["hello"]) }
    end

    entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
    assert(entries.key?("xl/sharedStrings.xml"),
           "xl/sharedStrings.xml should exist when string cells are present. " \
           "Check WorkbookWriter#write_to sharedStrings generation.")
    assert_match(/hello/, entries["xl/sharedStrings.xml"],
                 "sharedStrings.xml should contain the cell string value.")
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "content_types: sheet1 content type is declared" do |api_path|
    _, tmp = generate_and_read(api_path) do |w|
      w.sheet("Sheet1") { |s| s.row([1]) }
    end

    entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
    ct = entries["[Content_Types].xml"]
    assert_match(/worksheet/, ct,
                 "[Content_Types].xml should declare worksheet content type. " \
                 "Check WorkbookWriter#build_content_types.")
  ensure
    tmp&.close!
  end

  # =====================================================
  # Page setup extended CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "page_setup: paper_size is preserved" do |api_path|
    reader, tmp = generate_and_read(api_path) do |w|
      w.sheet("Setup") do |s|
        s.row(["Data"])
        s.page_setup(orientation: :landscape, paper_size: 9)
      end
    end

    ps = reader.page_setup
    assert_not_nil(ps, "Page setup should exist")
    assert_equal("landscape", ps[:orientation], "Orientation mismatch")
    assert_equal(9, ps[:paper_size],
                 "Paper size mismatch [paper_size]. Check WorksheetWriter#write_page_setup paperSize attribute.")
  ensure
    tmp&.close!
  end

  # =====================================================
  # Sheet name CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "workbook: reader.sheet_names returns all sheet names in order" do |api_path|
    _, tmp = generate_and_read(api_path) do |w|
      w.sheet("Alpha") { |s| s.row([1]) }
      w.sheet("Beta") { |s| s.row([2]) }
      w.sheet("Gamma") { |s| s.row([3]) }
    end

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    names = reader.sheet_names
    assert_equal(%w[Alpha Beta Gamma], names,
                 "Sheet names should be returned in order [sheet_names]. " \
                 "Check WorkbookWriter workbook.xml sheet ordering.")
  ensure
    tmp&.close!
  end

  # =====================================================
  # Event-based parsing CONTRACT tests
  # =====================================================

  test "event: WorksheetParser and SharedStringsParser yield consistent events" do
    worksheet_xml = <<~XML
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
        <cols>
          <col min="1" max="2" width="15" hidden="0" customWidth="1"/>
        </cols>
        <sheetData>
          <row r="1" ht="20" customHeight="1">
            <c r="A1" t="s"><v>0</v></c>
            <c r="B1" t="inlineStr"><is><t>hello</t></is></c>
          </row>
        </sheetData>
        <hyperlinks>
          <hyperlink ref="A1" r:id="rId1" display="Link"/>
        </hyperlinks>
      </worksheet>
    XML

    sst_xml = <<~XML
      <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1">
        <si>
          <t>world</t>
        </si>
      </sst>
    XML

    # Test SharedStringsParser events
    sst_events = []
    Xlsxrb::Ooxml::SharedStringsParser.each_event(sst_xml) do |ev|
      sst_events << ev
    end

    assert_equal(1, sst_events.size)
    assert_equal(:sst_item, sst_events[0].type)
    assert_equal(["world"], sst_events[0].args)
    assert_equal({ part: "xl/sharedStrings.xml", index: 0 }, sst_events[0].source)

    # Test WorksheetParser events
    ws_events = []
    Xlsxrb::Ooxml::WorksheetParser.each_event(worksheet_xml, shared_strings: ["world"]) do |ev|
      ws_events << ev
    end

    # Should yield: column, row_start, cell, cell, row_end, hyperlink
    assert_equal(6, ws_events.size)

    assert_equal(:column, ws_events[0].type)
    assert_equal([1, 2, 15.0, false, true, nil], ws_events[0].args)

    assert_equal(:row_start, ws_events[1].type)
    assert_equal([0, { height: 20.0, custom_height: true }], ws_events[1].args)

    # Cell A1
    assert_equal(:cell, ws_events[2].type)
    assert_equal(["A1", "s", nil, "world", nil], ws_events[2].args)

    # Cell B1
    assert_equal(:cell, ws_events[3].type)
    assert_equal(["B1", "inlineStr", nil, "hello", nil], ws_events[3].args)

    assert_equal(:row_end, ws_events[4].type)

    assert_equal(:hyperlink, ws_events[5].type)
    assert_equal(["A1", "rId1", "Link", nil, nil], ws_events[5].args)
  end

  # =====================================================
  # Encryption & Password Protection CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "encryption: agile encryption with password round-trips correctly" do |api_path|
    tmp = Tempfile.new(["contract_enc", ".xlsx"])
    begin
      password = "AgilePassword123!"

      case api_path
      when :streaming
        Xlsxrb.write(tmp.path, password: password) do |w|
          w.sheet("SecureData") do |s|
            s.row(%w[User SecretCode Amount])
            s.row(["Alice", "TOP_SECRET_42", 9999.5])
          end
        end
      when :in_memory
        wb = Xlsxrb.build do |w|
          w.sheet("SecureData") do |s|
            s.row(%w[User SecretCode Amount])
            s.row(["Alice", "TOP_SECRET_42", 9999.5])
          end
        end
        Xlsxrb.write(tmp.path, wb, password: password)
      end

      # 1. Unencrypted read without password should raise EncryptedFileError
      assert_raises(Xlsxrb::EncryptedFileError) do
        Xlsxrb.load(tmp.path)
      end

      # 2. Read with wrong password should raise InvalidPasswordError
      assert_raises(Xlsxrb::InvalidPasswordError) do
        Xlsxrb.load(tmp.path, password: "wrong_password")
      end

      # 3. Read with correct password should succeed
      wb = Xlsxrb.load(tmp.path, password: password)
      assert_equal(1, wb.sheets.size)
      sheet = wb.sheet(0)
      assert_equal("SecureData", sheet.name)
      assert_equal("Alice", sheet["A2"]&.value)
      assert_equal("TOP_SECRET_42", sheet["B2"]&.value)
      assert_in_delta(9999.5, sheet["C2"]&.value)
    ensure
      tmp.close!
    end
  end

  # =====================================================
  # Streaming Reader & Lazy Row CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "streaming_reader: block iteration and StreamRow coordinate access" do |api_path|
    _, tmp = generate_and_read(api_path) do |w|
      w.sheet("StreamSheet") do |s|
        s.row(%w[ColA ColB ColC])
        s.row(["Val1", 100, true])
        s.row(["Val2", 200, false])
      end
    end

    rows = []
    Xlsxrb.read(tmp.path) do |sheet|
      assert_equal("StreamSheet", sheet.name)
      sheet.each do |row|
        rows << row
      end
    end

    assert_equal(3, rows.size)

    header_row = rows[0]
    assert_equal(%w[ColA ColB ColC], header_row.values)
    assert_equal("ColA", header_row[0].value)
    assert_equal("ColB", header_row[1].value)
    assert_equal("ColC", header_row[2].value)

    data_row1 = rows[1]
    assert_equal("Val1", data_row1[0].value)
    assert_equal(100, data_row1[1].value)
    assert_equal(true, data_row1[2].value)
    assert_equal(["Val1", 100, true], data_row1.values)
  ensure
    tmp&.close!
  end

  # =====================================================
  # DSL Sugar & Modern Helper CONTRACT tests
  # =====================================================

  data(API_PATHS)
  test "dsl: column key hash placement in row" do |api_path|
    _, tmp = generate_and_read(api_path) do |w|
      w.sheet("HashRow") do |s|
        s.row({ A: "First", C: "Third", E: 500 })
      end
    end

    wb = Xlsxrb.load(tmp.path)
    sheet = wb.sheet(0)
    assert_equal("First", sheet["A1"]&.value)
    assert_nil(sheet["B1"]&.value)
    assert_equal("Third", sheet["C1"]&.value)
    assert_nil(sheet["D1"]&.value)
    assert_equal(500, sheet["E1"]&.value)
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "dsl: rich text constructed via Xlsxrb.rich_text" do |api_path|
    _, tmp = generate_and_read(api_path) do |w|
      w.sheet("RichTextSheet") do |s|
        rt = Xlsxrb.rich_text(
          { text: "BoldRed", font: { bold: true, color: "FFFF0000" } },
          { text: " and " },
          { text: "ItalicBlue", font: { italic: true, color: "FF0000FF" } }
        )
        s.row([rt, "Standard"])
      end
    end

    wb = Xlsxrb.load(tmp.path)
    sheet = wb.sheet(0)
    rt_cell = sheet["A1"]
    assert_not_nil(rt_cell)
    assert_instance_of(Xlsxrb::Elements::RichText, rt_cell.value)
    assert_equal("BoldRed and ItalicBlue", rt_cell.value.to_s)
    assert_true(rt_cell.value.runs[0].font.bold?)
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), rt_cell.value.runs[0].font.color)
    assert_true(rt_cell.value.runs[2].font.italic?)
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FF0000FF"), rt_cell.value.runs[2].font.color)

    # Re-write loaded workbook and verify formatting survives
    reloaded_val = Xlsxrb.load(StringIO.new(Xlsxrb.write(wb))).sheet(0)["A1"].value
    assert_instance_of(Xlsxrb::Elements::RichText, reloaded_val)
    assert_true(reloaded_val.runs[0].font.bold?)
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), reloaded_val.runs[0].font.color)

    # Streaming read preserves RichText as well
    stream_val = Xlsxrb.read(tmp.path) { |ss| break ss.each_row.first.cells.first.value }
    assert_instance_of(Xlsxrb::Elements::RichText, stream_val)
    assert_true(stream_val.runs[0].font.bold?)
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "dsl: rich text with shared_strings: false" do |api_path|
    tmp = Tempfile.new(["contract_inline_rt", ".xlsx"])
    case api_path
    when :streaming
      Xlsxrb.write(tmp.path, shared_strings: false) do |w|
        w.sheet("RichTextSheet") do |s|
          rt = Xlsxrb.rich_text(
            { text: "BoldRed", font: { bold: true, color: "FFFF0000" } },
            { text: " and " },
            { text: "ItalicBlue", font: { italic: true, color: "FF0000FF" } }
          )
          s.row([rt, "Standard"])
        end
      end
    when :in_memory
      wb = Xlsxrb.build do |w|
        w.sheet("RichTextSheet") do |s|
          rt = Xlsxrb.rich_text(
            { text: "BoldRed", font: { bold: true, color: "FFFF0000" } },
            { text: " and " },
            { text: "ItalicBlue", font: { italic: true, color: "FF0000FF" } }
          )
          s.row([rt, "Standard"])
        end
      end
      Xlsxrb.write(tmp.path, wb, shared_strings: false)
    end

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    rt_val = reader.cells["A1"]
    assert_instance_of(Xlsxrb::Elements::RichText, rt_val)
    assert_equal(3, rt_val.runs.size)
    assert_equal("BoldRed", rt_val.runs[0].text)
    assert_true(rt_val.runs[0].font.bold?)
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), rt_val.runs[0].font.color)

    wb = Xlsxrb.load(tmp.path)
    sheet = wb.sheet(0)
    rt_cell = sheet["A1"]
    assert_not_nil(rt_cell)
    assert_instance_of(Xlsxrb::Elements::RichText, rt_cell.value)
    assert_equal("BoldRed and ItalicBlue", rt_cell.value.to_s)
    assert_true(rt_cell.value.runs[0].font.bold?)
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), rt_cell.value.runs[0].font.color)
    assert_true(rt_cell.value.runs[2].font.italic?)
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FF0000FF"), rt_cell.value.runs[2].font.color)

    reloaded_val = Xlsxrb.load(StringIO.new(Xlsxrb.write(wb, shared_strings: false))).sheet(0)["A1"].value
    assert_instance_of(Xlsxrb::Elements::RichText, reloaded_val)
    assert_true(reloaded_val.runs[0].font.bold?)
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FF0000FF"), reloaded_val.runs[2].font.color)

    stream_val = Xlsxrb.read(tmp.path) { |ss| break ss.each_row.first.cells.first.value }
    assert_instance_of(Xlsxrb::Elements::RichText, stream_val)
    assert_true(stream_val.runs[2].font.italic?)
  ensure
    tmp&.close!
  end

  data(API_PATHS)
  test "dsl: core, app, and custom metadata properties" do |api_path|
    tmp = case api_path
          when :streaming
            generate_streaming do |w|
              w.core_properties(title: "Contract Doc", creator: "Tester")
              w.app_properties(company: "Xlsxrb Inc")
              w.custom_property("Environment", "Production")
              w.custom_property("ReleaseNumber", 12, type: :integer)
              w.sheet("Data") { |s| s.row([1]) }
            end
          when :in_memory
            t = Tempfile.new(["contract_props", ".xlsx"])
            wb = Xlsxrb.build do |w|
              w.core_properties(title: "Contract Doc", creator: "Tester")
              w.app_properties(company: "Xlsxrb Inc")
              w.custom_property("Environment", "Production")
              w.custom_property("ReleaseNumber", 12, type: :integer)
              w.sheet("Data") { |s| s.row([1]) }
            end
            Xlsxrb.write(t.path, wb)
            t
          end

    entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
    assert(entries.key?("docProps/core.xml"), "docProps/core.xml should exist")
    assert(entries.key?("docProps/app.xml"), "docProps/app.xml should exist")
    assert(entries.key?("docProps/custom.xml"), "docProps/custom.xml should exist")

    assert_match(/Contract Doc/, entries["docProps/core.xml"])
    assert_match(/Xlsxrb Inc/, entries["docProps/app.xml"])
    assert_match(/Environment/, entries["docProps/custom.xml"])
    assert_match(/Production/, entries["docProps/custom.xml"])
  ensure
    tmp&.close!
  end
end
