# frozen_string_literal: true

require "test_helper"
require "delegate"
require "tempfile"

class RoundTripFidelityTest < Test::Unit::TestCase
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

  GALLERY = Dir[File.expand_path("../../examples/visual/*.rb", __dir__)].to_h { |path| [File.basename(path, ".rb"), path] }.freeze

  GALLERY_CHARTS = [*GALLERY.keys.grep(/\Achart_/), "report_sales_dashboard"].freeze

  # What the workbook loaded from the file of a built one and the one loaded from the file of a stream are not equal
  # in, by the attribute that differs: the examples, and why. An example that has become equal, and an attribute that
  # starts to differ, fail the test.
  BUILT_AND_STREAMED = {
    # A stream has written the first sheet before it knows that no other one is marked as selected. Excel shows the
    # first one in both cases. This difference stays.
    /\Asheets\[\]\.sheet_view\.tab_selected\z/ => GALLERY.keys,
    # A stream has no cells left to take the cached values of a chart from.
    /\Asheets\[\]\.charts\[\]\.series\[\]\.\w+_cache\z/ => GALLERY_CHARTS,
    # A password gets a new salt each time the block runs. This difference stays.
    /\Asheets\[\]\.sheet_protection\.(hash|salt)_value\z/ => %w[sheet_protection]
  }.freeze

  def test_gallery_workbooks_equal_the_ones_loaded_from_their_files
    assert_gallery_differences({}) { |workbooks| workbooks.values_at(:built, :loaded) }
  end

  def test_gallery_workbooks_loaded_from_a_stream_equal_the_built_ones
    assert_gallery_differences(BUILT_AND_STREAMED) { |workbooks| workbooks.values_at(:loaded, :streamed) }
  end

  def test_gallery_workbooks_are_written_again_as_they_were_read
    self.class.gallery_workbooks.each do |example, workbooks|
      loaded = workbooks.fetch(:loaded)
      again = Xlsxrb.load(StringIO.new(Xlsxrb.write(loaded)))
      assert_equal([], differing_attributes(attributes_of(loaded), attributes_of(again)), example)
      assert_equal([], differing_attributes(attributes_of(loaded), attributes_of(Xlsxrb.load(StringIO.new(Xlsxrb.write(without_kept_parts(loaded)))))), "#{example} from the attributes")
    end
  end

  def test_gallery_charts_are_made_again_from_their_to_h
    charts = self.class.gallery_workbooks.values_at(*GALLERY_CHARTS).flat_map { |workbooks| workbooks.values_at(:loaded, :streamed).flat_map { |workbook| workbook.sheets.flat_map(&:charts) } }
    assert_operator(charts.size, :>=, 2 * GALLERY_CHARTS.size)
    content = ->(workbook) { workbook.sheet("Other") { |sheet| charts.each { |chart| sheet.chart(**chart.to_h) } } }
    built = Xlsxrb.build(&content)
    streamed = Xlsxrb.load(StringIO.new(Xlsxrb.write(&content)))
    [built, streamed].each { |workbook| assert_equal([], differing_attributes(attributes_of(charts), attributes_of(workbook.sheet(0).charts))) }
    assert_equal([charts] * 2, [built, streamed].map { |workbook| workbook.sheet(0).charts })
  end

  def test_a_line_without_paint_keeps_its_other_settings
    line = { none: true, width: 2.25, dash: :dash, cap: :round, join: :round }
    content = lambda do |workbook|
      workbook.sheet("S") do |sheet|
        sheet.row([1])
        sheet.shape(preset: :line, line: { **line, head_end: { type: :arrow } })
        sheet.chart(type: :scatter, series: [{ values: "A1:A1", line: line }])
      end
    end
    bytes = Xlsxrb.write(&content)
    [Xlsxrb.build(&content), Xlsxrb.load(StringIO.new(bytes))].each do |workbook|
      shape, chart = workbook.sheet(0).then { |sheet| [sheet.shapes.first, sheet.charts.first] }
      assert_equal({ **line, head_end: { type: :arrow } }, shape.line.to_h)
      assert_equal(line, chart.series.first.line.to_h)
      assert_equal(shape, Xlsxrb::Elements::Shape.new(**shape.to_h))
      assert_equal(chart, Xlsxrb::Elements::Chart.new(**chart.to_h))
    end
    assert_include(sheet_xml(bytes, "xl/drawings/drawing1.xml"), '<a:ln w="28575" cap="rnd"><a:noFill/><a:prstDash val="dash"/><a:round/><a:headEnd type="arrow"/></a:ln>')
  end

  def test_the_lines_of_a_scatter_chart_that_excel_saved_without_them_are_taken_again
    charts = Xlsxrb.load(File.expand_path("../fixtures/excel/drawings.xlsx", __dir__)).sheets.flat_map(&:charts)
    given = charts.find { |chart| chart.series.any? { |series| series.line&.none? } }
    assert_equal({ none: true, width: 3.0 }, given.series.first.line.to_h)
    built = Xlsxrb.build { |workbook| workbook.sheet("S") { |sheet| sheet.chart(**given.to_h) } }.sheet(0).charts.first
    assert_equal(given.series.map(&:line), built.series.map(&:line))
  end

  def test_round_trip_preserves_workbook_and_worksheet_attributes
    wb = Xlsxrb.build do |b|
      b.core_properties(creator: "Author One", title: "Comprehensive Round-Trip")
      b.app_properties(company: "Engineering Org")
      b.custom_property("Classification", "Internal")
      b.workbook_protection(lock_structure: true)
      b.defined_name("DataRange", "Sheet1!$A$1:$B$2")
      b.sheet("Sheet1") do |s|
        s.freeze_pane(row: 1, column: 1)
        s.sheet_view(show_grid_lines: false, tab_selected: true, zoom_scale: 120)
        s.sheet_properties(tab_color: "FFFF0000")
        s.sheet_format(default_row_height: 20)
        s.page_setup(orientation: :landscape, paper_size: 9)
        s.page_margins(left: 0.7, right: 0.7, top: 0.75, bottom: 0.75)
        s.header_footer(odd_header: "&CTest Header", odd_footer: "&RPage &P")
        s.print_options(grid_lines: true)
        s.sheet_protection(sheet: true)
        s.merge("C1:D2")
        s.auto_filter = "F1:G2"
        s.conditional_format("A1:A5", type: :cell_is, operator: :greater_than, formulas: "10")
        s.data_validation("B1:B5", type: :whole, operator: :between, formula1: "1", formula2: "100")
        s.row_break(5)
        s.column_break(3)
        s.hyperlink("A2", "https://example.com", tooltip: "Example")
        s.comment("B2", "Audited cell", author: "QA")
        s.image(MINIMAL_PNG, extension: "png", from_column: 4, from_row: 4, to_column: 6, to_row: 6)
        s.table("A1:B5", columns: %w[ColA ColB], name: "RoundTripTable")

        s.row %w[ColA ColB Merged1 Merged2]
        s.row [15, 50, "MergedVal", ""]
        s.row [5, 20, "", ""]
        s.row [25, 80, "", ""]
        s.row [35, 10, "", ""]
        s.row ["FooterRow", "End", "", ""]
      end
      b.sheet("Sheet2", state: :hidden) do |s|
        s.row ["HiddenContent"]
      end
    end

    tmp1 = Tempfile.new(["fidelity_initial", ".xlsx"])
    tmp2 = Tempfile.new(["fidelity_roundtrip_stream", ".xlsx"])
    tmp3 = Tempfile.new(["fidelity_roundtrip_loaded", ".xlsx"])

    begin
      Xlsxrb.write(tmp1.path, wb)

      # 1. Read back initially
      read1 = Xlsxrb.load(tmp1.path)

      # 2. Round-trip
      Xlsxrb.write(tmp2.path, without_kept_parts(read1))
      read_from_stream = Xlsxrb.load(tmp2.path)

      # 3. Round-trip via loaded in-memory Worksheet
      loaded_wb = Xlsxrb.load(tmp1.path)
      Xlsxrb.write(tmp3.path, without_kept_parts(loaded_wb))
      read_from_loaded = Xlsxrb.load(tmp3.path)

      [read_from_stream, read_from_loaded].each do |roundtrip_wb|
        assert_equal "Author One", roundtrip_wb.core_properties.creator
        assert_equal "Comprehensive Round-Trip", roundtrip_wb.core_properties.title
        assert_equal "Engineering Org", roundtrip_wb.app_properties.company
        assert_equal({ "Classification" => { name: "Classification", value: "Internal", type: :string } }, roundtrip_wb.custom_properties.transform_values(&:to_h))
        assert_equal({ lock_structure: true }, roundtrip_wb.workbook_protection.to_h)
        assert_equal :hidden, roundtrip_wb.sheet(1).state
        assert_equal([{ name: "DataRange", hidden: false, value: "Sheet1!$A$1:$B$2" }], roundtrip_wb.defined_names.map(&:to_h))

        s = roundtrip_wb.sheet(0)
        assert_equal({ row: 1, column: 1, top_left_cell: "B2", state: :frozen, active_pane: :bottom_right }, s.freeze_pane.to_h)
        assert_equal({ show_grid_lines: false, tab_selected: true, zoom_scale: 120 }, s.sheet_view.to_h)
        assert_equal({ orientation: :landscape, paper_size: 9 }, s.page_setup.to_h)
        assert_equal(0.7, s.page_margins.left)
        assert_equal(0.7, s.page_margins.right)
        assert_equal(0.75, s.page_margins.top)
        assert_equal(0.75, s.page_margins.bottom)
        assert_equal({ odd_header: "&CTest Header", odd_footer: "&RPage &P" }, s.header_footer.to_h)
        assert_equal({ grid_lines: true }, s.print_options.to_h)
        assert_equal({ sheet: true }, s.sheet_protection.to_h)
        assert_equal ["C1:D2"], s.merged_cells
        assert_equal "F1:G2", s.auto_filter.ref
        assert_equal [{ id: 5, max: 16_383, manual: true }], s.row_breaks.map(&:to_h)
        assert_equal [{ id: 3, max: 1_048_575, manual: true }], s.column_breaks.map(&:to_h)
        assert_equal([{ ref: "A2", url: "https://example.com", tooltip: "Example" }], s.hyperlinks.map(&:to_h))
        assert_equal [{ ref: "B2", text: "Audited cell", author: "QA", visible: false }], s.comments.map(&:to_h)
        assert_equal 1, s.images.size
        assert_equal 1, s.tables.size
        assert_equal "RoundTripTable", s.tables.first.name
        assert_equal "A1:B5", s.tables.first.ref
        assert_equal [{ id: 1, name: "ColA" }, { id: 2, name: "ColB" }], s.tables.first.columns.map(&:to_h)
        assert_equal [{ sqref: "A1:A5", type: :cell_is, priority: 1, operator: :greater_than, formulas: ["10"] }], s.conditional_formats.map(&:to_h)
        assert_equal [{ sqref: "B1:B5", type: :whole, operator: :between, show_error_message: true, formula1: "1", formula2: "100" }], s.data_validations.map(&:to_h)
        assert_equal({ tab_color: { rgb: "FFFF0000" } }, s.sheet_properties.to_h)
        assert_equal({ default_row_height: 20.0, custom_height: true }, s.sheet_format.to_h)
      end
    ensure
      tmp1.close!
      tmp2.close!
      tmp3.close!
    end
  end

  def test_phase3_features_round_trip_via_load_and_read
    wb = Xlsxrb.build do |b|
      b.sheet("Analytics") do |s|
        s.row(%w[Month Sales Expenses])
        s.row(["Jan", 100, 80])
        s.row(["Feb", 120, 90])
        s.row(["Mar", 150, 110])
        s.print_area = "A1:C4"
        s.print_titles(rows: "1:1", columns: "A:A")
        s.sparkline_group(
          sparklines: [{ sqref: "D2", formula: "B2:C2" }],
          type: :line,
          markers: true,
          high: true,
          color_series: "FF0000FF",
          manual_max: 200,
          line_weight: 1.5
        )
        s.chart(:column) do |c|
          c.title = "Quarterly Sales"
          c.series(name: "Sales", values: "Analytics!$B$2:$B$4", categories: "Analytics!$A$2:$A$4")
        end
      end
    end

    tmp = Tempfile.new(["phase3_features", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path, wb)

      # 1. Test via Xlsxrb.load
      loaded = Xlsxrb.load(tmp.path)
      ws = loaded.sheet(0)
      assert_equal("A1:C4", ws.print_area)
      assert_not_nil(ws.print_titles)
      assert_equal("1:1", ws.print_titles.rows)
      assert_equal("A:A", ws.print_titles.columns)

      assert_equal(1, ws.sparkline_groups.size)
      sg = ws.sparkline_groups.first
      assert_instance_of(Xlsxrb::Elements::SparklineGroup, sg)
      assert_equal(:line, sg.type)
      assert_equal(true, sg.markers?)
      assert_equal(true, sg.high?)
      assert_equal(Xlsxrb::Elements::Color.new(rgb: "FF0000FF"), sg.color_series)
      assert_equal(200, sg.manual_max)
      assert_equal(1.5, sg.line_weight)
      assert_equal(1, sg.sparklines.size)
      assert_equal("D2", sg.sparklines.first.sqref)

      assert_equal(1, ws.charts.size)
      ch = ws.charts.first
      assert_instance_of(Xlsxrb::Elements::Chart, ch)
      assert_equal(:bar, ch.type)
      assert_equal("Quarterly Sales", ch.title.text)

      # 2. Test via Xlsxrb.read (StreamSheet streaming mode)
      read_sheets = []
      Xlsxrb.read(tmp.path) do |stream_sheet|
        read_sheets << stream_sheet
        assert_equal("A1:C4", stream_sheet.print_area)
        assert_not_nil(stream_sheet.print_titles)
        assert_equal("1:1", stream_sheet.print_titles.rows)
        assert_equal("A:A", stream_sheet.print_titles.columns)

        assert_equal(1, stream_sheet.sparkline_groups.size)
        st_sg = stream_sheet.sparkline_groups.first
        assert_instance_of(Xlsxrb::Elements::SparklineGroup, st_sg)
        assert_equal(:line, st_sg.type)
        assert_equal(true, st_sg.markers?)
        assert_equal(true, st_sg.high?)
        assert_equal(Xlsxrb::Elements::Color.new(rgb: "FF0000FF"), st_sg.color_series)
        assert_equal(200, st_sg.manual_max)
        assert_equal(1.5, st_sg.line_weight)
        assert_equal(1, stream_sheet.sparkline_groups.first.sparklines.size)
        assert_equal("D2", stream_sheet.sparkline_groups.first.sparklines.first.sqref)

        assert_equal(1, stream_sheet.charts.size)
        st_ch = stream_sheet.charts.first
        assert_instance_of(Xlsxrb::Elements::Chart, st_ch)
        assert_equal(:bar, st_ch.type)
        assert_equal("Quarterly Sales", st_ch.title.text)

        # 3. Test StreamSheet#load materialization preserving all Phase 3 properties
        mat_ws = stream_sheet.load
        assert_equal("A1:C4", mat_ws.print_area)
        assert_not_nil(mat_ws.print_titles)
        assert_equal("1:1", mat_ws.print_titles.rows)
        assert_equal("A:A", mat_ws.print_titles.columns)
        assert_equal(1, mat_ws.sparkline_groups.size)
        assert_equal(1, mat_ws.charts.size)
      end
      assert_equal(1, read_sheets.size)
    ensure
      tmp.close!
    end
  end

  def test_filter_top10_without_top_attribute_stays_a_top_filter
    source = Xlsxrb.write do |w|
      w.sheet("S") do |s|
        s.row(%w[a b c])
        s.auto_filter = "A1:C2"
        s.filter_column(0, { type: :top10, value: 3 })
        s.filter_column(1, { type: :top10, value: 3, top: false, percent: true })
      end
    end
    # ECMA-376 gives top the default true and percent the default false.
    assert_equal(['<top10 val="3"/>', '<top10 top="0" percent="1" val="3"/>'], sheet_xml(source).scan(/<top10[^>]*>/))

    loaded = Xlsxrb.load(StringIO.new(source))
    filters = loaded.sheet(0).filter_columns
    assert_equal([true, false], [filters[0].top10.top?, filters[0].top10.percent?])
    assert_equal([false, true], [filters[1].top10.top?, filters[1].top10.percent?])

    written = sheet_xml(Xlsxrb.write(loaded)).scan(/<top10[^>]*>/)
    assert_no_match(/top="0"/, written[0])
    assert_match(/top="0"/, written[1])

    spelled_out = with_sheet_xml(source) { |xml| xml.sub('<top10 val="3"/>', '<top10 top="true" percent="true" val="3"/>').sub('top="0" percent="1"', 'top="false" percent="false"') }
    filters = Xlsxrb.load(StringIO.new(spelled_out)).sheet(0).filter_columns
    assert_equal([[true, true], [false, false]], [0, 1].map { |i| [filters[i].top10.top?, filters[i].top10.percent?] })
  end

  def test_auto_page_breaks_is_written_in_build_and_stream
    {
      { fit_to_page: true, auto_page_breaks: false } => '<pageSetUpPr autoPageBreaks="0" fitToPage="1"/>',
      { auto_page_breaks: false } => '<pageSetUpPr autoPageBreaks="0"/>',
      { auto_page_breaks: true } => '<pageSetUpPr autoPageBreaks="1"/>',
      { fit_to_page: true } => '<pageSetUpPr fitToPage="1"/>'
    }.each do |options, expected|
      definition = lambda do |w|
        w.sheet("S") do |s|
          s.sheet_properties(**options)
          s.row([1])
        end
      end
      built = Xlsxrb.write(Xlsxrb.build(&definition))
      [built, Xlsxrb.write(&definition), Xlsxrb.write(Xlsxrb.load(StringIO.new(built)))].each do |bytes|
        assert_equal([expected], sheet_xml(bytes).scan(%r{<pageSetUpPr[^>]*/>}), options.inspect)
        assert_equal(options.fetch(:auto_page_breaks, true), Xlsxrb.load(StringIO.new(bytes)).sheet(0).sheet_properties.auto_page_breaks?)
      end
    end
  end

  def test_filter_calendar_type_and_date_group_items_survive_build_load_and_write
    date_group_items = [{ date_time_grouping: :month, year: 2024, month: 3 }, { date_time_grouping: :second, year: 2024, month: 3, day: 9, hour: 8, minute: 7, second: 6 }]
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.row(%w[a b c])
        s.auto_filter = "A1:C2"
        s.filter_column(0, { filters: ["x"], calendar_type: :gregorian, date_group_items: date_group_items })
        s.filter_column(1, { type: :filters, date_group_items: [{ date_time_grouping: :year, year: 2023 }] })
        s.filter_column(2, { filters: ["y"], calendar_type: :japan })
      end
    end
    expected = [
      '<filterColumn colId="0"><filters calendarType="gregorian"><filter val="x"/>' \
      '<dateGroupItem dateTimeGrouping="month" year="2024" month="3"/>' \
      '<dateGroupItem dateTimeGrouping="second" year="2024" month="3" day="9" hour="8" minute="7" second="6"/></filters></filterColumn>',
      '<filterColumn colId="1"><filters><dateGroupItem dateTimeGrouping="year" year="2023"/></filters></filterColumn>',
      '<filterColumn colId="2"><filters calendarType="japan"><filter val="y"/></filters></filterColumn>'
    ]

    built = Xlsxrb.build(&definition)
    streamed = Xlsxrb.write(&definition)
    loaded = Xlsxrb.load(StringIO.new(streamed))
    [Xlsxrb.write(built), streamed, Xlsxrb.write(loaded)].each do |bytes|
      assert_equal(expected, sheet_xml(bytes).scan(%r{<filterColumn.*?</filterColumn>}))
    end
    [built, loaded].each do |workbook|
      filters = workbook.sheet(0).filter_columns
      assert_equal([:gregorian, nil, :japan], filters.values.map(&:calendar_type))
      assert_equal([[[:month, 2024, 3, nil], [:second, 2024, 3, 6]], [[:year, 2023, nil, nil]], []],
                   filters.values.map { |filter| filter.date_group_items.map { |item| [item.date_time_grouping, item.year, item.month, item.second] } })
      assert_equal([["x"], [], ["y"]], filters.values.map(&:filters))
    end
    Xlsxrb.read(StringIO.new(streamed)) { |stream_sheet| assert_equal(loaded.sheet(0).filter_columns, stream_sheet.filter_columns) }
  end

  def test_filter_column_shorthand_values_are_written_alike_in_build_and_stream
    { %w[p q] => '<filters><filter val="p"/><filter val="q"/></filters>', [1, 2] => '<filters><filter val="1"/><filter val="2"/></filters>', [] => "" }.each do |shorthand, expected|
      assert_filter_shorthand_written_alike(shorthand, expected)
    end
  end

  def test_filter_column_single_value_is_written_alike_in_build_and_stream
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    { "solo" => '<filters><filter val="solo"/></filters>', 5 => '<filters><filter val="5"/></filters>' }.each do |value, expected|
      assert_filter_shorthand_written_alike(value, expected)
    end
  end

  def test_sort_state_is_written_without_an_auto_filter
    without_filter = lambda do |w|
      w.sheet("S") do |s|
        s.row(%w[a b c])
        s.row([1, 2, 3])
        s.merge("E1:F1")
        s.sort_state("A1:C2", [{ ref: "A1:A2", descending: true }], case_sensitive: true)
      end
    end
    with_filter = lambda do |w|
      w.sheet("S") do |s|
        s.row(%w[a b c])
        s.auto_filter = "A1:C2"
        s.sort_state("A1:C2", [{ ref: "A1:A2", descending: true }], case_sensitive: true)
      end
    end
    sort_state_xml = '<sortState ref="A1:C2" caseSensitive="1"><sortCondition ref="A1:A2" descending="1"/></sortState>'

    built = Xlsxrb.write(Xlsxrb.build(&without_filter))
    [built, Xlsxrb.write(&without_filter), Xlsxrb.write(Xlsxrb.load(StringIO.new(built)))].each do |bytes|
      xml = sheet_xml(bytes)
      # ECMA-376 places sortState after autoFilter and before mergeCells in a worksheet.
      assert_include(xml, "</sheetData>#{sort_state_xml}<mergeCells")
      assert_not_include(xml, "<autoFilter")
      sort_state = Xlsxrb.load(StringIO.new(bytes)).sheet(0).sort_state
      assert_equal(["A1:C2", true], [sort_state.ref, sort_state.case_sensitive?])
    end
    [Xlsxrb.write(Xlsxrb.build(&with_filter)), Xlsxrb.write(&with_filter)].each do |bytes|
      assert_include(sheet_xml(bytes), "<autoFilter ref=\"A1:C2\">#{sort_state_xml}</autoFilter>")
    end
  end

  X14_DATA_BAR_ID = "{A1B2C3D4-0000-4000-8000-000000000001}"
  # What Excel 2010 and later add for a data bar: an id inside the rule, and the rule
  # again, in another namespace, inside the extLst of the worksheet.
  X14_DATA_BAR_RULE_EXT = <<~XML.delete("\n")
    <extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}">
    <x14:id>#{X14_DATA_BAR_ID}</x14:id></ext></extLst>
  XML
  X14_DATA_BAR_SHEET_EXT = <<~XML.delete("\n")
    <extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}">
    <x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">
    <x14:cfRule type="dataBar" id="#{X14_DATA_BAR_ID}"><x14:dataBar minLength="0" maxLength="100" border="1">
    <x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:borderColor rgb="FF638EC6"/><x14:negativeFillColor rgb="FFFF0000"/>
    </x14:dataBar></x14:cfRule><xm:sqref>A1:A9</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>
  XML

  def test_x14_data_bar_in_ext_lst_is_not_loaded_as_a_second_conditional_format
    plain = Xlsxrb.write do |w|
      w.sheet("S") do |s|
        s.row([1])
        s.conditional_format("A1:A9", type: :data_bar, data_bar: { color: "FF638EC6" })
        s.conditional_format("B1:B9", type: :cell_is, operator: :greater_than, formulas: "1")
      end
    end
    with_ext = with_sheet_xml(plain) do |xml|
      xml.sub("</dataBar>", "</dataBar>#{X14_DATA_BAR_RULE_EXT}").sub("</worksheet>", "#{X14_DATA_BAR_SHEET_EXT}</worksheet>")
    end
    assert_equal(2, sheet_xml(with_ext).scan("x14:cfRule").size)

    expected = Xlsxrb.load(StringIO.new(plain)).sheet(0).conditional_formats
    assert_equal(%w[A1:A9 B1:B9], expected.map(&:sqref))
    loaded = Xlsxrb.load(StringIO.new(with_ext))
    assert_equal(expected, loaded.sheet(0).conditional_formats)
    Xlsxrb.read(StringIO.new(with_ext)) { |stream_sheet| assert_equal(expected, stream_sheet.conditional_formats) }
    assert_equal(sheet_xml(plain).scan(%r{<conditionalFormatting.*?</conditionalFormatting>}), sheet_xml(Xlsxrb.write(loaded)).scan(%r{<conditionalFormatting.*?</conditionalFormatting>}))
  end

  def test_conditional_format_priorities_count_across_the_sheet_in_build_and_stream
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.row([1, 2, 3])
        s.conditional_format("A1:A9", type: :cell_is, operator: :greater_than, formulas: "1", fill_color: "FFFF0000")
        s.conditional_format("B1:B9", type: :cell_is, operator: :less_than, formulas: "2", fill_color: "FF00FF00")
        s.conditional_format("A1:A9", type: :cell_is, operator: :equal, formulas: "3", fill_color: "FF0000FF")
        s.conditional_format("C1:C9", type: :cell_is, operator: :equal, formulas: "4", fill_color: "FF0000FF", priority: 9)
        s.conditional_format("C1:C9", type: :cell_is, operator: :equal, formulas: "5", fill_color: "FF0000FF")
      end
    end
    [Xlsxrb.write(Xlsxrb.build(&definition)), Xlsxrb.write(&definition)].each do |bytes|
      assert_equal([1, 3, 2, 9, 5], sheet_xml(bytes).scan(/<cfRule[^>]*priority="(\d+)"/).flatten.map(&:to_i))
      assert_equal([1, 2, 3, 9, 5], Xlsxrb.load(StringIO.new(bytes)).sheet(0).conditional_formats.sort_by { |cf| cf.formulas.first.to_i }.map(&:priority))
    end
  end

  def test_icon_set_without_the_icon_set_attribute_stays_the_schema_default
    source = Xlsxrb.write do |w|
      w.sheet("S") do |s|
        s.row([1, 2, 3])
        s.conditional_format("A1:C1", type: :icon_set, icon_set: { icon_style: :three_arrows })
      end
    end
    # ECMA-376 gives the iconSet attribute the default 3TrafficLights1.
    without_attribute = with_sheet_xml(source) { |xml| xml.sub('<iconSet iconSet="3Arrows">', "<iconSet>") }
    assert_equal(["<iconSet>"], sheet_xml(without_attribute).scan(/<iconSet[^>]*>/))

    loaded = Xlsxrb.load(StringIO.new(without_attribute))
    assert_equal(:three_traffic_lights1, loaded.sheet(0).conditional_formats.first.icon_set.icon_style)
    assert_equal(['<iconSet iconSet="3TrafficLights1">'], sheet_xml(Xlsxrb.write(loaded)).scan(/<iconSet[^>]*>/))

    loaded = Xlsxrb.load(StringIO.new(source))
    assert_equal(:three_arrows, loaded.sheet(0).conditional_formats.first.icon_set.icon_style)
    assert_equal(['<iconSet iconSet="3Arrows">'], sheet_xml(Xlsxrb.write(loaded)).scan(/<iconSet[^>]*>/))
  end

  def test_streamed_file_has_the_styles_and_style_indexes_of_a_built_one
    {
      "no dates" => ->(s) { s.row(["a", 1], cell_styles: [:strong, nil]) },
      "a date and a time" => ->(s) { s.row([Date.new(2026, 1, 2), Time.utc(2026, 1, 2, 3), "a"], cell_styles: [nil, nil, :strong]) },
      "a time before a date" => lambda do |s|
        s.row([Time.utc(2026, 1, 2, 3)])
        s.row([Date.new(2026, 1, 2)])
      end
    }.each do |name, rows|
      definition = lambda do |w|
        w.style(:strong, bold: true)
        w.sheet("S", &rows)
      end
      built = Xlsxrb.load(StringIO.new(Xlsxrb.write(Xlsxrb.build(&definition))))
      streamed = Xlsxrb.load(StringIO.new(Xlsxrb.write(&definition)))
      assert_equal(built.styles, streamed.styles, name)
      assert_equal(built.sheet(0).rows.map { |row| row.cells.map(&:style_index) }, streamed.sheet(0).rows.map { |row| row.cells.map(&:style_index) }, name)
    end

    without_dates = Xlsxrb.load(StringIO.new(Xlsxrb.write { |w| w.sheet("S") { |s| s.row(["a"]) } }))
    assert_equal({}, without_dates.styles.to_h.fetch(:number_formats))
    assert_equal(1, without_dates.styles.to_h.fetch(:cell_formats).size)
  end

  def test_pivot_table_predicates_agree_between_built_and_loaded
    flags = %i[show_row_headers? show_column_headers? show_row_stripes? show_column_stripes?]
    {
      { column_grand_totals: false, style_info: { name: "PivotStyleLight16", show_row_headers: true, show_column_headers: true, show_row_stripes: true, show_column_stripes: true } } =>
        [false, true, true, true, true, true],
      { row_grand_totals: false, style_info: { name: "PivotStyleLight16", show_row_headers: true, show_column_headers: false, show_row_stripes: false, show_column_stripes: true } } =>
        [true, false, true, false, false, true],
      { column_grand_totals: true } => [true, true, false, false, false, false]
    }.each do |options, expected|
      definition = lambda do |w|
        w.sheet("S") do |s|
          s.row(%w[k v])
          s.row(["a", 1])
          s.pivot_table("A1:B2", row_fields: [0], data_fields: [{ field: 1, subtotal: :sum }], **options)
        end
      end
      built = Xlsxrb.build(&definition)
      workbooks = [built, Xlsxrb.load(StringIO.new(Xlsxrb.write(built))), Xlsxrb.load(StringIO.new(Xlsxrb.write(&definition)))]
      workbooks.each_with_index do |workbook, index|
        pivot_table = workbook.sheet(0).pivot_tables.first
        shown = [pivot_table.column_grand_totals?, pivot_table.row_grand_totals?, *flags.map { |flag| pivot_table.style_info&.public_send(flag) || false }]
        assert_equal(expected, shown, "#{options.inspect} (workbook #{index})")
      end
    end
  end

  def test_page_setup_writes_every_attribute_it_takes_in_build_and_stream
    {
      { cell_comments: :at_end } => 'cellComments="atEnd"',
      { cell_comments: :as_displayed } => 'cellComments="asDisplayed"',
      { use_first_page_number: true, first_page_number: 3 } => 'firstPageNumber="3" useFirstPageNumber="1"',
      { use_first_page_number: false } => nil,
      { copies: 2 } => 'copies="2"',
      { cell_errors: :dash } => 'errors="dash"',
      { cell_errors: :na, paper_width: "100mm", paper_height: "3.5in" } => 'errors="NA" paperWidth="100mm" paperHeight="3.5in"',
      { use_printer_defaults: false } => 'usePrinterDefaults="0"',
      { use_printer_defaults: true } => nil
    }.each do |options, expected|
      definition = lambda do |w|
        w.sheet("S") do |s|
          s.page_setup(**options)
          s.row([1])
        end
      end
      built = Xlsxrb.write(Xlsxrb.build(&definition))
      [built, Xlsxrb.write(&definition), Xlsxrb.write(Xlsxrb.load(StringIO.new(built)))].each do |bytes|
        assert_equal(expected ? ["<pageSetup #{expected}/>"] : [], sheet_xml(bytes).scan(/<pageSetup[^>]*>/), options.inspect)
        page_setup = Xlsxrb.load(StringIO.new(bytes)).sheet(0).page_setup
        expected_attributes = Xlsxrb::Elements::PageSetup.new(**options)
        assert_equal(%i[cell_comments use_first_page_number? first_page_number copies use_printer_defaults? cell_errors paper_width paper_height].map { |name| expected_attributes.public_send(name) },
                     %i[cell_comments use_first_page_number? first_page_number copies use_printer_defaults? cell_errors paper_width paper_height].map { |name| page_setup.public_send(name) }, options.inspect)
      end
    end
  end

  def test_page_setup_checks_the_values_of_cell_errors_and_paper_lengths
    { { cell_errors: :hidden } => /Invalid cell_errors: :hidden/, { paper_width: "wide" } => /Invalid paper_width: "wide" \(expected a length with its unit/,
      { paper_height: 297 } => /Invalid paper_height: 297/ }.each do |options, message|
      error = assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.page_setup(**options) } } }
      assert_match(message, error.message)
      error = assert_raise(ArgumentError) { Xlsxrb.write(StringIO.new) { |w| w.sheet("S") { |s| s.page_setup(**options) } } }
      assert_match(message, error.message)
    end
  end

  def test_the_security_descriptors_of_a_protected_range_are_kept
    file = Xlsxrb.write { |w| w.sheet("S") { |s| s.protected_range("Data", "A1:B2") } }
    file = with_sheet_xml(file) do |xml|
      xml.sub(%r{(<protectedRange [^>]*)/>}, '\1><securityDescriptor>O:WDG:WD</securityDescriptor><securityDescriptor>D:&amp;</securityDescriptor></protectedRange>')
    end
    loaded = Xlsxrb.load(StringIO.new(file))

    assert_equal(["O:WDG:WD", "D:&"], loaded.sheet(0).protected_ranges.first.security_descriptors)
    assert_include(sheet_xml(Xlsxrb.write(loaded)), "<securityDescriptor>O:WDG:WD</securityDescriptor><securityDescriptor>D:&amp;</securityDescriptor>")
    assert_equal([], Xlsxrb::Elements::ProtectedRange.new(name: "Data", sqref: "A1").security_descriptors)
  end

  def test_sheet_properties_attributes_are_written_in_build_and_stream_and_load_back
    {
      { sync_horizontal: true, sync_vertical: true, sync_ref: "B2", transition_evaluation: true, transition_entry: true, published: false,
        code_name: "Data", filter_mode: true, enable_format_conditions_calculation: false } =>
        '<sheetPr syncHorizontal="1" syncVertical="1" syncRef="B2" transitionEvaluation="1" transitionEntry="1" published="0" ' \
        'codeName="Data" filterMode="1" enableFormatConditionsCalculation="0"/>',
      { sync_horizontal: false, sync_vertical: false, transition_evaluation: false, transition_entry: false, published: true,
        filter_mode: false, enable_format_conditions_calculation: true } =>
        '<sheetPr syncHorizontal="0" syncVertical="0" transitionEvaluation="0" transitionEntry="0" published="1" ' \
        'filterMode="0" enableFormatConditionsCalculation="1"/>',
      { sync_vertical: true, tab_color: "FFFF0000" } => '<sheetPr syncVertical="1">',
      { filter_mode: true } => '<sheetPr filterMode="1"/>',
      { sync_ref: "C3" } => '<sheetPr syncRef="C3"/>'
    }.each do |options, expected|
      definition = lambda do |w|
        w.sheet("S") do |s|
          s.sheet_properties(**options)
          s.row([1])
        end
      end
      built = Xlsxrb.build(&definition)
      written = Xlsxrb.write(built)
      [written, Xlsxrb.write(&definition), Xlsxrb.write(Xlsxrb.load(StringIO.new(written)))].each do |bytes|
        assert_equal([expected], sheet_xml(bytes).scan(/<sheetPr[^>]*>/), options.inspect)
        assert_equal(built.sheet(0).sheet_properties, Xlsxrb.load(StringIO.new(bytes)).sheet(0).sheet_properties, options.inspect)
      end
    end
  end

  def test_filter_enums_given_as_symbols_are_written_as_schema_values_in_build_and_stream
    {
      { dynamic_filter: { type: :above_average } } => '<dynamicFilter type="aboveAverage"/>',
      { dynamic_filter: { type: :year_to_date } } => '<dynamicFilter type="yearToDate"/>',
      { dynamic_filter: { type: :q1 } } => '<dynamicFilter type="Q1"/>',
      { dynamic_filter: { type: :m12 } } => '<dynamicFilter type="M12"/>',
      { dynamic_filter: { type: :last_week } } => '<dynamicFilter type="lastWeek"/>',
      { type: :custom, operator: :greater_than, value: 1 } => '<customFilters><customFilter operator="greaterThan" val="1"/></customFilters>',
      { type: :custom, operator: :less_than, value: 1 } => '<customFilters><customFilter operator="lessThan" val="1"/></customFilters>',
      { custom_filters_and: true, custom_filters: [{ operator: :greater_than_or_equal, value: 1 }, { operator: :not_equal, value: 5 }] } =>
        '<customFilters and="1"><customFilter operator="greaterThanOrEqual" val="1"/><customFilter operator="notEqual" val="5"/></customFilters>',
      { type: :filters, calendar_type: :gregorian_us, date_group_items: [{ date_time_grouping: :month, year: 2024, month: 3 }] } =>
        '<filters calendarType="gregorianUs"><dateGroupItem dateTimeGrouping="month" year="2024" month="3"/></filters>',
      { filters: ["a"], calendar_type: :gregorian_xlit_english } => '<filters calendarType="gregorianXlitEnglish"><filter val="a"/></filters>'
    }.each do |filter, expected|
      definition = lambda do |w|
        w.sheet("S") do |s|
          s.row(%w[a b c])
          s.auto_filter = "A1:C2"
          s.filter_column(1, filter)
        end
      end
      built = Xlsxrb.write(Xlsxrb.build(&definition))
      [built, Xlsxrb.write(&definition), Xlsxrb.write(Xlsxrb.load(StringIO.new(built)))].each do |bytes|
        assert_equal(["<filterColumn colId=\"1\">#{expected}</filterColumn>"], sheet_xml(bytes).scan(%r{<filterColumn.*?</filterColumn>}), filter.inspect)
      end
    end
  end

  def test_pivot_table_style_is_written_from_a_name_or_a_hash_in_build_and_stream
    {
      "PivotStyleLight16" => '<pivotTableStyleInfo name="PivotStyleLight16"/>',
      { name: "PivotStyleMedium9", show_row_headers: true, show_column_headers: true, show_row_stripes: false, show_column_stripes: true, show_last_column: true } =>
        '<pivotTableStyleInfo name="PivotStyleMedium9" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="1" showLastColumn="1"/>'
    }.each do |style, expected|
      definition = pivot_table_with_style(style)
      built = Xlsxrb.build(&definition)
      written = Xlsxrb.write(built)
      [written, Xlsxrb.write(&definition), Xlsxrb.write(without_kept_parts(Xlsxrb.load(StringIO.new(written))))].each do |bytes|
        assert_equal([expected], sheet_xml(bytes, "xl/pivotTables/pivotTable1.xml").scan(/<pivotTableStyleInfo[^>]*>/), style.inspect)
      end
      loaded = Xlsxrb.load(StringIO.new(written)).sheet(0).pivot_tables.first.style_info
      assert_equal(Xlsxrb::Elements::PivotTableStyleInfo.new(**(style.is_a?(String) ? { name: style } : style)), loaded)
      assert_equal(loaded, built.sheet(0).pivot_tables.first.style_info, style.inspect)
    end
  end

  def test_pivot_table_style_that_cannot_be_written_is_rejected_in_build_and_stream
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    {
      { name: "PivotStyleLight16", show_colum_headers: true } => "unknown keyword: :show_colum_headers for pivot_table style_info; did you mean :show_column_headers?",
      { show_first_column: true } => "unknown keyword: :show_first_column for pivot_table style_info; did you mean :show_last_column?",
      :PivotStyleLight16 => "Invalid style_info: :PivotStyleLight16 (expected a style name String or a Hash)",
      16 => "Invalid style_info: 16 (expected a style name String or a Hash)"
    }.each do |style, message|
      definition = pivot_table_with_style(style)
      assert_raise(ArgumentError.new(message)) { Xlsxrb.build(&definition) }
      assert_raise(ArgumentError.new(message)) { Xlsxrb.write(&definition) }
    end
  end

  def test_chart_of_a_built_workbook_has_the_cached_values_of_cells_on_other_sheets
    workbook = Xlsxrb.build do |w|
      w.sheet("Sheet1") { |s| s.row(["k", 9]) }
      w.sheet("My Data") do |s|
        s.row(%w[Quarter Sales])
        s.row(["Q1", 10])
        s.row(["Q2", 20])
      end
      w.sheet("Charts") do |s|
        s.row(["own", 5])
        s.chart(type: :column, series: [
                  { name: "'My Data'!$B$1", categories: "'My Data'!$A$2:$A$3", values: "'My Data'!$B$2:$B$3" },
                  { categories: "Charts!$A$1:$A$1", values: "Sheet1!$B$1:$B$1" }
                ])
      end
    end
    written = Xlsxrb.write(workbook)
    chart_xml = sheet_xml(written, "xl/charts/chart1.xml")
    caches = chart_xml.scan(%r{<c:f>([^<]*)</c:f><c:(?:str|num)Cache>(.*?)</c:(?:str|num)Cache>}).to_h { |ref, cache| [ref, cache.scan(%r{<c:v>([^<]*)</c:v>}).flatten] }

    assert_equal({ "&apos;My Data&apos;!$B$1" => ["Sales"], "&apos;My Data&apos;!$A$2:$A$3" => %w[Q1 Q2], "&apos;My Data&apos;!$B$2:$B$3" => %w[10 20],
                   "Charts!$A$1:$A$1" => ["own"], "Sheet1!$B$1:$B$1" => ["9"] }, caches)
    assert_equal(5, chart_xml.scan("<c:f>").size)
    assert_equal(chart_xml, sheet_xml(Xlsxrb.write(without_kept_parts(Xlsxrb.load(StringIO.new(written)))), "xl/charts/chart1.xml"))
  end

  def test_sizes_given_as_integers_are_the_floats_of_the_loaded_workbook
    built = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.sheet_format(default_row_height: 15, default_column_width: 10)
        s.page_margins(left: 1, right: 2, top: 3, bottom: 4, header: 5, footer: 6)
        s.row([1], height: 20)
        s.row([2], height: 30.5)
        s.row([3])
      end
    end
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(built)))
    sheet = built.sheet(0)

    assert_equal([20.0, 30.5, nil], sheet.rows.map(&:height))
    assert_equal([Float, Float, NilClass], sheet.rows.map { |row| row.height.class })
    assert_equal([true, true, false], sheet.rows.map(&:custom_height?))
    assert_equal({ default_row_height: 15.0, default_column_width: 10.0, custom_height: true }, sheet.sheet_format.to_h)
    assert_equal({ left: 1.0, right: 2.0, top: 3.0, bottom: 4.0, header: 5.0, footer: 6.0 }, sheet.page_margins.to_h)
    {
      rows: [sheet.rows, loaded.sheet(0).rows],
      sheet_format: [sheet.sheet_format, loaded.sheet(0).sheet_format],
      page_margins: [sheet.page_margins, loaded.sheet(0).page_margins]
    }.each do |name, (built_value, loaded_value)|
      assert_true(built_value.eql?(loaded_value), name.to_s)
      assert_equal(loaded_value.hash, built_value.hash, name.to_s)
    end
  end

  def test_rich_text_given_to_a_comment_is_written_with_its_runs_in_build_stream_and_rewrite
    rich_text = Xlsxrb.rich_text(["Bold ", { bold: true, color: "FFFF0000", size: 9, name: "Tahoma" }], "plain")
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.row(["a"])
        s.comment("A1", rich_text, author: "me")
        s.comment("B1", "plain text", author: "me")
      end
    end
    expected = '<comment ref="A1" authorId="0"><text><r><rPr><b/><sz val="9"/><color rgb="FFFF0000"/><rFont val="Tahoma"/></rPr><t xml:space="preserve">Bold </t></r><r><t>plain</t></r></text></comment>' \
               '<comment ref="B1" authorId="0"><text><r><t>plain text</t></r></text></comment>'
    built = Xlsxrb.build(&definition)
    written = Xlsxrb.write(built)
    loaded = Xlsxrb.load(StringIO.new(written))
    [written, Xlsxrb.write(&definition)].each do |bytes|
      assert_equal(expected, sheet_xml(bytes, "xl/comments1.xml")[%r{<commentList>(.*)</commentList>}m, 1])
    end
    assert_equal(built, loaded)
    [built, loaded, Xlsxrb.load(StringIO.new(Xlsxrb.write(loaded)))].each do |workbook|
      assert_equal([rich_text, "plain text"], workbook.sheet(0).comments.map(&:text))
    end
  end

  def test_every_font_element_of_a_differential_format_is_written_in_build_stream_and_rewrite
    font = { bold: true, italic: false, strike: true, outline: true, shadow: true, condense: true, extend: false, underline: :double,
             vertical_align: :superscript, size: 12, color: "FFFF0000", name: "MS PGothic", family: 3, charset: 128, scheme: :minor }
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.row([1, 2])
        s.conditional_format("A1:B1", type: :cell_is, operator: :greater_than, formulas: "0", font: font)
      end
    end
    expected = '<dxf><font><b/><i val="0"/><strike/><outline/><shadow/><condense/><extend val="0"/><u val="double"/><vertAlign val="superscript"/>' \
               '<sz val="12"/><color rgb="FFFF0000"/><name val="MS PGothic"/><family val="3"/><charset val="128"/><scheme val="minor"/></font></dxf>'
    built = Xlsxrb.build(&definition)
    written = Xlsxrb.write(built)
    loaded = Xlsxrb.load(StringIO.new(written))
    [written, Xlsxrb.write(&definition), Xlsxrb.write(loaded)].each do |bytes|
      assert_equal(expected, sheet_xml(bytes, "xl/styles.xml")[%r{<dxfs count="1">(.*)</dxfs>}m, 1])
    end
    assert_equal(built, loaded)
    assert_equal({ family: 3, charset: 128, scheme: :minor, outline: true, shadow: true, condense: true, extend: false },
                 loaded.styles.to_h.fetch(:differential_formats).first.fetch(:font).slice(:family, :charset, :scheme, :outline, :shadow, :condense, :extend))
  end

  def test_style_font_without_a_name_or_a_size_is_written_with_that_of_the_default_font
    definition = lambda do |w|
      w.default_font("MS PGothic", 10, charset: 128, family: 3)
      w.style(:strong, bold: true)
      w.style(:other, italic: true, font_name: "Arial")
      w.sheet("S") { |s| s.row(%w[a b c], cell_styles: [:strong, { strike: true }, :other]) }
    end
    typeface = '<name val="MS PGothic"/><family val="3"/><charset val="128"/>'
    fonts = "<font><sz val=\"10\"/>#{typeface}</font><font><b/><sz val=\"10\"/>#{typeface}</font><font><i/><sz val=\"10\"/><name val=\"Arial\"/></font><font><strike/><sz val=\"10\"/>#{typeface}</font>"
    built = Xlsxrb.build(&definition)
    written = Xlsxrb.write(built)
    [written, Xlsxrb.write(&definition), Xlsxrb.write(Xlsxrb.load(StringIO.new(written)))].each do |bytes|
      assert_equal(fonts, sheet_xml(bytes, "xl/styles.xml")[%r{<fonts count="4">(.*)</fonts>}m, 1])
    end
    assert_equal(["MS PGothic", "MS PGothic", "Arial", "MS PGothic"], built.styles.fonts.map(&:name))
    assert_equal(built, Xlsxrb.load(StringIO.new(written)))

    themed = lambda do |w|
      w.default_font("Aptos", 11, scheme: :minor)
      w.style(:strong, bold: true)
      w.sheet("S") { |s| s.row(["a"], cell_styles: [:strong]) }
    end
    plain = lambda do |w|
      w.style(:strong, bold: true)
      w.sheet("S") { |s| s.row(["a"], cell_styles: [:strong]) }
    end
    [Xlsxrb.write(Xlsxrb.build(&themed)), Xlsxrb.write(&themed)].each do |bytes|
      assert_include(sheet_xml(bytes, "xl/styles.xml"), '<font><b/><sz val="11"/><name val="Aptos"/><scheme val="minor"/></font>')
    end
    [Xlsxrb.write(Xlsxrb.build(&plain)), Xlsxrb.write(&plain)].each do |bytes|
      assert_include(sheet_xml(bytes, "xl/styles.xml"), '<font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font>')
    end
  end

  def test_font_charset_is_kept_in_build_stream_and_load
    run_font = { name: "MS PGothic", family: 3, charset: 128 }
    definition = lambda do |w|
      w.default_font("MS PGothic", 11, charset: 128, family: 3)
      w.style(:strong, bold: true)
      w.sheet("S") do |s|
        s.row([Xlsxrb.rich_text(["x", run_font], "y"), "z"], cell_styles: [nil, :strong])
      end
    end
    font_xml = '<font><sz val="11"/><name val="MS PGothic"/><family val="3"/><charset val="128"/></font>'
    run_xml = '<r><rPr><rFont val="MS PGothic"/><family val="3"/><charset val="128"/></rPr><t>x</t></r>'

    built = Xlsxrb.build(&definition)
    written = Xlsxrb.write(built)
    loaded = Xlsxrb.load(StringIO.new(written))
    assert_equal(built, loaded)
    [built, loaded].each do |workbook|
      assert_equal(128, workbook.styles.fonts.first.charset)
      assert_equal(Xlsxrb::Elements::Font.new(**run_font), workbook.sheet(0).rows.first.cells.first.value.runs.first.font)
    end
    {
      written => "xl/sharedStrings.xml", Xlsxrb.write(loaded) => "xl/sharedStrings.xml",
      Xlsxrb.write(&definition) => "xl/sharedStrings.xml", Xlsxrb.write(shared_strings: false, &definition) => "xl/worksheets/sheet1.xml"
    }.each do |bytes, strings_entry|
      assert_include(sheet_xml(bytes, "xl/styles.xml"), font_xml)
      assert_include(sheet_xml(bytes, strings_entry), run_xml)
      assert_equal(run_font, Xlsxrb.load(StringIO.new(bytes)).sheet(0).rows.first.cells.first.value.runs.first.font.to_h)
    end

    # A font other than the default one that has a charset in the file keeps it too.
    edited = with_sheet_xml(written, "xl/styles.xml") { |xml| xml.sub(%r{(<font><b/>.*?)<charset val="128"/>}, '\1<charset val="134"/>') }
    reloaded = Xlsxrb.load(StringIO.new(edited))
    assert_equal([128, 134], reloaded.styles.fonts.map(&:charset))
    assert_equal([128, 134], Xlsxrb.load(StringIO.new(Xlsxrb.write(reloaded))).styles.fonts.map(&:charset))
  end

  def test_style_sections_given_as_a_hash_or_in_a_block_write_the_same_style_in_build_and_stream
    side = { style: :thin, color: "FF0000" }
    sections = {
      font: [
        { bold: true, italic: true, size: 12, name: "Arial", color: "FF0000", underline: :double, strike: true, outline: true, shadow: true,
          condense: true, extend: true, vertical_align: :superscript, family: 2, charset: 128, scheme: :minor },
        { superscript: true }, { subscript: true }
      ],
      fill: [{ pattern_type: :dark_gray, foreground_color: "FF0000", background_color: "00FF00" }],
      border: [
        { all: side, outline: false },
        { left: side, right: { style: :medium }, top: { style: :dashed }, bottom: { style: :double }, diagonal: { style: :thin, up: true, down: true },
          start: { style: :hair }, end: { style: :dotted }, vertical: { style: :thick }, horizontal: { style: :medium_dashed } }
      ],
      alignment: [
        { horizontal: :distributed, vertical: :center, wrap_text: true, text_rotation: 45, indent: 2, shrink_to_fit: true, reading_order: 2,
          justify_last_line: true, relative_indent: 1 }
      ],
      protection: [{ locked: false, hidden: true }]
    }

    # The colors of a fill are held under the names of the 0.3 series.
    held = { foreground_color: :foreground_color, background_color: :background_color }
    sections.each do |section, cases|
      assert_equal(Xlsxrb::StyleBuilder.const_get(:NESTED_OPTION_KEYS).fetch(section).sort, cases.flat_map(&:keys).uniq.map { |key| held.fetch(key, key) }.sort, section.inspect)
      cases.each do |options|
        as_hash = styled_cell { |w| w.style(:a, section => options) }
        as_block = styled_cell { |w| w.style(:a) { |style| style.public_send(section, **options) } }
        built = Xlsxrb.build(&as_hash)
        written = Xlsxrb.write(built)
        expected = style_parts(Xlsxrb.write(Xlsxrb.build(&as_block)))
        [written, Xlsxrb.write(&as_hash), Xlsxrb.write(&as_block)].each { |bytes| assert_equal(expected, style_parts(bytes), options.inspect) }
        assert_equal(built, Xlsxrb.load(StringIO.new(written)), options.inspect)
        # Every key is applied: the style differs from the one given without it.
        options.each_key do |key|
          without = styled_cell { |w| w.style(:a, section => options.except(key)) }
          assert_not_equal(expected, style_parts(Xlsxrb.write(&without)), "#{section}: #{key}")
        end
      end
    end

    alignment = sections.fetch(:alignment).first
    assert_include(
      style_parts(Xlsxrb.write(&styled_cell { |w| w.style(:a, alignment: alignment) })).last,
      '<alignment horizontal="distributed" vertical="center" wrapText="1" textRotation="45" indent="2" relativeIndent="1" shrinkToFit="1" readingOrder="2" justifyLastLine="1"/>'
    )
  end

  def test_the_scenarios_and_the_consolidation_of_a_loaded_sheet_are_written
    scenarios = '<scenarios current="1" show="0" sqref="A1"><scenario name="Low &amp; slow" locked="1" count="2" user="u" comment="c"><inputCells r="A1" val="1"/>' \
                '<inputCells r="A2" val="x" deleted="1" undone="1" numFmtId="2"/></scenario><scenario name="High" hidden="1" count="1"><inputCells r="A1" val="9"/></scenario></scenarios>'
    consolidation = '<dataConsolidate function="average" startLabels="1" leftLabels="1" topLabels="1" link="1"><dataRefs count="1"><dataRef ref="A1:B2" name="n" sheet="S"/></dataRefs></dataConsolidate>'
    source = Xlsxrb.write do |w|
      w.sheet("S") do |s|
        s.auto_filter = "A1:B2"
        s.merge("D1:E1")
        s.row([1, 2])
        s.protected_range("p", "A1")
      end
    end
    file = with_sheet_xml(source) do |xml|
      xml.sub("<autoFilter", "#{scenarios}<autoFilter").sub("<mergeCells", "#{consolidation.sub("</dataRefs>", '<dataRef r:id="rId9" ref="A1"/></dataRefs>')}<mergeCells")
    end
    loaded = Xlsxrb.load(StringIO.new(file))
    streamed = Xlsxrb.read(StringIO.new(file)) { |sheet| break sheet.load }
    [loaded, loaded.with(sheets: [loaded.sheet(0).with(name: "T")]), loaded.with(sheets: [streamed])].each do |workbook|
      written = sheet_xml(Xlsxrb.write(workbook))
      assert_include(written, "</protectedRanges>#{scenarios}<autoFilter")
      assert_include(written, "#{consolidation}<mergeCells")
    end
    assert_true(loaded.sheet(0).unmapped_data.frozen?)
    assert_equal({}, Xlsxrb.load(StringIO.new(source)).sheet(0).unmapped_data)
  end

  def test_the_text_of_a_comment_is_read_and_written_as_the_text_of_a_cell
    texts = ["_x0041_", "x\u0001y", "a\r\nb", " a < b & c ", "\u6F22\u5B57"]
    texts.each do |text|
      file = Xlsxrb.write do |w|
        w.sheet("S") do |s|
          s.comment("A1", text, author: text)
          s.row([text])
        end
      end
      sheet = Xlsxrb.load(StringIO.new(file)).sheet(0)
      comment = sheet.comments.first
      assert_equal([sheet["A1"].value] * 2, [comment.text, comment.author])
      encoded = ->(xml) { xml[%r{<t(?: [^>]*)?>.*?</t>}m] }
      assert_equal(encoded.call(sheet_xml(file, "xl/sharedStrings.xml")), encoded.call(sheet_xml(file, "xl/comments1.xml"))) if text != texts[2]
    end
  end

  # Excel writes an object that uses a later feature with one of older versions in an mc:Fallback.
  def test_one_version_of_an_object_with_alternatives_is_read
    drawing = "xl/drawings/drawing1.xml"
    source = Xlsxrb.write do |w|
      w.sheet("S") do |s|
        s.shape(preset: :rect, text: "new", from_column: 1, from_row: 1)
        s.shape(preset: :rect, text: "old", from_column: 1, from_row: 9)
        s.chart(type: :column, series: [{ values: "S!$A$1:$A$2" }])
        s.row([1])
        s.row([2])
      end
    end
    parts = sheet_xml(source, drawing)
    choice, fallback = parts.scan(%r{<xdr:sp>.*?</xdr:sp>}m)
    chart = parts[%r{<xdr:graphicFrame.*?</xdr:graphicFrame>}m]
    waterfall = chart.sub(%r{<a:graphicData.*?</a:graphicData>}m, '<a:graphicData uri="http://schemas.microsoft.com/office/drawing/2014/chartex"><cx:chart xmlns:cx="cx" r:id="rId1"/></a:graphicData>')
    read = lambda do |first, second|
      alternatives = %(<mc:AlternateContent xmlns:mc="mc"><mc:Choice Requires="a14">#{first}</mc:Choice><mc:Fallback>#{second}</mc:Fallback></mc:AlternateContent>)
      file = with_sheet_xml(source, drawing) { |xml| xml.sub(fallback, "").sub(choice, alternatives) }
      streamed = nil
      Xlsxrb.read(StringIO.new(file)) { |sheet| streamed = [sheet.shapes.map(&:text), sheet.charts.size, sheet.images.size] }
      sheet = Xlsxrb.load(StringIO.new(file)).sheet(0)
      assert_equal([sheet.shapes.map(&:text), sheet.charts.size, sheet.images.size], streamed)
      streamed
    end
    assert_equal([["new"], 1, 0], read.call(choice, fallback))
    assert_equal([["new"], 1, 0], read.call(choice, "<mc:AlternateContent><mc:Fallback>#{fallback}</mc:Fallback></mc:AlternateContent>#{fallback}"))
    assert_equal([[], 2, 0], read.call(chart, fallback))
    # Nothing of a waterfall chart can be read, so its replacement is.
    assert_equal([["old"], 1, 0], read.call(waterfall, fallback))
    assert_equal([["old"], 1, 0], read.call("", fallback))
  end

  # Excel gives every comment a shapeId.
  def test_a_comment_with_the_attributes_that_excel_writes_is_loaded
    base = Xlsxrb.write do |w|
      w.sheet("S") do |s|
        s.comment("A1", "c", author: "a")
        s.row([1])
      end
    end
    properties = '<commentPr locked="1" altText="t"><anchor moveWithCells="1"><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' \
                 "<xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to></anchor></commentPr>"
    file = with_sheet_xml(base, "xl/comments1.xml") do |xml|
      xml.sub("<comments ", '<comments xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ')
         .sub('<comment ref="A1"', '<comment ref="A1" shapeId="0" guid="{00000000-0000-0000-0000-000000000001}"').sub("</text>", "</text>#{properties}")
    end
    workbook = Xlsxrb.load(StringIO.new(file))
    streamed = nil
    Xlsxrb.read(StringIO.new(file)) { |sheet| streamed = [sheet.comments.first, sheet.comment("A1"), sheet.load.comments.first] }
    comment = Xlsxrb.load(StringIO.new(base)).sheet(0).comments.first
    assert_equal("c", comment.text)
    assert_equal([comment] * 6, [workbook.sheet(0).comments.first, workbook.sheet(0).comment("A1"), workbook.sheet(0)["A1"].comment, *streamed])
    assert_equal(sheet_xml(base, "xl/comments1.xml"), sheet_xml(Xlsxrb.write(workbook), "xl/comments1.xml"))
  end

  def test_the_runs_of_a_comment_keep_every_property_of_their_font
    base = Xlsxrb.write do |w|
      w.sheet("S") do |s|
        s.comment("A1", "c")
        s.row([1])
      end
    end
    comment = lambda do |text|
      file = with_sheet_xml(base, "xl/comments1.xml") { |xml| xml.sub(%r{<text>.*</text>}, "<text>#{text}</text>") }
      loaded = Xlsxrb.load(StringIO.new(file))
      [loaded.sheet(0).comments.first.text, sheet_xml(Xlsxrb.write(loaded), "xl/comments1.xml")[%r{<text>(.*)</text>}, 1]]
    end
    font = '<rPr><b val="0"/><i/><strike/><outline/><shadow/><condense/><extend/><u val="double"/><vertAlign val="superscript"/><sz val="9.0"/>' \
           '<color theme="1" tint="0.5"/><rFont val="Tahoma"/><family val="2"/><charset val="128"/><scheme val="minor"/></rPr>'
    text, written = comment.call("<r>#{font}<t>a</t></r><r><rPr><color auto=\"1\"/><u/></rPr><t>b</t></r>")
    assert_equal("<r>#{font}<t>a</t></r><r><rPr><u/><color auto=\"1\"/></rPr><t>b</t></r>", written)
    assert_equal([false, true, :superscript, :double, 128], text[0].font.to_h.values_at(:bold, :italic, :vertical_align, :underline, :charset))
    assert_equal(:single, text[1].font.underline)

    furigana = '<rPh sb="0" eb="1"><t>x</t></rPh>'
    assert_equal("a_x", comment.call("<t>a_x</t>#{furigana}")[0])
    assert_equal(%w[b c], comment.call("<r><t>b</t></r><r><rPr><b/></rPr><t>c</t></r>#{furigana}")[0].map(&:text))
  end

  # The workbook of each example of the gallery: built, loaded from its file, and loaded from the file of a stream.
  def self.gallery_workbooks
    @gallery_workbooks ||= GALLERY.transform_values do |path|
      content = gallery_block(path)
      built = Xlsxrb.build(&content)
      files = { loaded: Xlsxrb.write(built), streamed: Xlsxrb.write(&content) }
      { built: built, **files.transform_values { |bytes| Xlsxrb.load(StringIO.new(bytes)) } }
    end
  end

  # Runs an example with an Xlsxrb whose write keeps the block in place of writing a file, and returns the block.
  def self.gallery_block(path)
    content = nil
    library = SimpleDelegator.new(Xlsxrb)
    library.define_singleton_method(:write) { |_path, &block| content = block }
    example = Object.new
    example.singleton_class.const_set(:Xlsxrb, library)
    example.instance_eval(File.read(path, encoding: Encoding::UTF_8), path)
    content
  end
  private_class_method :gallery_block

  # Excel gives the first style to a cell that names none, whatever the style of its row or its column.
  def test_a_cell_without_a_style_in_a_styled_row_or_column_stays_without_one
    xml = <<~XML
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <cols><col min="1" max="2" width="9" style="1"/></cols>
        <sheetData>
          <row r="1"><c r="A1"><v>1</v></c><c r="B1" s="1"><v>2</v></c><c r="C1"><v>3</v></c></row>
          <row r="2" s="1" customFormat="1"><c r="A2"><v>1</v></c><c r="C2"><f>A1</f><v>1</v></c></row>
        </sheetData>
      </worksheet>
    XML
    source = Xlsxrb.build do |workbook|
      workbook.style(:bold, font: { bold: true })
      workbook.sheet("S") { |sheet| sheet.row([1], cell_styles: :bold) }
    end
    file = rewrite_entry(Xlsxrb.write(source), "xl/worksheets/sheet1.xml") { xml }
    styles = ->(workbook) { workbook.sheet(0).rows.flat_map(&:cells).to_h { |cell| [cell.ref, cell.style_index] } }

    loaded = Xlsxrb.load(StringIO.new(file))
    expected = { "A1" => nil, "B1" => 1, "C1" => nil, "A2" => nil, "C2" => nil }
    assert_equal expected, styles.call(loaded)
    written = Xlsxrb.load(StringIO.new(Xlsxrb.write(loaded)))
    assert_equal expected, styles.call(written)
    assert_equal loaded.sheet(0).rows, written.sheet(0).rows
    # The first style of a row or a column is one, too.
    first_style = Xlsxrb.load(StringIO.new(rewrite_entry(file, "xl/worksheets/sheet1.xml") { xml.gsub(/style="1"|(?<=<row r="2" )s="1"/) { |given| given.sub("1", "0") } }))
    assert_equal expected, styles.call(first_style)
    assert_equal expected, styles.call(Xlsxrb.load(StringIO.new(Xlsxrb.write(first_style))))

    # A changed or a moved cell keeps its look, and a new one takes the style of its column.
    sheet = loaded.sheet(0)
    first = sheet.rows.first
    cells = [first.cells[0].with(value: 5), Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 1, value: 6)]
    changed = loaded.with(sheets: [sheet.with(rows: [first.with(cells: cells), first.with(index: 4)])])
    assert_equal({ "A1" => nil, "B1" => 1, "A5" => nil, "B5" => 1, "C5" => nil }, styles.call(Xlsxrb.load(StringIO.new(Xlsxrb.write(changed)))))
    given = loaded.with(sheets: [sheet.with(rows: [first.with(cells: [first.cells[0].with(style_index: nil)])])])
    assert_equal({ "A1" => 1 }, styles.call(Xlsxrb.load(StringIO.new(Xlsxrb.write(given)))))
  end

  def test_the_flags_of_sparklines_that_are_given_as_false_are_read_as_false
    flags = %i[markers high low first last negative display_x_axis display_hidden right_to_left].to_h { |flag| [flag, false] }
    content = ->(workbook) { workbook.sheet("S") { |sheet| sheet.sparkline_group(sparklines: [{ sqref: "D1", formula: "S!A1:C1" }], **flags) } }
    built = Xlsxrb.build(&content).sheet(0).sparkline_groups
    assert_equal(flags, built.first.to_h.slice(*flags.keys))
    [Xlsxrb.write(Xlsxrb.build(&content)), Xlsxrb.write(&content)].each do |file|
      assert_equal(built, Xlsxrb.load(StringIO.new(file)).sheet(0).sparkline_groups)
    end
  end

  def test_empty_values_of_a_drawing_are_read_as_they_were_given
    gradient = { stops: [{ position: 0, color: "FF0000" }, { position: 100, color: "0000FF" }], angle: 90, tile_rect: {} }
    content = lambda do |workbook|
      workbook.sheet("S") do |sheet|
        sheet.row([1, 2])
        sheet.shape(preset: :rect, fill: { gradient: gradient })
        sheet.chart(type: :bar, frame_macro: "", series: [{ values: "S!$A$1:$B$1" }])
      end
    end
    built = Xlsxrb.build(&content).sheet(0)
    assert_equal({}, built.shapes.first.fill.to_h[:gradient][:tile_rect])
    assert_nil(built.charts.first.frame_macro)
    assert_equal(built.charts.first, built.charts.first.with(frame_macro: ""))
    [Xlsxrb.write(Xlsxrb.build(&content)), Xlsxrb.write(&content)].each do |file|
      loaded = Xlsxrb.load(StringIO.new(file)).sheet(0)
      assert_equal(built.shapes, loaded.shapes)
      assert_equal(nil, loaded.charts.first.frame_macro)
    end
  end

  def test_a_sheet_that_a_file_has_with_a_pane_without_a_split_is_made_again_from_its_to_h
    file = rewrite_entry(Xlsxrb.write(Xlsxrb.build { |workbook| workbook.sheet("S") { |sheet| sheet.freeze_pane(row: 1) } }), "xl/worksheets/sheet1.xml") do |xml|
      xml.sub(/<pane [^>]*>/, '<pane state="frozen"/>')
    end
    sheet = Xlsxrb.load(StringIO.new(file)).sheet(0)
    assert_equal({ row: 0, column: 0, state: :frozen }, sheet.freeze_pane.to_h)
    assert_equal(sheet, Xlsxrb::Elements::Worksheet.new(**sheet.to_h))
    assert_equal(sheet, sheet.with(**sheet.to_h))
    assert_raise(ArgumentError) { Xlsxrb::Elements::Worksheet.new(name: "S", freeze_pane: { row: 0, column: 0 }) }
  end

  def test_an_image_of_a_sheet_keeps_a_content_type_that_is_not_the_one_of_its_extension
    [Xlsxrb::Elements::BackgroundImage, Xlsxrb::Elements::HeaderFooterImage].each do |klass|
      image = klass.new(filename: "a.png", extension: "png", content_type: "image/jpeg", data: MINIMAL_PNG)
      assert_equal(image, image.with(**image.to_h))
      assert_equal(["gif", "image/gif"], image.with(extension: "gif").then { |changed| [changed.extension, changed.content_type] })
    end
  end

  def test_a_workbook_of_the_1904_date_system_is_made_again_from_its_to_h
    workbook = Xlsxrb::Elements::Workbook.new(sheets: [Xlsxrb::Elements::Worksheet.new(name: "S")], date1904: true)
    assert_equal(workbook, Xlsxrb::Elements::Workbook.new(**workbook.to_h))
    assert_true(Xlsxrb.load(StringIO.new(Xlsxrb.write(workbook))).date1904?)
    properties = { workbook_properties: { code_name: "Book" } }
    kept = Xlsxrb::Elements::Workbook.new(sheets: workbook.sheets, unmapped_data: properties, date1904: true)
    assert_equal({ code_name: "Book", date1904: true }, Xlsxrb.load(StringIO.new(Xlsxrb.write(kept))).workbook_properties.to_h.slice(:code_name, :date1904))
  end

  def test_the_data_labels_of_a_chart_of_excel_stay_apart_from_those_of_its_series
    idle = { show_legend_key: false, show_value: false, show_category_name: false, show_series_name: false, show_percent: false, show_bubble_size: false }
    charts = Xlsxrb.load("test/fixtures/excel/chart_types.xlsx").sheets.flat_map(&:charts).select(&:data_labels)
    assert_include(charts.map { |chart| chart.data_labels.to_h }, idle)
    charts.each do |chart|
      built = Xlsxrb.build { |workbook| workbook.sheet("S") { |sheet| sheet.chart(**chart.to_h) } }
      read = Xlsxrb.load(StringIO.new(Xlsxrb.write(built))).sheet(0).charts.first
      [built.sheet(0).charts.first, read].each do |made|
        assert_equal(chart.data_labels, made.data_labels, chart.type)
        assert_equal(chart.series.map(&:data_labels), made.series.map(&:data_labels), chart.type)
      end
    end
  end

  def test_the_data_labels_of_a_chart_next_to_other_ones_of_a_series
    series = [{ values: "S!$A$1:$A$2", data_labels: { show_percent: true } }, { values: "S!$B$1:$B$2" }]
    file = Xlsxrb.build { |workbook| workbook.sheet("S") { |sheet| sheet.chart(type: :column, data_labels: { show_value: true }, series: series) } }
    chart = Xlsxrb.load(StringIO.new(Xlsxrb.write(file))).sheet(0).charts.first
    assert_equal({ show_value: true }, chart.data_labels.to_h)
    assert_equal([{ show_percent: true }, { show_value: true }], chart.series.map { |held| held.data_labels.to_h })
    hidden = Xlsxrb.build { |workbook| workbook.sheet("S") { |sheet| sheet.chart(type: :column, data_labels: { show_value: true }, series: [series.first, { **series.last, data_labels: false }]) } }
    assert_equal([{ show_percent: true }, nil], Xlsxrb.load(StringIO.new(Xlsxrb.write(hidden))).sheet(0).charts.first.series.map { |held| held.data_labels&.to_h })
    # Labels of a chart that show nothing but have one of a point go to the series, as they did.
    off = { show_legend_key: false, show_value: false, show_category_name: false, show_series_name: false, show_percent: false, show_bubble_size: false }
    point = { **off, labels: [{ index: 0, show_value: true }] }
    [off, point].zip([0, 1]).each do |labels, count|
      bytes = Xlsxrb.write { |workbook| workbook.sheet("S") { |sheet| sheet.chart(type: :column, data_labels: labels, series: [{ values: "S!$A$1:$A$2" }]) } }
      xml = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.read_entry("xl/charts/chart1.xml") }
      assert_equal(count, xml[%r{<c:ser>.*</c:ser>}m].scan("<c:dLbls>").size)
    end
  end

  # The styles of a build and of a stream have the same flags as before, whatever is kept of a loaded file.
  def test_the_styles_of_a_builder_say_what_they_apply_and_leave_out_flags_that_are_off
    define = lambda do |workbook|
      workbook.cell_style("Mine", font: { bold: false, italic: true }, fill_color: "FF0000", number_format: "0.00", align_horizontal: :center, locked: false)
      workbook.cell_style("Plain")
      workbook.sheet("S") { |sheet| sheet.row([1], cell_styles: ["Mine"]) }
    end
    built = Xlsxrb.build(&define)
    assert_equal(built, Xlsxrb.load(StringIO.new(Xlsxrb.write(built))))
    [Xlsxrb.write(built), Xlsxrb.write(&define)].each do |bytes|
      xml = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.read_entry("xl/styles.xml") }
      applied = xml[%r{<cellStyleXfs.*</cellStyleXfs>}m].scan(/<xf [^>]*>/).map { |tag| tag.scan(/apply\w+="\d"/).sort }
      assert_equal([[], %w[applyAlignment="1" applyFill="1" applyFont="1" applyNumberFormat="1" applyProtection="1"], []], applied)
      assert_not_include(xml, "<b ")
    end
  end

  # The files of Excel in the fixtures, and the parts of other files that a writer once changed.
  def test_a_file_that_is_loaded_and_written_is_loaded_as_the_same_workbook
    Dir["test/fixtures/excel/*.xlsx"].each do |path|
      workbook = Xlsxrb.load(path)
      assert_equal(workbook, Xlsxrb.load(StringIO.new(Xlsxrb.write(workbook))), path)
    end

    base = Xlsxrb.write(Xlsxrb.build do |workbook|
      workbook.core_properties(title: "T", created: Time.utc(2026, 1, 2, 3, 4, 5), modified: Time.utc(2026, 1, 2, 3, 4, 5))
      workbook.style("bold", bold: true, fill_color: "FF0000", number_format: "0.00", align_horizontal: :center)
      workbook.sheet("S") { |sheet| sheet.row([1], cell_styles: ["bold"]) }
    end)
    changes = {
      "xl/styles.xml" => {
        ->(xml) { xml.sub(%r{<cellStyleXfs.*?</cellStyleXfs>}m, '<cellStyleXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="2" fontId="1" fillId="2" borderId="0" applyAlignment="0"><alignment horizontal="center"/></xf></cellStyleXfs>') } =>
          ->(workbook) { workbook.styles.cell_style_formats.last.to_h.select { |name, _| name.start_with?("apply") } },
        ->(xml) { xml.sub("<b/>", '<b val="0"/><i val="0"/>') } => ->(workbook) { workbook.styles.fonts.last.to_h.slice(:bold, :italic) },
        ->(xml) { xml.sub("</styleSheet>", '<tableStyles count="0"/></styleSheet>') } => ->(workbook) { workbook.styles.to_h[:table_styles] }
      },
      "docProps/core.xml" => {
        ->(xml) { xml.gsub("03:04:05Z", "03:04:05.1234567Z") } => ->(workbook) { workbook.core_properties.created.subsec }
      },
      "xl/worksheets/sheet1.xml" => {
        ->(xml) { xml.sub("</worksheet>", "<headerFooter scaleWithDoc=\"1\" alignWithMargins=\"1\"><oddHeader/><oddFooter/></headerFooter></worksheet>") } => ->(workbook) { workbook.sheet(0).header_footer.to_h },
        ->(xml) { xml.sub("</worksheet>", '<printOptions gridLinesSet="1"/></worksheet>') } => ->(workbook) { workbook.sheet(0).print_options.to_h },
        ->(xml) { xml.sub("</worksheet>", '<pageSetup usePrinterDefaults="1"/></worksheet>') } => ->(workbook) { workbook.sheet(0).page_setup.to_h }
      }
    }
    seen = changes.flat_map do |part, edits|
      edits.map do |edit, held|
        workbook = Xlsxrb.load(StringIO.new(rewrite_entry(base, part, &edit)))
        again = Xlsxrb.load(StringIO.new(Xlsxrb.write(workbook)))
        assert_equal(held.call(workbook), held.call(again), part)
        assert_equal(workbook, again, part)
        held.call(workbook)
      end
    end
    assert_equal([
                   { apply_alignment: false }, { bold: false, italic: false }, {}, Rational(1_234_567, 10_000_000),
                   { odd_header: "", odd_footer: "", scale_with_document: true, align_with_margins: true }, { grid_lines_set: true }, { use_printer_defaults: true }
                 ], seen)
  end

  def test_a_row_or_a_cell_without_its_index_raises_when_it_is_written
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    cell = ->(row, column) { Xlsxrb::Elements::Cell.new(row_index: row, column_index: column, value: 1) }
    row = ->(index, *cells) { Xlsxrb::Elements::Row.new(index: index, cells: cells) }
    {
      row[2, cell[2, 0], cell[2, nil]] => "Sheet \"S\": row 2: the column_index of the cell at position 1 of the row is nil",
      row[2, cell[nil, 0]] => "Sheet \"S\": row 2: the row_index of the cell at position 0 of the row is nil",
      row[nil, cell[2, 1]] => "Sheet \"S\": the index of a row is nil (its first cell is B3)",
      row[nil] => "Sheet \"S\": the index of a row is nil"
    }.each do |held, message|
      workbook = Xlsxrb::Elements::Workbook.new(sheets: [Xlsxrb::Elements::Worksheet.new(name: "S", rows: [row[0, cell[0, 0]], held])])
      assert_equal(message, assert_raise(ArgumentError) { Xlsxrb.write(workbook) }.message)
      assert_not_empty(workbook.errors)
    end
  end

  # Files that the Open XML SDK made, most of them without a part or an attribute that other applications write.
  def test_a_file_of_the_open_xml_sdk_that_is_loaded_and_written_is_loaded_as_the_same_workbook
    paths = Dir[File.expand_path("../fixtures/reader_generated/*.xlsx", __dir__)]
    omit "The fixtures are not generated" if paths.empty?

    unequal = paths.reject do |path|
      workbook = Xlsxrb.load(path)
      workbook == Xlsxrb.load(StringIO.new(Xlsxrb.write(workbook)))
    end
    # Its pivot table has no dataCaption, which the specification requires.
    assert_equal(%w[reader_pivot_table_generated_by_sdk.xlsx], unequal.map { |path| File.basename(path) })
  end

  # Ways to change a loaded workbook, or to make another one of it, after which the writer completes what the classes
  # do not hold (ADR 0072).
  COMPLETED_CHANGES = {
    "numbers" => ->(book) { changed_cells(book) { |cell| cell.value.is_a?(Numeric) ? cell.with(value: cell.value + 1) : cell } },
    "a formula without a value" => ->(book) { changed_cells(book) { |cell| cell.with(value: Xlsxrb.formula("B1")) } },
    "other types" => ->(book) { changed_cells(book) { |cell| cell.with(value: [1.5, "t", true, nil, Xlsxrb.formula("B1", cached_value: 2)][cell.column_index % 5]) } },
    "cells away" => ->(book) { changed_sheets(book) { |sheet| { rows: sheet.rows.drop(1) } } },
    "no styles" => ->(book) { changed_cells(book) { |cell| cell.with(style_index: nil) } },
    "order of sheets" => ->(book) { book.with(sheets: book.sheets.reverse) },
    "a sheet away" => ->(book) { book.sheets.size > 1 ? book.with(sheets: book.sheets.drop(1)) : book },
    "a new sheet" => ->(book) { book.with(sheets: [Xlsxrb::Elements::Worksheet.new(name: "New"), *book.sheets]) },
    "order of drawings" => ->(book) { changed_sheets(book) { |sheet| drawings(sheet).transform_values(&:reverse) } },
    "drawings of another sheet" => ->(book) { book.with(sheets: book.sheets.zip(book.sheets.rotate).map { |sheet, other| sheet.with(**drawings(other)) }) },
    "drawings with another text" => ->(book) { changed_sheets(book) { |sheet| drawings(sheet).to_h { |kind, list| [kind, list.map { |object| changed_text(object) }] } } },
    "new objects" => ->(book) { changed_sheets(book) { |sheet| drawings(sheet).merge(new_drawings(sheet.name)) { |_, held, added| [*added, *held, *added] } } },
    "order of the rest" => lambda { |book|
      changed_sheets(book) { |sheet| %i[comments hyperlinks merged_cells data_validations conditional_formats columns rows tables pivot_tables].to_h { |kind| [kind, sheet.public_send(kind).reverse] } }
    },
    "assembled from the sheets" => ->(book) { Xlsxrb::Elements::Workbook.new(sheets: book.sheets) },
    "assembled from the values" => lambda { |book|
      cells = ->(row) { row.cells.map { |cell| Xlsxrb::Elements::Cell.new(row_index: cell.row_index, column_index: cell.column_index, value: cell.value) } }
      Xlsxrb::Elements::Workbook.new(sheets: book.sheets.map { |sheet| Xlsxrb::Elements::Worksheet.new(name: sheet.name, rows: sheet.rows.map { |row| Xlsxrb::Elements::Row.new(index: row.index, cells: cells.call(row)) }, **drawings(sheet)) })
    }
  }.freeze

  class << self
    private

    def changed_sheets(book) = book.with(sheets: book.sheets.map { |sheet| sheet.with(**yield(sheet)) })

    def changed_cells(book, &) = changed_sheets(book) { |sheet| { rows: sheet.rows.map { |row| row.with(cells: row.cells.map(&)) } } }

    def drawings(sheet) = { images: sheet.images, charts: sheet.charts, shapes: sheet.shapes }

    def changed_text(object) = object.with((object.is_a?(Xlsxrb::Elements::Chart) ? :title : :description) => "New", discard_unsupported: true)

    def new_drawings(name)
      cells = "'#{name.gsub("'", "''")}'!$A$1:$A$3"
      {
        images: [Xlsxrb::Elements::Image.new(filename: "new.png", data: MINIMAL_PNG, from_column: 1, from_row: 1)],
        charts: [Xlsxrb::Elements::Chart.new(type: :bar, series: [Xlsxrb::Elements::ChartSeries.new(values: cells)], from_column: 1, from_row: 1, to_column: 5, to_row: 9)],
        shapes: [Xlsxrb::Elements::Shape.new(text: "new", from_column: 1, from_row: 1, to_column: 3, to_row: 3)]
      }
    end
  end

  # The writer completes a workbook once: what is loaded from its file is written and loaded again as an equal one.
  def assert_completed_once(workbook, message)
    first = Xlsxrb.load(StringIO.new(Xlsxrb.write(workbook)))
    second = Xlsxrb.load(StringIO.new(Xlsxrb.write(first)))
    assert_equal([], differing_attributes(attributes_of(first), attributes_of(second)), message) unless first == second
    assert_equal(first, second, message)
    first
  end

  def completed_book
    @completed_book ||= lambda do |w|
      w.defined_name("Total", "S!$A$1")
      w.style("day", number_format: "yyyy-mm-dd")
      w.sheet("S") do |s|
        s.column(0, width: 12)
        s.column(1, width: 14)
        s.row(%w[h1 h2 h3])
        4.times { |index| s.row([index, "t#{index}", index * 2]) }
        s.row([Date.new(2026, 1, 2), Xlsxrb.formula("A2+1", cached_value: 3), true], cell_styles: ["day"])
        2.times do |index|
          s.image("#{MINIMAL_PNG}#{index}", from_column: index)
          s.shape(text: "shape #{index}", from_row: index)
          s.chart(type: :bar, series: [{ categories: "S!$B$2:$B$5", values: "#{%w[S T][index]}!$A$2:$A$3" }], from_row: index)
          s.comment("A#{index + 1}", "comment #{index}")
          s.hyperlink("B#{index + 1}", "https://example.com/#{index}")
          s.merge("F#{index + 1}:G#{index + 1}")
          s.data_validation("A#{index + 1}", type: :whole, operator: :greater_than, formula1: index.to_s)
          s.conditional_format("A#{index + 1}", type: :expression, formulas: ["A1>#{index}"])
        end
      end
      w.sheet("T") do |s|
        s.row(%w[a b])
        2.times { |index| s.row([index, index + 1]) }
        s.table("A1:B3", columns: %w[a b], name: "Numbers")
      end
      w.sheet("P") { |s| s.pivot_table("S!A1:C5", row_fields: ["h1"], data_fields: [{ field: "h3" }], destination: "E3") }
      w.sheet("H", state: :hidden) { |s| s.row(["z"]) }
    end
  end

  def test_a_changed_workbook_is_completed_once
    omit "Takes minutes with RBS runtime checks" if defined?(RBS::Test)

    built = Xlsxrb.build(&completed_book)
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(built)))
    streamed = Xlsxrb.load(StringIO.new(Xlsxrb.write(&completed_book)))
    # What was built, and what was loaded and not changed, is complete.
    [built, loaded, streamed].each { |workbook| assert_equal(workbook, assert_completed_once(workbook, "unchanged")) }

    sources = { "built" => built, "loaded" => loaded, "streamed" => streamed, **Dir["test/fixtures/excel/*.xlsx"].to_h { |path| [path, Xlsxrb.load(path)] } }
    completed = COMPLETED_CHANGES.select do |change, block|
      sources.map { |name, source| block.call(source).then { |workbook| assert_completed_once(workbook, "#{name}: #{change}") != workbook } }.any?
    end
    # These do complete something, so the test would notice if nothing was compared.
    assert_empty(["numbers", "a formula without a value", "order of sheets", "drawings of another sheet", "new objects", "assembled from the values"] - completed.keys)

    # One change after another.
    COMPLETED_CHANGES.to_a.each_cons(2) do |(first, change), (second, other)|
      assert_completed_once(other.call(change.call(loaded)), "#{first}, #{second}")
    end
  end

  def test_a_changed_file_of_the_open_xml_sdk_is_completed_once
    omit "Takes minutes with RBS runtime checks" if defined?(RBS::Test)
    paths = Dir[File.expand_path("../fixtures/reader_generated/*.xlsx", __dir__)]
    omit "The fixtures are not generated" if paths.empty?

    changes = ["numbers", "a formula without a value", "drawings with another text", "new objects", "assembled from the values"]
    paths.each do |path|
      workbook = Xlsxrb.load(path)
      changes.each { |change| assert_completed_once(COMPLETED_CHANGES.fetch(change).call(workbook), "#{File.basename(path)}: #{change}") }
    end
  end

  def test_an_assembled_cell_is_completed_once
    values = [1, 1.0, 1e300, 10**20, BigDecimal("1.10"), "a", "", " a\n", "a\r\nb", "_x000D_", "12", "TRUE", true, false, nil, Date.new(2026, 1, 2), DateTime.new(2026, 1, 2, 3, 4, 5), Time.utc(2026, 1, 2, 3, 4, 5.5r),
              :word, Xlsxrb::Elements::CellError.new(code: "#N/A"), Xlsxrb.formula("A1"), Xlsxrb.formula("A1", cached_value: "x"), Xlsxrb.formula("A1", cached_value: Date.new(2026, 1, 2))]
    values.product([false, true]).each do |value, date1904|
      cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: value)
      sheet = Xlsxrb::Elements::Worksheet.new(name: "S", rows: [Xlsxrb::Elements::Row.new(index: 0, cells: [cell])])
      assert_completed_once(Xlsxrb::Elements::Workbook.new(sheets: [sheet], date1904: date1904), "#{value.inspect}, #{date1904}")
    end
  end

  # A loaded workbook is written without what its file leaves out, as long as nothing that a caller changed needs it.
  def test_what_a_file_leaves_out_is_not_filled_in
    base = Xlsxrb.write(Xlsxrb.build do |workbook|
      workbook.sheet("S") { |sheet| [%w[a b], [1, 2]].each { |row| sheet.row(row) } && sheet.table("A1:B2", columns: %w[a b]) }
      workbook.sheet("T") { |sheet| [sheet.row([1]), sheet.sheet_view(show_zeros: false)] }
    end)
    bare = rewrite_entry(base, "xl/styles.xml") { nil }
    { "[Content_Types].xml" => %r{<Override PartName="/xl/styles.xml"[^>]*>}, "xl/_rels/workbook.xml.rels" => /<Relationship [^>]*Target="styles.xml"[^>]*>/, "xl/worksheets/sheet1.xml" => / tabSelected="1"/ }.each do |part, left_out|
      bare = rewrite_entry(bare, part) { |xml| xml.sub(left_out, "").tap { |changed| assert_not_equal(xml, changed, part) } }
    end
    bare = rewrite_entry(bare, "xl/tables/table1.xml") { |xml| xml.sub("<table ", '<table headerRowCount="1" ') }
    entries = ->(bytes) { Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes), &:read_all) }
    selected = ->(bytes) { entries.call(bytes).values_at("xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml").map { |xml| xml.include?('tabSelected="1"') } }

    workbook = Xlsxrb.load(StringIO.new(bare))
    written = Xlsxrb.write(workbook)
    assert_equal(workbook, Xlsxrb.load(StringIO.new(written)))
    parts = entries.call(written)
    assert_false(parts.key?("xl/styles.xml"))
    assert_not_include(parts.values_at("[Content_Types].xml", "xl/_rels/workbook.xml.rels").join, "styles")
    assert_equal([false, false], selected.call(written))
    assert_include(parts["xl/tables/table1.xml"], 'headerRowCount="1"')

    # A caller's change has the styles and the tab that it needs.
    sheet = workbook.sheets[0]
    cell = Xlsxrb::Elements::Cell.new(row_index: 1, column_index: 0, value: Date.new(2027, 1, 2))
    dated = Xlsxrb.write(workbook.with(sheets: [sheet.with(rows: [sheet.rows[0], sheet.rows[1].with(cells: [cell])]), workbook.sheets[1]]))
    assert_include(entries.call(dated)["xl/styles.xml"], "<cellStyleXfs ")
    assert_equal(Date.new(2027, 1, 2), Xlsxrb.load(StringIO.new(dated)).sheets[0].rows[1].cells[0].typed_value)
    marked = Xlsxrb.write(workbook.with(sheets: [sheet.with(conditional_formats: [{ sqref: "A1", type: :expression, formulas: ["TRUE"], differential_format: { font: { bold: true } } }]), workbook.sheets[1]]))
    assert_equal(true, Xlsxrb.load(StringIO.new(marked)).styles.differential_formats[0].font.bold?)

    # Two sheets that are selected together stay so, and a sheet that a caller makes the active one is the only one.
    both = Xlsxrb.load(StringIO.new(rewrite_entry(base, "xl/worksheets/sheet2.xml") { |xml| xml.sub("<sheetView ", '<sheetView tabSelected="1" ') }))
    assert_equal([true, true], selected.call(Xlsxrb.write(both)))
    assert_equal(both, Xlsxrb.load(StringIO.new(Xlsxrb.write(both))))
    assert_equal([false, true], selected.call(Xlsxrb.write(Xlsxrb.load(StringIO.new(base)).with(workbook_view: { active_sheet_index: 1 }))))

    # A workbook that a caller made has all of them, as before.
    made = Xlsxrb.write(Xlsxrb::Elements::Workbook.new(sheets: [Xlsxrb::Elements::Worksheet.new(name: "S"), Xlsxrb::Elements::Worksheet.new(name: "T")]))
    assert_true(entries.call(made).key?("xl/styles.xml"))
    assert_equal([true, false], selected.call(made))
  end

  def test_the_formats_of_a_file_without_the_formats_of_named_styles
    base = Xlsxrb.write { |workbook| workbook.sheet("S") { |sheet| sheet.row([1], cell_styles: [{ bold: true }]) } }
    bare = rewrite_entry(base, "xl/styles.xml") { |xml| xml.sub(%r{<cellStyleXfs.*</cellStyleXfs>}m, "").sub('<xf numFmtId="0" fontId="1"', "<xf ") }
    workbook = Xlsxrb.load(StringIO.new(bare))
    assert_equal([[], nil, nil], [workbook.styles.cell_style_formats, *workbook.styles.cell_formats[1].to_h.values_at(:number_format_id, :font_id)])
    assert_equal(workbook, Xlsxrb.load(StringIO.new(Xlsxrb.write(workbook))))
  end

  private

  # Compares two workbooks of each example, which the block picks, by == and by every attribute, and checks that
  # they differ in the attributes and for the examples of +expected+, and in nothing else.
  def assert_gallery_differences(expected)
    differing = Hash.new { |examples, attribute| examples[attribute] = [] }
    self.class.gallery_workbooks.each do |example, workbooks|
      one, other = yield(workbooks)
      attributes = differing_attributes(attributes_of(one), attributes_of(other))
      # What == compares and what to_h returns agree, so neither hides a difference that the other shows.
      assert_equal(attributes.empty?, one == other, "#{example}: == of the workbooks, which differ in #{attributes.uniq.inspect}")
      assert_equal(attributes.grep(/\Asheets/).empty?, one.sheets == other.sheets, "#{example}: == of the sheets")
      attributes.each { |attribute| differing[expected.keys.find { |known| known.match?(attribute) } || attribute] |= [example] }
    end

    expected.each { |attribute, examples| assert_equal(examples, differing.delete(attribute) || [], "the examples that differ in #{attribute.source}; take one that is equal now off the list") }
    assert_equal({}, differing, "attributes that differ and are not on the list")
  end

  # Returns a value with each object of the library in it as its to_h.
  def attributes_of(value)
    case value
    when Array then value.map { |item| attributes_of(item) }
    when Hash then value.transform_values { |item| attributes_of(item) }
    else value.class.name.start_with?("Xlsxrb::") ? attributes_of(value.to_h) : value
    end
  end

  # Returns the places at which two values differ, such as "sheets[].charts[].legend".
  def differing_attributes(one, other, place = "")
    if one.is_a?(Hash) && other.is_a?(Hash)
      (one.keys | other.keys).flat_map { |key| differing_attributes(one[key], other[key], place.empty? ? key.to_s : "#{place}.#{key}") }
    elsif one.is_a?(Array) && other.is_a?(Array) && one.size == other.size
      one.zip(other).flat_map { |pair| differing_attributes(*pair, "#{place}[]") }
    else
      one == other ? [] : [place]
    end
  end

  def assert_filter_shorthand_written_alike(shorthand, expected)
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.row(%w[a b c])
        s.auto_filter = "A1:C2"
        s.filter_column(1, shorthand)
        s.filter_column("C", { filters: ["z"] })
      end
    end
    expected_columns = ["<filterColumn colId=\"1\">#{expected}</filterColumn>", '<filterColumn colId="2"><filters><filter val="z"/></filters></filterColumn>']
    [Xlsxrb.write(Xlsxrb.build(&definition)), Xlsxrb.write(&definition)].each do |bytes|
      assert_equal(expected_columns, sheet_xml(bytes).scan(%r{<filterColumn.*?</filterColumn>}), shorthand.inspect)
    end
  end

  def pivot_table_with_style(style)
    lambda do |w|
      w.sheet("S") do |s|
        s.row(%w[k v])
        s.row(["a", 1])
        s.pivot_table("A1:B2", row_fields: [0], data_fields: [{ field: 1, subtotal: :sum }], style_info: style)
      end
    end
  end

  # A workbook definition with one cell that uses the style :a, which the block defines.
  def styled_cell(&style)
    lambda do |w|
      style.call(w)
      w.sheet("S") { |s| s.row(["x"], cell_styles: [:a]) }
    end
  end

  # The fonts, fills and borders of the stylesheet, and the cell format that was added last.
  def style_parts(bytes)
    xml = sheet_xml(bytes, "xl/styles.xml")
    [xml[%r{<fonts.*</fonts>}m], xml[%r{<fills.*</fills>}m], xml[%r{<borders.*</borders>}m], xml[%r{<cellXfs.*</cellXfs>}m].scan(%r{<xf [^>]*?(?:/>|>.*?</xf>)}m).last]
  end

  def sheet_xml(bytes, entry = "xl/worksheets/sheet1.xml")
    Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.read_entry(entry).force_encoding(Encoding::UTF_8) }
  end

  # The bytes of the workbook with the XML of one entry replaced by what the block returns.
  def with_sheet_xml(bytes, entry = "xl/worksheets/sheet1.xml")
    reader = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(bytes))
    patched = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(patched) do |zip|
      reader.entry_names.each do |name|
        content = reader.read_entry(name)
        content = yield(content.force_encoding(Encoding::UTF_8)) if name == entry
        zip.add_binary_entry(name, content.b)
      end
    end
    patched.string
  end
end
