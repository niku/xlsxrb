# frozen_string_literal: true

require "test_helper"
require "nokogiri"
require "zip"
require "tempfile"
require_relative "support/kitchen_sink_workbook"
require_relative "support/xsd_validator"

class XsdValidationTest < Test::Unit::TestCase
  XSD_DIR = File.expand_path("fixtures/xsd", __dir__)
  SCHEMAS = {
    sml: "sml.xsd",
    drawing: "dml-spreadsheetDrawing.xsd",
    chart: "dml-chart.xsd",
    app_props: "shared-documentPropertiesExtended.xsd",
    custom_props: "shared-documentPropertiesCustom.xsd"
  }.transform_values do |filename|
    path = File.join(XSD_DIR, filename)
    Nokogiri::XML::Schema.from_document(Nokogiri::XML(File.read(path), path))
  end

  # Helper to validate all relevant XML parts in an XLSX file against ECMA-376 XSD schemas
  def validate_xlsx_file(file_path)
    Zip::File.open(file_path) do |zip|
      zip.each do |entry|
        next unless entry.file?
        next unless entry.name.end_with?(".xml")

        xml_content = entry.get_input_stream.read
        doc = XsdValidator.parse_part(xml_content)

        case entry.name
        when %r{\Axl/workbook\.xml\z},
             %r{\Axl/worksheets/sheet\d+\.xml\z},
             %r{\Axl/styles\.xml\z},
             %r{\Axl/sharedStrings\.xml\z},
             %r{\Axl/tables/table\d+\.xml\z},
             %r{\Axl/comments\d+\.xml\z},
             %r{\Axl/pivotTables/pivotTable\d+\.xml\z},
             %r{\Axl/pivotCache/pivotCacheDefinition\d+\.xml\z}
          errors = SCHEMAS[:sml].validate(doc)
          assert_empty errors, "#{entry.name} failed SML XSD validation: #{errors.join(", ")}"

        when %r{\Axl/drawings/drawing\d+\.xml\z}
          errors = SCHEMAS[:drawing].validate(doc)
          assert_empty errors, "#{entry.name} failed DrawingML XSD validation: #{errors.join(", ")}"

        when %r{\Axl/charts/chart\d+\.xml\z}
          errors = SCHEMAS[:chart].validate(doc)
          assert_empty errors, "#{entry.name} failed ChartML XSD validation: #{errors.join(", ")}"

        when %r{\AdocProps/app\.xml\z}
          errors = SCHEMAS[:app_props].validate(doc)
          assert_empty errors, "#{entry.name} failed App Properties XSD validation: #{errors.join(", ")}"

        when %r{\AdocProps/custom\.xml\z}
          errors = SCHEMAS[:custom_props].validate(doc)
          assert_empty errors, "#{entry.name} failed Custom Properties XSD validation: #{errors.join(", ")}"
        end
      end
    end
  end

  # 1. Basic workbook and multiple sheets
  def test_basic_workbook_and_multiple_sheets
    tmp = Tempfile.new(["xsd_basic", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.sheet("Sheet1") do |s|
          s.row(["Hello", 123, 45.67, true, false, nil])
        end
        w.sheet("Sheet2") do |s|
          s.row(["Second Sheet", Date.today])
        end
      end

      validate_xlsx_file(tmp.path)
    ensure
      tmp.close!
    end
  end

  # 2. Rich styles (fonts, fills, borders, alignments, numfmts)
  def test_styles_xml_validation
    tmp = Tempfile.new(["xsd_styles", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.style("header",
                font: { bold: true, size: 14, color: "FFFFFFFF", name: "Arial" },
                fill: { pattern_type: :solid, foreground_color: "FF4F81BD" },
                alignment: { horizontal: :center, vertical: :center, wrap_text: true },
                border: { bottom: { style: :double, color: "FF000000" } })

        w.style("currency_cell",
                number_format: "$#,##0.00;($#,##0.00);\"-\"",
                font: { italic: true },
                border: {
                  left: { style: :thin, color: "FFCCCCCC" },
                  right: { style: :thin, color: "FFCCCCCC" }
                })

        w.sheet("StylesSheet") do |s|
          s.row(["Header 1", "Header 2"], cell_styles: %w[header header])
          s.row(["Item", 1234.56], cell_styles: [nil, "currency_cell"])
        end
      end

      validate_xlsx_file(tmp.path)
    ensure
      tmp.close!
    end
  end

  # 3. Rich worksheet features (autofilter, data validation, conditional formatting, sparklines, etc.)
  def test_worksheet_rich_features_validation
    tmp = Tempfile.new(["xsd_rich_features", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.sheet("RichSheet", tab_color: "FFFF0000") do |s|
          s.column(0..1, width: 20)

          s.freeze_pane(row: 1, column: 0)
          s.row(%w[Product Sales Status])
          s.row(["Widget A", 100, "Active"])
          s.row(["Widget B", 200, "Pending"])
          s.row(["Widget C", 300, "Active"])

          s.auto_filter = "A1:C4"
          s.merge("A6:C6")

          s.conditional_format("B2:B4",
                               type: :cell_is,
                               operator: :greater_than,
                               formulas: ["150"],
                               font: { bold: true, color: "FF006100" }, fill: { foreground_color: "FFC6EFCE" })

          s.data_validation("C2:C4", type: :list, formula1: '"Active,Pending,Closed"')

          s.sparkline_group(type: :line,
                            sparklines: [{ sqref: "D2", formula: "RichSheet!B2:B4" }])

          s.page_margins(left: 0.7, right: 0.7, top: 0.75, bottom: 0.75)
          s.page_setup(orientation: :landscape, paper_size: 9)
          s.header_footer(odd_header: "&L&G&CHeader Title", odd_footer: "&RPage &P of &N")
          s.sheet_protection(password: "secret", allow_select_locked_cells: false, allow_sort: true)
        end
      end

      validate_xlsx_file(tmp.path)
    ensure
      tmp.close!
    end
  end

  # 4. Tables validation (table1.xml)
  def test_table_validation
    tmp = Tempfile.new(["xsd_table", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.sheet("TableSheet") do |s|
          s.row(%w[ID Name Department Salary])
          s.row([1, "Alice", "Engineering", 95_000])
          s.row([2, "Bob", "Design", 80_000])
          s.row([3, "Charlie", "Marketing", 75_000])

          s.table("A1:D4", columns: %w[ID Name Department Salary], name: "EmployeesTable", style_info: "TableStyleMedium9", totals_row_count: 0)
        end
      end

      validate_xlsx_file(tmp.path)
    ensure
      tmp.close!
    end
  end

  def test_table_column_attributes_validation
    definition = lambda do |w|
      w.sheet("TableSheet") do |s|
        s.row(%w[ID Name])
        s.row([1, "Alice"])
        s.row(["Total", nil])
        column = {
          name: "ID", unique_name: "id", totals_row_label: "Total", header_row_differential_format_id: 0, data_differential_format_id: 0, totals_row_differential_format_id: 0,
          header_row_cell_style: "Normal", data_cell_style: "Normal", totals_row_cell_style: "Normal"
        }
        s.table("A1:B3", columns: [column, { name: "Name", totals_row_function: :count }], totals_row_count: 1)
      end
    end
    streamed = Tempfile.new(["xsd_table_column_streamed", ".xlsx"])
    built = Tempfile.new(["xsd_table_column_built", ".xlsx"])
    begin
      Xlsxrb.write(streamed.path, &definition)
      Xlsxrb.write(built.path, Xlsxrb.build(&definition))

      validate_xlsx_file(streamed.path)
      validate_xlsx_file(built.path)
    ensure
      streamed.close!
      built.close!
    end
  end

  def test_table_calculated_columns_and_totals_row_formula_validation
    tmp = Tempfile.new(["xsd_table_formulas", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.sheet("FormulasTable") do |s|
          s.row(%w[Item Qty Price Total])
          s.row(["Widget", 10, 5.0, 50.0])
          s.row(["Gadget", 20, 15.0, 300.0])
          s.row(["Totals", nil, nil, 350.0])

          s.table("A1:D4") do |t|
            t.name = "TableWithFormulas"
            t.column(:item)
            t.column(:qty, totals_row_function: :sum)
            t.column(:price, totals_row_function: :average)
            t.calculated_column(:total, "[@Qty]*[@Price]", totals_row_formula: "SUBTOTAL(109,[Total])")
            t.totals_row_count = 1
          end
        end
      end

      validate_xlsx_file(tmp.path)
    ensure
      tmp.close!
    end
  end

  # 5. Charts and Drawings validation (chart1.xml, drawing1.xml)
  def test_charts_and_drawings_validation
    tmp = Tempfile.new(["xsd_charts", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.sheet("ChartSheet") do |s|
          s.row(%w[Category Q1 Q2])
          s.row(["North", 100, 150])
          s.row(["South", 200, 250])
          s.row(["East", 120, 180])
          s.row(["West", 300, 320])

          s.chart(type: :column,
                  title: "Regional Sales",
                  series: [
                    { categories: "ChartSheet!$A$2:$A$5", values: "ChartSheet!$B$2:$B$5" },
                    { categories: "ChartSheet!$A$2:$A$5", values: "ChartSheet!$C$2:$C$5" }
                  ],
                  legend: { position: :right },
                  category_axis: { title: "Region" },
                  value_axis: { title: "Revenue" })
        end
      end

      validate_xlsx_file(tmp.path)
    ensure
      tmp.close!
    end
  end

  # 6. Comments validation (comments1.xml)
  def test_comments_validation
    tmp = Tempfile.new(["xsd_comments", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.sheet("CommentSheet") do |s|
          s.row(["Reviewed Item", 100])
          s.comment("A1", "Approved by manager", author: "Auditor")
        end
      end

      validate_xlsx_file(tmp.path)
    ensure
      tmp.close!
    end
  end

  # 7. Document properties validation (app.xml, custom.xml)
  def test_document_properties_validation
    tmp = Tempfile.new(["xsd_docprops", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.core_properties(title: "Financial Report", subject: "FY2026", creator: "Finance Dept")
        w.app_properties(company: "Acme Corp", manager: "Jane Doe")
        w.custom_property("Department", "Accounting")
        w.custom_property("Reviewed", true, type: :boolean)
        w.custom_property("VersionCode", 42, type: :integer)
        w.sheet("Data") do |s|
          s.row(["OK"])
        end
      end

      validate_xlsx_file(tmp.path)
    ensure
      tmp.close!
    end
  end

  # 8. In-Memory Workbook build validation
  def test_in_memory_build_validation
    tmp = Tempfile.new(["xsd_in_memory", ".xlsx"])
    begin
      wb = Xlsxrb.build do |w|
        w.sheet("MemorySheet") do |s|
          s.row(["In-Memory", 999, Date.today])
          s.merge("A1:B1")
        end
      end
      Xlsxrb.write(tmp.path, wb)

      validate_xlsx_file(tmp.path)
    ensure
      tmp.close!
    end
  end

  # 9. All chart types validation (line, pie, area, scatter, doughnut, radar, bar3d)
  def test_all_chart_types_validation
    chart_types = %i[line pie area scatter doughnut radar bar3d]
    chart_types.each do |chart_type|
      tmp = Tempfile.new(["xsd_chart_#{chart_type}", ".xlsx"])
      begin
        Xlsxrb.write(tmp.path) do |w|
          w.sheet("ChartData") do |s|
            s.row(%w[Cat Val1 Val2])
            s.row(["A", 10, 20])
            s.row(["B", 30, 40])
            s.chart(type: chart_type,
                    title: "#{chart_type.to_s.capitalize} Chart",
                    series: [
                      { categories: "ChartData!$A$2:$A$3", values: "ChartData!$B$2:$B$3" }
                    ])
          end
        end

        validate_xlsx_file(tmp.path)
      ensure
        tmp.close!
      end
    end
  end

  # Combo chart with primary and secondary value axes validation
  def test_every_chart_type_has_only_the_options_of_its_type
    tmp = Tempfile.new(["xsd_chart_options", ".xlsx"])
    options = {
      grouping: :stacked, bar_direction: :bar, vary_colors: true, wireframe: true, band_formats: [{ index: 0 }], gap_width: 50, gap_depth: 60, overlap: 10,
      bar_shape: :cone, bubble_3d: true, bubble_scale: 50, show_negative_bubbles: true, size_represents: :area, of_pie_type: :bar, split_type: :pos, split_position: 1,
      custom_split: [1], second_pie_size: 70, first_slice_angle: 30, hole_size: 40, series_lines: true, drop_lines: true, high_low_lines: true, up_down_bars: true,
      marker: true, smooth: true, scatter_style: :line, radar_style: :filled, data_labels: { show_value: true }
    }
    series = {
      categories: "S!$A$2:$A$4", values: "S!$B$2:$B$4", marker: { symbol: :circle }, data_points: [{ index: 0, fill: { color: "FF0000" } }], trendlines: [{ type: :linear }],
      error_bars: { bar_type: :both, value_type: :fixed_value, value: 1 }, smooth: true, invert_if_negative: true, shape: :box, explosion: 5, bubble_sizes: "S!$B$2:$B$4"
    }
    types = Xlsxrb::Ooxml::Writer::CHART_TYPE_MAP.keys - %i[combo]
    define = lambda do |w|
      w.sheet("S") do |s|
        [%w[C V], ["A", 1], ["B", 2], ["C", 3]].each { |row| s.row(row) }
        types.each { |type| s.chart(type, series: [series] * 3, **options) }
        s.chart(:combo, series: [{ **series, type: :column }, { **series, type: :line }], **options)
      end
    end
    parts = {
      "c:dropLines" => %i[line area line3d area3d stock combo], "c:wireframe" => %i[surface surface3d], "c:firstSliceAng" => %i[pie doughnut], "c:overlap" => %i[bar column combo],
      "c:gapDepth" => %i[bar3d column3d line3d area3d], "c:bubbleScale" => %i[bubble], "c:custSplit" => %i[of_pie], "c:upDownBars" => %i[line stock combo],
      "c:trendline" => %i[bar line area scatter bar3d line3d area3d stock bubble combo column column3d], "c:explosion" => %i[pie doughnut pie3d of_pie], "c:bubbleSize" => %i[bubble]
    }
    [-> { Xlsxrb.write(tmp.path, Xlsxrb.build(strict_excel_mode: false, &define)) }, -> { Xlsxrb.write(tmp.path, strict_excel_mode: false, &define) }].each do |write|
      assert_match(/keyword :hole_size for chart with series of type :bar is not written.*keyword :smooth for chart series of type :bar is not written/m, capture_warnings(&write))
      validate_xlsx_file(tmp.path)
      charts = Xlsxrb::Ooxml::ZipReader.open(tmp.path) { |zip| [*types, :combo].each_with_index.to_h { |type, index| [type, zip.read_entry("xl/charts/chart#{index + 1}.xml")] } }
      parts.each { |tag, having| assert_equal(having.sort, charts.select { |_type, xml| xml.include?("<#{tag}") }.keys.sort, tag) }
      assert_equal([1, 2], ["c:dropLines", "c:trendline"].map { |tag| charts.fetch(:combo).scan(%r{<#{tag}[>/]}).size })
    end
  ensure
    tmp&.close!
  end

  def test_combo_chart_with_secondary_axis_xsd_validation
    tmp = Tempfile.new(["xsd_combo_chart", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.sheet("Sales") do |s|
          s.row(%w[Month Revenue Units])
          s.row(["Jan", 10_000, 50])
          s.row(["Feb", 12_000, 65])
          s.row(["Mar", 15_000, 80])
          s.chart(type: :combo,
                  title: "Revenue vs Units",
                  category_axis: { title: "Month" },
                  value_axis: { title: "Revenue ($)" },
                  secondary_value_axis: { title: "Units Sold", major_gridlines: false },
                  series: [
                    { type: :bar, name: "Revenue", categories: "Sales!$A$2:$A$4", values: "Sales!$B$2:$B$4" },
                    { type: :line, name: "Units", categories: "Sales!$A$2:$A$4", values: "Sales!$C$2:$C$4", secondary_axis: true }
                  ])
        end
      end

      validate_xlsx_file(tmp.path)

      doc = Xlsxrb::Ooxml::Reader.new(tmp.path)
      charts = doc.charts(sheet: "Sales")
      assert_equal(1, charts.size)
      chart = charts.first
      assert_equal("comboChart", chart[:type])
      assert_equal(2, chart[:series].size)
      assert_equal("Revenue ($)", chart[:val_axis_title])
      assert_equal("Units Sold", chart[:sec_val_axis_title])
      assert_equal(true, chart[:series][1][:secondary_axis])
    ensure
      tmp.close!
    end
  end

  def test_surface3d_ser_ax_xsd_validation
    tmp = Tempfile.new(["xsd_surface3d_serax", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.sheet("Surface") do |s|
          s.row(%w[A 1 2])
          s.row(["B", 3, 4])
          s.chart(
            type: :surface3d,
            series: [
              { name: "S1", categories: "Surface!$A$1:$A$2", values: "Surface!$B$1:$B$2" },
              { name: "S2", categories: "Surface!$A$1:$A$2", values: "Surface!$C$1:$C$2" }
            ],
            series_axis: { orientation: :max_min, delete: true, position: :top, major_tick_mark: :out, minor_tick_mark: :in,
                           tick_label_position: :high, tick_label_skip: 2, tick_mark_skip: 3 }
          )
        end
      end

      validate_xlsx_file(tmp.path)
    ensure
      tmp.close!
    end
  end

  # 10. Shared strings rich text XML validation
  def test_rich_text_shared_strings_validation
    tmp = Tempfile.new(["xsd_rich_text", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.sheet("RichTextSheet") do |s|
          rt = Xlsxrb.rich_text(
            { text: "Bold Part", font: { bold: true, color: "FFFF0000" } },
            { text: " and " },
            { text: "Italic Part", font: { italic: true, color: "FF0000FF" } }
          )
          s.row([rt, "Normal String"])
        end
      end

      validate_xlsx_file(tmp.path)
    ensure
      tmp.close!
    end
  end

  def test_rich_text_inline_strings_validation
    tmp = Tempfile.new(["xsd_inline_rich_text", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path, shared_strings: false) do |w|
        w.sheet("RichTextSheet") do |s|
          s.style(:header, bold: true)
          rt = Xlsxrb.rich_text(
            { text: "Bold Part", font: { bold: true, color: "FFFF0000" } },
            { text: " and " },
            { text: "Italic Part", font: { italic: true, color: "FF0000FF" } }
          )
          s.row([rt, "Normal String"])
          s.row([rt, "Styled String"], cell_styles: [:header, nil])
        end
      end

      validate_xlsx_file(tmp.path)
    ensure
      tmp.close!
    end
  end

  # 11. Protected ranges and cell watches XML schema validation
  def test_protected_ranges_and_cell_watches_validation
    tmp = Tempfile.new(["xsd_prot_ranges_watches", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.sheet("ProtectedSheet") do |s|
          s.sheet_protection(sheet: true)
          s.protected_range("Range1", "A1:B10", password: "pwd")
          s.protected_range("Range2", "C1:D5")
          s.cell_watch("A1")
          s.cell_watch("C5")
          s.row(%w[Val1 Val2 Val3 Val4])
        end
      end

      validate_xlsx_file(tmp.path)
    ensure
      tmp.close!
    end
  end

  # 12. Structured color (theme, indexed, auto) round-trip XML schema validation
  def test_structured_color_roundtrip_styles_validation
    tmp = Tempfile.new(["xsd_structured_colors", ".xlsx"])
    begin
      sheet = Xlsxrb::Elements::Worksheet.new(
        name: "Sheet1",
        rows: [
          Xlsxrb::Elements::Row.new(
            index: 0,
            cells: [
              Xlsxrb::Elements::Cell.fast_create(0, 0, "Test", 1, nil, nil, nil, false)
            ]
          )
        ],
        styles: {
          fonts: [
            {},
            { size: 12, name: "Calibri", color: { theme: 1, tint: 0.4 } }
          ],
          fills: [
            { pattern_type: "none" },
            { pattern_type: "gray125" },
            { pattern_type: "solid", foreground_color: { indexed: 64 }, background_color: { theme: 2, tint: -0.25 } }
          ],
          borders: [
            {},
            { left: { style: "thin", color: { auto: true } }, right: { style: "double", color: { theme: 3 } } }
          ],
          cell_formats: [
            { font_id: 0, fill_id: 0, border_id: 0, number_format_id: 0 },
            { font_id: 1, fill_id: 2, border_id: 1, number_format_id: 0 }
          ]
        }
      )
      wb = Xlsxrb::Elements::Workbook.new(sheets: [sheet])

      out = Xlsxrb.write(wb)
      tmp.binmode
      tmp.write(out)
      tmp.flush
      validate_xlsx_file(tmp.path)
    ensure
      tmp.close!
    end
  end

  # 13. DrawingML line properties and character properties sequence order validation
  def test_drawingml_line_and_char_properties_sequence_order_validation
    # The keywords a shape holds warn where they are given.
    without_warnings do
      tmp = Tempfile.new(["xsd_drawing_seq", ".xlsx"])
      begin
        Xlsxrb.write(tmp.path) do |w|
          w.sheet("Shapes") do |s|
            s.shape(
              preset: :round_rect,
              from_column: 1,
              from_row: 1,
              to_column: 5,
              to_row: 5,
              text: "Rounded",
              line_color: "FF0000",
              line_width: 2,
              line_join: :miter,
              line_miter_limit: 800_000,
              text_font: {
                name: "Arial",
                line_color: "0000FF",
                line_width: 1,
                outer_shadow: { blur_rad: 20_000, dist: 30_000, color: "000000" }
              }
            )
            s.row(["Cell"])
          end
        end

        validate_xlsx_file(tmp.path)
      ensure
        tmp.close!
      end
    end
  end

  # 14. Data validation with child sqref and page setup negative firstPageNumber validation
  def test_data_validation_and_page_setup_validation
    tmp = Tempfile.new(["xsd_dv_ps", ".xlsx"])
    begin
      sheet = Xlsxrb::Elements::Worksheet.new(
        name: "Sheet1",
        rows: [
          Xlsxrb::Elements::Row.new(index: 0, cells: [Xlsxrb::Elements::Cell.fast_create(0, 0, "A", 0, nil, nil, nil, false)])
        ],
        data_validations: [
          { sqref: "A1", type: "list", formula1: '"Option1,Option2"' },
          { sqref: nil, type: "list", formula1: "$B$1:$B$5" } # Should be omitted because sqref is required
        ],
        page_setup: {
          first_page_number: -1 # Should be omitted because firstPageNumber must be unsignedInt
        }
      )
      wb = Xlsxrb::Elements::Workbook.new(sheets: [sheet])

      out = Xlsxrb.write(wb)
      tmp.binmode
      tmp.write(out)
      tmp.flush
      validate_xlsx_file(tmp.path)
    ensure
      tmp.close!
    end
  end

  # 15. Ignored errors XSD sequence conformance
  def test_ignored_errors_and_sheet_properties_xsd_validation
    tmp = Tempfile.new(["xsd_ignored_errors", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.sheet("IgnoredErrorsSheet") do |s|
          s.row(["0123", Xlsxrb.formula("1/0")])
          s.ignored_error("A1:A10", number_stored_as_text: true)
          s.ignored_error("B1", evaluation_error: true, unlocked_formula: true)
        end
      end

      validate_xlsx_file(tmp.path)
    ensure
      tmp.close!
    end
  end

  # 16. Phonetic properties XSD sequence conformance
  def test_outer_white_space_xsd_validation
    [true, false].each do |shared_strings|
      tmp = Tempfile.new(["xsd_white_space", ".xlsx"])
      Xlsxrb.write(tmp.path, shared_strings: shared_strings) do |w|
        w.sheet("White space") do |s|
          s.row([" text ", Xlsxrb.rich_text(["bold ", { bold: true }], " plain")])
          s.comment("A1", " comment ", author: "Author")
        end
      end
      validate_xlsx_file(tmp.path)
    ensure
      tmp&.close!
    end
  end

  def test_phonetic_properties_xsd_validation
    tmp = Tempfile.new(["xsd_phonetic", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.sheet("PhoneticSheet") do |s|
          s.row(%w[漢字 かんじ])
          s.phonetic_properties = { font_id: 0, type: :hiragana, alignment: :distributed }
          s.merge("A1:B1")
          s.conditional_format("A1:B1", type: :cell_is, operator: :not_equal, formulas: ["\"\""], bold: true)
        end
      end

      validate_xlsx_file(tmp.path)
    ensure
      tmp.close!
    end
  end

  def test_differential_format_font_with_every_element_xsd_validation
    tmp = Tempfile.new(["xsd_dxf_font", ".xlsx"])
    begin
      font = { bold: true, italic: false, strike: true, outline: true, shadow: true, condense: true, extend: false, underline: :double,
               vertical_align: :superscript, size: 12, color: "FFFF0000", name: "MS PGothic", family: 3, charset: 128, scheme: :minor }
      Xlsxrb.write(tmp.path) do |w|
        w.sheet("S") do |s|
          s.row([1, 2])
          s.conditional_format("A1:B1", type: :cell_is, operator: :greater_than, formulas: "0", font: font)
        end
      end

      validate_xlsx_file(tmp.path)
    ensure
      tmp.close!
    end
  end

  # 17. Code name, fit-to-page, and sheetCalcPr XSD sequence conformance
  def test_code_name_fit_to_page_and_sheet_calc_pr_xsd_validation
    tmp = Tempfile.new(["xsd_sheet_props", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.code_name = "ThisWorkbook"
        w.sheet("Sheet1", code_name: "Sheet1Code") do |s|
          s.fit_to_page = true
          s.page_setup(fit_to_width: 1, fit_to_height: 2)
          s.row([1, 2, 3])
          s.sheet_calculation_properties = { full_calculation_on_load: true }
          s.sheet_protection(password: "secret")
        end
      end

      validate_xlsx_file(tmp.path)
    ensure
      tmp.close!
    end
  end

  # 18. Background image (<picture>) XSD sequence conformance
  def test_background_image_xsd_validation
    tmp = Tempfile.new(["xsd_bg_image", ".xlsx"])
    dummy_png = [
      0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A,
      0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
      0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
      0x08, 0x06, 0x00, 0x00, 0x00, 0x1F, 0x15, 0xC4,
      0x89, 0x00, 0x00, 0x00, 0x0A, 0x49, 0x44, 0x41,
      0x54, 0x78, 0x9C, 0x63, 0x00, 0x01, 0x00, 0x00,
      0x05, 0x00, 0x01, 0x0D, 0x0A, 0x2D, 0xB4, 0x00,
      0x00, 0x00, 0x00, 0x49, 0x45, 0x4E, 0x44, 0xAE,
      0x42, 0x60, 0x82
    ].pack("C*")
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.sheet("BgSheet") do |s|
          s.row([1, 2, 3])
          s.background_image = { data: dummy_png, extension: "png" }
          s.table("A1:C1", columns: %w[Col1 Col2 Col3], name: "Table1")
        end
      end

      validate_xlsx_file(tmp.path)
    ensure
      tmp.close!
    end
  end

  # 19. Extended conditional formatting rules (aboveAverage, top10, duplicateValues, containsErrors, timePeriod, etc.)
  def test_extended_conditional_formatting_xsd_validation
    tmp = Tempfile.new(["xsd_cf_extended", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.sheet("CfExtended") do |s|
          s.row([10, 20, 30, 40, 50])
          s.row([15, 25, 35, 45, 55])

          # 1. aboveAverage
          s.conditional_format("A1:A10") do |cf|
            cf.type = :above_average
            cf.above_average = true
            cf.equal_average = true
            cf.standard_deviation = 1
            cf.font = { bold: true, color: "FF006100" }
          end

          # 2. top10
          s.conditional_format("B1:B10") do |cf|
            cf.type = :top10
            cf.rank = 3
            cf.percent = false
            cf.bottom = true
            cf.fill = { foreground_color: "FFFFC7CE" }
          end

          # 3. duplicateValues & uniqueValues
          s.conditional_format("C1:C10", type: :duplicate_values, font: { italic: true })
          s.conditional_format("C1:C10", type: :unique_values, font: { color: "FF0000FF" })

          # 4. containsBlanks & notContainsBlanks
          s.conditional_format("D1:D10", type: :contains_blanks, fill: { foreground_color: "FFFFFF00" })
          s.conditional_format("D1:D10", type: :not_contains_blanks, font: { bold: true })

          # 5. containsErrors & notContainsErrors
          s.conditional_format("E1:E10", type: :contains_errors, fill: { foreground_color: "FFFF0000" })
          s.conditional_format("E1:E10", type: :not_contains_errors, font: { color: "FF00FF00" })

          # 6. timePeriod
          s.conditional_format("F1:F10", time_period: :this_month, font: { bold: true })
        end
      end

      validate_xlsx_file(tmp.path)
    ensure
      tmp.close!
    end
  end

  # 20. Outline properties (<outlinePr>) and row/column grouping XSD sequence conformance
  def test_outlines_and_grouping_xsd_validation
    tmp = Tempfile.new(["xsd_outlines", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.sheet("OutlinesSheet") do |s|
          s.outline_properties(apply_styles: true, summary_below: true, summary_right: false, show_outline_symbols: true)
          s.group_columns(0..2, outline_level: 1, collapsed: true, hidden: true)

          s.row(%w[A B C D])
          s.group_rows(outline_level: 1, collapsed: true, hidden: true) do
            s.row([1, 2, 3, 4])
            s.row([5, 6, 7, 8])
          end
          s.row([6, 8, 10, 12])
        end
      end

      validate_xlsx_file(tmp.path)
    ensure
      tmp.close!
    end
  end

  def test_font_decorations_and_vertical_alignment_xsd_validation
    tmp = Tempfile.new(["xsd_font_decorations", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.style("u_double", font: { underline: :double })
        w.style("u_single_acct", font: { underline: :single_accounting })
        w.style("u_double_acct", font: { underline: :double_accounting })
        w.style("super", font: { superscript: true })
        w.style("sub", font: { subscript: true })

        w.sheet("FontDecorations") do |s|
          s.row(["Double", "Single Acct", "Double Acct", "Super", "Sub"],
                cell_styles: %w[u_double u_single_acct u_double_acct super sub])

          rt = Xlsxrb.rich_text(
            { text: "E = mc", font: { bold: true } },
            { text: "2", font: { vertical_align: :superscript, bold: true } },
            { text: " and H", font: { italic: true } },
            { text: "2", font: { vertical_align: :subscript } },
            { text: "O with ", font: { underline: :double } },
            { text: "Accounting", font: { underline: :single_accounting } }
          )
          s.row([rt])
        end
      end

      validate_xlsx_file(tmp.path)
    ensure
      tmp.close!
    end
  end

  def test_shared_formulas_xsd_validation
    tmp = Tempfile.new(["xsd_shared_formulas", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.sheet("SharedFormulasSheet") do |s|
          s.row([10, Xlsxrb.shared_formula("A1*2", shared_index: 0, ref: "B1:B3", cached_value: 20)])
          s.row([20, Xlsxrb.shared_formula(shared_index: 0, cached_value: 40)])
          s.row([30, Xlsxrb.shared_formula(shared_index: 0, cached_value: 60)])
        end
      end

      validate_xlsx_file(tmp.path)
    ensure
      tmp.close!
    end
  end

  def test_extended_border_properties_xsd_validation
    tmp = Tempfile.new(["xsd_borders", ".xlsx"])
    begin
      writer = Xlsxrb::Ooxml::Writer.new
      brd_id = writer.add_border(
        start: { style: "thin", color: "FF112233" },
        end: { style: "medium", color: "FF445566" },
        left: { style: "thin" },
        right: { style: "thin" },
        top: { style: "thin" },
        bottom: { style: "thin" },
        diagonal: { style: "dotted" },
        vertical: { style: "dashed" },
        horizontal: { style: "hair" },
        diagonal_up: true,
        outline: false
      )
      style_id = writer.add_cell_style(border_id: brd_id)
      writer.set_cell("A1", "Bordered")
      writer.set_cell_style("A1", style_id)
      writer.write(tmp.path)

      validate_xlsx_file(tmp.path)

      wb = Xlsxrb.load(tmp.path)
      tmp2 = Tempfile.new(["xsd_borders_wb", ".xlsx"])
      begin
        Xlsxrb.write(tmp2.path, wb)
        validate_xlsx_file(tmp2.path)
      ensure
        tmp2.close!
      end
    ensure
      tmp.close!
    end
  end

  def test_extended_app_properties_xsd_validation
    tmp_stream = Tempfile.new(["xsd_app_stream", ".xlsx"])
    tmp_ooxml = Tempfile.new(["xsd_app_ooxml", ".xlsx"])
    begin
      Xlsxrb.write(tmp_stream.path) do |w|
        w.app_properties(
          app_name: "Xlsxrb",
          app_version: "16.0300",
          document_security: 0,
          scale_crop: false,
          heading_pairs: [["Worksheets", 1]],
          titles_of_parts: ["AppPropsSheet"],
          manager: "Alice",
          company: "Acme Corp",
          links_up_to_date: true,
          shared_document: false,
          hyperlink_base: "https://example.com/",
          hyperlinks_changed: false
        )
        w.sheet("AppPropsSheet") { |s| s.row(["value"]) }
      end
      validate_xlsx_file(tmp_stream.path)

      writer = Xlsxrb::Ooxml::Writer.new
      writer.set_cell("A1", "value")
      writer.app_property(:app_name, "Xlsxrb")
      writer.app_property(:app_version, "16.0300")
      writer.app_property(:document_security, 2)
      writer.app_property(:scale_crop, true)
      writer.app_property(:heading_pairs, [["Worksheets", 1]])
      writer.app_property(:titles_of_parts, ["Sheet1"])
      writer.app_property(:manager, "Bob")
      writer.app_property(:company, "Beta Inc")
      writer.app_property(:links_up_to_date, false)
      writer.app_property(:shared_document, true)
      writer.app_property(:hyperlink_base, "https://example.net/")
      writer.app_property(:hyperlinks_changed, true)
      writer.write(tmp_ooxml.path)
      validate_xlsx_file(tmp_ooxml.path)
    ensure
      tmp_stream.close!
      tmp_ooxml.close!
    end
  end

  def test_legacy_drawing_hf_with_comments_and_background_picture_xsd_validation
    tmp = Tempfile.new(["xsd_legacy_drawing_hf", ".xlsx"])
    begin
      png_data = "\x89PNG\r\n\x1a\nXSD_HF".b
      wb = Xlsxrb::Elements::Workbook.new(
        sheets: [
          Xlsxrb::Elements::Worksheet.new(
            name: "HFSheet",
            rows: [
              Xlsxrb::Elements::Row.new(
                index: 0,
                cells: [Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "Header")]
              )
            ],
            comments: [Xlsxrb::Elements::Comment.new(ref: "A1", text: "Annotated")],
            unmapped_data: {
              header_footer: { odd_header: "&L&G" },
              header_footer_images: [
                Xlsxrb::Elements::HeaderFooterImage.new(position: "LH", extension: "png", data: png_data)
              ],
              background_image: { extension: "png", data: png_data }
            }
          )
        ]
      )
      Xlsxrb.write(tmp.path, wb)
      validate_xlsx_file(tmp.path)
    ensure
      tmp.close!
    end
  end

  def test_workbook_protection_charsets_and_custom_property_link_target_xsd_and_roundtrip
    tmp_stream = Tempfile.new(["xsd_wp_charset_stream", ".xlsx"])
    tmp_ooxml = Tempfile.new(["xsd_wp_charset_ooxml", ".xlsx"])
    begin
      Xlsxrb.write(tmp_stream.path) do |w|
        w.workbook_protection(
          legacy_password_hash: "ABCD",
          workbook_password_character_set: "ISO-8859-1",
          legacy_revisions_password_hash: "1234",
          revisions_password_character_set: "UTF-8",
          lock_structure: true
        )
        w.custom_property("LinkedRange", "TargetValue", link_target: "Summary!$A$1")
        w.sheet("Summary") { |s| s.row(["TargetValue"]) }
      end
      validate_xlsx_file(tmp_stream.path)

      loaded = Xlsxrb.load(tmp_stream.path)
      assert_equal "ABCD", loaded.workbook_protection.legacy_password_hash
      assert_equal "1234", loaded.workbook_protection.legacy_revisions_password_hash
      assert_equal "ISO-8859-1", loaded.workbook_protection.workbook_password_character_set
      assert_equal "UTF-8", loaded.workbook_protection.revisions_password_character_set
      assert_equal "Summary!$A$1", loaded.custom_properties["LinkedRange"].link_target

      writer = Xlsxrb::Ooxml::Writer.new
      writer.set_cell("A1", "value")
      writer.set_workbook_protection(
        password: "ABCD",
        workbook_password_character_set: "ISO-8859-1",
        revisions_password: "1234",
        revisions_password_character_set: "UTF-8",
        lock_structure: true
      )
      writer.custom_property("LinkedRange", "TargetValue", link_target: "Sheet1!$A$1")
      writer.write(tmp_ooxml.path)
      validate_xlsx_file(tmp_ooxml.path)

      reader = Xlsxrb::Ooxml::Reader.new(tmp_ooxml.path)
      assert_equal "ISO-8859-1", reader.workbook_protection[:workbook_password_character_set]
      assert_equal "UTF-8", reader.workbook_protection[:revisions_password_character_set]
      assert_equal "Sheet1!$A$1", reader.custom_properties.find { |p| p[:name] == "LinkedRange" }[:link_target]
    ensure
      tmp_stream.close!
      tmp_ooxml.close!
    end
  end

  def test_row_spans_and_cell_metadata_xsd_and_roundtrip
    tmp = Tempfile.new(["xsd_row_spans_cell_meta", ".xlsx"])
    begin
      writer = Xlsxrb::Ooxml::Writer.new
      writer.set_cell("A1", "Metric")
      writer.set_cell("B1", 42)
      writer.set_cell("C1", true)
      writer.set_row_spans(1, "1:3")
      writer.set_cell_metadata("A1", cm: 1)
      writer.set_cell_metadata("B1", cm: 2, vm: 3)
      writer.write(tmp.path)
      validate_xlsx_file(tmp.path)

      reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
      assert_equal "1:3", reader.row_attributes[1][:spans]
      assert_equal({ "A1" => { cm: 1 }, "B1" => { cm: 2, vm: 3 } }, reader.cell_metadata)
    ensure
      tmp.close!
    end
  end

  def test_comment_pr_pivot_selection_and_chart_pivot_fmts_xsd_and_roundtrip
    tmp = Tempfile.new(["xsd_comment_pr_pivot_sel_fmts", ".xlsx"])
    begin
      writer = Xlsxrb::Ooxml::Writer.new
      writer.set_cell("A1", "Region")
      writer.set_cell("B1", "Sales")
      writer.set_cell("A2", "North")
      writer.set_cell("B2", 100)
      writer.set_cell("A3", "South")
      writer.set_cell("B3", 200)

      writer.add_comment(
        "B2",
        "Pivot note",
        author: "Analyst",
        comment_pr: {
          locked: true,
          default_size: false,
          print: true,
          disabled: false,
          auto_fill: true,
          auto_line: true,
          alt_text: "Note box",
          text_h_align: "left",
          text_v_align: "top",
          lock_text: true,
          just_last_x: false,
          auto_scale: false,
          anchor: {
            move_with_cells: true,
            size_with_cells: false,
            from: { col: 2, col_off: 1000, row: 1, row_off: 2000 },
            to: { col: 4, col_off: 3000, row: 5, row_off: 4000 }
          }
        }
      )

      writer.add_pivot_selection(
        pane: "topLeft",
        show_header: true,
        label: true,
        data: false,
        count: 1,
        axis: "axisRow",
        dimension: 0,
        active_row: 1,
        active_col: 0,
        r_id: "rId1",
        pivot_area: {
          field: 0,
          type: "normal",
          data_only: false,
          label_only: true,
          outline: true,
          offset: "A1:B3",
          references: [
            { field: 0, count: 1, selected: true, values: [0] }
          ]
        }
      )

      writer.add_chart(
        type: :bar,
        title: "Regional Pivot Chart",
        cat_ref: "Sheet1!$A$2:$A$3",
        val_ref: "Sheet1!$B$2:$B$3",
        pivot_fmts: [
          {
            idx: 0,
            fill_color: "4F81BD",
            line_color: "1F497D",
            line_width: 1.5,
            line_dash: "solid",
            marker: { symbol: "circle", size: 7 }
          }
        ]
      )

      writer.write(tmp.path)
      validate_xlsx_file(tmp.path)

      reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
      comments = reader.comments
      assert_equal 1, comments.size
      cp = comments.first[:comment_pr]
      assert_equal true, cp[:locked]
      assert_equal false, cp[:default_size]
      assert_equal "Note box", cp[:alt_text]
      assert_equal true, cp[:anchor][:move_with_cells]
      assert_equal({ col: 2, col_off: 1000, row: 1, row_off: 2000 }, cp[:anchor][:from])
      assert_equal({ col: 4, col_off: 3000, row: 5, row_off: 4000 }, cp[:anchor][:to])

      sels = reader.pivot_selections
      assert_equal 1, sels.size
      assert_equal "axisRow", sels.first[:axis]
      assert_equal "rId1", sels.first[:r_id]
      assert_equal "A1:B3", sels.first[:pivot_area][:offset]
      assert_equal [0], sels.first[:pivot_area][:references].first[:values]

      charts = reader.charts
      assert_equal 1, charts.size
      pfs = charts.first[:pivot_fmts]
      assert_equal 1, pfs.size
      assert_equal 0, pfs.first[:idx]
      assert_equal "4F81BD", pfs.first[:fill_color]
      assert_equal "1F497D", pfs.first[:line_color]
      assert_equal "solid", pfs.first[:line_dash]
      assert_equal({ symbol: "circle", size: 7 }, pfs.first[:marker])
    ensure
      tmp.close!
    end
  end

  # A sort state without an auto filter is a child of the worksheet, between autoFilter and mergeCells.
  def test_sort_state_without_auto_filter_xsd_validation
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.row(%w[a b c])
        s.row([1, 2, 3])
        s.sheet_protection(sheet: true)
        s.merge("E1:F1")
        s.sort_state("A1:C2", [{ ref: "A1:A2", descending: true }], case_sensitive: true)
      end
    end

    [->(path) { Xlsxrb.write(path, &definition) }, ->(path) { Xlsxrb.write(path, Xlsxrb.build(&definition)) }].each do |write|
      tmp = Tempfile.new(["xsd_sort_state", ".xlsx"])
      begin
        write.call(tmp.path)
        validate_xlsx_file(tmp.path)
      ensure
        tmp.close!
      end
    end
  end

  def test_page_setup_with_every_attribute_xsd_validation
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.page_setup(paper_size: 9, orientation: :landscape, scale: 80, fit_to_width: 1, fit_to_height: 2, first_page_number: 3,
                     use_first_page_number: true, black_and_white: true, draft: true, cell_comments: :at_end, use_printer_defaults: false,
                     copies: 2, page_order: :over_then_down, horizontal_dpi: 300, vertical_dpi: 600)
        s.row([1])
      end
    end

    [->(path) { Xlsxrb.write(path, &definition) }, ->(path) { Xlsxrb.write(path, Xlsxrb.build(&definition)) }].each do |write|
      tmp = Tempfile.new(["xsd_page_setup", ".xlsx"])
      begin
        write.call(tmp.path)
        validate_xlsx_file(tmp.path)
      ensure
        tmp.close!
      end
    end
  end

  def test_sheet_properties_with_every_attribute_xsd_validation
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.sheet_properties(sync_horizontal: true, sync_vertical: false, sync_ref: "B2", transition_evaluation: true, transition_entry: false,
                           published: false, code_name: "Data", filter_mode: true, enable_format_conditions_calculation: false,
                           tab_color: "FFFF0000", summary_below: false, fit_to_page: true)
        s.row([1])
      end
    end

    [->(path) { Xlsxrb.write(path, &definition) }, ->(path) { Xlsxrb.write(path, Xlsxrb.build(&definition)) }].each do |write|
      tmp = Tempfile.new(["xsd_sheet_pr", ".xlsx"])
      begin
        write.call(tmp.path)
        validate_xlsx_file(tmp.path)
      ensure
        tmp.close!
      end
    end
  end

  def test_filter_enums_given_as_symbols_xsd_validation
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.row(%w[a b c d])
        s.auto_filter = "A1:D2"
        s.filter_column(0, { type: :dynamic, dynamic_type: :above_average })
        s.filter_column(1, { type: :custom, and: true, filters: [{ operator: :greater_than_or_equal, value: 1 }, { operator: :not_equal, value: 5 }] })
        s.filter_column(2, { type: :filters, calendar_type: :gregorian_us, date_group_items: [{ date_time_grouping: :month, year: 2024, month: 3 }] })
        s.filter_column(3, { type: :dynamic, dynamic_type: :q1 })
      end
    end

    [->(path) { Xlsxrb.write(path, &definition) }, ->(path) { Xlsxrb.write(path, Xlsxrb.build(&definition)) }].each do |write|
      tmp = Tempfile.new(["xsd_filter_enums", ".xlsx"])
      begin
        write.call(tmp.path)
        validate_xlsx_file(tmp.path)
      ensure
        tmp.close!
      end
    end
  end

  def test_table_flags_without_a_style_name_xsd_validation
    definition = lambda do |w|
      w.sheet("S") do |s|
        s.row(%w[a b])
        s.row([1, 2])
        s.table("A1:B2", name: "Flagged", columns: %w[a b], style_info: { show_row_stripes: false, show_first_column: true, show_last_column: false, show_column_stripes: true })
      end
    end

    [
      ->(path) { Xlsxrb.write(path, &definition) },
      ->(path) { Xlsxrb.write(path, Xlsxrb.build(&definition)) }
    ].each do |write|
      tmp = Tempfile.new(["xsd_table_flags", ".xlsx"])
      begin
        write.call(tmp.path)
        validate_xlsx_file(tmp.path)
        table_xml = Xlsxrb::Ooxml::ZipReader.open(tmp.path) { |zip| zip.read_entry("xl/tables/table1.xml") }
        assert_include(table_xml, '<tableStyleInfo name="TableStyleMedium2" showFirstColumn="1" showLastColumn="0" showRowStripes="0" showColumnStripes="1"/>')
      ensure
        tmp.close!
      end
    end
  end

  def test_workbook_flags_set_to_false_xsd_validation
    definition = lambda do |w|
      w.workbook_properties(date1904: false, filter_privacy: false, refresh_all_connections: false)
      w.calculation_properties(full_calculation_on_load: false)
      w.workbook_protection(lock_structure: false, lock_windows: false, lock_revision: false)
      w.sheet("S") { |s| s.row([1]) }
    end

    [
      ->(path) { Xlsxrb.write(path, &definition) },
      ->(path) { Xlsxrb.write(path, Xlsxrb.build(&definition)) },
      ->(path) { Xlsxrb.write(path, Xlsxrb.load(StringIO.new(Xlsxrb.write(Xlsxrb.build(&definition))))) }
    ].each do |write|
      tmp = Tempfile.new(["xsd_false_flags", ".xlsx"])
      begin
        write.call(tmp.path)
        validate_xlsx_file(tmp.path)
        workbook_xml = Xlsxrb::Ooxml::ZipReader.open(tmp.path) { |zip| zip.read_entry("xl/workbook.xml") }
        assert_include(workbook_xml, '<calcPr fullCalcOnLoad="0"/>')
        assert_include(workbook_xml, '<workbookProtection lockStructure="0" lockWindows="0" lockRevision="0"/>')
      ensure
        tmp.close!
      end
    end
  end

  def test_font_charset_xsd_validation
    definition = lambda do |w|
      w.default_font("MS PGothic", 11, charset: 128, family: 3)
      w.sheet("S") do |s|
        s.row([Xlsxrb.rich_text(["x", { name: "MS PGothic", family: 3, charset: 128, bold: true }], "y")])
      end
    end

    [
      ->(path) { Xlsxrb.write(path, &definition) },
      ->(path) { Xlsxrb.write(path, shared_strings: false, &definition) },
      ->(path) { Xlsxrb.write(path, Xlsxrb.build(&definition)) }
    ].each do |write|
      tmp = Tempfile.new(["xsd_font_charset", ".xlsx"])
      begin
        write.call(tmp.path)
        validate_xlsx_file(tmp.path)
      ensure
        tmp.close!
      end
    end
  end

  def test_style_alignment_hash_with_every_key_xsd_validation
    alignment = {
      horizontal: :distributed, vertical: :center, wrap_text: true, text_rotation: 45, indent: 2, shrink_to_fit: true, reading_order: 2,
      justify_last_line: true, relative_indent: 1
    }
    definition = lambda do |w|
      w.style(:a, alignment: alignment)
      w.sheet("S") { |s| s.row(["x"], cell_styles: [:a]) }
    end

    [->(path) { Xlsxrb.write(path, &definition) }, ->(path) { Xlsxrb.write(path, Xlsxrb.build(&definition)) }].each do |write|
      tmp = Tempfile.new(["xsd_style_alignment", ".xlsx"])
      begin
        write.call(tmp.path)
        validate_xlsx_file(tmp.path)
      ensure
        tmp.close!
      end
    end
  end

  # Writes the workbook of +definition+ through the stream and through Xlsxrb.build, validates
  # both files, and returns the part named +name+ of each, without namespaces.
  def validated_parts(definition, name)
    [->(path) { Xlsxrb.write(path, &definition) }, ->(path) { Xlsxrb.write(path, Xlsxrb.build(&definition)) }].map do |write|
      tmp = Tempfile.new(["xsd_line_options", ".xlsx"])
      begin
        write.call(tmp.path)
        validate_xlsx_file(tmp.path)
        Zip::File.open(tmp.path) { |zip| Nokogiri::XML(zip.read(name)).tap(&:remove_namespaces!) }
      ensure
        tmp.close!
      end
    end
  end

  # Asserts that each shape of +nested+ is written and held as the shape at the same index
  # of +held+, which gives the keywords of the 0.3 series, that both files are valid, and
  # that no shape of +nested+ warns. Returns the drawing part of the stream and of Xlsxrb.build.
  def assert_shapes_written_alike(nested, held)
    definition = lambda do |shapes|
      lambda do |w|
        w.sheet("Shapes") do |s|
          s.row(["x"])
          shapes.each { |options| s.shape(preset: :rect, **options) }
        end
      end
    end
    parts = nil
    assert_equal("", capture_warnings { parts = validated_parts(definition.call(nested), "xl/drawings/drawing1.xml") })
    without_warnings do
      assert_equal(validated_parts(definition.call(held), "xl/drawings/drawing1.xml").map(&:to_xml), parts.map(&:to_xml))
      assert_equal(Xlsxrb.build(&definition.call(held)), Xlsxrb.build(&definition.call(nested)))
    end
    parts
  end

  # Asserts that each Hash of +cases+, given to a shape in both modes, raises ArgumentError
  # with the message it is the key of.
  def assert_shape_raises(cases)
    [Xlsxrb.method(:build), Xlsxrb.method(:write)].each do |entry|
      cases.each do |message, options|
        error = assert_raise(ArgumentError, options.inspect) { without_warnings { entry.call { |w| w.sheet("S") { |s| s.shape(**options) } } } }
        assert_equal(message, error.message)
      end
    end
  end

  # The XLSX bytes of +bytes+ with the part +name+ replaced by what the block returns for it.
  def with_part(bytes, name)
    entries = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(bytes)).read_all
    entries[name] = yield entries.fetch(name).dup.force_encoding(Encoding::UTF_8)
    io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io) { |zip| entries.each { |entry, data| zip.add_binary_entry(entry, data) } }
    io.string
  end

  # fLocksText is an attribute of xdr:sp. a:spLocks, where it was written, has no such attribute.
  def test_shape_f_locks_text_xsd_validation_and_roundtrip
    # The keywords a shape holds warn where they are given.
    without_warnings do
      definition = lambda do |w|
        w.sheet("Locks") do |s|
          s.row(["x"])
          s.shape(preset: :rect, f_locks_text: true)
          s.shape(preset: :rect, f_locks_text: true, no_grp: true, no_rot: true, macro: "M", textlink: "$A$1")
          s.shape(preset: :rect, no_rot: true)
          s.shape(preset: :rect)
        end
      end

      validated_parts(definition, "xl/drawings/drawing1.xml").each do |drawing|
        assert_equal([{ "fLocksText" => "1" }, { "macro" => "M", "textlink" => "$A$1", "fLocksText" => "1" }, {}, {}],
                     drawing.xpath("//sp").map { |shape| shape.attributes.transform_values(&:value) })
        assert_equal([{ "noGrp" => "1", "noRot" => "1" }, { "noRot" => "1" }], drawing.xpath("//spLocks").map { |locks| locks.attributes.transform_values(&:value) })
      end
      flags = ->(bytes) { Xlsxrb.load(StringIO.new(bytes)).sheets.first.shapes.map { |shape| shape.to_h[:f_locks_text] } }
      bytes = Xlsxrb.write(&definition)
      assert_equal([true, true, nil, nil], flags.call(bytes))
      assert_equal([true, true, nil, nil], flags.call(Xlsxrb.write(Xlsxrb.load(StringIO.new(bytes)))))

      # The flag of a file from another writer is read from xdr:sp, set or not, and the flag of a
      # file written by an earlier version from a:spLocks.
      other = with_part(bytes, "xl/drawings/drawing1.xml") do |xml|
        xml.sub('fLocksText="1"', 'fLocksText="0"').sub('fLocksText="1"', 'fLocksText="true"').sub('<a:spLocks noRot="1"/>', '<a:spLocks noRot="1" fLocksText="1"/>')
      end
      assert_equal([false, true, true, nil], flags.call(other))
    end
  end

  # fPublished is an attribute of xdr:sp, xdr:pic, and xdr:graphicFrame. The anchor, where it
  # was written, has no such attribute.
  def test_published_shape_image_and_chart_xsd_validation_and_roundtrip
    # The keywords a shape holds warn where they are given.
    without_warnings do
      definition = lambda do |published|
        lambda do |w|
          w.sheet("Published") do |s|
            s.row(["a", 1])
            s.shape(preset: :rect, published: published, f_locks_text: true)
            s.image(KitchenSinkWorkbook::MINIMAL_PNG, extension: "png", published: published)
            s.chart(:column, published: published, series: [{ categories: "Published!$A$1:$A$1", values: "Published!$B$1:$B$1" }])
          end
        end
      end
      marked = ->(drawing, name) { drawing.xpath("//#{name}").map { |element| element["fPublished"] } }

      validated_parts(definition.call(true), "xl/drawings/drawing1.xml").each do |drawing|
        assert_equal([["1"], ["1"], ["1"], [nil, nil, nil]], %w[sp pic graphicFrame twoCellAnchor].map { |name| marked.call(drawing, name) })
      end
      [false, nil].each do |published|
        validated_parts(definition.call(published), "xl/drawings/drawing1.xml").each do |drawing|
          assert_equal([[nil], [nil], [nil], [nil, nil, nil]], %w[sp pic graphicFrame twoCellAnchor].map { |name| marked.call(drawing, name) })
        end
      end

      flags = lambda do |bytes|
        sheet = Xlsxrb.load(StringIO.new(bytes)).sheets.first
        [sheet.shapes, sheet.images, sheet.charts].map { |parts| parts.map { |part| part.to_h[:published] } }
      end
      bytes = Xlsxrb.write(&definition.call(true))
      assert_equal([[true], [true], [true]], flags.call(bytes))
      assert_equal([[true], [true], [true]], flags.call(Xlsxrb.write(Xlsxrb.load(StringIO.new(bytes)))))
      assert_equal([[nil], [nil], [nil]], flags.call(Xlsxrb.write(&definition.call(nil))))

      # A file written by an earlier version has the flag on the anchor.
      earlier = with_part(bytes, "xl/drawings/drawing1.xml") { |xml| xml.gsub(' fPublished="1"', "").gsub("<xdr:twoCellAnchor", '<xdr:twoCellAnchor fPublished="1"') }
      assert_equal([[true], [true], [true]], flags.call(earlier))
      # Another writer may spell the boolean out.
      spelled = with_part(bytes, "xl/drawings/drawing1.xml") { |xml| xml.gsub('fPublished="1"', 'fPublished="true"') }
      assert_equal([[true], [true], [true]], flags.call(spelled))
    end
  end

  # The edges of a:tileRect are read as the Integers they were given as, so a loaded gradient
  # equals the built one and is written back unchanged.
  def test_gradient_tile_rect_roundtrip_and_xsd_validation
    # The keywords a shape holds warn where they are given.
    without_warnings do
      tile_rect = { l: 10_000, t: 0, r: -5_000, b: 25_000 }
      definition = lambda do |w|
        w.sheet("Gradient") do |s|
          s.row(["x"])
          s.shape(preset: :rect, gradient_fill: { stops: [{ pos: 0, color: "FF0000" }, { pos: 100_000, color: "0000FF" }], angle: 0, tile_rect: tile_rect })
        end
      end
      read = ->(bytes) { Xlsxrb.load(StringIO.new(bytes)).sheets.first.shapes.first.to_h[:gradient_fill][:tile_rect] }
      written = ->(bytes) { Xlsxrb::Ooxml::ZipReader.new(StringIO.new(bytes)).read_all.fetch("xl/drawings/drawing1.xml")[%r{<a:tileRect[^>]*/>}] }

      validated_parts(definition, "xl/drawings/drawing1.xml").each do |drawing|
        assert_equal({ "l" => "10000", "t" => "0", "r" => "-5000", "b" => "25000" }, drawing.at_xpath("//tileRect").attributes.transform_values(&:value))
      end
      bytes = Xlsxrb.write(&definition)
      assert_equal(tile_rect, read.call(bytes))
      rewritten = Xlsxrb.write(Xlsxrb.load(StringIO.new(bytes)))
      assert_equal(written.call(bytes), written.call(rewritten))
      assert_equal(tile_rect, read.call(rewritten))

      # The percent form of the schema is not an Integer and is kept as it was read.
      percent = with_part(bytes, "xl/drawings/drawing1.xml") { |xml| xml.sub('<a:tileRect l="10000"', '<a:tileRect l="10%"') }
      assert_equal(tile_rect.merge(l: "10%"), read.call(percent))
      assert_include(written.call(Xlsxrb.write(Xlsxrb.load(StringIO.new(percent)))), 'l="10%"')
    end
  end

  # The properties of a text run have elements of the same names as xdr:spPr for the fill and the
  # outline of the text. They are not the fill and the line of the shape.
  def test_shape_fill_and_line_are_read_from_sp_pr_only
    # The keywords a shape holds warn where they are given.
    without_warnings do
      gradient = '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="111111"/></a:gs><a:gs pos="100000"><a:srgbClr val="222222"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>'
      outline = '<a:ln w="9525" cap="rnd"><a:solidFill><a:srgbClr val="333333"><a:alpha val="50000"/><a:lumMod val="50000"/></a:srgbClr></a:solidFill>' \
                '<a:custDash><a:ds d="100000" sp="100000"/></a:custDash><a:headEnd type="triangle"/><a:tailEnd type="oval"/></a:ln>'
      font_color = '<a:solidFill><a:srgbClr val="00FF00"/></a:solidFill>'
      run_properties = {
        "<a:ln><a:noFill/></a:ln><a:noFill/>" => { bold: true },
        gradient => { bold: true },
        '<a:pattFill prst="pct5"><a:fgClr><a:srgbClr val="111111"/></a:fgClr><a:bgClr><a:srgbClr val="222222"/></a:bgClr></a:pattFill>' => { bold: true },
        "#{outline}#{font_color}" => { bold: true, color: "00FF00", line_width: 9525, line_cap: "rnd", line_color: "333333" },
        "#{font_color}<a:uLn w=\"9525\"><a:solidFill><a:srgbClr val=\"444444\"/></a:solidFill></a:uLn><a:uFill><a:solidFill><a:srgbClr val=\"555555\"/></a:solidFill></a:uFill>" => { bold: true, color: "00FF00" },
        "<a:uLn><a:noFill/></a:uLn><a:uFill><a:noFill/></a:uFill>" => { bold: true }
      }
      list_style = "<a:lstStyle><a:lvl1pPr><a:defRPr><a:ln><a:noFill/></a:ln><a:noFill/></a:defRPr></a:lvl1pPr></a:lstStyle>"
      end_properties = "<a:endParaRPr><a:ln><a:noFill/></a:ln>#{gradient}</a:endParaRPr>"
      shape_keys = %i[fill_color fill_alpha fill_color_transforms no_fill gradient_fill pattern_fill line_color line_alpha line_color_transforms
                      line_width line_cap line_dash line_custom_dash head_end tail_end no_line]

      [{ fill_color: "FF0000", line_color: "0000FF", line_width: 12_700 }, {}].each do |shape_options|
        bytes = Xlsxrb.write do |w|
          w.sheet("Runs") do |s|
            s.row(["x"])
            s.shape(preset: :rect, text: "x", text_font: { bold: true, color: "00FF00" }, **shape_options)
          end
        end
        shape_properties = ->(xlsx) { Xlsxrb::Ooxml::ZipReader.new(StringIO.new(xlsx)).read_all.fetch("xl/drawings/drawing1.xml")[%r{<xdr:spPr>.*</xdr:spPr>}] }

        run_properties.each do |children, font|
          crafted = with_part(bytes, "xl/drawings/drawing1.xml") do |xml|
            xml.sub(font_color, children).sub("<a:lstStyle/>", list_style).sub("</a:r></a:p>", "</a:r>#{end_properties}</a:p>")
          end
          Tempfile.create(["xsd_run_properties", ".xlsx"]) do |file|
            file.binmode
            file.write(crafted)
            file.close
            validate_xlsx_file(file.path)
          end

          shape = Xlsxrb.load(StringIO.new(crafted)).sheets.first.shapes.first.to_h
          assert_equal(shape_options, shape.slice(*shape_keys), children)
          assert_equal(font, shape[:text_font], children)
          assert_equal(shape_properties.call(bytes), shape_properties.call(Xlsxrb.write(Xlsxrb.load(StringIO.new(crafted)))), children)
        end
      end
    end
  end

  # A rotation given without a size is written as a:xfrm with no a:off and no a:ext, and a loaded
  # image has a size only when the file states one.
  def test_rotation_without_size_xsd_validation_and_roundtrip
    png = KitchenSinkWorkbook::MINIMAL_PNG
    definition = lambda do |w|
      w.sheet("Rotation") do |s|
        s.row(["x"])
        s.image(png, rotation: 5_400_000)
        s.image(png, rotation: 2_700_000, width_emu: 914_400, height_emu: 457_200)
        s.image(png, width_emu: 914_400, height_emu: 457_200)
        s.image(png)
        s.shape(preset: :rect, rotation: 5_400_000)
        s.shape(preset: :rect)
      end
    end
    sized = '<off x="0" y="0"/><ext cx="914400" cy="457200"/>'

    validated_parts(definition, "xl/drawings/drawing1.xml").each do |drawing|
      transforms = ->(name) { drawing.xpath("//#{name}/spPr").map { |properties| properties.at_xpath("xfrm")&.to_xml(indent: 0)&.delete("\n") } }
      assert_equal(['<xfrm rot="5400000"/>', %(<xfrm rot="2700000">#{sized}</xfrm>), "<xfrm>#{sized}</xfrm>", nil], transforms.call("pic"))
      assert_equal(['<xfrm rot="5400000"/>', nil], transforms.call("sp"))
    end

    sizes = [{ rotation: 5_400_000 }, { rotation: 2_700_000, width_emu: 914_400, height_emu: 457_200 }, { width_emu: 914_400, height_emu: 457_200 }, {}]
    read = lambda do |bytes|
      sheet = Xlsxrb.load(StringIO.new(bytes)).sheets.first
      [sheet.images.map { |image| image.to_h.slice(:rotation, :width_emu, :height_emu).compact }, sheet.shapes.map { |shape| shape.to_h[:rotation] }]
    end
    drawing_of = ->(bytes) { Xlsxrb::Ooxml::ZipReader.new(StringIO.new(bytes)).read_all.fetch("xl/drawings/drawing1.xml") }
    bytes = Xlsxrb.write(&definition)
    assert_equal([sizes, [5_400_000, nil]], read.call(bytes))
    assert_equal(drawing_of.call(bytes), drawing_of.call(Xlsxrb.write(Xlsxrb.load(StringIO.new(bytes)))))

    # A file written by an earlier version has zeros beside the rotation. They are not a size.
    earlier = with_part(bytes, "xl/drawings/drawing1.xml") do |xml|
      xml.gsub('<a:xfrm rot="5400000"/>', '<a:xfrm rot="5400000"><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm>')
    end
    assert_equal(2, drawing_of.call(earlier).scan('<a:ext cx="0" cy="0"/>').size)
    assert_equal([sizes, [5_400_000, nil]], read.call(earlier))
    assert_equal(drawing_of.call(bytes), drawing_of.call(Xlsxrb.write(Xlsxrb.load(StringIO.new(earlier)))))
  end

  # The effects of a shape and of a font in it are written in the order of CT_EffectList,
  # whichever of them are given.
  def test_shape_and_font_effects_in_every_combination_xsd_validation
    # The keywords a shape holds warn where they are given.
    without_warnings do
      effects = {
        outer_shadow: { blur_rad: 50_800, dist: 38_100, dir: 2_700_000, color: "000000" }, glow: { rad: 101_600, color: "FF0000" },
        inner_shadow: { blur_rad: 63_500, dist: 25_400, dir: 5_400_000, color: "0000FF" },
        reflection: { blur_rad: 6350, st_a: 50_000, end_a: 300, dist: 38_100, dir: 5_400_000, algn: "bl" }, soft_edge: { rad: 63_500 },
        blur: { rad: 50_800, grow: false }
      }
      combinations = (1..effects.size).flat_map { |size| effects.keys.combination(size).to_a }
      definition = lambda do |w|
        w.sheet("Effects") do |s|
          s.row(["x"])
          combinations.each { |keys| s.shape(preset: :rect, **effects.slice(*keys)) }
          s.shape(preset: :rect, text: "x", text_font: effects)
        end
      end
      elements = { blur: "blur", glow: "glow", inner_shadow: "innerShdw", outer_shadow: "outerShdw", reflection: "reflection", soft_edge: "softEdge" }

      validated_parts(definition, "xl/drawings/drawing1.xml").each do |drawing|
        lists = drawing.xpath("//effectLst").map { |list| list.element_children.map(&:name) }
        assert_equal(combinations.map { |keys| elements.values_at(*elements.keys.intersection(keys)) } + [elements.values], lists)
      end
    end
  end

  # The properties of a paragraph of a shape are written in the order of
  # CT_TextParagraphProperties: the tab stops follow the bullet.
  def test_shape_paragraph_with_bullet_and_tab_stops_xsd_validation
    # The keywords a shape holds warn where they are given.
    without_warnings do
      tab_stops = [{ pos: 914_400, align: "l" }, { pos: 1_828_800, align: "r" }]
      spacing = { line: 1200, before: 600, after_pct: 50_000 }
      bullets = [
        { type: "none" }, { type: "char", char: "*", color: "FF0000", size_pts: 1200, font: "Arial" }, { type: "auto", auto_type: "arabicPeriod", start_at: 3 },
        { color: "00FF00", font: "Arial" }
      ]
      definition = lambda do |w|
        w.sheet("Paragraphs") do |s|
          s.row(["x"])
          bullets.each { |bullet| s.shape(preset: :rect, text: "x", text_bullet: bullet, text_tab_stops: tab_stops, text_spacing: spacing, text_def_rpr: { bold: true }) }
          s.shape(preset: :rect, text_paragraphs: bullets.map { |bullet| { text: "p", bullet: bullet, tab_stops: tab_stops, spacing: spacing, def_rpr: { italic: true } } })
        end
      end
      spacings = %w[lnSpc spcBef spcAft]
      children = [%w[buNone], %w[buClr buSzPts buFont buChar], %w[buAutoNum], %w[buClr buFont]].map { |bullet| spacings + bullet + %w[tabLst defRPr] }

      validated_parts(definition, "xl/drawings/drawing1.xml").each do |drawing|
        assert_equal(children * 2, drawing.xpath("//pPr").map { |properties| properties.element_children.map(&:name) })
      end
      loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(&definition))).sheets.first.shapes.map(&:to_h)
      assert_equal(bullets.map { |bullet| [bullet, tab_stops] }, loaded.first(4).map { |shape| shape.values_at(:text_bullet, :text_tab_stops) })
      assert_equal(bullets.map { |bullet| [bullet, tab_stops] }, loaded.last[:text_paragraphs].map { |paragraph| paragraph.values_at(:bullet, :tab_stops) })
    end
  end

  # The line options of a shape and of the fonts in it: every canonical Symbol of each
  # enumeration is written as its OOXML token.
  def test_line_options_of_shapes_with_every_canonical_value_xsd_validation
    # The keywords a shape holds warn where they are given.
    without_warnings do
      enums = Xlsxrb::Elements::Enums
      each = ->(category, &block) { enums.symbols_for(category).each(&block) }
      definition = lambda do |w|
        w.sheet("Lines") do |s|
          s.row(["x"])
          each.call(:line_dash) { |dash| s.shape(preset: :line, line_dash: dash, text: "x", text_font: { line_dash: dash }) }
          each.call(:line_cap) { |cap| s.shape(preset: :line, line_cap: cap, text: "x", text_def_rpr: { line_cap: cap }) }
          each.call(:line_join) { |join| s.shape(preset: :line, line_join: join, text_paragraphs: [{ runs: [{ text: "x", font: { line_join: join } }] }]) }
          each.call(:line_compound) { |compound| s.shape(preset: :line, line_compound: compound) }
          each.call(:line_alignment) { |alignment| s.shape(preset: :line, line_align: alignment) }
          each.call(:line_end_type) { |type| s.shape(preset: :line, head_end: { type: type }, tail_end: { type: type }) }
          each.call(:line_end_size) { |size| s.shape(preset: :line, head_end: { w: size, len: size }, tail_end: { w: size, len: size }) }
        end
      end

      validated_parts(definition, "xl/drawings/drawing1.xml").each do |drawing|
        values = ->(xpath) { drawing.xpath(xpath).map(&:value) }
        dashes = enums.xml_values_for(:line_dash)
        caps = enums.xml_values_for(:line_cap)
        assert_equal(dashes, values.call("//spPr/ln/prstDash/@val"))
        assert_equal(dashes, values.call("//rPr/ln/prstDash/@val"))
        assert_equal(caps, values.call("//spPr/ln/@cap"))
        assert_equal(caps, values.call("//defRPr/ln/@cap"))
        assert_equal(%w[round bevel miter], drawing.xpath("//spPr/ln/*").map(&:name) - %w[prstDash headEnd tailEnd])
        assert_equal(%w[round bevel miter], drawing.xpath("//rPr/ln/*").map(&:name) - %w[prstDash])
        assert_equal(enums.xml_values_for(:line_compound), values.call("//spPr/ln/@cmpd"))
        assert_equal(enums.xml_values_for(:line_alignment), values.call("//spPr/ln/@algn"))
        assert_equal(enums.xml_values_for(:line_end_type), values.call("//headEnd/@type"))
        assert_equal(enums.xml_values_for(:line_end_type), values.call("//tailEnd/@type"))
        sizes = enums.xml_values_for(:line_end_size)
        assert_equal([sizes] * 4, %w[headEnd/@w headEnd/@len tailEnd/@w tailEnd/@len].map { |path| values.call("//#{path}") })
      end
    end
  end

  # line: and fill: of a shape take points, percent, degrees, and canonical Symbols, and are
  # written and held as the keywords they replace are.
  def test_shape_line_and_fill_xsd_validation_and_roundtrip
    elements = Xlsxrb::Elements
    color = { scheme: :accent1, alpha: 50, transforms: [{ type: :luminance_modulation, value: 75 }, { type: :shade, value: 90 }] }
    line = { color: "000000", width: 1.5, dash: :system_dash, cap: :round, compound: :double, alignment: :inset, join: :miter, miter_limit: 800,
             head_end: { type: :triangle, width: :medium, length: :large }, tail_end: { type: :oval } }
    gradient = { stops: [{ position: 0, color: "FF0000" }, { position: 100, color: { scheme: :accent2, alpha: 40 } }], angle: 90, scaled: true, flip: :xy,
                 rotate_with_shape: false, tile_rect: { left: 10, bottom: -5 } }
    new_form = lambda do |w|
      w.sheet("Shapes") do |s|
        s.row(["x"])
        s.shape(fill: { color: color }, line: line)
        s.shape(from_row: 6, to_row: 11, fill: { color: { rgb: "00ff00", alpha: 25, transforms: [{ type: :tint, value: 10 }] } }, line: { color: color, custom_dash: [{ dash: 300, space: 100 }] })
        s.shape(from_row: 12, to_row: 17, fill: { gradient: gradient }, line: { none: true })
        s.shape(from_row: 18, to_row: 23, fill: { gradient: { stops: gradient[:stops], path: :rectangle } }, line: elements::DrawingLine.new(width: 0))
        s.shape(from_row: 24, to_row: 29, fill: { pattern: { preset: :percent5, foreground_color: :red, background_color: { scheme: :background1 } } }, line: {})
        s.shape(from_row: 30, to_row: 35, fill: elements::DrawingFill.new(none: true))
      end
    end
    held_color = { scheme: "accent2", transforms: [{ type: "alpha", val: 40_000 }] }
    held_stops = [{ pos: 0, color: "FF0000" }, { pos: 100_000, color: held_color }]
    transforms = [{ type: "lumMod", val: 75_000 }, { type: "shade", val: 90_000 }]
    held_form = lambda do |w|
      w.sheet("Shapes") do |s|
        s.row(["x"])
        s.shape(fill_color: { scheme: "accent1" }, fill_alpha: 50_000, fill_color_transforms: transforms, line_color: "000000", line_width: 19_050, line_dash: "sysDash",
                line_cap: "rnd", line_compound: "dbl", line_align: "in", line_join: "miter", line_miter_limit: 800_000,
                head_end: { type: "triangle", w: "med", len: "lg" }, tail_end: { type: "oval" })
        s.shape(from_row: 6, to_row: 11, fill_color: "00FF00", fill_alpha: 25_000, fill_color_transforms: [{ type: "tint", val: 10_000 }],
                line_color: { scheme: "accent1" }, line_alpha: 50_000, line_color_transforms: transforms, line_custom_dash: [{ d: 300_000, sp: 100_000 }])
        s.shape(from_row: 12, to_row: 17, gradient_fill: { stops: held_stops, angle: 5_400_000, scaled: true, flip: "xy", rot_with_shape: false, tile_rect: { l: 10_000, b: -5000 } }, no_line: true)
        s.shape(from_row: 18, to_row: 23, gradient_fill: { stops: held_stops, path: "rect" }, line_width: 0)
        s.shape(from_row: 24, to_row: 29, pattern_fill: { preset: "pct5", foreground_color: "FF0000", background_color: { scheme: "bg1" } })
        s.shape(from_row: 30, to_row: 35, no_fill: true)
      end
    end

    assert_equal("", capture_warnings { validated_parts(new_form, "xl/drawings/drawing1.xml") })
    drawings = validated_parts(new_form, "xl/drawings/drawing1.xml")
    assert_equal(without_warnings { validated_parts(held_form, "xl/drawings/drawing1.xml") }.map(&:to_xml), drawings.map(&:to_xml))
    drawings.each do |drawing|
      assert_equal(%w[19050 0], drawing.xpath("//sp/spPr/ln/@w").map(&:value))
      assert_equal(%w[rnd dbl in sysDash 800000], ["@cap", "@cmpd", "@algn", "prstDash/@val", "miter/@lim"].map { |path| drawing.at_xpath("//sp/spPr/ln/#{path}").value })
      assert_equal([%w[triangle med lg], ["oval", nil, nil]], drawing.xpath("//sp/spPr/ln/*[self::headEnd or self::tailEnd]").map { |line_end| %w[type w len].map { |name| line_end[name] } })
      assert_equal(%w[alpha lumMod shade], drawing.xpath("(//sp)[1]/spPr/solidFill/schemeClr/*").map(&:name))
      assert_equal(%w[25000 10000], drawing.xpath("(//sp)[2]/spPr/solidFill/srgbClr[@val='00FF00']/*/@val").map(&:value))
      assert_equal(%w[300000 100000], drawing.xpath("(//sp)[2]/spPr/ln/custDash/ds").flat_map { |stop| [stop["d"], stop["sp"]] })
      assert_equal(["5400000", "1", "xy", "0", "10000", "-5000"], ["lin/@ang", "lin/@scaled", "@flip", "@rotWithShape", "tileRect/@l", "tileRect/@b"].map { |path| drawing.at_xpath("(//sp)[3]/spPr/gradFill/#{path}").value })
      assert_equal(["rect"], drawing.xpath("//sp/spPr/gradFill/path/@path").map(&:value))
      assert_equal(%w[pct5 FF0000 bg1], ["@prst", "fgClr/srgbClr/@val", "bgClr/schemeClr/@val"].map { |path| drawing.at_xpath("//sp/spPr/pattFill/#{path}").value })
      assert_equal(2, drawing.xpath("//sp/spPr/noFill | //sp/spPr/ln/noFill").size)
    end

    built = Xlsxrb.build(&new_form)
    held = without_warnings { Xlsxrb.build(&held_form) }
    assert_equal(held, built)
    lines = [
      elements::DrawingLine.new(**line), elements::DrawingLine.new(color: color, custom_dash: [{ dash: 300, space: 100 }]), elements::DrawingLine.new(none: true),
      elements::DrawingLine.new(width: 0), nil, nil
    ]
    fills = [
      elements::DrawingFill.new(color: color), elements::DrawingFill.new(color: { rgb: "00FF00", alpha: 25, transforms: [{ type: :tint, value: 10 }] }),
      elements::DrawingFill.new(gradient: gradient), elements::DrawingFill.new(gradient: { stops: gradient[:stops], path: :rectangle }),
      elements::DrawingFill.new(pattern: { preset: :percent5, foreground_color: "FF0000", background_color: { scheme: :background1 } }), elements::DrawingFill.new(none: true)
    ]
    assert_equal(lines, built.sheet(0).shapes.map(&:line))
    assert_equal(fills, built.sheet(0).shapes.map(&:fill))
    [Xlsxrb.load(StringIO.new(Xlsxrb.write(built))), Xlsxrb.load(StringIO.new(Xlsxrb.write(&new_form)))].each do |workbook|
      shapes = workbook.sheet(0).shapes
      assert_equal(lines, shapes.map(&:line))
      # The reader does not give the alpha of a gradient stop.
      assert_equal(fills.values_at(0, 1, 4, 5), shapes.values_at(0, 1, 4, 5).map(&:fill))
      assert_equal(held.sheet(0).shapes.values_at(1, 4, 5), shapes.values_at(1, 4, 5))
      assert_equal(shapes, Xlsxrb.load(StringIO.new(Xlsxrb.write(workbook))).sheet(0).shapes)
    end
  end

  # A nested keyword of a shape raises where it is given, in both modes, and is not given
  # together with a keyword it replaces.
  def test_shape_line_and_fill_raise_where_they_are_given
    shape = ->(**options) { ->(w) { w.sheet("S") { |s| s.shape(**options) } } }
    call_line = __LINE__ - 1
    [Xlsxrb.method(:build), Xlsxrb.method(:write)].each do |entry|
      assert_raise(ArgumentError.new("Invalid shape line: { width: }: 12700 (expected a number from 0 to 1584, in points)")) { entry.call(&shape.call(line: { width: 12_700 })) }
      assert_raise(ArgumentError.new("Invalid shape line: { dash: }: \"sysDash\" (expected a canonical Symbol such as :solid, :dot, :dash, :large_dash, :dash_dot, :large_dash_dot, :large_dash_dot_dot, :system_dash, :system_dot, :system_dash_dot, :system_dash_dot_dot); did you mean :system_dash?")) do
        entry.call(&shape.call(line: { dash: "sysDash" }))
      end
      assert_raise(ArgumentError.new("unknown keyword: :line_color for shape line:; use :color")) { entry.call(&shape.call(line: { line_color: "FF0000" })) }
      assert_raise(ArgumentError.new("shape line: takes none: true or other keys, not both")) { entry.call(&shape.call(line: { none: true, color: "FF0000" })) }
      assert_raise(ArgumentError.new("shape fill: takes one of color:, none:, gradient:, and pattern:, not color: and pattern:")) do
        entry.call(&shape.call(fill: { color: "FF0000", pattern: { preset: :wave } }))
      end
      assert_raise(ArgumentError.new("Missing shape fill: { pattern: { preset: } }")) { entry.call(&shape.call(fill: { pattern: { foreground_color: "FF0000" } })) }
      assert_raise(ArgumentError.new("shape fill: { gradient: { stops: [{ color: }] } } takes alpha: and transforms: with scheme: only; with rgb: they are not available for shape yet")) do
        entry.call(&shape.call(fill: { gradient: { stops: [{ position: 0, color: { rgb: "FF0000", alpha: 50 } }, { position: 100, color: "0000FF" }] } }))
      end
      without_warnings do
        assert_raise(ArgumentError.new("shape takes :line or :line_width, not both")) { entry.call(&shape.call(line: { color: "FF0000" }, line_width: 12_700)) }
        assert_raise(ArgumentError.new("shape takes :fill or :no_fill, not both")) { entry.call(&shape.call(fill: { color: "FF0000" }, no_fill: true)) }
      end
      # The keywords a shape holds warn where they are given, and hold what the nested keywords hold.
      flat = nil
      warnings = capture_warnings { flat = entry.call(&shape.call(fill_color: :red, line_width: 19_050)) }
      assert_equal(
        ["keyword :fill_color for shape is deprecated; use fill: { color: }.", "keyword :line_width for shape is deprecated; use line: { width: } in points."],
        warnings.lines.map { |text| text[/DEPRECATION\] (.*) It will be rejected in version 0\.4\.0\.$/, 1] }
      )
      assert_true(warnings.lines.all? { |text| text.start_with?("#{__FILE__}:#{call_line}: warning: ") }) unless defined?(RBS::Test)
      nested = entry.call(&shape.call(fill: { color: :red }, line: { width: 1.5 }))
      entry == Xlsxrb.method(:build) ? assert_equal(nested, flat) : assert_equal(nested.bytesize, flat.bytesize)
    end
  end

  # effects: of a shape takes points, percent, and degrees, and is written and held as the
  # six keywords it replaces are.
  def test_shape_effects_xsd_validation_and_roundtrip
    scheme = { scheme: :accent1, alpha: 40, transforms: [{ type: :tint, value: 10 }] }
    nested = [
      { effects: { outer_shadow: { blur_radius: 4, distance: 3, direction: 45, alignment: :top_left, rotate_with_shape: false, color: { rgb: "000000", alpha: 40 } } } },
      { effects: { inner_shadow: { blur_radius: 5, distance: 2, direction: -90, color: scheme }, glow: { radius: 8, color: :red }, soft_edge: { radius: 2.5 } } },
      { effects: { reflection: { blur_radius: 0.5, start_alpha: 50, end_alpha: 0, distance: 3, direction: 90, fade_direction: 90, scale_x: 100, scale_y: -100,
                                 skew_x: 10, skew_y: -10, alignment: :bottom_left, rotate_with_shape: false },
                   blur: { radius: 4, grow: false } } },
      { effects: { reflection: {}, blur: {}, glow: { color: { scheme: :accent2 } } } }, { effects: {} }, { effects: nil }
    ]
    held = [
      { outer_shadow: { blur_rad: 50_800, dist: 38_100, dir: 2_700_000, algn: "tl", rot_with_shape: false, color: "000000", alpha: 40_000 } },
      { inner_shadow: { blur_rad: 63_500, dist: 25_400, dir: 16_200_000, color: { scheme: "accent1", transforms: [{ type: "tint", val: 10_000 }] }, alpha: 40_000 },
        glow: { rad: 101_600, color: "FF0000" }, soft_edge: { rad: 31_750 } },
      { reflection: { blur_rad: 6350, st_a: 50_000, end_a: 0, dist: 38_100, dir: 5_400_000, fade_dir: 5_400_000, sx: 100_000, sy: -100_000,
                      kx: 600_000, ky: -600_000, algn: "bl", rot_with_shape: false },
        blur: { rad: 50_800, grow: false } },
      { reflection: {}, blur: {}, glow: { color: { scheme: "accent2" } } }, {}, {}
    ]
    assert_shapes_written_alike(nested, held).each do |drawing|
      lists = drawing.xpath("//effectLst").map { |list| list.element_children.map(&:name) }
      assert_equal([%w[outerShdw], %w[glow innerShdw softEdge], %w[blur reflection], %w[blur glow reflection]], lists)
      assert_equal(%w[50800 38100 2700000 tl 0], %w[blurRad dist dir algn rotWithShape].map { |name| drawing.at_xpath("//outerShdw")[name] })
      assert_equal(%w[40000], drawing.xpath("//outerShdw/srgbClr/alpha").map { |alpha| alpha["val"] })
    end
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write { |w| w.sheet("S") { |s| nested.each { |options| s.shape(**options) } } })).sheet(0).shapes
    assert_equal(held[0], loaded[0].to_h.slice(:outer_shadow))
    assert_equal(held[2], loaded[2].to_h.slice(:reflection, :blur))
  end

  def test_shape_effects_raise_where_they_are_given
    assert_shape_raises(
      "Missing shape effects: { glow: { color: } }" => { effects: { glow: { radius: 1 } } },
      "Missing shape effects: { soft_edge: { radius: } }" => { effects: { soft_edge: {} } },
      "unknown keyword: :blur_rad for shape effects: { outer_shadow: }; use :blur_radius" => { effects: { outer_shadow: { blur_rad: 50_800, color: "000000" } } },
      "Invalid shape effects: { blur: { radius: } }: 50800 (expected a number from 0 to 1584, in points)" => { effects: { blur: { radius: 50_800 } } },
      "Invalid shape effects: { reflection: { skew_x: } }: 90 (expected a number from -89.9999 to 89.9999, in degrees)" => { effects: { reflection: { skew_x: 90 } } },
      "Invalid shape effects: { blur: { grow: } }: 1 (expected true or false)" => { effects: { blur: { grow: 1 } } },
      "Invalid shape effects: [] (expected a Hash)" => { effects: [] },
      "shape effects: { glow: { color: } } takes transforms: with scheme: only; with rgb: they are not available for shape yet" =>
        { effects: { glow: { color: { rgb: "FF0000", transforms: [{ type: :gray }] } } } },
      "shape takes :effects or :glow, not both" => { effects: { blur: {} }, glow: { rad: 1, color: "FF0000" } }
    )
    return if defined?(RBS::Test) # The line a warning names is the wrapper's under RBS runtime checks.

    warnings = capture_warnings { Xlsxrb.build { |w| w.sheet("S") { |s| s.shape(soft_edge: { rad: 12_700 }, blur: nil) } } }
    assert_equal(
      ["#{__FILE__}:#{__LINE__ - 2}: warning: [Xlsxrb DEPRECATION] keyword :soft_edge for shape is deprecated; use effects: { soft_edge: }. It will be rejected in version 0.4.0.\n",
       "#{__FILE__}:#{__LINE__ - 3}: warning: [Xlsxrb DEPRECATION] keyword :blur for shape is deprecated; use effects: { blur: }. It will be rejected in version 0.4.0.\n"],
      warnings.lines
    )
  end

  # font: and end_paragraph_font: of a shape take points and percent, and are written and
  # held as text_font: and text_end_para_rpr: are. A flag that is false is written as 0.
  def test_shape_font_xsd_validation_and_roundtrip
    font = {
      bold: true, italic: true, size: 10.5, underline: :wavy_double, strike: :single_strike, baseline: 30, spacing: -1.5, kerning: 12, capitals: :small, language: "en-US",
      alternative_language: "ja-JP", no_proof: true, normalize_height: true, kumimoji: true, dirty: true, smart_tag_clean: true, error: true, bookmark: "b",
      color: { scheme: :accent1, alpha: 50, transforms: [{ type: :tint, value: 10 }] }, highlight: :yellow, name: "Arial", east_asian_font: "Meiryo",
      complex_script_font: "Tahoma", symbol_font: "Symbol", underline_line_follows_text: true, underline_fill_follows_text: true,
      line: { color: "FF0000", width: 0.75, dash: :system_dash, cap: :round, join: :miter, miter_limit: 800 },
      effects: { glow: { radius: 2, color: { rgb: "00FF00", alpha: 60 } }, soft_edge: { radius: 1 } }
    }
    held_font = {
      bold: true, italic: true, size: 1050, underline: "wavyDbl", strike: "sngStrike", baseline: 30_000, spacing: -150, kern: 1200, cap: "small", lang: "en-US",
      alt_lang: "ja-JP", no_proof: true, normalize_h: true, kumimoji: true, dirty: true, smt_clean: true, err: true, bmk: "b",
      color: { scheme: "accent1", transforms: [{ type: "alpha", val: 50_000 }, { type: "tint", val: 10_000 }] }, highlight: "FFFF00", name: "Arial", ea_font: "Meiryo",
      cs_font: "Tahoma", sym_font: "Symbol", u_ln_tx: true, u_fill_tx: true,
      line_color: "FF0000", line_width: 9525, line_dash: "sysDash", line_cap: "rnd", line_join: "miter", line_miter_limit: 800_000,
      glow: { rad: 25_400, color: "00FF00", alpha: 60_000 }, soft_edge: { rad: 12_700 }
    }
    nested = [
      { text: "x", font: font, end_paragraph_font: { size: 12, language: "en-US", color: :red } },
      { text: "x", font: { underline_line_follows_text: false, underline_fill_follows_text: false, size: 409, spacing: 0, kerning: 0, line: {}, effects: {} } },
      { text: "x", font: {}, end_paragraph_font: {} }, { text: "x", font: nil, end_paragraph_font: nil },
      # A shape that takes a font and no text holds an empty text, for the font is written with a text only.
      { font: { bold: true } }, { end_paragraph_font: { italic: true } }
    ]
    held = [
      { text: "x", text_font: held_font, text_end_para_rpr: { size: 1200, lang: "en-US", color: "FF0000" } },
      { text: "x", text_font: { size: 40_900, spacing: 0, kern: 0 } },
      { text: "x", text_font: {}, text_end_para_rpr: {} }, { text: "x" },
      { text: "", text_font: { bold: true } }, { text: "", text_end_para_rpr: { italic: true } }
    ]
    assert_shapes_written_alike(nested, held).each do |drawing|
      properties = drawing.xpath("//rPr")
      assert_equal(%w[1 1 1050 wavyDbl sngStrike 30000 -150 1200 small 1 1 1], %w[b i sz u strike baseline spc kern cap dirty smtClean err].map { |name| properties[0][name] })
      assert_equal(%w[ln solidFill effectLst highlight uLnTx uFillTx latin ea cs sym], properties[0].element_children.map(&:name))
      assert_equal(["", ""], drawing.xpath("//sp")[4..].map { |shape| shape.at_xpath(".//t").text })
    end

    # false is written for a flag of a nested keyword, and is not written for the keywords of the 0.3 series.
    flags = { bold: false, italic: false, no_proof: false, normalize_height: false, kumimoji: false, dirty: false, smart_tag_clean: false, error: false }
    old_flags = { bold: false, italic: false, no_proof: false, normalize_h: false, kumimoji: false, dirty: false, smt_clean: false, err: false }
    definition = lambda do |w|
      w.sheet("Flags") do |s|
        s.row(["x"])
        s.shape(text: "x", font: flags, end_paragraph_font: flags)
        without_warnings { s.shape(text: "x", text_font: old_flags, text_end_para_rpr: old_flags) }
      end
    end
    validated_parts(definition, "xl/drawings/drawing1.xml").each do |drawing|
      written = (drawing.xpath("//rPr") + drawing.xpath("//endParaRPr")).map { |node| node.attributes.transform_values(&:value) }
      zeros = %w[b i noProof normalizeH kumimoji dirty smtClean err].to_h { |name| [name, "0"] }
      assert_equal([zeros, {}, zeros, {}], written)
    end
  end

  def test_shape_font_raises_where_it_is_given
    assert_shape_raises(
      "Invalid shape font: { size: }: 1400 (expected a number from 1 to 409, in points)" => { text: "x", font: { size: 1400 } },
      "Invalid shape font: { bold: }: 1 (expected true or false)" => { text: "x", font: { bold: 1 } },
      "Invalid shape font: { name: }: :arial (expected a String)" => { text: "x", font: { name: :arial } },
      "unknown keyword: :kern for shape font:; use :kerning" => { text: "x", font: { kern: 1200 } },
      "shape font: { color: } takes alpha: and transforms: with scheme: only; with rgb: they are not available for shape yet" =>
        { text: "x", font: { color: { rgb: "FF0000", alpha: 50 } } },
      "shape font: { line: { compound: } } is not available for the font of a shape yet; its line takes color:, width:, dash:, cap:, join:, and miter_limit:" =>
        { text: "x", font: { line: { compound: :double } } },
      "Missing shape end_paragraph_font: { effects: { soft_edge: { radius: } } }" => { text: "x", end_paragraph_font: { effects: { soft_edge: {} } } },
      "Invalid shape font: \"Arial\" (expected a Hash)" => { text: "x", font: "Arial" },
      "shape takes :font or :text_font, not both" => { text: "x", font: { bold: true }, text_font: { italic: true } },
      "shape takes :end_paragraph_font or :text_end_para_rpr, not both" => { end_paragraph_font: {}, text_end_para_rpr: {} }
    )
    return if defined?(RBS::Test) # The line a warning names is the wrapper's under RBS runtime checks.

    warnings = capture_warnings { Xlsxrb.build { |w| w.sheet("S") { |s| s.shape(text: "x", text_font: { bold: true }, text_end_para_rpr: { size: 1200 }) } } }
    assert_equal(
      ["#{__FILE__}:#{__LINE__ - 2}: warning: [Xlsxrb DEPRECATION] keyword :text_font for shape is deprecated; use font:. It will be rejected in version 0.4.0.\n",
       "#{__FILE__}:#{__LINE__ - 3}: warning: [Xlsxrb DEPRECATION] keyword :text_end_para_rpr for shape is deprecated; use end_paragraph_font:. It will be rejected in version 0.4.0.\n"],
      warnings.lines
    )
  end

  # paragraph: of a shape takes points and percent, and is written and held as the text
  # keywords of the paragraph are.
  def test_shape_paragraph_xsd_validation_and_roundtrip
    paragraph = {
      alignment: :justify_low, font_alignment: :baseline, default_tab_size: 72, margin_left: 27, margin_right: 9, indent: -27, rtl: true, east_asian_line_break: true,
      latin_line_break: true, hanging_punctuation: true, level: 2, spacing: { line_percent: 150, before: 6, after: 0 },
      tab_stops: [{ position: 72, alignment: :decimal }, { position: 144 }],
      bullet: { type: :character, character: "*", color: { scheme: :accent2 }, size: 12, font_name: "Arial" }, default_font: { bold: true, size: 12, color: :red }
    }
    held_paragraph = {
      text_align: "justLow", text_font_align: "base", text_def_tab_sz: 914_400, text_indent: { left: 342_900, right: 114_300, indent: -342_900 }, text_rtl: true,
      text_ea_ln_brk: true, text_latin_ln_brk: true, text_hanging_punct: true, text_level: 2, text_spacing: { line_pct: 150_000, before: 600, after: 0 },
      text_tab_stops: [{ pos: 914_400, align: "dec" }, { pos: 1_828_800 }],
      text_bullet: { type: "char", char: "*", color: { scheme: "accent2" }, size_pts: 1200, font: "Arial" }, text_def_rpr: { bold: true, size: 1200, color: "FF0000" }
    }
    nested = [
      { text: "x", paragraph: paragraph },
      { text: "x", paragraph: { bullet: { type: :auto_number, auto_type: :roman_uppercase_period, start_at: 3 }, spacing: { line: 14, before_percent: 50, after_percent: 0 } } },
      { text: "x", paragraph: { bullet: { type: :none }, tab_stops: [], spacing: {}, default_font: {} } }, { text: "x", paragraph: {} }, { text: "x", paragraph: nil },
      # A shape that takes a paragraph and no text holds an empty text.
      { paragraph: { alignment: :right } }
    ]
    held = [
      { text: "x", **held_paragraph },
      { text: "x", text_bullet: { type: "auto", auto_type: "romanUcPeriod", start_at: 3 }, text_spacing: { line: 1400, before_pct: 50_000, after_pct: 0 } },
      { text: "x", text_bullet: { type: "none" }, text_tab_stops: [], text_spacing: {}, text_def_rpr: {} }, { text: "x" }, { text: "x" },
      { text: "", text_align: "r" }
    ]
    assert_shapes_written_alike(nested, held).each do |drawing|
      properties = drawing.xpath("//pPr")
      assert_equal(%w[justLow base 914400 1 1 1 1 2 342900 114300 -342900], %w[algn fontAlgn defTabSz rtl eaLnBrk latinLnBrk hangingPunct lvl marL marR indent].map { |name| properties[0][name] })
      assert_equal(%w[lnSpc spcBef spcAft buClr buSzPts buFont buChar tabLst defRPr], properties[0].element_children.map(&:name))
      assert_equal(%w[lnSpc spcBef spcAft buAutoNum], properties[1].element_children.map(&:name))
      assert_equal(%w[romanUcPeriod 3], %w[type startAt].map { |name| drawing.at_xpath("//buAutoNum")[name] })
    end
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write { |w| w.sheet("S") { |s| s.shape(**nested[0]) } })).sheet(0).shapes.first.to_h
    assert_equal(held_paragraph.except(:text_def_rpr), loaded.slice(*held_paragraph.keys).except(:text_def_rpr))

    # false is written for a flag of the nested keyword, and is not written for the keywords of the 0.3 series.
    definition = lambda do |w|
      w.sheet("Flags") do |s|
        s.row(["x"])
        s.shape(text: "x", paragraph: { rtl: false, east_asian_line_break: false, latin_line_break: false, hanging_punctuation: false })
        without_warnings { s.shape(text: "x", text_rtl: false, text_ea_ln_brk: false, text_latin_ln_brk: false, text_hanging_punct: false) }
      end
    end
    validated_parts(definition, "xl/drawings/drawing1.xml").each do |drawing|
      assert_equal([{ "rtl" => "0", "eaLnBrk" => "0", "latinLnBrk" => "0", "hangingPunct" => "0" }], drawing.xpath("//pPr").map { |node| node.attributes.transform_values(&:value) })
    end

    # The size of a bullet in percent is written as the Integer that Excel writes, which the
    # schema of the fixture does not take, so the file is not validated.
    bytes = Xlsxrb.write { |w| w.sheet("S") { |s| s.shape(text: "x", paragraph: { bullet: { type: :none, size_percent: 150 } }) } }
    assert_include(Xlsxrb::Ooxml::ZipReader.new(StringIO.new(bytes)).read_all.fetch("xl/drawings/drawing1.xml"), '<a:buSzPct val="150000"/><a:buNone/>')
  end

  def test_shape_paragraph_raises_where_it_is_given
    assert_shape_raises(
      "Invalid shape paragraph: { margin_left: }: 342900 (expected a number from 0 to 4032, in points)" => { text: "x", paragraph: { margin_left: 342_900 } },
      "Invalid shape paragraph: { level: }: 9 (expected an Integer from 0 to 8)" => { text: "x", paragraph: { level: 9 } },
      "unknown keyword: :align for shape paragraph:; use :alignment" => { text: "x", paragraph: { align: :left } },
      "shape paragraph: { spacing: } takes before: or before_percent:, not both" => { text: "x", paragraph: { spacing: { before: 6, before_percent: 50 } } },
      "Missing shape paragraph: { bullet: { type: } }" => { text: "x", paragraph: { bullet: { character: "*" } } },
      "shape paragraph: { bullet: } takes character: with type: :character, and only with it" => { text: "x", paragraph: { bullet: { type: :character } } },
      "shape paragraph: { bullet: } takes auto_type: with type: :auto_number, and only with it" => { text: "x", paragraph: { bullet: { type: :auto_number } } },
      "shape paragraph: { bullet: } takes size: or size_percent:, not both" => { text: "x", paragraph: { bullet: { type: :none, size: 12, size_percent: 100 } } },
      "Missing shape paragraph: { tab_stops: [{ position: }] }" => { text: "x", paragraph: { tab_stops: [{ alignment: :left }] } },
      "Invalid shape paragraph: { default_font: { size: } }: 1200 (expected a number from 1 to 409, in points)" => { text: "x", paragraph: { default_font: { size: 1200 } } },
      "shape takes :paragraph or :text_align, not both" => { text: "x", paragraph: { level: 1 }, text_align: "l" }
    )
    return if defined?(RBS::Test) # The line a warning names is the wrapper's under RBS runtime checks.

    warnings = capture_warnings { Xlsxrb.build { |w| w.sheet("S") { |s| s.shape(text: "x", text_align: "ctr", text_indent: { left: 342_900 }) } } }
    assert_equal(
      ["#{__FILE__}:#{__LINE__ - 2}: warning: [Xlsxrb DEPRECATION] keyword :text_align for shape is deprecated; use paragraph: { alignment: }. It will be rejected in version 0.4.0.\n",
       "#{__FILE__}:#{__LINE__ - 3}: warning: [Xlsxrb DEPRECATION] keyword :text_indent for shape is deprecated; use paragraph: { margin_left:, margin_right:, indent: } in points. " \
       "It will be rejected in version 0.4.0.\n"],
      warnings.lines
    )
  end

  # text_body: of a shape takes points, percent, and degrees, and is written and held as the
  # text keywords of the body are.
  def test_shape_text_body_xsd_validation_and_roundtrip
    body = {
      rotation: -90, wrap: :none, anchor: :center, anchor_center: true, vertical_overflow: :ellipsis, horizontal_overflow: :clip, spacing_first_last_paragraph: true,
      column_count: 2, column_spacing: 18, rtl_columns: true, from_word_art: true, upright: true, compatible_line_spacing: true, force_anti_alias: true,
      vertical: :east_asian_vertical, insets: { left: 7.2, top: 3.6, right: 7.2, bottom: 0 }, warp: { preset: :text_arch_up },
      autofit: { type: :normal, font_scale: 90, line_spacing_reduction: 10 }
    }
    held_body = {
      text_rot: -5_400_000, text_wrap: "none", text_anchor: "ctr", text_anchor_ctr: true, text_vert_overflow: "ellipsis", text_horz_overflow: "clip",
      text_spc_first_last_para: true, text_num_col: 2, text_spc_col: 228_600, text_rtl_col: true, text_from_word_art: true, text_upright: true,
      text_compat_ln_spc: true, text_force_aa: true, text_vertical: "eaVert", text_insets: { left: 91_440, top: 45_720, right: 91_440, bottom: 0 },
      text_warp: { preset: "textArchUp" }, autofit: { type: "normal", font_scale: 90_000, ln_spc_reduction: 10_000 }
    }
    nested = [
      { text: "x", text_body: body }, { text: "x", text_body: { autofit: :shape, insets: {} } }, { text: "x", text_body: { autofit: { type: :none }, vertical: :vertical270 } },
      { text: "x", text_body: { autofit: :normal } }, { text: "x", text_body: {} }, { text: "x", text_body: nil },
      # A shape that takes a text body and no text holds an empty text.
      { text_body: { anchor: :bottom } }
    ]
    held = [
      { text: "x", **held_body }, { text: "x", autofit: "shape", text_insets: {} }, { text: "x", autofit: "none", text_vertical: "vert270" },
      { text: "x", autofit: "normal" }, { text: "x" }, { text: "x" }, { text: "", text_anchor: "b" }
    ]
    assert_shapes_written_alike(nested, held).each do |drawing|
      bodies = drawing.xpath("//bodyPr")
      names = %w[rot wrap anchor anchorCtr vertOverflow horzOverflow spcFirstLastPara numCol spcCol rtlCol fromWordArt upright compatLnSpc forceAA vert lIns tIns rIns bIns]
      assert_equal(%w[-5400000 none ctr 1 ellipsis clip 1 2 228600 1 1 1 1 1 eaVert 91440 45720 91440 0], names.map { |name| bodies[0][name] })
      assert_equal([%w[prstTxWarp normAutofit], %w[spAutoFit], %w[noAutofit], %w[normAutofit], [], [], []], bodies.map { |node| node.element_children.map(&:name) })
      assert_equal(%w[90000 10000], %w[fontScale lnSpcReduction].map { |name| drawing.at_xpath("//normAutofit")[name] })
    end
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write { |w| w.sheet("S") { |s| s.shape(**nested[0]) } })).sheet(0).shapes.first.to_h
    assert_equal(held_body, loaded.slice(*held_body.keys))

    # false is written for a flag of the nested keyword, and is not written for the keywords of the 0.3 series.
    flags = { anchor_center: false, spacing_first_last_paragraph: false, rtl_columns: false, from_word_art: false, upright: false, compatible_line_spacing: false, force_anti_alias: false }
    old_flags = { text_anchor_ctr: false, text_spc_first_last_para: false, text_rtl_col: false, text_from_word_art: false, text_upright: false, text_compat_ln_spc: false, text_force_aa: false }
    definition = lambda do |w|
      w.sheet("Flags") do |s|
        s.row(["x"])
        s.shape(text: "x", text_body: flags)
        without_warnings { s.shape(text: "x", **old_flags) }
      end
    end
    validated_parts(definition, "xl/drawings/drawing1.xml").each do |drawing|
      zeros = %w[spcFirstLastPara anchorCtr rtlCol fromWordArt upright compatLnSpc forceAA].to_h { |name| [name, "0"] }
      assert_equal([zeros, {}], drawing.xpath("//bodyPr").map { |node| node.attributes.transform_values(&:value) })
    end
  end

  def test_shape_text_body_raises_where_it_is_given
    assert_shape_raises(
      "Invalid shape text_body: { column_count: }: 0 (expected an Integer from 1 to 16)" => { text: "x", text_body: { column_count: 0 } },
      "Invalid shape text_body: { rotation: }: 5400000 (expected a number from -35791.394 to 35791.394, in degrees)" => { text: "x", text_body: { rotation: 5_400_000 } },
      "Invalid shape text_body: { autofit: }: \"shape\" (expected a canonical Symbol such as :none, :normal, :shape); did you mean :shape?" =>
        { text: "x", text_body: { autofit: "shape" } },
      "shape text_body: { autofit: } takes font_scale: and line_spacing_reduction: with type: :normal only" => { text: "x", text_body: { autofit: { type: :shape, font_scale: 90 } } },
      "Missing shape text_body: { warp: { preset: } }" => { text: "x", text_body: { warp: {} } },
      "unknown keyword: :text_wrap for shape text_body:; use :wrap" => { text: "x", text_body: { text_wrap: :none } },
      "Invalid shape text_body: { upright: }: 1 (expected true or false)" => { text: "x", text_body: { upright: 1 } },
      "shape takes :text_body or :autofit, not both" => { text: "x", text_body: { wrap: :none }, autofit: "shape" }
    )
    return if defined?(RBS::Test) # The line a warning names is the wrapper's under RBS runtime checks.

    warnings = capture_warnings { Xlsxrb.build { |w| w.sheet("S") { |s| s.shape(text: "x", text_wrap: "none", autofit: "shape") } } }
    assert_equal(
      ["#{__FILE__}:#{__LINE__ - 2}: warning: [Xlsxrb DEPRECATION] keyword :text_wrap for shape is deprecated; use text_body: { wrap: }. It will be rejected in version 0.4.0.\n",
       "#{__FILE__}:#{__LINE__ - 3}: warning: [Xlsxrb DEPRECATION] keyword :autofit for shape is deprecated; use text_body: { autofit: }. It will be rejected in version 0.4.0.\n"],
      warnings.lines
    )
  end

  # paragraphs: of a shape takes a text or runs, the fonts, and paragraph: for each paragraph,
  # and is written and held as text_paragraphs: is.
  def test_shape_paragraphs_xsd_validation_and_roundtrip
    paragraphs = [
      { text: "Title", font: { bold: true, size: 14 }, paragraph: { alignment: :center, spacing: { after: 6 }, default_font: { italic: true } }, end_paragraph_font: { size: 14 } },
      { runs: [{ text: "plain " }, { text: "red", font: { color: :red, underline: :single } }],
        paragraph: { bullet: { type: :character, character: "*" }, margin_left: 18, indent: -18, level: 1, tab_stops: [{ position: 72 }] } },
      { text: "" }, {}
    ]
    held_paragraphs = [
      { text: "Title", font: { bold: true, size: 1400 }, align: "ctr", spacing: { after: 600 }, def_rpr: { italic: true }, end_para_rpr: { size: 1400 } },
      { runs: [{ text: "plain " }, { text: "red", font: { color: "FF0000", underline: "sng" } }],
        bullet: { type: "char", char: "*" }, indent: { left: 228_600, indent: -228_600 }, level: 1, tab_stops: [{ pos: 914_400 }] },
      { text: "" }, {}
    ]
    nested = [{ paragraphs: paragraphs }, { paragraphs: [{ text: "one" }], text_body: { anchor: :center } }, { paragraphs: nil, text: "x" }]
    held = [{ text_paragraphs: held_paragraphs }, { text_paragraphs: [{ text: "one" }], text_anchor: "ctr" }, { text: "x" }]
    assert_shapes_written_alike(nested, held).each do |drawing|
      first = drawing.xpath("//sp")[0].xpath(".//p")
      assert_equal([%w[pPr r endParaRPr], %w[pPr r r], %w[r], %w[r]], first.map { |node| node.element_children.map(&:name) })
      assert_equal(["Title", "plain ", "red", "", ""], first.xpath(".//t").map(&:text))
      assert_equal(%w[1 228600 -228600], %w[lvl marL indent].map { |name| first[1].at_xpath("pPr")[name] })
    end
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write { |w| w.sheet("S") { |s| s.shape(**nested[0]) } })).sheet(0).shapes.first.to_h
    assert_equal(["Title", "plain red", "", ""], loaded[:text_paragraphs].map { |entry| entry[:text] })
  end

  def test_shape_paragraphs_raise_where_they_are_given
    assert_shape_raises(
      "shape paragraphs: takes one paragraph or more" => { paragraphs: [] },
      "shape paragraphs: takes runs:, or text: and font:, in a paragraph, not both" => { paragraphs: [{ text: "a", runs: [{ text: "b" }] }] },
      "Missing shape paragraphs: [{ runs: [{ text: }] }]" => { paragraphs: [{ runs: [{ font: { bold: true } }] }] },
      "Invalid shape paragraphs: \"a\" (expected an Array of Hashes)" => { paragraphs: "a" },
      "unknown keyword: :align for shape paragraphs:" => { paragraphs: [{ text: "a", align: "ctr" }] },
      "Invalid shape paragraphs: [{ paragraph: { level: } }]: 9 (expected an Integer from 0 to 8)" => { paragraphs: [{ paragraph: { level: 9 } }] },
      "shape takes :paragraphs or :text, not both" => { text: "x", paragraphs: [{ text: "a" }] },
      "shape takes :paragraphs or :font, not both" => { paragraphs: [{ text: "a" }], font: { bold: true } },
      "shape takes :paragraphs or :paragraph, not both" => { paragraphs: [{ text: "a" }], paragraph: { level: 1 } },
      "shape takes :paragraphs or :end_paragraph_font, not both" => { paragraphs: [{ text: "a" }], end_paragraph_font: {} },
      "shape takes :paragraphs or :text_paragraphs, not both" => { paragraphs: [{ text: "a" }], text_paragraphs: [{ text: "b" }] },
      "shape takes :text_paragraphs or :font, not both" => { text_paragraphs: [{ text: "a" }], font: { bold: true } }
    )
    return if defined?(RBS::Test) # The line a warning names is the wrapper's under RBS runtime checks.

    warnings = capture_warnings { Xlsxrb.build { |w| w.sheet("S") { |s| s.shape(text_paragraphs: [{ text: "a", align: "ctr" }]) } } }
    assert_equal(
      ["#{__FILE__}:#{__LINE__ - 2}: warning: [Xlsxrb DEPRECATION] keyword :text_paragraphs for shape is deprecated; use paragraphs:. It will be rejected in version 0.4.0.\n"],
      warnings.lines
    )
  end

  # text_link:, locks_text:, no_group:, no_rotation:, and formula: of an adjust value are
  # written and held as the shortened keywords they replace are, and a flag that is false is written.
  def test_shape_renamed_keywords_xsd_validation_and_roundtrip
    nested = [
      { preset: :round_rect, text_link: "$A$1", locks_text: true, no_group: true, no_rotation: true, adjust_values: [{ name: "adj", formula: "val 25000" }] },
      { text_link: nil, locks_text: nil, no_group: nil, no_rotation: nil, adjust_values: [] }
    ]
    held = [
      { preset: :round_rect, textlink: "$A$1", f_locks_text: true, no_grp: true, no_rot: true, adjust_values: [{ name: "adj", fmla: "val 25000" }] }, { adjust_values: [] }
    ]
    assert_shapes_written_alike(nested, held).each do |drawing|
      shape = drawing.at_xpath("//sp")
      assert_equal(["$A$1", "1"], [shape["textlink"], shape["fLocksText"]])
      assert_equal({ "noGrp" => "1", "noRot" => "1" }, shape.at_xpath(".//spLocks").attributes.transform_values(&:value))
      assert_equal({ "name" => "adj", "fmla" => "val 25000" }, shape.at_xpath(".//gd").attributes.transform_values(&:value))
    end
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write { |w| w.sheet("S") { |s| s.shape(**nested[0]) } })).sheet(0).shapes.first.to_h
    assert_equal(held[0].except(:preset), loaded.slice(*held[0].keys).except(:preset))

    definition = lambda do |w|
      w.sheet("Flags") do |s|
        s.row(["x"])
        s.shape(locks_text: false, no_group: false, no_rotation: false)
        without_warnings { s.shape(f_locks_text: false, no_grp: false, no_rot: false) }
      end
    end
    validated_parts(definition, "xl/drawings/drawing1.xml").each do |drawing|
      assert_equal(%w[0 0], drawing.xpath("//sp").map { |shape| shape["fLocksText"] })
      assert_equal([{ "noGrp" => "0", "noRot" => "0" }] * 2, drawing.xpath("//spLocks").map { |node| node.attributes.transform_values(&:value) })
    end
    # The old keywords write 0 for the Integer 0, the value a shape holds for a false given in a nested keyword.
    zeros = { text: "x", f_locks_text: 0, no_rot: 0, text_rtl: 0, text_upright: 0, text_font: { bold: 0 } }
    validated_parts(->(w) { w.sheet("Zeros") { |s| without_warnings { s.shape(**zeros) } } }, "xl/drawings/drawing1.xml").each do |drawing|
      flags = { "sp" => "fLocksText", "spLocks" => "noRot", "pPr" => "rtl", "bodyPr" => "upright", "rPr" => "b" }
      assert_equal(["0"] * 5, flags.map { |element, attribute| drawing.at_xpath("//#{element}")[attribute] })
    end
  end

  # The readers of a shape give the same value objects for a built and for a loaded shape,
  # and the nested keywords take them back.
  def test_the_nested_parts_of_a_built_and_a_loaded_shape_are_read_alike
    font = {
      bold: true, italic: true, size: 10.5, underline: :single, strike: :single_strike, baseline: 30, spacing: 1.5, kerning: 12, capitals: :small,
      language: "en-US", alternative_language: "ja-JP", no_proof: true, color: { scheme: :accent1 }, highlight: :yellow, name: "Arial", east_asian_font: "Meiryo",
      complex_script_font: "Tahoma", symbol_font: "Wingdings", line: { color: :red, width: 1, join: :miter, miter_limit: 800 }, effects: { glow: { radius: 1, color: :red } }
    }
    paragraph = {
      alignment: :center, font_alignment: :baseline, default_tab_size: 36, margin_left: 18, margin_right: 9, indent: -18, spacing: { line_percent: 150, before: 6, after: 3 },
      rtl: false, east_asian_line_break: false, latin_line_break: true, hanging_punctuation: true, tab_stops: [{ position: 72, alignment: :right }],
      bullet: { type: :auto_number, auto_type: :arabic_period, start_at: 3, color: :red, size_percent: 80, font_name: "Arial" }, level: 2, default_font: { size: 8 }
    }
    body = {
      rotation: 45, wrap: :none, anchor: :center, anchor_center: false, column_count: 2, column_spacing: 3, vertical: :vertical270, insets: { left: 7.2, bottom: 0 },
      warp: { preset: :text_arch_up }, autofit: { type: :normal, font_scale: 90 }
    }
    effects = {
      outer_shadow: { blur_radius: 4, distance: 3, direction: 45, alignment: :top_left, rotate_with_shape: false, color: { rgb: "000000", alpha: 40 } },
      inner_shadow: { distance: 1, color: { rgb: "000000" } }, glow: { radius: 5, color: { scheme: :accent1 } }, soft_edge: { radius: 2 }, reflection: {}, blur: { radius: 3, grow: false }
    }
    shapes = [
      { text: "x", effects: effects, font: font, paragraph: paragraph, end_paragraph_font: { italic: true }, text_body: body, text_link: "$A$1", no_group: true, no_rotation: true },
      { paragraphs: [{ text: "a", font: { bold: true }, paragraph: paragraph }, { runs: [{ text: "b " }, { text: "c", font: { size: 9 } }], end_paragraph_font: { size: 7 } }] },
      { text: "x", text_body: { autofit: :shape } }, { text: "x" }, { preset: :rect }, { paragraphs: [{ text: "only", font: { bold: true } }] }
    ]
    built = Xlsxrb.build { |w| w.sheet("S") { |s| shapes.each { |options| s.shape(**options) } } }
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(built)))
    names = %i[line fill effects font end_paragraph_font paragraph text_body paragraphs text_link locks_text? no_group? no_rotation?]
    built.sheet(0).shapes.zip(loaded.sheet(0).shapes) do |shape, read|
      names.each { |name| assert_equal([shape.public_send(name)], [read.public_send(name)], name) }
      next if read.paragraphs.nil?

      parts = { text: nil, font: nil, paragraph: nil, end_paragraph_font: nil, paragraphs: read.paragraphs, effects: read.effects, text_body: read.text_body }
      assert_equal(names.map { |name| read.public_send(name) }, names.map { |name| read.with(**parts).public_send(name) })
    end
    first = loaded.sheet(0).shapes.first
    assert_equal([4.0, 40.0, 7.2, 10.5], [first.effects.outer_shadow.blur_radius, first.effects.outer_shadow.color.alpha, first.text_body.insets.left, first.font.size])
    assert_equal([6.0, 72.0, :arabic_period], [first.paragraph.spacing.before, first.paragraph.tab_stops.first.position, first.paragraph.bullet.auto_type])
  end

  def test_shape_renamed_keywords_raise_where_they_are_given
    assert_shape_raises(
      "Invalid shape text_link: :a1 (expected a String)" => { text_link: :a1 },
      "Invalid shape locks_text: 1 (expected true or false)" => { locks_text: 1 },
      "Invalid shape no_group: \"yes\" (expected true or false)" => { no_group: "yes" },
      "Invalid shape adjust_values: [{ formula: }]: 25000 (expected a String)" => { adjust_values: [{ name: "adj", formula: 25_000 }] },
      "Missing shape adjust_values: [{ name: }]" => { adjust_values: [{ formula: "val 25000" }] },
      "unknown keyword: :fmla for shape adjust_values:; use :formula" => { adjust_values: [{ name: "a", formula: "val 1" }, { name: "b", fmla: "val 2" }] },
      "shape takes :text_link or :textlink, not both" => { text_link: "A1", textlink: "A1" },
      "shape takes :no_rotation or :no_rot, not both" => { no_rotation: true, no_rot: true }
    )
    return if defined?(RBS::Test) # The line a warning names is the wrapper's under RBS runtime checks.

    warnings = capture_warnings { Xlsxrb.build { |w| w.sheet("S") { |s| s.shape(textlink: "A1", no_rot: true, adjust_values: [{ name: "adj", fmla: "val 1" }]) } } }
    assert_equal(
      ["#{__FILE__}:#{__LINE__ - 2}: warning: [Xlsxrb DEPRECATION] keyword :textlink for shape is deprecated; use text_link:. It will be rejected in version 0.4.0.\n",
       "#{__FILE__}:#{__LINE__ - 3}: warning: [Xlsxrb DEPRECATION] keyword :no_rot for shape is deprecated; use no_rotation:. It will be rejected in version 0.4.0.\n",
       "#{__FILE__}:#{__LINE__ - 4}: warning: [Xlsxrb DEPRECATION] keyword :fmla for shape adjust_values is deprecated; use formula:. It will be rejected in version 0.4.0.\n"],
      warnings.lines
    )
  end

  # line:, source_rect:, and alpha_modulation: of an image take points and percent, and are
  # written and held as the keywords they replace are.
  def test_image_line_source_rect_and_alpha_modulation_xsd_validation_and_roundtrip
    png = KitchenSinkWorkbook::MINIMAL_PNG
    elements = Xlsxrb::Elements
    color = { scheme: :accent1, alpha: 50, transforms: [{ type: :luminance_modulation, value: 75 }, { type: :gray }] }
    new_form = lambda do |w|
      w.sheet("Images") do |s|
        s.row(["x"])
        s.image(png, line: { color: color, width: 1.5 }, source_rect: { top: 10, left: 2.5, right: -5 }, alpha_modulation: 75)
        s.image(png, from_column: 7, to_column: 9, line: elements::DrawingLine.new(color: "ff0000", width: 0.75), source_rect: elements::SourceRect.new(bottom: 100), alpha_modulation: 0)
        s.image(png, from_column: 11, to_column: 13, line: {}, source_rect: {})
      end
    end
    held_form = lambda do |w|
      w.sheet("Images") do |s|
        s.row(["x"])
        s.image(png, line_color: { scheme: "accent1", transforms: [{ type: "alpha", val: 50_000 }, { type: "lumMod", val: 75_000 }, { type: "gray" }] }, line_width: 19_050,
                     src_rect: { top: 10_000, left: 2500, right: -5000 }, alpha_mod_fix: 75_000)
        s.image(png, from_column: 7, to_column: 9, line_color: "FF0000", line_width: 9525, src_rect: { bottom: 100_000 }, alpha_mod_fix: 0)
        s.image(png, from_column: 11, to_column: 13)
      end
    end
    lines = [elements::DrawingLine.new(color: color, width: 1.5), elements::DrawingLine.new(color: "FF0000", width: 0.75), nil]
    rects = [elements::SourceRect.new(top: 10.0, left: 2.5, right: -5.0), elements::SourceRect.new(bottom: 100.0), nil]

    assert_equal("", capture_warnings { validated_parts(new_form, "xl/drawings/drawing1.xml") })
    drawings = validated_parts(new_form, "xl/drawings/drawing1.xml")
    assert_equal(without_warnings { validated_parts(held_form, "xl/drawings/drawing1.xml") }.map(&:to_xml), drawings.map(&:to_xml))
    drawings.each do |drawing|
      assert_equal(%w[19050 9525], drawing.xpath("//pic/spPr/ln/@w").map(&:value))
      assert_equal(%w[alpha lumMod gray], drawing.xpath("//pic/spPr/ln/solidFill/schemeClr/*").map(&:name))
      assert_equal(%w[75000 0], drawing.xpath("//blip/alphaModFix/@amt").map(&:value))
      assert_equal([%w[10000 2500 -5000], ["100000"]], drawing.xpath("//srcRect").map { |rect| %w[t l r b].filter_map { |side| rect[side] } })
    end

    built = Xlsxrb.build(&new_form)
    held = without_warnings { Xlsxrb.build(&held_form) }
    assert_equal(held, built)
    [built, Xlsxrb.load(StringIO.new(Xlsxrb.write(built))), Xlsxrb.load(StringIO.new(Xlsxrb.write(&new_form)))].each do |workbook|
      images = workbook.sheet(0).images
      assert_equal(held.sheet(0).images, images)
      assert_equal(lines, images.map(&:line))
      assert_equal(rects, images.map(&:source_rect))
      assert_equal([75.0, 0.0, nil], images.map(&:alpha_modulation))
    end
  end

  # A color transform that takes no value is an element without attributes.
  def test_color_transforms_of_every_type_xsd_validation
    valueless = Xlsxrb::Ooxml::Writer::VALUELESS_COLOR_TRANSFORMS
    transforms = Xlsxrb::Ooxml::Writer::COLOR_TRANSFORMS.map { |type| valueless.include?(type) ? { type: type } : { type: type, val: 50_000 } }
    definition = lambda do |w|
      w.sheet("Colors") do |s|
        s.row(["x"])
        s.shape(preset: :rect, fill_color: "FF0000", fill_color_transforms: transforms, line_color: { scheme: "accent1" }, line_color_transforms: transforms)
        s.image(KitchenSinkWorkbook::MINIMAL_PNG, line_color: { scheme: "accent2", transforms: transforms })
      end
    end

    # line_color: of an image takes the transforms as an image holds them, and warns.
    without_warnings { validated_parts(definition, "xl/drawings/drawing1.xml") }.each do |drawing|
      %w[//sp/spPr/solidFill/srgbClr //sp/spPr/ln/solidFill/schemeClr //pic/spPr/ln/solidFill/schemeClr].each do |color|
        written = drawing.xpath("#{color}/*")
        assert_equal(Xlsxrb::Ooxml::Writer::COLOR_TRANSFORMS, written.map(&:name), color)
        assert_equal(valueless, written.reject { |element| element["val"] }.map(&:name), color)
      end
    end
  end

  # The line of every part of a chart that has one: a canonical Symbol is written as its token.
  def test_line_options_of_every_chart_part_xsd_validation
    dashes = Xlsxrb::Elements::Enums.symbols_for(:line_dash).cycle
    line = -> { { line: { color: "FF0000", dash: dashes.next } } }
    marker = -> { { marker: { symbol: :circle, **line.call } } }
    data = { categories: "Lines!$A$1:$A$2", values: "Lines!$B$1:$B$2" }
    series = {
      line: { color: "FF0000", dash: dashes.next, cap: :square, join: :bevel },
      data_points: [{ index: 0, **marker.call, **line.call }],
      trendlines: { type: :linear, label: line.call, **line.call },
      error_bars: { direction: :y, bar_type: :both, value_type: :fixed_value, value: 1, **line.call },
      data_labels: { show_value: true, labels: [{ index: 0, **line.call }], leader_lines: line.call, **line.call },
      **data, **marker.call
    }
    axis = -> { { title: { text: "Axis", **line.call }, major_gridlines: line.call, minor_gridlines: line.call, **line.call } }
    charts = {
      line: {
        series: [series], title: { text: "Title", **line.call }, legend: { position: :right, **line.call }, category_axis: axis.call,
        value_axis: { display_units: { built_in_unit: :thousands, label: line.call }, **axis.call }, plot_area: line.call, chart_space: line.call,
        drop_lines: line.call, high_low_lines: line.call, up_down_bars: { up_bars: line.call, down_bars: line.call },
        data_table: { show_keys: true, **line.call }, pivot_formats: [{ index: 0, **line.call }]
      },
      bar3d: { series: [data], floor: line.call, side_wall: line.call, back_wall: line.call },
      surface: { series: [data], band_formats: [{ index: 0, **line.call }] },
      bar: { series: [data, data.merge(secondary_axis: true)], grouping: :stacked, bar_direction: :column, series_lines: line.call, secondary_value_axis: axis.call }
    }
    definition = lambda do |w|
      w.sheet("Lines") do |s|
        s.row(["a", 1])
        s.row(["b", 2])
        charts.each { |type, options| s.chart(type, **options) }
      end
    end
    parents = {
      "chart1" => %w[
        title pivotFmt ser marker marker dPt dLbl dLbls leaderLines trendline trendlineLbl errBars dropLines hiLowLines upBars downBars
        majorGridlines minorGridlines title catAx majorGridlines minorGridlines title valAx dispUnitsLbl dTable plotArea legend chartSpace
      ],
      "chart2" => %w[floor sideWall backWall], "chart3" => %w[bandFmt],
      "chart4" => %w[serLines serLines majorGridlines minorGridlines title valAx]
    }

    parents.each do |name, expected|
      validated_parts(definition, "xl/charts/#{name}.xml").each do |chart|
        lines = chart.xpath("//prstDash")
        assert_equal(expected, lines.map { |dash| dash.parent.parent.parent.name }, name)
        assert_empty(lines.map { |dash| dash["val"] } - Xlsxrb::Elements::Enums.xml_values_for(:line_dash))
        assert_equal(%w[sq], chart.xpath("//ln/@cap").map(&:value)) if name == "chart1"
        assert_equal(1, chart.xpath("//ser/spPr/ln/bevel").size) if name == "chart1"
      end
    end
  end
end
