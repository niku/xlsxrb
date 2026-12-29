# frozen_string_literal: true

require "date"
require "stringio"

# Builds a multi-feature "Kitchen-Sink" workbook covering both streaming (`Xlsxrb.write`)
# and in-memory (`Xlsxrb.build`) modes, plus optional Agile encryption.
module KitchenSinkWorkbook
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

  REGIONS = %w[East West North].freeze
  QUARTERS = %w[Q1 Q2].freeze

  module_function

  # Builds and serializes the Kitchen-Sink workbook into binary XLSX bytes.
  def build_bytes(mode: :stream, password: nil, large_rows: 2_000, include_threaded_comments: true)
    raise ArgumentError, "large_rows must be >= 12 for pivot source rows" if large_rows < 12

    author_proc = build_dsl(large_rows: large_rows, include_threaded_comments: include_threaded_comments)
    io = StringIO.new

    case mode
    when :stream
      Xlsxrb.write(io, password: password, &author_proc)
    when :build
      wb = Xlsxrb.build(&author_proc)
      Xlsxrb.write(io, wb, password: password)
    else
      raise ArgumentError, "unknown mode: #{mode.inspect}"
    end

    io.string
  end

  def expected_total_sales(large_rows: 2_000)
    (1..large_rows).sum { |idx| 1_000 + ((idx - 1) * 25) }
  end

  def expected_average_sales(large_rows: 2_000)
    expected_total_sales(large_rows: large_rows).to_f / large_rows
  end

  def build_dsl(large_rows: 2_000, include_threaded_comments: true)
    last_data_row = large_rows + 1
    lambda do |wb|
      wb.core_properties(creator: "Xlsxrb QA", title: "Kitchen-Sink Interop Workbook")
      wb.app_properties(company: "Xlsxrb Project")
      wb.custom_property("Suite", "KitchenSink")
      wb.defined_name("SALES_AMOUNTS", "'Sales Data (2026)'!$E$2:$E$#{last_data_row}")

      wb.style(:banner, font: { bold: true, size: 14, color: "FFFFFFFF", name: "Noto Sans CJK JP" },
                        fill: { pattern_type: :solid, foreground_color: "FF1E3A8A" },
                        alignment: { horizontal: :center, vertical: :center })
      wb.style(:header, font: { bold: true, color: "FFFFFFFF", name: "Noto Sans CJK JP" },
                        fill: { pattern_type: :solid, foreground_color: "FF2563EB" },
                        border_all: { style: :thin, color: "FFCBD5E1" },
                        alignment: { horizontal: :center })
      wb.style(:cell, font: { name: "Noto Sans CJK JP" },
                      border_all: { style: :thin, color: "FFCBD5E1" })
      wb.style(:jpy, font: { name: "Noto Sans CJK JP" },
                     number_format: "¥#,##0",
                     border_all: { style: :thin, color: "FFCBD5E1" })
      wb.style(:pct, font: { name: "Noto Sans CJK JP" },
                     number_format: "0.0%",
                     border_all: { style: :thin, color: "FFCBD5E1" })
      wb.style(:date, number_format: "yyyy-mm-dd",
                      border_all: { style: :thin, color: "FFCBD5E1" })
      wb.style(:wrap, font: { name: "Noto Sans CJK JP" },
                      alignment: { wrap_text: true, vertical: :top },
                      border_all: { style: :thin, color: "FFCBD5E1" })

      # 1. Executive Summary & Multi-feature Sheet
      wb.sheet("Summary & KPIs", tab_color: "FF2563EB") do |s|
        s.column(0, width: 24)
        s.column(1, width: 22)
        s.column(2, width: 16)
        s.column(3, width: 18)
        s.column(4, width: 18)
        s.freeze_pane(row: 2, column: 1)

        s.merge("A1:E1")
        s.row(["Kitchen-Sink Summary & KPIs", nil, nil, nil, nil], cell_styles: :banner, height: 28)
        s.row(%w[Metric Value Status Budget TaxedAmount], cell_styles: :header)

        rt = Xlsxrb.rich_text(
          { text: "Total ", font: { bold: true } },
          { text: "Sales & <KPI>", font: { color: "FFDC2626", italic: true } }
        )
        s.row([rt, Xlsxrb.formula("SUM('Sales Data (2026)'!E2:E#{last_data_row})"), "Approved", 10_000,
               Xlsxrb.formula("SUM('日本語シート'!C3:C5)")],
              cell_styles: %i[cell jpy cell jpy jpy])
        s.row(["Average Deal", Xlsxrb.formula("AVERAGE('Sales Data (2026)'!E2:E#{last_data_row})"), "Open", 25_000,
               Xlsxrb.formula("AVERAGE('日本語シート'!C3:C5)")],
              cell_styles: %i[cell jpy cell jpy jpy])
        s.row(["Jump to Data", Xlsxrb.formula("COUNTIF('Sales Data (2026)'!B2:B#{last_data_row},\"East\")"),
               "Closed", 50_000, 0.25],
              cell_styles: %i[cell cell cell jpy pct])

        s.conditional_format("D3:D5", type: :cell_is, operator: :greater_than, formulas: "20000", priority: 1, fill_color: "FFDBEAFE")
        s.conditional_format("B3:B5", type: :color_scale, priority: 2)
        s.conditional_format("E3:E4", type: :data_bar, priority: 3, data_bar: { color: "FF0EA5E9" })

        s.print_area = "A1:E5"
        s.print_titles(rows: "1:2")
        s.page_setup(orientation: :landscape, paper_size: 9)
        s.page_margins(left: 0.5, right: 0.5, top: 0.6, bottom: 0.6)
        s.header_footer(odd_header: "&CKitchen Sink Report", odd_footer: "&RPage &P of &N")

        s.image(MINIMAL_PNG, extension: "png", from_column: 6, from_row: 0, to_column: 8, to_row: 4)
        s.chart(type: :column, title: "KPI Budget Comparison", from_column: 0, from_row: 7, to_column: 5, to_row: 19,
                series: [{ name: "Budget", categories: "'Summary & KPIs'!$C$3:$C$5", values: "'Summary & KPIs'!$D$3:$D$5" }])
        s.chart(type: :line, title: "Quarter Trend", from_column: 6, from_row: 7, to_column: 11, to_row: 19,
                series: [{ name: "BudgetLine", categories: "'Summary & KPIs'!$C$3:$C$5", values: "'Summary & KPIs'!$D$3:$D$5" }])
        s.shape(preset: :round_rect, text: "Audit Check OK", from_column: 6, from_row: 5, to_column: 8, to_row: 6)

        s.comment("A3", "Cross-sheet KPI aggregate", author: "QA")
        s.threaded_comment("B3", "Verify KPI total formula", author: "Reviewer") if include_threaded_comments
        s.hyperlink("A3", "https://example.com/kpi", tooltip: "KPI spec")
        s.hyperlink("A5", location: "'Sales Data (2026)'!A1", display: "Jump to Data")

        s.data_validation("C3:C5", list: %w[Open Approved Closed])
        s.data_validation("D3:D5", type: :whole, operator: :between, formula1: "1", formula2: "9999999")
      end

      # 2. Large Data Sheet (>64KB StreamWriter chunk flush + Native Table + Outline)
      wb.sheet("Sales Data (2026)", tab_color: "FF10B981") do |s|
        s.column(0, width: 10)
        s.column(1, width: 12)
        s.column(2, width: 10)
        s.column(3, width: 14, column_style: :date)
        s.column(4, width: 16, column_style: :jpy)

        s.row(%w[ID Region Quarter Date Amount], cell_styles: :header)
        base_date = Date.new(2026, 1, 1)
        data_row = lambda do |i|
          idx = i + 1
          region = REGIONS[i % REGIONS.size]
          quarter = QUARTERS[i % QUARTERS.size]
          s.row([idx, region, quarter, base_date + (i % 90), 1_000 + (i * 25)])
        end
        data_row.call(0)
        s.group_rows(outline_level: 1) { (1..3).each(&data_row) }
        (4...large_rows).each(&data_row)
        s.table(
          "A1:E#{last_data_row}",
          columns: %w[ID Region Quarter Date Amount],
          name: "SalesRecords",
          style_info: "TableStyleMedium2"
        )
      end

      # 3. Native Pivot Table Sheet
      wb.sheet("Pivot Analysis") do |s|
        s.column(0..3, width: 16)
        s.row(["Sum of Amount", "Quarter", nil, nil])
        s.row(["Region", "Q1", "Q2", "Grand Total"])
        s.row(["East", 2_000, 2_300, 4_300])
        s.row(["North", 2_100, 2_400, 4_500])
        s.row(["West", 2_050, 2_350, 4_400])
        s.row(["Grand Total", 6_150, 7_050, 13_200])

        s.pivot_table(
          "'Sales Data (2026)'!A1:E13",
          field_names: %w[ID Region Quarter Date Amount],
          row_fields: ["Region"],
          column_fields: ["Quarter"],
          data_fields: [{ field: "Amount", name: "Sum of Amount", subtotal: :sum }],
          items: { 1 => REGIONS, 2 => QUARTERS },
          destination: "A1",
          name: "SalesPivot"
        )
      end

      # 4. Japanese Sheet + Special XML Characters + Protection
      wb.sheet("日本語シート", tab_color: "FFF59E0B") do |s|
        s.column(0, width: 28)
        s.column(1, width: 16)
        s.column(2, width: 18)

        s.row(["区分 & メモ <\"テスト\">", "構成比", "税込金額"], cell_styles: :header)
        s.row(%w[注意事項 率 金額], cell_styles: :header)
        s.row(["東京拠点: 複数行の折り返しテキスト確認 <A&B>", 0.5, Xlsxrb.formula("B3*100000")], cell_styles: %i[wrap pct jpy])
        s.row(["大阪拠点: '引用符' と \"二重引用符\" を含む明細", 0.3, Xlsxrb.formula("B4*100000")], cell_styles: %i[wrap pct jpy])
        s.row(["名古屋拠点: サマリー", 0.2, Xlsxrb.formula("B5*100000")], cell_styles: %i[wrap pct jpy])
        s.sheet_protection(sheet: true)
      end

      # 5. Hidden Config Sheet
      wb.sheet("Hidden Config", state: :hidden) do |s|
        s.row(%w[Key Value])
        s.row(["Active", true])
        s.row(["Threshold", 10_000])
      end
    end
  end
end
