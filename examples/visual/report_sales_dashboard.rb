# frozen_string_literal: true

require "xlsxrb"

output_path = ARGV[0] || "report_sales_dashboard.xlsx"

Xlsxrb.write(output_path) do |wb|
  wb.style(:banner, font: { size: 14, bold: true, color: "FFFFFFFF" },
                    fill: { pattern_type: :solid, foreground_color: "FF0F172A" },
                    alignment: { horizontal: :center, vertical: :center })
  wb.style(:header, font: { bold: true, color: "FFFFFFFF" },
                    fill: { pattern_type: :solid, foreground_color: "FF1D4ED8" },
                    alignment: { horizontal: :center })
  wb.style(:currency, number_format: "$#,##0", border_all: { style: :thin, color: "FFE2E8F0" })
  wb.style(:pct, number_format: "0.0%", border_all: { style: :thin, color: "FFE2E8F0" })
  wb.style(:label, border_all: { style: :thin, color: "FFE2E8F0" })
  wb.style(:total_row, font: { bold: true },
                       fill: { pattern_type: :solid, foreground_color: "FFF1F5F9" },
                       number_format: "$#,##0",
                       border_all: { style: :thin, color: "FF94A3B8" })

  wb.sheet("Sales Dashboard", tab_color: "FF1D4ED8") do |s|
    s.freeze_pane(row: 2, column: 0)
    s.sheet_properties(fit_to_page: true)
    s.page_setup(orientation: :landscape, paper_size: 9, fit_to_width: 1, fit_to_height: 1)

    s.column(0, width: 16)
    s.column(1..3, width: 14)
    s.column(4, width: 12)

    s.merge("A1:E1")
    s.row(["Regional Sales Dashboard (H1 2026)", nil, nil, nil, nil], cell_styles: :banner, height: 26)
    s.row(%w[Region Q1 Q2 Total Share], cell_styles: :header, height: 20)

    s.row(["East", 120_000, 145_000, Xlsxrb.formula("SUM(B3:C3)", cached_value: 265_000), Xlsxrb.formula("D3/$D$7", cached_value: 265_000.0 / 633_000.0)],
          cell_styles: %i[label currency currency currency pct])
    s.row(["West", 98_000, 112_000, Xlsxrb.formula("SUM(B4:C4)", cached_value: 210_000), Xlsxrb.formula("D4/$D$7", cached_value: 210_000.0 / 633_000.0)],
          cell_styles: %i[label currency currency currency pct])
    s.row(["North", 72_000, 86_000, Xlsxrb.formula("SUM(B5:C5)", cached_value: 158_000), Xlsxrb.formula("D5/$D$7", cached_value: 158_000.0 / 633_000.0)],
          cell_styles: %i[label currency currency currency pct])
    s.row(["South", 64_000, 74_000, Xlsxrb.formula("SUM(B6:C6)", cached_value: 138_000), Xlsxrb.formula("D6/$D$7", cached_value: 138_000.0 / 633_000.0)],
          cell_styles: %i[label currency currency currency pct])

    s.table("A2:E6", columns: %w[Region Q1 Q2 Total Share], name: "DashboardSales", style_info: "TableStyleMedium2")
    s.conditional_format("D3:D6", type: :color_scale, priority: 1)

    s.row([
            "Grand Total",
            Xlsxrb.formula("SUM(B3:B6)", cached_value: 354_000),
            Xlsxrb.formula("SUM(C3:C6)", cached_value: 417_000),
            Xlsxrb.formula("SUM(D3:D6)", cached_value: 771_000),
            1.0
          ], cell_styles: %i[total_row total_row total_row total_row pct])

    s.chart(
      type: :column,
      title: "Q1 vs Q2 Regional Sales",
      from_column: 0,
      from_row: 8,
      to_column: 5,
      to_row: 20,
      series: [
        { name: "Q1", categories: "'Sales Dashboard'!$A$3:$A$6", values: "'Sales Dashboard'!$B$3:$B$6", fill: { color: "2563EB" } },
        { name: "Q2", categories: "'Sales Dashboard'!$A$3:$A$6", values: "'Sales Dashboard'!$C$3:$C$6", fill: { color: "10B981" } }
      ]
    )
  end
end
