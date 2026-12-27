# frozen_string_literal: true

require "xlsxrb"
output_path = ARGV[0] || "chart_bar_percent_stacked.xlsx"
Xlsxrb.write(output_path) do |wb|
  wb.sheet("Data") do |s|
    s.column(0, width: 10)
    s.column(1, width: 11)
    s.column(2, width: 11)
    s.sheet_properties(fit_to_page: true)
    s.page_setup(fit_to_width: 1, fit_to_height: 1)
    s.row(["Year", "Sales A", "Sales B"])
    s.row([2024, 100, 150])
    s.row([2025, 120, 180])
    s.row([2026, 140, 210])
    s.chart(
      type: :column,
      grouping: :percent_stacked,
      title: "100% Stacked Bar Chart",
      from_column: 0, from_row: 5, to_column: 7, to_row: 17,
      series: [
        { categories: "'Data'!$A$2:$A$4", values: "'Data'!$B$2:$B$4", name: "'Data'!$B$1", fill: { color: "4F81BD" } },
        { categories: "'Data'!$A$2:$A$4", values: "'Data'!$C$2:$C$4", name: "'Data'!$C$1", fill: { color: "C0504D" } }
      ]
    )
  end
end
