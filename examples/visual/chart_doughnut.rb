# frozen_string_literal: true

require "xlsxrb"
output_path = ARGV[0] || "chart_doughnut.xlsx"
Xlsxrb.write(output_path) do |wb|
  wb.sheet("Data") do |s|
    s.sheet_properties(fit_to_page: true)
    s.page_setup(fit_to_width: 1, fit_to_height: 1)
    s.column(0, width: 10)
    s.column(1, width: 10)
    s.row(%w[Label Percent])
    s.row(["A", 40])
    s.row(["B", 60])
    s.chart(
      type: :doughnut,
      title: "Ratio",
      from_column: 2, from_row: 0, to_column: 7, to_row: 12,
      series: [{
        categories: "Data!$A$2:$A$3",
        values: "Data!$B$2:$B$3",
        data_points: [
          { index: 0, fill: { color: "4F81BD" } },
          { index: 1, fill: { color: "C0504D" } }
        ]
      }]
    )
  end
end
