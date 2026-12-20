# frozen_string_literal: true

require "xlsxrb"
output_path = ARGV[0] || "chart_line.xlsx"
Xlsxrb.write(output_path) do |wb|
  wb.sheet("Data") do |s|
    s.sheet_properties(fit_to_page: true)
    s.page_setup(fit_to_width: 1, fit_to_height: 1)
    s.column(0, width: 10)
    s.column(1, width: 10)
    s.row(%w[Day Value])
    s.row(["Mon", 10])
    s.row(["Tue", 15])
    s.row(["Wed", 12])
    s.chart(
      type: :line,
      title: "Daily Value",
      from_column: 2, from_row: 0, to_column: 7, to_row: 12,
      series: [{ categories: "Data!$A$2:$A$4", values: "Data!$B$2:$B$4", line_color: "4F81BD", line_width: 2.0 }]
    )
  end
end
