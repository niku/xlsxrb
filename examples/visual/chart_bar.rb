# frozen_string_literal: true

require "xlsxrb"

output_path = ARGV[0] || "chart_bar.xlsx"

Xlsxrb.write(output_path) do |wb|
  wb.sheet("Sales Data") do |s|
    s.sheet_properties(fit_to_page: true)
    s.page_setup(fit_to_width: 1, fit_to_height: 1)
    s.column(0, width: 10)
    s.column(1, width: 10)
    s.row(%w[Month Value])
    s.row(["Jan", 100])
    s.row(["Feb", 200])

    s.chart(
      type: :column,
      title: "Monthly Sales",
      from_column: 2,
      from_row: 0,
      to_column: 7,
      to_row: 12,
      series: [
        { categories: "'Sales Data'!$A$2:$A$3", values: "'Sales Data'!$B$2:$B$3", fill: { color: "4F81BD" } }
      ]
    )
  end
end
