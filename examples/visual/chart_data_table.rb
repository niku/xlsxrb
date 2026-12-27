# frozen_string_literal: true

require "xlsxrb"

output_path = ARGV[0] || "chart_data_table.xlsx"

Xlsxrb.write(output_path) do |wb|
  wb.sheet("Sales") do |s|
    s.sheet_properties(fit_to_page: true)
    s.page_setup(fit_to_width: 1, fit_to_height: 1)
    s.column(0, width: 14)
    s.column(1, width: 12)
    s.column(2, width: 12)

    s.row(%w[Quarter North South])
    s.row(["Q1", 120, 95])
    s.row(["Q2", 150, 110])
    s.row(["Q3", 180, 145])
    s.row(["Q4", 210, 175])

    s.chart(:column, title: "Quarterly Sales with Data Table", from_column: 0, from_row: 6, to_column: 8, to_row: 22) do |c|
      c.series(name: "Sales!$B$1", categories: "Sales!$A$2:$A$5", values: "Sales!$B$2:$B$5", fill: { color: "2563EB" })
      c.series(name: "Sales!$C$1", categories: "Sales!$A$2:$A$5", values: "Sales!$C$2:$C$5", fill: { color: "F59E0B" })
      c.gap_width = 65
      c.data_table(show_horizontal_border: true, show_vertical_border: true, show_outline: true, show_keys: true)
    end
  end
end
