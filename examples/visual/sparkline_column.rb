# frozen_string_literal: true

require "xlsxrb"
output_path = ARGV[0] || "sparkline_column.xlsx"
Xlsxrb.write(output_path) do |wb|
  wb.sheet("Sparkline") do |s|
    s.sheet_properties(fit_to_page: true)
    s.page_setup(fit_to_width: 1, fit_to_height: 1)
    s.column(0, width: 8)
    s.column(1, width: 8)
    s.column(2, width: 8)
    s.column(3, width: 8)
    s.column(4, width: 14)
    s.row([5, 12, 8, 15, nil])
    s.sparkline_group(
      type: :column,
      sparklines: [{ location_ref: "E1", data_ref: "Sparkline!A1:D1" }]
    )
  end
end
