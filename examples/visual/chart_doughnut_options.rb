# frozen_string_literal: true

require "xlsxrb"

output_path = ARGV[0] || "chart_doughnut_options.xlsx"

Xlsxrb.write(output_path) do |wb|
  wb.sheet("Share") do |s|
    s.sheet_properties(fit_to_page: true)
    s.page_setup(fit_to_width: 1, fit_to_height: 1)
    s.column(0, width: 16)
    s.column(1, width: 12)

    s.row(%w[Segment Share])
    s.row(["Enterprise", 45])
    s.row(["Mid-Market", 30])
    s.row(["SMB", 25])

    s.chart(:doughnut, title: "Market Share (Hole 70%, 90 deg)", from_column: 3, from_row: 0, to_column: 10, to_row: 14) do |c|
      c.hole_size = 70
      c.first_slice_angle = 90
      c.legend(position: :right)
      c.series(
        name: "Share!$B$1",
        categories: "Share!$A$2:$A$4",
        values: "Share!$B$2:$B$4",
        data_points: [
          { index: 0, fill: { color: "1E40AF" } },
          { index: 1, fill: { color: "3B82F6" } },
          { index: 2, fill: { color: "93C5FD" } }
        ]
      )
    end
  end
end
