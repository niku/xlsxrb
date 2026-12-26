# frozen_string_literal: true

require "xlsxrb"

output_path = ARGV[0] || "conditional_formatting.xlsx"

Xlsxrb.write(output_path) do |wb|
  wb.style("center") { |style| style.align_horizontal = :center }
  wb.sheet("Scores") do |s|
    s.column(0, width: 10)
    s.column(1, width: 10)
    s.column(2, width: 10)
    s.column(3, width: 10)
    s.row([90, 45, 72, 88], cell_styles: %w[center center center center])

    s.conditional_format("A1:D1",
                         type: :cell_is, operator: :greater_than,
                         formulas: "80", priority: 1,
                         fill_color: "FFFFC7CE")
  end
end
