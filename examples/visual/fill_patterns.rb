# frozen_string_literal: true

require "xlsxrb"
output_path = ARGV[0] || "fill_patterns.xlsx"
Xlsxrb.write(output_path) do |wb|
  wb.style("dark_gray") { |s| s.fill(pattern_type: :dark_gray, foreground_color: "FFC0C0C0", background_color: "FFFFFFFF") }
  wb.style("grid_fill") { |s| s.fill(pattern_type: :dark_grid, foreground_color: "FFC0C0C0", background_color: "FFFFFFFF") }
  wb.sheet("Patterns") do |s|
    s.column(0, width: 13)
    s.column(1, width: 14)
    s.row(%w[Pattern Preview])
    s.row(["Dark Gray", "Pattern Fill"], cell_styles: { 1 => "dark_gray" })
    s.row(["Dark Grid", "Grid Fill"], cell_styles: { 1 => "grid_fill" })
  end
end
