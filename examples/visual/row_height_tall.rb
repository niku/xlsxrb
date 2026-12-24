# frozen_string_literal: true

require "xlsxrb"
output_path = ARGV[0] || "row_height_tall.xlsx"
Xlsxrb.write(output_path) do |wb|
  wb.style("border") { |style| style.border_all = { style: :thin, color: "FF000000" } }
  wb.sheet("Row Height") do |s|
    s.column(0, width: 26)
    s.column(1, width: 8)
    s.row(["Very Tall Row (Height 60)", ""], height: 60, cell_styles: %w[border border])
    s.row(["Normal Row", ""], cell_styles: %w[border border])
  end
end
