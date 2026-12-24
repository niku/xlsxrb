# frozen_string_literal: true

require "xlsxrb"
output_path = ARGV[0] || "col_grouping.xlsx"
Xlsxrb.write(output_path) do |wb|
  wb.style("border") { |style| style.border_all = { style: :thin, color: "FF000000" } }
  wb.sheet("Col Grouping") do |s|
    s.sheet_properties(fit_to_page: true)
    s.page_setup(fit_to_width: 1, fit_to_height: 1)
    s.column(0, width: 10, outline_level: 0)
    s.column(1, width: 17, outline_level: 1)
    s.column(2, width: 17, outline_level: 1)
    s.row(["Col A", "Col B (Grouped)", "Col C (Grouped)"], cell_styles: %w[border border border])
  end
end
