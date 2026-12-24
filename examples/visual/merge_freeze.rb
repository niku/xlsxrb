# frozen_string_literal: true

require "xlsxrb"

output_path = ARGV[0] || "merge_freeze.xlsx"

Xlsxrb.write(output_path) do |wb|
  wb.style("title") do |style|
    style.border_all = { style: :thin, color: "FF000000" }
    style.align_horizontal = :center
  end
  wb.style("border") { |style| style.border_all = { style: :thin, color: "FF000000" } }
  wb.sheet("Merge & Freeze") do |s|
    s.sheet_properties(fit_to_page: true)
    s.page_setup(fit_to_width: 1, fit_to_height: 1)
    s.column(0, width: 14)
    s.column(1, width: 14)
    s.column(2, width: 14)
    s.freeze_pane(row: 2, column: 0)
    s.row(["Merged Title Row", nil, nil], cell_styles: %w[title title title])
    s.row(["Header A", "Header B", "Header C"], cell_styles: %w[border border border])
    s.row(["Row 1 Col A", "Row 1 Col B", "Row 1 Col C"], cell_styles: %w[border border border])
    s.row(["Row 2 Col A", "Row 2 Col B", "Row 2 Col C"], cell_styles: %w[border border border])

    s.merge("A1:C1")
  end
end
