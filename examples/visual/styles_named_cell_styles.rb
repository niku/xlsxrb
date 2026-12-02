# frozen_string_literal: true

require "xlsxrb"

output_path = ARGV[0] || "styles_named_cell_styles.xlsx"

Xlsxrb.write(output_path) do |wb|
  wb.cell_style("Heading 1", builtin_id: 16, bold: true, font_size: 16, font_color: "1F4E79",
                             border_bottom: { style: :medium, color: "4F81BD" })
  wb.cell_style("Accent Banner", bold: true, font_color: "1F4E79", fill_color: "D9E1F2", align_horizontal: :center)
  wb.cell_style("Good Metric", bold: true, font_color: "006100", fill_color: "C6EFCE", number_format: "$#,##0")
  wb.cell_style("Muted Note", italic: true, font_color: "64748B")

  wb.sheet("Cell Styles") do |s|
    s.column(0, width: 28)
    s.column(1, width: 18)

    s.row(["Q4 Executive Overview", nil], cell_styles: ["Heading 1", "Heading 1"], height: 26)
    s.row(%w[Metric Value], cell_styles: "Accent Banner")
    s.row(["Net Revenue", 482_500], cell_styles: [nil, "Good Metric"])
    s.row(["Styled via workbook-level cell_style (<cellStyles>).", nil], cell_styles: ["Muted Note", nil])
  end
end
