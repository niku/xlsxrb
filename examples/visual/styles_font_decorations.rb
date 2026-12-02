# frozen_string_literal: true

require "xlsxrb"

output_path = ARGV[0] || "styles_font_decorations.xlsx"

Xlsxrb.write(output_path) do |wb|
  wb.style(:hdr, bold: true, font_color: "FFFFFF", fill_color: "1E293B")
  wb.style(:outline_f, font: { name: "Arial", size: 16, bold: true, outline: true, color: "1E40AF" })
  wb.style(:shadow_f, font: { name: "Arial", size: 16, bold: true, shadow: true, color: "0F766E" })
  wb.style(:condense_f, font: { name: "Arial", size: 14, condense: true })
  wb.style(:extend_f, font: { name: "Arial", size: 14, extend: true })

  wb.sheet("Font Decorations") do |s|
    s.column(0, width: 22)
    s.column(1, width: 32)

    s.row(%w[Decoration Preview], cell_styles: :hdr)
    s.row(["Outline", "Outlined Text"], cell_styles: [nil, :outline_f], height: 26)
    s.row(["Shadow", "Shadowed Text"], cell_styles: [nil, :shadow_f], height: 26)
    s.row(["Condense", "Condensed Text"], cell_styles: [nil, :condense_f], height: 24)
    s.row(["Extend", "Extended Text"], cell_styles: [nil, :extend_f], height: 24)
  end
end
