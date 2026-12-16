# frozen_string_literal: true

require "xlsxrb"

output_path = ARGV[0] || "sheet_protection.xlsx"

Xlsxrb.write(output_path) do |wb|
  wb.style(:header, bold: true, fill_color: "4F81BD", font_color: "FFFFFF")
  wb.style(:cell, border_all: { style: :thin, color: "D9D9D9" })

  wb.sheet("Protected Sheet") do |s|
    s.column(0, width: 20)
    s.column(1, width: 30)

    s.row(%w[Setting Status], cell_styles: :header)
    s.row(["Protection", "Enabled with password"], cell_styles: :cell)
    s.row(["Select Locked", "Allowed"], cell_styles: :cell)
    s.row(["Select Unlocked", "Allowed"], cell_styles: :cell)

    # Protect worksheet against unauthorized edits
    s.sheet_protection(password: "secret", allow_select_locked_cells: true, allow_select_unlocked_cells: true)
  end
end
