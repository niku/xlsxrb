# frozen_string_literal: true

require "xlsxrb"
output_path = ARGV[0] || "cf_contains_text.xlsx"
Xlsxrb.write(output_path) do |wb|
  wb.sheet("CF Contains") do |s|
    s.column(0, width: 12)
    s.row(["Status"])
    s.row(["Error"])
    s.row(["Success"])
    s.row(["Pending"])
    s.conditional_format("A2:A4", type: :contains_text, operator: :contains_text, text: "Error", formulas: 'NOT(ISERROR(SEARCH("Error",A2)))', fill_color: :red)
  end
end
