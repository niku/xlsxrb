# frozen_string_literal: true

require "xlsxrb"
output_path = ARGV[0] || "cf_begins_with.xlsx"
Xlsxrb.write(output_path) do |wb|
  wb.sheet("CF Begins") do |s|
    s.column(0, width: 12)
    s.row(["Code"])
    s.row(["A-100"])
    s.row(["B-200"])
    s.row(["A-300"])
    s.conditional_format("A2:A4", type: :begins_with, operator: :begins_with, text: "A", formulas: 'LEFT(A2,1)="A"', fill_color: "FFFFC7CE")
  end
end
