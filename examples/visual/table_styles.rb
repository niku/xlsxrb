# frozen_string_literal: true

require "xlsxrb"

output_path = ARGV[0] || "table_styles.xlsx"

Xlsxrb.write(output_path) do |wb|
  wb.sheet("Table Example") do |sheet|
    sheet.column(0, width: 8)
    sheet.column(1, width: 16)
    sheet.column(2, width: 16)
    sheet.column(3, width: 14)
    sheet.row(%w[ID Name Department Salary])
    sheet.row([101, "Alice Smith", "Engineering", 120_000])
    sheet.row([102, "Bob Jones", "Marketing", 95_000])
    sheet.row([103, "Carol White", "Sales", 110_000])
    sheet.row([104, "David Brown", "Engineering", 130_000])

    sheet.table("A1:D5", columns: %w[ID Name Department Salary], name: "EmployeeTable", style_info: "TableStyleMedium9", totals_row_count: 0)
  end
end
