# frozen_string_literal: true

require "xlsxrb"

output_path = ARGV[0] || "pivot_table.xlsx"

Xlsxrb.write(output_path) do |wb|
  wb.sheet("SalesData") do |sheet|
    sheet.column(0..3, width: 14)
    sheet.row(%w[Region Quarter Sales Rep])
    sheet.row(["East", "Q1", 1000, "Alice"])
    sheet.row(["West", "Q1", 1500, "Bob"])
    sheet.row(["East", "Q2", 1200, "Alice"])
    sheet.row(["West", "Q2", 1800, "Bob"])
    sheet.row(["North", "Q1", 800, "Charlie"])
    sheet.row(["North", "Q2", 950, "Charlie"])

    # The spreadsheet application fills in the table when it opens the file. The cells from destination: on
    # have to be empty; Excel shows #SPILL! otherwise.
    sheet.pivot_table(
      "SalesData!A1:D7",
      field_names: %w[Region Quarter Sales Rep],
      row_fields: ["Region"],
      data_fields: [{ field: "Sales", name: "Sum of Sales", subtotal: :sum }],
      column_fields: ["Quarter"],
      destination: "A10",
      name: "RegionalSalesSummary"
    )
  end
end
