# frozen_string_literal: true

require "xlsxrb"

output_path = ARGV[0] || "table_header_and_totals.xlsx"

Xlsxrb.write(output_path) do |wb|
  wb.style(:currency, number_format: "$#,##0")

  wb.sheet("Tables") do |s|
    s.column(0, width: 18)
    s.column(1, width: 12)
    s.column(2, width: 14)

    s.row(%w[Product Units Revenue])
    s.row(["Laptop", 12, 18_000], cell_styles: [nil, nil, :currency])
    s.row(["Monitor", 25, 10_000], cell_styles: [nil, nil, :currency])
    s.row(
      ["Total", Xlsxrb.formula("SUBTOTAL(109,B2:B3)", cached_value: 37), Xlsxrb.formula("SUBTOTAL(109,C2:C3)", cached_value: 28_000)],
      cell_styles: [nil, nil, :currency]
    )

    s.table("A1:C4", name: "SalesWithTotals", style_info: "TableStyleMedium2") do |t|
      t.column("Product", totals_row_label: "Total")
      t.column("Units", totals_row_function: :sum)
      t.column("Revenue", totals_row_function: :sum)
      t.totals_row_count = 1
      t.totals_row_shown = true
    end

    s.skip_rows(1)
    s.row(["Region East", 42, 51_000], cell_styles: [nil, nil, :currency])
    s.row(["Region West", 31, 39_000], cell_styles: [nil, nil, :currency])

    s.table("A6:C7", name: "HeaderlessTbl", style_info: "TableStyleLight9", columns: %w[Region Units Revenue]) do |t|
      t.header_row_count = 0
      t.totals_row_shown = false
    end
  end
end
