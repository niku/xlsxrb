# frozen_string_literal: true

require "xlsxrb"

output_path = ARGV[0] || "interactive_comment_anchor.xlsx"

Xlsxrb.write(output_path) do |wb|
  wb.sheet("Comment Anchor") do |s|
    s.sheet_properties(fit_to_page: true)
    s.page_setup(orientation: :landscape, fit_to_width: 1, fit_to_height: 1)
    (0..2).each { |col| s.column(col, width: 11) }
    (3..5).each { |col| s.column(col, width: 12) }

    s.row(%w[Metric Value Status])
    s.row(["Revenue", 125_000, "Reviewed"])
    s.comment(
      "B2",
      "Verified against Q4 ledger.\nAnchored at columns D..F.",
      author: "Auditor",
      visible: true,
      from_column: 3,
      from_column_offset: 11.25,
      from_row: 0,
      from_row_offset: 7.5,
      to_column: 5,
      to_column_offset: 11.25,
      to_row: 4,
      to_row_offset: 3
    )
  end
end
