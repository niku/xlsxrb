# frozen_string_literal: true

require "xlsxrb"

output_path = ARGV[0] || "report_multipage_ja.xlsx"

Xlsxrb.write(output_path) do |wb|
  wb.style(:header, font: { name: "Noto Sans CJK JP", size: 10, bold: true, color: "FFFFFFFF" },
                    fill: { pattern_type: :solid, foreground_color: "FF1E40AF" },
                    border_all: { style: :thin, color: "FF94A3B8" },
                    alignment: { horizontal: :center, vertical: :center })
  wb.style(:id_col, font: { name: "Noto Sans CJK JP", size: 10 },
                    border_all: { style: :thin, color: "FFCBD5E1" },
                    alignment: { horizontal: :center, vertical: :top })
  wb.style(:wrap_col, font: { name: "Noto Sans CJK JP", size: 10 },
                      border_all: { style: :thin, color: "FFCBD5E1" },
                      alignment: { wrap_text: true, vertical: :top })
  wb.style(:amount_col, font: { name: "Noto Sans CJK JP", size: 10 },
                        number_format: "¥#,##0",
                        border_all: { style: :thin, color: "FFCBD5E1" },
                        alignment: { horizontal: :right, vertical: :top })

  wb.sheet("監査明細") do |s|
    s.print_titles(rows: "1:1")
    s.print_area = "A1:C37"
    s.page_setup(orientation: :portrait, paper_size: 9)
    s.page_margins(left: 0.5, right: 0.5, top: 0.6, bottom: 0.6)
    s.header_footer(odd_header: "&C月次監査詳細レポート", odd_footer: "&L機密&RPage &P / &N")

    s.column(0, width: 10)
    s.column(1, width: 34)
    s.column(2, width: 16)

    s.row(%w[項目ID 詳細内容 予算金額], cell_styles: :header, height: 22)
    36.times do |i|
      idx = i + 1
      note = "第#{idx}件目: 日本語複数行折り返し表示およびページ見出し繰返し印刷の検証用レコード"
      s.row([idx, note, 10_000 + (idx * 500)], cell_styles: %i[id_col wrap_col amount_col], height: 34)
    end
  end
end
