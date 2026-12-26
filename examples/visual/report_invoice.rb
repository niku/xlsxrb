# frozen_string_literal: true

require "xlsxrb"

output_path = ARGV[0] || "report_invoice.xlsx"

Xlsxrb.write(output_path) do |wb|
  wb.style(:title, font: { name: "Noto Sans CJK JP", size: 16, bold: true, color: "FFFFFFFF" },
                   fill: { pattern_type: :solid, foreground_color: "FF1E3A8A" },
                   alignment: { horizontal: :center, vertical: :center })
  wb.style(:section_label, font: { name: "Noto Sans CJK JP", size: 10, bold: true, color: "FF1E3A8A" },
                           border: { bottom: { style: :medium, color: "FF1E3A8A" } })
  wb.style(:meta, font: { name: "Noto Sans CJK JP", size: 10 })
  wb.style(:header, font: { name: "Noto Sans CJK JP", size: 10, bold: true, color: "FFFFFFFF" },
                    fill: { pattern_type: :solid, foreground_color: "FF334155" },
                    border_all: { style: :thin, color: "FF94A3B8" },
                    alignment: { horizontal: :center, vertical: :center })
  wb.style(:cell, font: { name: "Noto Sans CJK JP", size: 10 },
                  border_all: { style: :thin, color: "FFCBD5E1" },
                  alignment: { vertical: :center })
  wb.style(:qty, font: { name: "Noto Sans CJK JP", size: 10 },
                 number_format: "#,##0",
                 border_all: { style: :thin, color: "FFCBD5E1" },
                 alignment: { horizontal: :right, vertical: :center })
  wb.style(:jpy, font: { name: "Noto Sans CJK JP", size: 10 },
                 number_format: "¥#,##0",
                 border_all: { style: :thin, color: "FFCBD5E1" },
                 alignment: { horizontal: :right, vertical: :center })
  wb.style(:total_label, font: { name: "Noto Sans CJK JP", size: 10, bold: true },
                         fill: { pattern_type: :solid, foreground_color: "FFF1F5F9" },
                         border_all: { style: :thin, color: "FF94A3B8" },
                         alignment: { horizontal: :right, vertical: :center })
  wb.style(:total_jpy, font: { name: "Noto Sans CJK JP", size: 11, bold: true, color: "FF0F172A" },
                       fill: { pattern_type: :solid, foreground_color: "FFE2E8F0" },
                       number_format: "¥#,##0",
                       border_all: { style: :thin, color: "FF94A3B8" },
                       alignment: { horizontal: :right, vertical: :center })

  wb.sheet("請求書") do |s|
    s.page_setup(orientation: :portrait, paper_size: 9, fit_to_width: 1, fit_to_height: 1)
    s.sheet_properties(fit_to_page: true)
    s.header_footer(odd_header: "&C御請求書", odd_footer: "&L株式会社サンプル&RPage &P")
    s.print_options(grid_lines: false)

    s.column(0, width: 28)
    s.column(1, width: 10)
    s.column(2, width: 14)
    s.column(3, width: 16)

    s.merge("A1:D1")
    s.row(["御 請 求 書", nil, nil, nil], cell_styles: :title, height: 32)
    s.row([])
    s.row(["請求先: サンプル商事株式会社 御中", nil, "発行日:", "2026-05-01"], cell_styles: %i[section_label section_label meta meta])
    s.row(["件名: 2026年4月度システム利用料", nil, "請求番号:", "INV-2026-0401"], cell_styles: :meta)
    s.row([])

    s.row(%w[品目 数量 単価 金額], cell_styles: :header, height: 22)
    s.row(["クラウド基盤基本利用料", 1, 120_000, Xlsxrb.formula("B7*C7", cached_value: 120_000)], cell_styles: %i[cell qty jpy jpy], height: 20)
    s.row(["帳票出力エンジン追加ノード", 3, 25_000, Xlsxrb.formula("B8*C8", cached_value: 75_000)], cell_styles: %i[cell qty jpy jpy], height: 20)
    s.row(["導入・運用サポート", 2, 15_000, Xlsxrb.formula("B9*C9", cached_value: 30_000)], cell_styles: %i[cell qty jpy jpy], height: 20)

    s.row([nil, nil, "小計", Xlsxrb.formula("SUM(D7:D9)", cached_value: 225_000)], cell_styles: [nil, nil, :total_label, :total_jpy], height: 22)
    s.row([nil, nil, "消費税 (10%)", Xlsxrb.formula("ROUND(D10*0.1,0)", cached_value: 22_500)], cell_styles: [nil, nil, :total_label, :total_jpy], height: 22)
    s.row([nil, nil, "合計金額", Xlsxrb.formula("D10+D11", cached_value: 247_500)], cell_styles: [nil, nil, :total_label, :total_jpy], height: 24)
  end
end
