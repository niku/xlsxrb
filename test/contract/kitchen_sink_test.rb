# frozen_string_literal: true

require "test_helper"
require "stringio"
require_relative "../support/kitchen_sink_workbook"
require_relative "../support/xsd_validator"
require_relative "../support/excel_rules"

class KitchenSinkTest < Test::Unit::TestCase
  %i[stream build].each do |mode|
    test "kitchen-sink workbook (#{mode}) passes XSD, ExcelRules, reload, and streaming read" do
      bytes = KitchenSinkWorkbook.build_bytes(mode: mode)

      # Exceeds 64 KB compressed package size and exercises StreamWriter multi-chunk flush.
      assert_operator bytes.bytesize, :>, 65_536

      assert_empty XsdValidator.check(bytes), "#{mode}: XSD validation failed"
      assert_empty ExcelRules.check(bytes), "#{mode}: ExcelRules validation failed"

      wb = Xlsxrb.load(StringIO.new(bytes))
      assert_equal ["Summary & KPIs", "Sales Data (2026)", "Pivot Analysis", "日本語シート", "Hidden Config"],
                   wb.sheets.map(&:name)

      summary = wb.sheet("Summary & KPIs")
      assert_equal ["A1:E1"], summary.merged_cells
      assert_equal 2, summary.freeze_pane.row
      assert_equal 1, summary.freeze_pane.column
      assert_equal 2, summary.charts.size
      assert_equal 1, summary.images.size
      assert_equal 1, summary.comments.size
      assert_equal 1, summary.threaded_comments.size
      assert_equal 2, summary.hyperlinks.size
      assert_equal 3, summary.conditional_formats.size
      assert_equal 2, summary.data_validations.size

      sales = wb.sheet("Sales Data (2026)")
      assert_equal 2_001, sales.rows.size
      assert_equal 1, sales.tables.size
      assert_equal "SalesRecords", sales.tables.first.name

      assert_equal 1, wb.sheet("Pivot Analysis").pivot_tables.size
      assert_equal :hidden, wb.sheet("Hidden Config").state
      assert_equal true, wb.sheet("Hidden Config")["B2"].value
      assert_equal "Xlsxrb QA", wb.core_properties.creator
      assert_equal "KitchenSink", wb.custom_properties["Suite"].value

      # Streaming read reproduces the same sheet list and row counts without errors.
      stream_counts = {}
      Xlsxrb.read(StringIO.new(bytes)) do |ss|
        stream_counts[ss.name] = ss.each_row.count
      end
      assert_equal(
        {
          "Summary & KPIs" => 5,
          "Sales Data (2026)" => 2_001,
          "Pivot Analysis" => 6,
          "日本語シート" => 5,
          "Hidden Config" => 3
        },
        stream_counts
      )

      # Load -> write round-trip also conforms to XSD and ExcelRules.
      [wb, without_kept_parts(wb)].each do |workbook|
        resaved = Xlsxrb.write(workbook)
        assert_empty XsdValidator.check(resaved), "#{mode} resaved: XSD validation failed"
        assert_empty ExcelRules.check(resaved), "#{mode} resaved: ExcelRules validation failed"
      end
    end
  end

  test "kitchen-sink workbook supports Agile encryption and decryption" do
    password = "KitchenSinkPass!2026"
    encrypted = KitchenSinkWorkbook.build_bytes(mode: :stream, password: password)

    assert_true Xlsxrb::Ooxml::Crypto.encrypted?(encrypted)
    assert_raise(Xlsxrb::EncryptedFileError) { Xlsxrb.load(StringIO.new(encrypted)) }
    assert_raise(Xlsxrb::InvalidPasswordError) { Xlsxrb.load(StringIO.new(encrypted), password: "wrong") }

    wb = Xlsxrb.load(StringIO.new(encrypted), password: password)
    assert_equal 5, wb.sheets.size
    assert_equal 2_001, wb.sheet("Sales Data (2026)").rows.size
  end
end
