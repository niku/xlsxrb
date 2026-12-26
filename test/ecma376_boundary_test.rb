# frozen_string_literal: true

require "test_helper"

class Ecma376BoundaryTest < Test::Unit::TestCase
  test "1904 date system boundaries" do
    tmp = Tempfile.new(["1904_boundary", ".xlsx"])
    begin
      wb = Xlsxrb.build do |w|
        w.workbook_properties(date1904: true)
        w.sheet "Sheet1" do |s|
          s.row [Date.new(1904, 1, 1), Date.new(1904, 1, 2)]
        end
      end
      Xlsxrb.write(tmp.path, wb)

      read_wb = Xlsxrb.load(tmp.path)
      sheet = read_wb.sheets.first

      val1 = sheet.rows.first.cells[0].value
      val2 = sheet.rows.first.cells[1].value

      # In 1904 date system, Jan 1 1904 is day 0, Jan 2 1904 is day 1
      assert_equal 0, val1
      assert_equal 1, val2

      # A date before 1904 has no serial number in this date system, so the build raises.
      error = assert_raise(ArgumentError) do
        Xlsxrb.build do |w|
          w.workbook_properties(date1904: true)
          w.sheet "Sheet1" do |s|
            s.row [Date.new(1899, 12, 31)]
          end
        end
      end
      assert_equal("Date is before the 1904 date system epoch (1904-01-01)", error.message)
    ensure
      tmp.close
      tmp.unlink
    end
  end

  test "1900 date system leap year bugs" do
    tmp = Tempfile.new(["1900_boundary", ".xlsx"])
    begin
      wb = Xlsxrb.build do |w|
        w.workbook_properties(date1904: false)
        w.sheet "Sheet1" do |s|
          s.row [Date.new(1900, 2, 28), Date.new(1900, 3, 1), Date.new(1899, 12, 31)]
        end
      end
      Xlsxrb.write(tmp.path, wb)

      read_wb = Xlsxrb.load(tmp.path)
      sheet = read_wb.sheets.first

      # Serial 59 = Feb 28, 1900. Serial 61 = Mar 1, 1900 (due to Lotus 1-2-3 leap year bug)
      assert_equal 59, sheet.rows.first.cells[0].value
      assert_equal 61, sheet.rows.first.cells[1].value
      assert_equal 0, sheet.rows.first.cells[2].value
    ensure
      tmp.close
      tmp.unlink
    end
  end

  test "extreme format codes" do
    tmp = Tempfile.new(["extreme_format", ".xlsx"])
    begin
      wb = Xlsxrb.build do |w|
        w.sheet "Sheet1" do |s|
          s.style "extreme", number_format: "[Red][<=100];[Blue][>100]"
          s.row [50, 150], cell_styles: "extreme"
        end
      end
      Xlsxrb.write(tmp.path, wb)

      read_wb = Xlsxrb.load(tmp.path)
      sheet = read_wb.sheets.first

      assert_equal 50, sheet.rows.first.cells[0].value

      style_index = sheet.rows.first.cells[0].style_index
      xf = read_wb.styles.cell_format(style_index)
      num_fmt = read_wb.styles.number_format_code(xf.number_format_id)

      assert_equal "[Red][<=100];[Blue][>100]", num_fmt
    ensure
      tmp.close
      tmp.unlink
    end
  end

  test "OOXML string limits (32767 chars)" do
    tmp = Tempfile.new(["string_limits", ".xlsx"])
    begin
      wb = Xlsxrb.build(strict_excel_mode: false) do |w|
        w.sheet "Sheet1" do |s|
          s.row ["A" * 32_767, "B" * 32_768]
        end
      end
      Xlsxrb.write(tmp.path, wb)

      read_wb = Xlsxrb.load(tmp.path)
      sheet = read_wb.sheets.first

      assert_equal "A" * 32_767, sheet.rows.first.cells[0].value
      assert_equal "B" * 32_768, sheet.rows.first.cells[1].value
    ensure
      tmp.close
      tmp.unlink
    end
  end
end
