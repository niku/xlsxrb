# frozen_string_literal: true

require "test_helper"

class DateTimeStyleTest < Test::Unit::TestCase
  test "auto injects default date and time styles" do
    temp = Tempfile.new(["test_dates", ".xlsx"])
    Xlsxrb.write(temp.path) do |w|
      w.sheet("S") do |s|
        s.row([Date.new(2026, 1, 1), Time.new(2026, 1, 1, 12, 0, 0)])
      end
    end
    wb = Xlsxrb.load(temp.path)
    sheet = wb.sheets.first
    date_cell = sheet.rows.first.cells[0]
    time_cell = sheet.rows.first.cells[1]

    # style_index should be > 0 (0 is normal)
    assert date_cell.style_index.positive?
    assert time_cell.style_index.positive?

    # Ensure numFmt is associated with these styles
    date_xf = wb.styles.cell_format(date_cell.style_index)
    time_xf = wb.styles.cell_format(time_cell.style_index)

    assert date_xf.number_format_id.positive?
    assert time_xf.number_format_id.positive?
  end

  test "stream writer gives unstyled dates the default formats in rows with attributes" do
    io = StringIO.new
    Xlsxrb.write(io) do |w|
      w.sheet("S") do |s|
        s.row([Date.new(2026, 1, 1), Time.new(2026, 1, 1, 12, 0, 0)], height: 20)
        s.row([Date.new(2026, 1, 1), Time.new(2026, 1, 1, 12, 0, 0)])
      end
    end
    wb = Xlsxrb.load(StringIO.new(io.string))
    attr_row, plain_row = wb.sheets.first.rows

    assert_equal plain_row.cells.map(&:style_index), attr_row.cells.map(&:style_index)
    assert_equal "yyyy-mm-dd", wb.styles.number_format_code(wb.styles.cell_format(attr_row.cells[0].style_index).number_format_id)
    assert_equal "yyyy-mm-dd hh:mm:ss", wb.styles.number_format_code(wb.styles.cell_format(attr_row.cells[1].style_index).number_format_id)
  end

  test "stream writer gives dates a date variant of the row or column style they inherit" do
    d = Date.new(2026, 4, 1)
    t = Time.utc(2026, 4, 1, 9, 0, 0)
    io = StringIO.new
    Xlsxrb.write(io) do |w|
      w.style("b", bold: true)
      w.style("rb", border_right: { style: :thin })
      w.style("n", number_format: "0.00")
      w.sheet("s") do |s|
        s.column(1, column_style: "rb")
        s.row([d, d, d])
        s.row([d, d, d], cell_styles: ["b", nil, nil])
        s.row([d, d, t], row_style: "b")
        s.row([d, 5], row_style: { italic: true })
        s.row([d], row_style: "n")
      end
    end
    wb = Xlsxrb.load(StringIO.new(io.string))
    styles = wb.styles
    describe = lambda do |cell|
      xf = styles.cell_format(cell.style_index.to_i)
      font = styles.fonts[xf.font_id.to_i]
      [styles.number_format_code(xf.number_format_id.to_i) || "General", font&.bold? ? :bold : nil, font&.italic? ? :italic : nil, xf.border_id.to_i.positive? ? :border : nil].compact
    end

    rows = wb.sheets.first.rows.map { |row| row.cells.map(&describe) }
    assert_equal [["yyyy-mm-dd"], ["yyyy-mm-dd", :border], ["yyyy-mm-dd"]], rows[0]
    assert_equal [["yyyy-mm-dd", :bold], ["yyyy-mm-dd", :border], ["yyyy-mm-dd"]], rows[1]
    assert_equal [["yyyy-mm-dd", :bold], ["yyyy-mm-dd", :bold], ["yyyy-mm-dd hh:mm:ss", :bold]], rows[2]
    assert_equal [["yyyy-mm-dd", :italic], ["General", :italic]], rows[3]
    # A style with its own number format keeps it.
    assert_equal [["0.00"]], rows[4]
  end

  test "build gives dates the variant of the row or column style they inherit, as stream does" do
    d = Date.new(2026, 4, 1)
    t = Time.utc(2026, 4, 1, 9, 0, 0)
    block = lambda do |w|
      w.style("b", bold: true)
      w.style("rb", border_right: { style: :thin })
      w.style("n", number_format: "0.00")
      w.sheet("s") do |s|
        s.column(1, column_style: "rb")
        s.row([d, d, d])
        s.row([d, d, d], cell_styles: ["b", nil, nil])
        s.row([d, d, t], row_style: "b")
        s.row([d, 5], row_style: { italic: true })
        s.row([d], row_style: "n")
      end
    end
    describe = lambda do |io|
      wb = Xlsxrb.load(StringIO.new(io.string))
      styles = wb.styles
      wb.sheets.first.rows.map do |row|
        row.cells.map do |cell|
          xf = styles.cell_format(cell.style_index.to_i)
          font = styles.fonts[xf.font_id.to_i]
          [styles.number_format_code(xf.number_format_id.to_i) || "General", font&.bold? ? :bold : nil, font&.italic? ? :italic : nil, xf.border_id.to_i.positive? ? :border : nil].compact
        end
      end
    end

    stream = StringIO.new.tap { |io| Xlsxrb.write(io) { |w| block.call(w) } }
    build = StringIO.new.tap { |io| Xlsxrb.write(io, Xlsxrb.build { |w| block.call(w) }) }
    built_rows = describe.call(build)
    assert_equal([["yyyy-mm-dd", :bold], ["yyyy-mm-dd", :bold], ["yyyy-mm-dd hh:mm:ss", :bold]], built_rows[2])
    assert_equal([["yyyy-mm-dd"], ["yyyy-mm-dd", :border], ["yyyy-mm-dd"]], built_rows[0])
    assert_equal(describe.call(stream), built_rows)
  end

  test "stream writer gives dates the variant of the style they have" do
    d = Date.new(2026, 4, 1)
    io = StringIO.new
    Xlsxrb.write(io) do |w|
      w.style(:b, bold: true)
      w.sheet("S") do |s|
        s.row([d], cell_styles: :b)
        s.style(:i, italic: true)
        s.row([d], cell_styles: :i)
      end
    end
    wb = Xlsxrb.load(StringIO.new(io.string))
    styles = wb.styles
    fonts = wb.sheets.first.rows.map do |row|
      xf = styles.cell_format(row.cells.first.style_index.to_i)
      assert_equal "yyyy-mm-dd", styles.number_format_code(xf.number_format_id.to_i)
      font = styles.fonts[xf.font_id.to_i]
      [font&.bold?, font&.italic?]
    end

    assert_equal [[true, false], [false, true]], fonts
  end

  # Claims to be a Time through is_a?, as ActiveSupport::TimeWithZone does, without being
  # one, so `when Time` does not match it. It has the wall clock of a zone 9 hours ahead.
  class TimeLikeValue
    def initialize(utc) = @local = utc.getlocal("+09:00")
    def is_a?(klass) = klass == Time || super
    alias kind_of? is_a?
    %i[year month day hour min sec subsec utc_offset].each { |name| define_method(name) { @local.public_send(name) } }
    def to_s = @local.strftime("%Y-%m-%d %H:%M:%S %z")
  end

  test "Time-like values are written as date-times with their wall clock in both modes" do
    value = TimeLikeValue.new(Time.utc(2026, 4, 1, 0, 30, 0))
    expected_serial = Xlsxrb::Ooxml::Utils.datetime_to_serial(Time.new(2026, 4, 1, 9, 30, 0, "+09:00"))
    block = lambda do |w|
      w.style("b", bold: true)
      w.style("n", number_format: "hh:mm")
      w.sheet("S") do |s|
        s.row([value])
        s.row([value], row_style: "b")
        s.row([value], cell_styles: ["n"])
      end
    end

    files = { stream: StringIO.new.tap { |io| Xlsxrb.write(io) { |w| block.call(w) } } }
    built = Xlsxrb.build { |w| block.call(w) }
    assert_equal([expected_serial] * 3, built.sheets.first.rows.map { |row| row.cells.first.value })
    assert_equal([Time.utc(2026, 4, 1, 9, 30, 0)] * 3, built.sheets.first.rows.map { |row| row.cells.first.typed_value })
    files[:build] = StringIO.new.tap { |io| Xlsxrb.write(io, built) }

    files.each do |mode, io|
      wb = Xlsxrb.load(StringIO.new(io.string))
      styles = wb.styles
      cells = wb.sheets.first.rows.map { |row| row.cells.first }
      described = cells.map do |cell|
        xf = styles.cell_format(cell.style_index.to_i)
        [cell.value, styles.number_format_code(xf.number_format_id.to_i), styles.fonts[xf.font_id.to_i]&.bold? ? :bold : nil].compact
      end
      assert_equal([[expected_serial, "yyyy-mm-dd hh:mm:ss"], [expected_serial, "yyyy-mm-dd hh:mm:ss", :bold], [expected_serial, "hh:mm"]], described, mode.to_s)
    end
  end

  test "a formula with a Time-like result gets the format that one with a Time gets, whatever its style is" do
    time_like = TimeLikeValue.new(Time.utc(2026, 4, 1, 0, 30, 0))
    time = Time.new(2026, 4, 1, 9, 30, 0, "+09:00")
    formula = ->(result) { Xlsxrb.formula("NOW()", cached_value: result) }
    write = lambda do |value|
      lambda do |w|
        w.style(:b, bold: true)
        w.style(:n, number_format: "hh:mm")
        w.cell_style("Named", italic: true)
        w.sheet("S") do |s|
          s.column(2, column_style: :b)
          s.column(3, column_style: :n)
          s.column(4, column_style: "Named")
          s.row([formula.call(value)] * 5)
          s.row([formula.call(value)] * 2, cell_styles: %i[b n])
          s.row([formula.call(value)] * 2, cell_styles: "Named")
          s.row([formula.call(value), value], row_style: :b)
          s.row([1, formula.call(value)], row_style: :n)
          s.row([formula.call(value)], cell_styles: [{ underline: true }])
        end
      end
    end
    [->(block) { Xlsxrb.write(&block) }, ->(block) { Xlsxrb.write(Xlsxrb.build(&block)) }].each do |mode|
      files = [time_like, time].map { |value| mode.call(write.call(value)) }
      cells = files.map do |file|
        workbook = Xlsxrb.load(StringIO.new(file))
        workbook.sheets[0].rows.map do |row|
          row.cells.map do |cell|
            format = workbook.styles.cell_format(cell.style_index.to_i)
            font = workbook.styles.fonts[format.font_id.to_i]
            [cell.value, workbook.styles.number_format_code(format.number_format_id.to_i), font&.bold?, font&.italic?, format.cell_style_format_id]
          end
        end
      end
      assert_equal(cells[1], cells[0])
      date = "yyyy-mm-dd hh:mm:ss"
      assert_equal([[date, date, date, "hh:mm", date], [date, "hh:mm"], [date, date], [date, date], ["hh:mm", "hh:mm"], [date]], cells[0].map { |row| row.map { |cell| cell[1] } })
    end
  end

  test "build leaves the cell_styles array it is given unchanged" do
    styles = [nil, :b]
    wb = Xlsxrb.build do |w|
      w.style(:b, bold: true)
      w.sheet("S") do |s|
        s.row([Date.new(2026, 1, 1), 1], cell_styles: styles)
        s.row(["x", 2], cell_styles: styles)
      end
    end

    assert_equal [nil, :b], styles
    second_row = wb.sheets.first.rows[1]
    assert_nil second_row.cells[0].style_index
    assert_nil second_row.cells[0].number_format
  end

  test "stream writer with date1904 property serializes dates with 1904 epoch and reads back correctly" do
    target_date = Date.new(2026, 9, 27)
    target_time = Time.utc(2026, 9, 27, 12, 0, 0)
    temp = Tempfile.new(["test_date1904", ".xlsx"])

    Xlsxrb.write(temp.path) do |w|
      w.workbook_properties(date1904: true)
      w.sheet("Dates1904") do |s|
        s.row([target_date, target_time])
      end
    end

    # Verify workbook.xml contains date1904="1"
    reader = Xlsxrb::Ooxml::Reader.new(temp.path)
    assert_equal(true, reader.workbook_properties[:date1904])
    assert_true(reader.date1904?)

    # Verify resolved date and datetime cells match expected values
    resolved_cells = reader.cells(sheet: "Dates1904")
    assert_equal(target_date, resolved_cells["A1"])
    assert_equal(target_time, resolved_cells["B1"])

    # Verify Xlsxrb.read parses date1904? flag and cells
    wb = Xlsxrb.load(temp.path)
    assert_true(wb.date1904?)
    sheet = wb["Dates1904"]
    assert_equal(target_date, sheet["A1"].to_date)
    assert_equal(target_time, sheet["B1"].to_time)

    # Verify raw serial values in sheet XML are 1462 less than 1900 system
    sheet_xml = reader.send(:load_worksheet_xml, "Dates1904")
    assert_includes(sheet_xml, "<v>44830</v>")
  end

  test "in-memory Elements::Workbook with date1904 round-trips through Xlsxrb.write and Xlsxrb.read" do
    target_date = Date.new(2026, 9, 27)
    styles = {
      cell_formats: [
        { number_format_id: 0 },
        { number_format_id: 14 }
      ],
      number_formats: {}
    }
    cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: target_date, style_index: 1)
    row = Xlsxrb::Elements::Row.new(index: 0, cells: [cell])
    ws = Xlsxrb::Elements::Worksheet.new(name: "Sheet1", rows: [row])
    wb = Xlsxrb::Elements::Workbook.new(
      sheets: [ws],
      styles: styles,
      date1904: true
    )
    assert_true(wb.date1904?)

    temp = Tempfile.new(["test_in_memory_1904", ".xlsx"])
    Xlsxrb.write(temp.path, wb)

    # Read back and verify round-trip
    wb_read = Xlsxrb.load(temp.path)
    assert_true(wb_read.date1904?)
    assert_equal(target_date, wb_read["Sheet1"]["A1"].to_date)

    # Verify reading back in-memory binary string
    wb_buf = Xlsxrb.load(StringIO.new(File.binread(temp.path)))
    assert_true(wb_buf.date1904?)
    assert_equal(target_date, wb_buf["Sheet1"]["A1"].to_date)

    reader = Xlsxrb::Ooxml::Reader.new(temp.path)
    assert_equal(true, reader.workbook_properties[:date1904])
    assert_true(reader.date1904?)
    assert_equal(target_date, reader.cells(sheet: "Sheet1")["A1"])
  end

  test "DOM Ooxml::Writer with date1904 serializes dates with 1904 offset" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.workbook_property(:date1904, true)
    target_date = Date.new(2026, 9, 27)
    target_time = Time.utc(2026, 9, 27, 12, 0, 0)
    writer.set_cell("A1", target_date)
    writer.set_cell("B1", target_time)

    temp = Tempfile.new(["test_writer_1904", ".xlsx"])
    writer.write(temp.path)

    reader = Xlsxrb::Ooxml::Reader.new(temp.path)
    assert_equal(true, reader.workbook_properties[:date1904])
    cells = reader.cells(sheet: "Sheet1")
    assert_equal(target_date, cells["A1"])
    assert_equal(target_time, cells["B1"])
  end

  test "named column style applies its number format to Date and Time cells in build and stream" do
    target_date = Date.new(2026, 4, 1)
    target_time = Time.utc(2026, 4, 1, 9, 30, 0)

    mem_bytes = Xlsxrb.write(Xlsxrb.build do |b|
      b.style(:col_fmt, bold: true, italic: true, number_format: "#,##0.00")
      b.sheet("S") do |s|
        s.column(0, width: 14, column_style: :col_fmt)
        s.row([target_date])
        s.row([target_time])
      end
    end)

    stream_bytes = Xlsxrb.write do |sw|
      sw.style(:col_fmt, bold: true, italic: true, number_format: "#,##0.00")
      sw.sheet("S") do |s|
        s.column(0, width: 14, column_style: :col_fmt)
        s.row([target_date])
        s.row([target_time])
      end
    end

    [mem_bytes, stream_bytes].each do |bytes|
      wb = Xlsxrb.load(StringIO.new(bytes))
      ws = wb.sheet(0)
      [0, 1].each do |row_idx|
        cell = ws.rows[row_idx][0]
        xf = wb.styles.cell_format(cell.style_index)
        font = wb.styles.fonts[xf.font_id.to_i]
        fmt = wb.styles.number_format_code(xf.number_format_id.to_i)
        assert_true(font.bold?)
        assert_true(font.italic?)
        assert_equal("#,##0.00", fmt)
      end
    end
  end

  test "Time-like value in a column with a style gets the style a Time gets in build and stream" do
    time_like = TimeLikeValue.new(Time.utc(2026, 4, 1, 0, 30, 0))
    time = Time.new(2026, 4, 1, 9, 30, 0, "+09:00")
    # Two names with the same definition share a style id, so the id of the column style
    # does not tell which name the column was given.
    { { number_format: "#,##0.00" } => ["#,##0.00", "yyyy-mm-dd hh:mm:ss"], { italic: true } => ["yyyy-mm-dd hh:mm:ss"] * 2 }.each do |format, expected|
      block = lambda do |w|
        w.style(:other, bold: true)
        w.style(:col_fmt, bold: true, **format)
        w.sheet("S") do |s|
          s.column(0, column_style: :col_fmt)
          s.column(1, column_style: :other)
          s.row([time_like, time_like])
          s.row([time, time])
        end
      end

      [Xlsxrb.write(Xlsxrb.build(&block)), Xlsxrb.write(&block)].each do |bytes|
        wb = Xlsxrb.load(StringIO.new(bytes))
        formats, bold = wb.sheet(0).rows.map do |row|
          xfs = row.cells.map { |cell| wb.styles.cell_format(cell.style_index) }
          [xfs.map { |xf| wb.styles.number_format_code(xf.number_format_id.to_i) }, xfs.map { |xf| wb.styles.fonts[xf.font_id.to_i].bold? }]
        end.transpose
        assert_equal([expected, expected], formats)
        assert_equal(bold[1], bold[0])
        assert_equal(wb.sheet(0).rows[1].cells.map(&:value), wb.sheet(0).rows[0].cells.map(&:value))
      end
    end
  end

  test "Cell#formatted_value, Row#formatted_values, and StreamRow#formatted_values honor date1904 flag" do
    target_date = Date.new(2026, 4, 1)
    target_time = Time.utc(2026, 4, 1, 9, 30, 0)

    mem_bytes = Xlsxrb.write(Xlsxrb.build do |b|
      b.workbook_properties(date1904: true)
      b.sheet("S") { |s| s.row([target_date, target_time]) }
    end)

    stream_bytes = Xlsxrb.write do |sw|
      sw.workbook_properties(date1904: true)
      sw.sheet("S") { |s| s.row([target_date, target_time]) }
    end

    [mem_bytes, stream_bytes].each do |bytes|
      wb = Xlsxrb.load(StringIO.new(bytes))
      assert_true(wb.date1904?)
      row = wb.sheet(0).rows.first
      assert_equal("2026-04-01", row[0].formatted_value)
      assert_equal("2026-04-01 09:30:00", row[1].formatted_value)
      assert_equal(["2026-04-01", "2026-04-01 09:30:00"], row.formatted_values)

      stream_rows = []
      Xlsxrb.read(StringIO.new(bytes)) do |sheet|
        sheet.each { |sr| stream_rows << sr.formatted_values }
      end
      assert_equal([["2026-04-01", "2026-04-01 09:30:00"]], stream_rows)
    end
  end
end
